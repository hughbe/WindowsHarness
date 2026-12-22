"""Static thread-local storage: the data a module declares with __declspec(thread), which the PE format's TLS
directory (IMAGE_DIRECTORY_ENTRY_TLS, the .tls section) describes, as Windows' loader sets it up. This follows
Wine's loader (dlls/ntdll/loader.c: alloc_tls_slot, alloc_thread_tls, call_tls_callbacks, MODULE_InitDLL):

* A module whose directory has data, zero fill or callbacks gets the first free index of the process's TLS
  modules when it is loaded, and the loader writes that index to the directory's AddressOfIndex.
* Each thread's TEB holds at +0x2C (ThreadLocalStoragePointer) an array of block pointers, one per index (room for
  32 to start with, doubled when more modules need one). At a module's index is the thread's own block: a copy of
  the module's template (StartAddressOfRawData up to EndAddressOfRawData) followed by SizeOfZeroFill zero bytes.
  Code reaches its variable as fs:[0x2C], then [array + 4 * index], then an offset into the block.
* A module loaded while threads run gets a block in each of them. A new thread gets a block for every module.
* The module's TLS callbacks (the null-terminated list at AddressOfCallBacks) are called as its entry point is,
  (module, reason, NULL), just before it, for process and thread attach.

A thread's array is made the first time it needs one (a module with TLS data loaded, or a thread started after
one was), so programs without static TLS leave the heap as it was."""

import struct
from typing import Dict, Iterator, List, NamedTuple, Optional, Tuple

FIRST_COUNT = 32  # Wine's starting tls_module_count
IMAGE_DIRECTORY_ENTRY_TLS = 9


class Directory(NamedTuple):
    """IMAGE_TLS_DIRECTORY32 or 64. Its addresses are virtual addresses in the mapped image."""
    start: int
    end: int
    index_address: int
    callbacks: int
    zero_fill: int
    characteristics: int


def directory(emu, base: int, pe) -> Optional[Directory]:
    """The TLS directory of the module mapped at `base`, read from its mapped (relocated) image, or None."""
    entries = pe.OPTIONAL_HEADER.DATA_DIRECTORY
    if len(entries) <= IMAGE_DIRECTORY_ENTRY_TLS or not entries[IMAGE_DIRECTORY_ENTRY_TLS].VirtualAddress:
        return None
    form = f"<4{emu.arch.code}2I"
    return Directory(*struct.unpack(form, emu.read(base + entries[IMAGE_DIRECTORY_ENTRY_TLS].VirtualAddress,
                                                   struct.calcsize(form))))


def _state(emu) -> dict:
    """The process's TLS modules: `slots` holds each index's directory (None for a free one), `count` the length
    of every thread's array, `bases` each module's index."""
    return emu.__dict__.setdefault("_static_tls", {"slots": [], "count": FIRST_COUNT, "bases": {}})


def _block(emu, d: Directory) -> int:
    """A thread's copy of the module's template, then its zero fill."""
    size = d.end - d.start
    block = emu.alloc(size + d.zero_fill)
    if size:
        emu.write(block, emu.read(d.start, size))
    if d.zero_fill:
        emu.write(block + size, bytes(d.zero_fill))
    return block


def _new_array(emu) -> int:
    """A thread's pointer array with a block for every TLS module (alloc_thread_tls)."""
    st = _state(emu)
    array = emu.alloc(emu.pointer_size * st["count"])
    for i, d in enumerate(st["slots"]):
        if d is not None and (d.end - d.start or d.zero_fill):
            emu.put_ptr(array + emu.pointer_size * i, _block(emu, d))
    return array


def _tebs(emu) -> Iterator[Tuple[int, object]]:
    """Each running thread's ThreadLocalStoragePointer, as (value, thread): the running thread's (thread None) is in
    the TEB's memory, the others' in their saved TEBs (threads.py swaps the TEB as it switches)."""
    from .emu import TEB_BASE

    at = emu.arch.tls_pointer
    yield emu.ptr(TEB_BASE + at), None
    st = emu.__dict__.get("_threads")
    for tid, t in (st["threads"].items() if st else ()):
        if tid != st["current"] and t.teb and t.state != "done":
            yield emu.arch.unpack(t.teb[at:at + emu.pointer_size])[0], t


def _set_pointer(emu, thread, value: int) -> None:
    from .emu import TEB_BASE

    if thread is None:
        emu.put_ptr(TEB_BASE + emu.arch.tls_pointer, value)
    else:
        teb = bytearray(thread.teb)
        teb[emu.arch.tls_pointer:emu.arch.tls_pointer + emu.pointer_size] = emu.arch.pack(value)
        thread.teb = bytes(teb)


def module_loaded(emu, base: int, pe) -> Optional[int]:
    """A module was mapped at `base` and its imports bound: give its TLS directory, if it has one with data, zero
    fill or callbacks, an index and a block in every running thread (alloc_tls_slot). Returns the index, or None."""
    d = directory(emu, base, pe)
    if d is None or not (d.end - d.start or d.zero_fill or d.callbacks):
        return None
    st = _state(emu)
    slots: List[Optional[Directory]] = st["slots"]
    index = next((i for i, s in enumerate(slots) if s is None), len(slots))
    old_count = st["count"]
    while index >= st["count"]:
        st["count"] *= 2
    for pointer, thread in list(_tebs(emu)):
        if not pointer:
            pointer = _new_array(emu)  # the thread's array, made now that a module needs one
        elif st["count"] > old_count:
            grown = emu.alloc(emu.pointer_size * st["count"])
            emu.write(grown, emu.read(pointer, emu.pointer_size * old_count))
            pointer = grown
        emu.put_ptr(pointer + emu.pointer_size * index, _block(emu, d))
        _set_pointer(emu, thread, pointer)
    emu.put_u32(d.index_address, index)
    if index == len(slots):
        slots.append(d)
    else:
        slots[index] = d
    st["bases"][base] = index
    return index


def thread_array(emu) -> int:
    """The pointer array for a thread being created: one with a block for every TLS module, or 0 while no module
    has TLS data (the array is made when one is loaded)."""
    st = emu.__dict__.get("_static_tls")
    return _new_array(emu) if st and st["slots"] else 0


def has_slot(emu, base: int) -> bool:
    """The module at `base` got a TLS index when it was loaded (its TlsIndex is -1 in Wine's terms), so its TLS
    callbacks are called."""
    st = emu.__dict__.get("_static_tls")
    return bool(st) and base in st["bases"]


def call_callbacks(emu, base: int, pe, reason: int) -> None:
    """The module's TLS callbacks, each called as callback(module, reason, NULL), in their list's order, when the
    module got a TLS index (call_tls_callbacks)."""
    if not has_slot(emu, base):
        return
    d = directory(emu, base, pe)
    if d is None or not d.callbacks:
        return
    entry = d.callbacks
    while True:
        callback = emu.ptr(entry)
        if not callback:
            return
        emu.call(callback, base, reason, 0)
        entry += emu.pointer_size


def blocks(emu) -> Dict[int, int]:
    """The running thread's block for each TLS index (for tests and checks)."""
    from .emu import TEB_BASE

    array = emu.ptr(TEB_BASE + emu.arch.tls_pointer)
    st = emu.__dict__.get("_static_tls")
    if not array or not st:
        return {}
    return {i: emu.ptr(array + emu.pointer_size * i) for i, d in enumerate(st["slots"]) if d is not None}
