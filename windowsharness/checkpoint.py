"""Checkpoints of a whole running setup: one or more emulators, the Python objects they and their stand-ins use, and
any other roots given (an Exchange server, say), put back exactly as they were, as often as needed.

Emulator.snapshot() saves an emulator's memory, registers and `state`, which is enough for a program that keeps
all its Python state there. A started Outlook keeps more: threads, windows, COM objects and the server it talks to,
reachable from closures and hooks as well as from the emulator. A deep copy can't be put back, because those closures
would still hold the old objects. So a checkpoint records the contents of every mutable object reachable from its
roots (dicts, lists, sets, bytearrays, closure cells, slots) and restore() puts those contents back into the same
objects. Objects made after the checkpoint are simply dropped by whatever held them.

Each emulator found also has its memory saved (the heap up to its top), its registers and its hooks: restore()
writes back only the pages that changed, unmaps memory mapped since, and removes hooks added since. Read-only
objects (cached DLL images, logged calls) aren't walked.
"""
from __future__ import annotations

import ctypes
import gc
import types
from typing import Any, Dict, Iterator, List, Optional, Tuple

from . import clock

PAGE = 0x1000
CHUNK = 16 * PAGE  # what a region's memory is looked through in
ZEROS = bytes(PAGE)
# Objects not walked: they never change once made, or aren't the program's state.
_OPAQUE_MODULES = ("pefile", "unicorn", "ctypes", "_ctypes", "threading", "socket", "_io", "_thread")
_ATOMIC = (int, float, complex, str, bytes, bool, type(None), range, slice, type, types.ModuleType,
           types.BuiltinFunctionType, types.CodeType)


class CheckpointError(TypeError):
    """A setup a checkpoint can't save."""


def _opaque(o) -> bool:
    """Whether an object isn't walked, which is the same for every object of its type."""
    if isinstance(o, _ATOMIC):
        return True
    module = type(o).__module__ or ""
    if module.split(".")[0] in _OPAQUE_MODULES:
        return True
    from .budget import Budget
    from .emu import ApiCall, Snapshot

    # A Budget's count is set by each call. An object whose class says so follows the state of something outside
    # Python that a restore changes by other means (emu.EngineSet, threads.Worker).
    return isinstance(o, (ApiCall, Snapshot, Budget)) or getattr(type(o), "checkpoint_opaque", False)


def _views(emu) -> Dict[int, Tuple[int, int, Any]]:
    """The emulator's mapped views of file-mapping sections, by address: (host address, size, the section's buffer).
    Unicorn maps each onto its section's host buffer (winapi.MapViewOfFileEx), shared with the other views."""
    views = {}
    for base, (section, offset, length, _) in emu.state.get("mapped_views", {}).items():
        buffer = section.get("buffer")
        if buffer is not None:
            views[base] = (ctypes.addressof(buffer) + offset, length, buffer)
    return views


def _hooks(uc) -> set:
    """The engine's hooks, without those that follow its memory map (Emulator._watch_bad_memory): restoring the map
    puts them back."""
    return set(uc._callbacks) - set(uc.__dict__.get("bad_memory_hooks", {}).values())


class _Region:
    """The bytes of a region of memory as they were, without those that can be had elsewhere: pages of zeros aren't
    kept, nor pages that are as in the image of the program or DLL mapped there. Of a started Outlook's memory that
    leaves about one page in twenty."""

    __slots__ = ("size", "image", "pages")

    def __init__(self, host: int, size: int, image=None):
        self.size, self.image = size, image
        self.pages: Dict[int, Optional[bytes]] = {}  # by offset; None for a page as in the image
        blank, data = bytes(CHUNK), None
        for start in range(0, size, CHUNK):
            data = ctypes.string_at(host + start, min(CHUNK, size - start))
            if data == blank:
                continue
            for at in range(0, len(data), PAGE):
                page = data[at:at + PAGE]
                if page != ZEROS[:len(page)]:
                    same = image is not None and image[start + at:start + at + PAGE] == page
                    self.pages[start + at] = None if same else page

    def changed(self, host: int) -> Iterator[Tuple[int, bytes]]:
        """(offset, what it was) for each page that is no longer as it was."""
        blank = bytes(CHUNK)
        for start in range(0, self.size, CHUNK):
            length = min(CHUNK, self.size - start)
            offsets = range(start, start + length, PAGE)
            data = ctypes.string_at(host + start, length)
            if data == blank and not any(at in self.pages for at in offsets):
                continue
            for at in offsets:
                size = min(PAGE, self.size - at)
                page = self.pages.get(at, ZEROS)
                page = self.image[at:at + size] if page is None else page[:size]
                if data[at - start:at - start + size] != page:
                    yield at, page


class _Memory:
    """One emulator's memory, registers and hooks."""

    def __init__(self, emu):
        self.emu = emu
        uc = emu.uc
        self.views = _views(emu)
        self.context = uc.context_save()
        self.clock = clock.now(emu)  # kept outside what saved_end gives of its region
        self.regions: List[Tuple[int, int, int, _Region]] = []
        images = {base: module.image for base, module in emu.modules.items()}
        images[emu.base] = emu.image
        for begin, end, perms in uc.mem_regions():
            last = emu.saved_end(begin, end)  # the heap up to its top, and so on
            region = _Region(emu.engine_set.host[begin][2], max(last - begin + 1, 0), images.get(begin))
            self.regions.append((begin, end, perms, region))
        self.hooks = _hooks(uc)

    def restore(self) -> None:
        from unicorn import UC_PROT_ALL

        emu = self.emu
        uc = emu.uc
        # Views first: one that isn't the same host buffer as at the checkpoint is unmapped, and each view of the
        # checkpoint is mapped onto its buffer again, so it stays shared with the section's other views.
        saved = {base: (host, length, buffer) for base, (host, length, buffer) in self.views.items()}
        for base, (host, length, _) in _views(emu).items():
            if saved.get(base, (None, None))[:2] != (host, length):
                emu.unmap_memory(base, length)
        now = {base: (host, length) for base, (host, length, _) in _views(emu).items()}
        for base, (host, length, buffer) in saved.items():
            if now.get(base) != (host, length):
                for begin, end, _ in list(uc.mem_regions()):
                    if begin < base + length and base <= end:
                        emu.unmap_memory(begin, end - begin + 1)
                emu.map_memory(base, length, UC_PROT_ALL, host, buffer)
        in_view = lambda address: any(b <= address < b + n for b, (_, n, _) in saved.items())
        kept = {begin for begin, _, _, _ in self.regions}
        for begin, end, _ in list(uc.mem_regions()):
            if begin not in kept and not in_view(begin):
                emu.unmap_memory(begin, end - begin + 1)
        mapped = {begin: (end, perms) for begin, end, perms in uc.mem_regions()}
        # What the run being undone keeps of each region (the heap up to its present top), before its top goes back
        kept = {begin: self.emu.saved_end(begin, end) for begin, (end, _) in mapped.items()}
        for begin, end, perms, data in self.regions:
            now_at = mapped.get(begin)
            if now_at is not None and now_at[0] != end and not in_view(begin):  # cut in two since, or mapped anew
                emu.unmap_memory(begin, now_at[0] - begin + 1)
                now_at = None
            if now_at is None and not in_view(begin):
                emu.map_memory(begin, end - begin + 1, perms)
            elif (now_at is not None and now_at[1] != perms) or (in_view(begin) and now_at != (end, perms)):
                emu.protect_memory(begin, end - begin + 1, perms)
            # Write back only the pages that changed, so code that didn't change keeps its translations.
            for at, page in data.changed(emu.engine_set.host[begin][2]) if data.size else ():
                uc.mem_write(begin + at, page)
                emu.drop_code(begin + at, begin + at + len(page))
        for begin, end, perms, data in self.regions:
            if begin in kept:
                self.emu.zero_after(begin + data.size, kept[begin])
        for handle in _hooks(uc) - self.hooks:
            uc.hook_del(handle)
        clock.set_now(emu, self.clock)
        uc.context_restore(self.context)

    def unchanged(self) -> bool:
        uc = self.emu.uc
        if _hooks(uc) != self.hooks or clock.now(self.emu) != self.clock:
            return False
        if [(b, e, p) for b, e, p in uc.mem_regions()] != [(b, e, p) for b, e, p, _ in self.regions]:
            return False
        host = self.emu.engine_set.host
        return not any(True for begin, _, _, data in self.regions for _ in data.changed(host[begin][2]))


class Checkpoint:
    """Everything reachable from `roots`, and the memory of every emulator among it, as it is now."""

    def __init__(self, *roots: Any):
        from .emu import Emulator, HostCopy

        self.roots = roots
        self.contents: List[Tuple[str, Any, Any]] = []
        self.memories: List[_Memory] = []
        seen = set()
        stack = list(roots)
        opaque: Dict[type, bool] = {}
        while stack:
            o = stack.pop()
            skip = opaque.get(type(o))
            if skip is None:
                skip = opaque[type(o)] = _opaque(o)
            if skip or id(o) in seen:
                continue
            seen.add(id(o))
            if isinstance(o, Emulator):
                from . import threads

                if threads.parked(o):
                    # Its Python frames and open runs are on a host thread, which a checkpoint can't save.
                    raise CheckpointError("a checkpoint can't save a thread that waits inside a callback")
                self.memories.append(_Memory(o))
            if isinstance(o, dict):
                self.contents.append(("dict", o, dict(o)))
                stack.extend(dict.keys(o))
                stack.extend(dict.values(o))  # not a Files' own values(), which reads every file
            elif isinstance(o, list):
                self.contents.append(("list", o, list(o)))
                stack.extend(o)
            elif isinstance(o, set):
                self.contents.append(("set", o, set(o)))
                stack.extend(o)
            elif isinstance(o, HostCopy) and _as_on_host(o):
                self.contents.append(("host copy", o, None))  # its bytes are in the file
            elif isinstance(o, bytearray):
                self.contents.append(("bytearray", o, bytes(o)))
            elif isinstance(o, ctypes.Array) and o._type_ is ctypes.c_char:
                self.contents.append(("buffer", o, o.raw))  # a host buffer, as a file mapping's section has
            elif isinstance(o, (tuple, frozenset)):
                stack.extend(o)
            elif isinstance(o, types.FunctionType):
                for cell in o.__closure__ or ():
                    try:
                        value = cell.cell_contents
                    except ValueError:
                        continue
                    self.contents.append(("cell", cell, value))
                    stack.append(value)
                stack.extend(o.__defaults__ or ())
            elif isinstance(o, types.MethodType):
                stack.append(o.__self__)
                stack.append(o.__func__)
            elif isinstance(o, (types.GeneratorType, types.CoroutineType)):
                raise TypeError(f"a checkpoint can't save a running {type(o).__name__}")
            else:
                if hasattr(o, "__dict__"):
                    stack.append(o.__dict__)
                slots = [s for k in type(o).__mro__ for s in getattr(k, "__slots__", ()) if s != "__dict__"]
                if slots:
                    values = {s: getattr(o, s) for s in slots if hasattr(o, s)}
                    self.contents.append(("slots", o, values))
                    stack.extend(values.values())

    def unchanged(self, ignore: Tuple[Tuple[Any, str], ...] = ()) -> bool:
        """Whether everything is as it was at the checkpoint: the same objects in every container, and the same
        memory and hooks. `ignore` names (object, attribute) pairs that may differ."""
        skip = {(id(o.__dict__), name) for o, name in ignore}
        for memory in self.memories:
            if not memory.unchanged():
                return False
        for kind, o, saved in self.contents:
            if kind == "dict":
                keys = set(o) ^ set(saved)
                if any((id(o), k) not in skip for k in keys):
                    return False
                if any(not (_same(dict.__getitem__(o, k), v) or _same_file(dict.__getitem__(o, k), v))
                       and (id(o), k) not in skip for k, v in saved.items() if k in o):
                    return False
            elif kind == "list":
                if len(o) != len(saved) or not all(map(_same, o, saved)):
                    return False
            elif kind == "set":
                if o != saved:
                    return False
            elif kind == "bytearray":
                if o != saved:
                    return False
            elif kind == "host copy":
                if not _as_on_host(o):
                    return False
            elif kind == "buffer":
                if o.raw != saved:
                    return False
            elif kind == "cell":
                try:
                    if not _same(o.cell_contents, saved):
                        return False
                except ValueError:
                    return False
            else:
                if any(not hasattr(o, k) or not _same(getattr(o, k), v) for k, v in saved.items()):
                    return False
        return True

    def restore(self) -> None:
        from . import threads
        from .emu import host_file

        for memory in self.memories:  # threads parked since, in any process: ended first, so nothing of theirs runs
            machine = memory.emu.__dict__.get("machine")
            for emu in list(machine["processes"].values()) if machine else [memory.emu]:
                threads.end_parked(emu)
        for memory in self.memories:
            memory.restore()
        for kind, o, saved in self.contents:
            if kind == "dict":
                o.clear()
                o.update(saved)
            elif kind == "list":
                o[:] = saved
            elif kind == "set":
                o.clear()
                o.update(saved)
            elif kind == "bytearray":
                o[:] = saved
            elif kind == "host copy":
                if not _as_on_host(o):
                    o[:] = host_file(o.path)[:]
            elif kind == "buffer":
                if o.raw != saved:
                    ctypes.memmove(o, saved, len(saved))
            elif kind == "cell":
                o.cell_contents = saved
            else:
                for name, value in saved.items():
                    object.__setattr__(o, name, value)


def _as_on_host(copy) -> bool:
    """Whether a file read from the host is as it is there."""
    from .emu import host_file

    try:
        return copy == host_file(copy.path)
    except (OSError, AttributeError):  # the file is gone, or this is a copy of a HostCopy
        return False


def _same_file(now, saved) -> bool:
    """Whether a file of an emulated disk that nothing had opened at the checkpoint has only been read since."""
    from .emu import HostCopy, HostFile

    return type(saved) is HostFile and type(now) is HostCopy and now.path == saved.path and _as_on_host(now)


def _same(a, b) -> bool:
    return a is b or (type(a) is type(b) and isinstance(a, _ATOMIC) and a == b)


# ----- reusing a setup -----------------------------------------------------

_REUSED = {}  # key: (roots, the checkpoint when made, {what was run from it: a later checkpoint}), oldest use first
_BY_EMULATOR = {}  # id(emulator): its _REUSED entry
KEEP = 2  # setups kept per process: each holds its emulators (hundreds of MB once Outlook has started)


def reuse(key, make) -> tuple:
    """The roots make() returns (an emulator and the server it uses, say), made once per process for `key`; each
    later call puts them back as make() left them, in far less time than making them again. With the environment
    variable HARNESS_NO_REUSE set, every call makes them afresh (to compare, or to rule reuse out)."""
    import os

    if os.environ.get("HARNESS_NO_REUSE"):
        return tuple(make())
    entry = _REUSED.pop(key, None)
    if entry is None:
        if len(_REUSED) >= KEEP:
            while len(_REUSED) >= KEEP:
                _forget(next(iter(_REUSED)))
            gc.collect()  # before the new one is made: a setup's objects refer to each other
        roots = tuple(make())
        entry = _REUSED[key] = (roots, Checkpoint(*roots), {})
        from .emu import Emulator

        for root in roots:
            if isinstance(root, Emulator):
                _BY_EMULATOR[id(root)] = entry
    else:
        entry[1].restore()
    _REUSED[key] = entry
    return entry[0]


def _forget(key) -> None:
    for root in _REUSED.pop(key)[0]:
        _BY_EMULATOR.pop(id(root), None)


def made(emu):
    """For an emulator from reuse(), still just as make() left it apart from `on_idle` (a driver's steps): its
    (roots, dict of later checkpoints by what was run). Otherwise None."""
    entry = _BY_EMULATOR.get(id(emu))
    if entry is None or not entry[1].unchanged(ignore=((emu, "on_idle"),)):
        return None
    return entry[0], entry[2]


def reuse_restore(emu) -> None:
    """Put an emulator from reuse(), and the other roots made with it, back as make() left them."""
    _BY_EMULATOR[id(emu)][1].restore()
