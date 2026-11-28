# Harness

Tools for working out unknown parts of the OPX format by experiment: change bytes in a chart, then run the original program's own code on the result to see what it does with them.

The parts:

- **`orgharness.mutate`** makes controlled changes to a file and always rewrites the footer checksums, so the program never rejects a mutant just for "Bad CRC".
- **`orgharness.app`** boots `ORGCHART.EXE` (the 1995 build, Notes.md §8) headless, opens a file in it and reports the verdict: accepted, or the message the program refuses it with. Any conversion messages the program shows are reported too.
- **`orgharness.run`** is the command line for opening files, sweeping a field's values and tracing what the program reads.
- **`orgharness.probes`** watches an open: `ReadTrace` records which bytes of the file the program's code reads, and which functions read them.
- **`orgharness.emu`** is the x86-32 emulator underneath (Unicorn). Every Win32 import is a Python stub: `winapi` (kernel), `user32` (a small window system), `gdi32` (device contexts that log every drawing call) and `other` (common dialogs, registry, OLE).
- **`orgharness.disasm`** disassembles the program with imports and exports named, and finds callers and function starts.

## Setup

```bash
brew install cabextract
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
.venv/bin/python -m pytest
```

The program is not committed as its own file. The first run extracts `ORGCHART.EXE` and `TEMPLATE.MSO` from `../Samples/msoc2.exe` into `.cache/`.

## Mutating files

```bash
.venv/bin/python -m orgharness.mutate dump ../Samples/Layout/OneBox.opx
.venv/bin/python -m orgharness.mutate check out/*.opx
.venv/bin/python -m orgharness.mutate edit ../Samples/Layout/OneBox.opx -o out/a.opx set=0x0051:24:u16=5 dup=0x0053
.venv/bin/python -m orgharness.mutate sweep ../Samples/Layout/OneBox.opx -d out/sweep 0x0051:24:u16 0:40
```

A record is selected as `ID`, `ID#N` (the Nth occurrence in file order, from 0) or `ID#*` (every occurrence). Offsets are payload offsets, as in Notes.md. Operations: `set`, `flip`, `delete`, `dup`, `truncate`, `extend` and `poke` (raw file offset). See `python -m orgharness.mutate -h`.

Sections have no length field, so deleting, duplicating or resizing a record only shifts the bytes after it. Only the footer needs rewriting.

## Opening files in the program

```bash
.venv/bin/python -m orgharness.run open ../Samples/Lots.opx
.venv/bin/python -m orgharness.run edit ../Samples/Layout/OneBox.opx set=0x0003:2:u16=1002
.venv/bin/python -m orgharness.run sweep ../Samples/Layout/OneBox.opx 0x0003:2:u16 999:1003
```

```
     999..1001  accepted
    1002..1003  refused 0x5E4: MS Organization Chart cannot open files with this version of OPX.
```

From Python:

```python
from orgharness.app import OrgChart

chart = OrgChart()            # boots the program once, about 0.3 s
verdict = chart.open(data)    # about 0.15 s per file
verdict.accepted, verdict.code, verdict.message, verdict.shown
```

How it works:

1. **Boot.** The program runs from its entry point. The C runtime starts, the program registers its window classes, builds the frame, the MDI client, the palette and the status bar, and creates its object store (a paged file in `C:\TEMP` on the virtual disk). It asks for a file (the stub cancels the dialog), and the run stops when it waits for input. That state is saved.
2. **Open.** Each `open` restores the saved state, puts the file at `C:\CHART.OPX` on the virtual disk and calls the exported `OEMOpenChart(path)`. That creates the document and chart windows and runs the OPX loader at `0x48B920`.
3. **Verdict.** The loader's return value is captured where it returns to its callers: 0 for accepted, otherwise the id of the string resource the program shows (`0x5DD`–`0x60E`). `shown` lists every message box, which includes the list of changes when a chart from another Org Plus edition is converted (Notes.md §6.1).

Things the stubs do on purpose:

- **Moveable memory works as on Windows.** `GlobalAlloc(GMEM_MOVEABLE)` returns a handle separate from the block, `GlobalReAlloc` keeps the handle, and a size-0 reallocation discards the block. The program's object store depends on all of this.
- **Window messages are delivered synchronously.** `SendMessage` and window creation run the window procedure as a nested emulated call.
- **Results are reproducible.** Memory is zeroed, and the time, tick count and font metrics are fixed.
- **Modal dialogs are answered with Cancel.** Common dialogs are cancelled too, and the registry is empty. OLE objects can't be created, but registering a class succeeds. What was asked for is in `emu.events`.

## Which bytes does the program read?

```bash
.venv/bin/python -m orgharness.run trace ../Samples/Layout/OneBox.opx
.venv/bin/python -m orgharness.run fields ../Samples/**/*.opx ../Samples/OPS/*.OPS
```

`trace` lists every record with the payload offsets the program read and the functions that read them (addresses to look up with `orgharness.disasm`). `fields` combines many files by record id and section, so offsets that no file had read are the ones the program ignores:

```
id     section                  count  lengths      read                     copied     never read
0x0051 4002/4003/4006/4007        134  36           2-3, 6-15, 18-33         -          0-1, 4-5, 16-17, 34-35
0x0054 4002/4003                  109  20           -                        0-19       -
```

How it works: every `_lread` from the chart maps the destination buffer back to file offsets. Hooks on the stack and the heap then record each instruction that reads a mapped byte, until the program overwrites it. Reads made by Python stubs (`lstrcpyA` and the like) count too.

- **Copies are followed when they are string moves** (`rep movsd`, and the C runtime's memcpy at `0x522244`). The destination stands for the same file bytes, so the function that later reads the copy is credited. Bytes that were copied but not read again during the open are listed as "copied". The canvas `0x0054` is one: it is kept as the default box layout.
- **Copies through a register are not followed** (`mov eax, [esi]; mov [edi], eax`). The function that made the copy is listed as the reader. That is why the canvas `0x0053` and `0x0092` look fully read by `0x48CA3B`.
- **"Read" means loaded, not used.** A field the open path stores and nothing ever uses (`0x0051` offset 24, say) still counts as read. To find out what a loaded value does, follow where it is stored.
- The checksum pass reads every byte. Those reads are kept apart in `trace.checksummed`.
- A traced open takes about 0.9 s, against 0.3 s without the trace.

## Lower level

```python
from orgharness.emu import Emulator
from orgharness import routines

emu = Emulator()
total, rotxor = routines.checksum(emu, data)  # the program's routine at 0x4C0880
```

- `emu.call(address, *args, budget=…)` calls a cdecl or stdcall function and returns EAX. A run fails with `EmuError` when it hits an import with no stub, makes a bad memory access, runs past its instruction budget, or (at the message loop) has nothing left to do. The error's `kind` says which.
- `emu.snapshot()` and `emu.restore()` save and roll back memory, registers and the stubs' state.
- `emu.watch(address, fn)` runs `fn(emu)` whenever execution reaches an address.
- `emu.files` is the virtual disk, keyed by upper-case path.
- `emu.messages` holds the text of every message box. `emu.api_log` lists every Win32 call with its arguments. `emu.gdi_log` lists every drawing call.
- `emu.strings` holds the string resources.

The executable is mapped at its preferred base (`0x400000`), so the addresses in Notes.md can be used as they are.

```bash
.venv/bin/python -m orgharness.disasm 0x48B920 -n 100 --no-stop
.venv/bin/python -m orgharness.disasm --callers 0x48B920
```

## Next steps

1. Diff the in-memory document after loading a baseline and a mutant.
2. Run open and then save (`OEMSaveChart`), and diff the output with the input.
3. Paint the chart window and replay `emu.gdi_log` as SVG.
4. Sweep values, and keep the mutants that reach code no earlier run reached.
