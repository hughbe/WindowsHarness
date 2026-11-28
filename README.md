# Harness

Tools for working out unknown parts of the OPX format by experiment: change bytes in a chart, then run the original program's own code on the result to see what it does with them.

The parts:

- **`orgharness.mutate`** makes controlled changes to a file and always rewrites the footer checksums, so the program never rejects a mutant just for "Bad CRC".
- **`orgharness.app`** boots `ORGCHART.EXE` (the 1995 build, Notes.md §8) headless, opens a file in it and reports the verdict: accepted, or the message the program refuses it with. Any conversion messages the program shows are reported too.
- **`orgharness.run`** is the command line for opening files, sweeping a field's values and tracing what the program reads.
- **`orgharness.probes`** watches an open: `ReadTrace` records which bytes of the file the program's code reads, and which functions read them.
- **`orgharness.effects`** changes bytes one at a time and reports what the program then does differently.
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
.venv/bin/python -m orgharness.run fields $(find ../Samples -iname "*.opx" -o -iname "*.ops")
```

`trace` opens and paints a file. For every record it lists:
- the payload offsets the program used, and the functions that used them (addresses to look up with `orgharness.disasm`);
- the offsets it only kept;
- the offsets used while painting;
- the Win32 calls that received a value derived from them.

`fields` combines many files by record id and section, so an offset that no file used or kept is one the program ignores. It runs one process per CPU, and takes about 40 s for all the samples on 10 cores.

```
id     section                  count  lengths      used                     painted        copied       never read
0x0051 4002/4003/4006/4007        134  36           2-3, 6-15, 18-23, 28-33  10-15, 18-23, 28-30, 32-33 24-27        0-1, 4-5, 16-17, 34-35
0x0092 4002/4003/4006/4007        134  16           2-10, 12-14              2-10, 12-14    -            0-1, 11, 15
```

```
00049D 0x0092 4002/4003/4006/4007  len 16  used 2-10  by 425F90, … 49607A, …  copied 12-14  painted 2-10  calls ExcludeClipRect, ExtCreatePen, LineTo, MoveToEx, OffsetRect, Polygon, SetRect
```

How it works: this is taint tracking. Every `_lread` from the chart marks the bytes it fills with the file offsets they came from. A hook on every instruction, and on every memory access, passes the marks on:

- **Moves** (`mov`, `movzx`, `push`, `pop`, `movs`, `stos`, `lods`, `xchg`) carry the marks byte for byte.
- **Everything else** gives what it writes the union of its inputs' marks. That covers arithmetic, shifts, logic, `lea` and the flags. So a unit conversion, or a colour rebuilt from three bytes, stays connected to the file bytes.
- **Constants and `xor r, r`** clear what they write.
- **Stubs:** copies the Python stubs make (`lstrcpyA`, `GlobalReAlloc` moving a block, `CopyRect`) keep their marks, and so do bytes paged out to the program's temporary files.
- **Flag words are tracked bit by bit.** The program's two flag helpers (`0x4E43FC`, `0x4E443E`) turn a value into a bit with a branch. The trace records which bit each value set, and a `test` or `and` with a constant mask takes only the marks of the bits it selects.

An offset is **used** when a value derived from it decides something:
- a branch, `setcc`, `cmovcc` or `adc` consumes flags computed from it (`cmp [x], 3; jne …` uses x);
- it forms part of a memory address (an index, or a pointer);
- it is passed to a Win32 call, or a stub reads it (`lstrcmpA`, `TextOutA`).

It is **copied** (kept) when it was only moved or converted, during both the open and the paint. Notes.md §7 lists values the program stores but never uses, and the trace agrees: `0x0051` offset 24, `0x0020` offset 20, `0x0042` offset 2, and the flag from `0x0FFD` offset 6 are all kept and not used. `0x009B` offsets 4–9 are kept for printing.

Checked against `effects` on every byte of `ShadowBottom.opx` and `Lots.opx`, for the group, box, border, shadow, line and global records: each byte that changes the drawing is used, apart from the control-flow cases below.

Limits:

- **Control flow isn't followed.** A value tested by a branch is used, but whatever the branch then stores carries no marks. For example, `0x0022` offset 8 sets a flag that the open path branches on, and the drawing changes as a result. Its mark never reaches the painter, so it shows as used but not painted. `effects` shows such cases.
- **Addresses don't pass marks on.** `mov eax, [ebx]` with a marked ebx is a use of ebx, and gives eax only the marks of the bytes it loads.
- **Flag words written directly** lose their bit-by-bit marks and fall back to marks for the whole word. That is, words changed by something other than the two helpers, as when converting a chart from another edition. This happens in `3DGOLD.OPS`.
- **Speed:** a traced open and paint takes about 4 s, against 0.16 s without the trace.

## What does each byte do?

```bash
.venv/bin/python -m orgharness.run effects ../Samples/Layout/OneBox.opx --id 0x0053 --section 4007 --details
```

```
0x0053 4002/4003/4006/4007
    drawn    2, 4, 10-12
    same     0-1, 3, 5-9, 13-15
         2 drawn: call 38 Polygon: ((1, 1), (75, 1), …) -> ((0, 0), (72, 0), …)
         4 drawn: call 38: Polygon became PaintRgn
        10 drawn: call 43 Line: {… 'colour': 33554432} -> {… 'colour': 33554433}
```

`effects` changes each payload byte of the chosen records (XOR 0x01 and 0x80 by default; `--flip` picks others), fixes the footer, opens and paints the chart, and compares the result with the unchanged file. Each byte is reported as `refused`, `failed` (the program crashed or looped), `shown` (a different message, such as a conversion), `drawn` (with the first drawing call that changed) or `same`. Each run takes about 0.13 s.

"same" means nothing on screen changed for this file. A byte can still matter for printing, saving or editing, or in combination with other values, and a flip tries only one other value.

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
3. Replay `emu.gdi_log` as SVG, to see what a drawing difference looks like.
4. Sweep values, and keep the mutants that reach code no earlier run reached.
