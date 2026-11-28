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

`trace` opens and paints a file. For every record it lists the payload offsets the program read, the functions that read them (addresses to look up with `orgharness.disasm`), the offsets it only copied, and the offsets the painter read. `fields` combines many files by record id and section, so offsets that no file had read are the ones the program ignores. It takes about 80 s for all the samples.

```
id     section                  count  lengths      read                     painted        copied       never read
0x0051 4002/4003/4006/4007        134  36           2-3, 6-15, 18-33         32-33          -            0-1, 4-5, 16-17, 34-35
0x009B 4002/4003                  109  10           2-3                      -              4-9          0-1
```

How it works: every `_lread` from the chart maps the destination buffer back to file offsets. Hooks on the stack, the heap and the program's global data then see each instruction that touches a mapped byte. Copies carry the mapping with them, so the function that finally looks at a value gets the credit rather than the one that moved it. The copies followed are:

- string moves (`rep movsd`, and the C runtime's memcpy);
- copies through a register (`mov reg, [file bytes]`, then `mov [dest], reg` or `push reg`). The store counts only when the code between the two is straight-line and leaves the register alone, which is checked by disassembling it, and the stored value is the one loaded;
- copies made by the Python stubs (`lstrcpyA`, `GlobalReAlloc` moving a block, `CopyRect`);
- bytes the program writes to its own temporary files and reads back.

A load whose register is then only stored counts as a copy. Any other instruction that touches a mapped byte (a compare, arithmetic, a load that is used) counts as a read. "copied" lists bytes that were moved but never read, during the open or the paint: `0x009B` offsets 4–9, for example, are kept for printing.

Limits:

- **Computed values aren't followed.** A colour rebuilt from its bytes (`mov al, [x]; shl eax, 8; or …`) is a read by the loader, and the painter's use of the result isn't traced back. That's why "painted" mostly shows text, the box shape and the shadow type. Use `effects` to see what a byte does.
- A traced open and paint takes about 0.8 s, against 0.16 s without the trace.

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
