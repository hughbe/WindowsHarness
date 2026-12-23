# WindowsHarness

Run old Windows programs headless, to find out what they do. The programs' own code runs in [Unicorn](https://www.unicorn-engine.org) (x86, in 64-bit, 32-bit and 16-bit protected mode), and every call into Windows goes to a Python stand-in: kernel, window system, GDI with real font metrics, common controls and dialogs, the registry, COM and OLE, MAPI, RPC and a network. A program is driven through its own menus, dialogs, mouse and keyboard, and what it shows, draws and saves is recorded.

It started in [OrgPlusChartReader](https://github.com/hughbe/OrgPlusChartReader) as the harness that runs Microsoft Organization Chart 2.0 (`ORGCHART.EXE`) to settle its file format, and grew to run:

- Microsoft Organization Chart 2.0's `ORGCHART.EXE` (1995);
- Outlook 97: `OUTLOOK.EXE` itself, its Rules Wizard (`RULESWIZ.DLL`), Exchange's Inbox and Out of Office Assistants (`EMSUIX32.DLL`), and Windows Messaging's own MAPI (`MAPI32.DLL`, `MSPST32.DLL`, `CONTAB32.DLL`), talking to an Exchange server modelled in Python (`exchange`, `exstore`);
- the MAPI and Personal Folders provider of Outlook 98 to 2024 and of Microsoft 365 (`messaging`), those of Outlook 2016 and later being 64-bit;
- Org Plus for Windows 3.0's 16-bit `OPW.EXE` and the DLLs on its disc (`win16`).

It is used by these repositories, cloned beside it:

- **[OrgPlusChartReader](https://github.com/hughbe/OrgPlusChartReader)** (`Harness/`, the `orgharness` package): Org Chart's driver (`orgharness.app`), the sample generator, the layout probes and the findings tests;
- **[OutlookRulesReader](https://github.com/hughbe/OutlookRulesReader)**: Outlook 97 rules files made by Outlook 97 itself (`ruleswiz`, `o97corpus`, `rwzparity`);
- **[PstReader](https://github.com/hughbe/PstReader)**: PST files made by the Personal Folders providers of Outlook 97 to 2019 (`messaging`, `realmapi`).

## Setup

```bash
brew install cabextract
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
.venv/bin/python -m pytest -n 6
```

Another project uses it with `pip install -e ../WindowsHarness`.

The emulator's budget (`windowsharness.budget`) is a few lines of C, compiled into `.cache` with the system's C compiler (`cc`, from Xcode's command-line tools) the first time; without one a slower Python hook counts the same blocks.

Text is measured with the TrueType fonts in macOS's `/System/Library/Fonts/Supplemental`, so faithful text layout needs macOS.

## The programs

None of the programs is committed. `binary.path(name)` finds each the first time it's needed, checks its SHA-256 where one is known, and keeps it in `.cache` (or wherever `WINDOWSHARNESS_CACHE` points):

| Program | Where it comes from |
|---|---|
| `ORGCHART.EXE`, `TEMPLATE.MSO` | `msoc2.exe`, Microsoft Organization Chart 2.0's installer: `../OrgPlusChartReader/Samples/msoc2.exe`, or `ORGCHART_INSTALLER` |
| `RULESWIZ.DLL` | Outlook 97's Rules Wizard installer `RulesWiz.exe`: `../OutlookRulesReader/docs/Internals/RulesWiz.exe`, or `RULESWIZ_INSTALLER` |
| Outlook 97's files (`OUTLOOK.EXE`, `EMSUIX32.DLL`, `MAPI32.DLL`, …) | The Outlook 97 CD image: `~/Downloads/microsoft-outlook-97.iso`, or `OUTLOOK97_ISO` (needs `bsdtar`) |
| `ADCONTAC.DLL` | `AdContac.exe`, or `ADCONTAC_ARCHIVE` |
| `OPW.EXE` and its DLLs | The Org Plus for Windows 3.0 disc, read by OrgPlusChartReader's `orgharness.orgplus3` (`ORGPLUS3_ISO`) |

The Outlook 97 and Rules Wizard tests are skipped when their installers aren't found. Most other tests run `ORGCHART.EXE`, so they need `msoc2.exe`.

## The modules

| Module | What it is |
|---|---|
| `arch` | The processor a machine runs: 32-bit x86 or x64, with the registers, calling convention, structure layouts and thread and process blocks of each. |
| `binary` | Find the programs the harness runs, extracting them the first time. |
| `cfb` | Compound files ([MS-CFB]), the format of OLE structured storage: reading one into a tree of storages and streams, and writing a tree back out. |
| `cfg` | Control-flow graphs of ORGCHART.EXE's functions, for following control dependence. |
| `checkpoint` | Checkpoints of a whole running setup: one or more emulators, the Python objects they and their stand-ins use, and any other roots given (an Exchange server, say), put back exactly as they were, as often as needed. |
| `clock` | Time on the emulated machine: one clock, in microseconds since the machine started, so runs repeat. |
| `collation` | Comparing strings as Windows NT does (CompareString, and lstrcmp and lstrcmpi, which call it), for the ANSI code page 1252. |
| `com` | COM's class objects across the machine's processes, as Windows' COM and its service control manager (SCM) give them out. |
| `comctl32` | COMCTL32: image lists, the drag image, toolbars made with CreateToolbarEx, and the calls exported by ordinal only. |
| `comdlg32` | COMDLG32's Open and Save As dialogs (GetOpenFileNameA, GetSaveFileNameA), modelled on Windows NT 4.0's Explorer-style dialog. |
| `comtrace` | Log the calls a module makes through vtables and function pointers: COM and MAPI interface calls into other emulated DLLs, which never pass through a stub and so never reach Emulator.call_observers. |
| `coverage` | Branch coverage of a program's code in the emulator: which sides of its conditional branches ever ran. |
| `dialogs` | Modal dialogs that run for real, answered by scripts. |
| `disasm` | Disassemble a program with imports and exports annotated. |
| `emsuix` | Exchange's Inbox Assistant and Out of Office Assistant (EMSUIX32.DLL, 5.0.1457.3), run headless. |
| `emu` | Run code from a 32-bit Windows program headless in an x86-32 emulator. |
| `exchange` | A Microsoft Exchange Server for the Exchange client providers on the Outlook 97 CD (EMSABP32.DLL, the address book, and EMSMDB32.DLL, the information store), in Python. |
| `exstore` | The information store behind exchange.Emsmdb: mailboxes of folders and messages, and the remote operations (ROPs) the client sends in EcDoRpc's buffer, from Microsoft's MS-OXCROPS, MS-OXCSTOR, MS-OXCFOLD, MS-OXCTABL, MS-OXCPRPT, MS-OXCMSG and MS-OXORULE. |
| `filesystem` | The disk a program sees: files in emu.files ({upper-case full path: bytearray}), directories, a current directory, attributes and times, as Windows' file system calls present them. |
| `fonts` | Real font metrics for the emulated GDI. |
| `forks` | Many pieces of work from one started emulator, each in a child process forked from it, so that starting a program is paid for once and a result depends on its own piece alone. |
| `gdi16` | GDI for a 16-bit program (`win16`), headless. |
| `gdi32` | GDI with no screen: objects and device contexts that keep their state, and a log of every drawing call. |
| `kernel` | KERNEL32 calls beyond the basics: initialisation files, locale and time formatting in both character sets, system information, and starting other programs (which only records what was asked: nothing else runs). |
| `kernel16` | KERNEL for a 16-bit program (`win16`): task start-up, global and local memory, files (through OpenFile, the `_l` calls and DOS's int 21h), profiles, atoms and strings. |
| `images` | Programs' images, moved to where they are mapped and kept in files in `.cache/images` (or wherever `WINDOWSHARNESS_IMAGES` points), so that processes share their memory. At most 2 GB. |
| `leaf64` | The calls that 64-bit programs make most often, answered in machine code instead of Python. |
| `listview` | COMCTL32's list view (SysListView32), as comctl32 4.7x behaves, for the report view programs of the time use. |
| `mailserver` | An Internet mail server on the machine's network (network.py): POP3 (RFC 1939) for collecting mail, and SMTP (RFC 821) for sending it. |
| `mapi` | Stand-ins for MAPI: the MAPI32 calls and the objects a MAPI client uses. |
| `mapistore` | A MAPI message store that keeps its folders and messages: what a store provider (Personal Folders, a mailbox) gives a client, kept in Python. |
| `mapisvc` | Message services: MAPISVC.INF, and IMsgServiceAdmin over a profile. |
| `mapisys` | The MAPI subsystem around a client: initialisation, profiles and profile administration. |
| `mapiutil` | MAPI32's utility calls that are not about profiles, sessions or stores: streams on files, and the property-value helpers. |
| `messaging` | Windows Messaging, MAPI and its Personal Folders provider, as each version of Outlook from 97 to 2019 installs it. |
| `mlang` | A stand-in for MLang (MLANG.DLL), the code page library, for 64-bit machines. |
| `msvcrt` | Python stand-ins for the Microsoft C runtime (MSVCRT.DLL) calls a program imports. |
| `native` | Small C functions, compiled once with the system's C compiler; without a compiler, runs give the same results more slowly. |
| `ndr` | NDR, the data representation of DCE RPC, as Windows NT 4.0's RPC run-time (RPCRT4.DLL) marshals it for the stubs MIDL generates: the interpreted ones (NdrClientCall, with an Oi procedure format string) and the inline ones, which call the run-time's helpers for each type (NdrPointerMarshall, NdrGetBuffer, NdrSendReceive and the rest). |
| `ne` | 16-bit Windows (NE) executables read statically: their resources (dialogs, string tables), segments, entry points and relocations, disassembled with their imports named. |
| `network` | The machine's network, and Windows Sockets 1.1 (WSOCK32.DLL) on it. |
| `o97corpus` | A corpus of Outlook 97 rules files, each made by Outlook 97's own Rules Wizard (RULESWIZ.DLL) and saved by its own code: Export Rules writes the export (G0), and OK writes its own copy (G1, 970102). |
| `o97corpus_bc` | Outlook 97 corpus cases for the new-rule wizard's pages (its templates, Back, Finish on each page, the questions it asks and the values it refuses), for Modify, and for Create Rule on a received message. |
| `o97corpus_df` | More Outlook 97 corpus cases (windowsharness.o97corpus): the Rules Wizard window's own buttons and keys, and the edges of the value dialogs: values refused and then given again, values set and then changed, dialogs cancelled. |
| `o97corpus_eg` | More Outlook 97 corpus cases (windowsharness.o97corpus): Export Rules and the Windows file dialogs (Save As for the export, Open for a reply template and a sound), and the "Document or Form Properties" dialog of `0x00DF` ("with selected properties of documents or forms"). |
| `o97corpus_file` | Outlook 97 corpus cases for loading and saving rules files: Outlook started with its rules file missing, with a template folder in it, or with no rule that runs on arriving mail; Import and Export of long strings, large files, files another program has open and files with no rules; Outlook's own copy read-only; File > Exit; and a profile whose name is a device name. |
| `o97corpus_fwd` | More Outlook 97 corpus cases (windowsharness.o97corpus): a client forward rule (0x012C, "forward it to") forwarding differently shaped messages. |
| `o97corpus_run` | Outlook 97 corpus cases where Outlook 97's own client rules run on mail: rules made in the Rules Wizard and saved with OK, then mail arriving at the Exchange server while Outlook runs (the server tells EMSMDB32, whose new-mail notification starts the rules), or a message written in Outlook's own form and sent (OnSubmit and OnWriteComplete start the rules for sent messages). |
| `o97corpus_srv` | More Outlook 97 corpus cases (windowsharness.o97corpus): the Exchange server's side of the rules. |
| `o97corpus_ui` | Outlook 97 corpus cases for the Rules Wizard's user interface: the new-rule wizard's Finish and its questions on pages the other cases didn't press it on, Modify and the window's description, the keyboard and mouse in the rule descriptions and on the window's buttons, Create Rule on messages with more than a sender and subject, edges of the Document or Form Properties and Deferred Delivery dialogs, the custom action's registration, and deferred action messages that Outlook 97 handles, or leaves, as it starts. |
| `ole32` | OLE32's memory streams and structured storage. |
| `oleaut` | OLE Automation (OLEAUT32) beyond BSTRs and variants: safe arrays, date conversions, error objects. |
| `other` | Stubs for the rest: common dialogs, the registry, OLE and process exit. |
| `outlook97` | Outlook 97 as its setup leaves it, and run as Windows runs it: OUTLOOK.EXE's own start-up, which calls OUTLLIB.DLL (Outlook) and MSO97.DLL (Office's shared code). |
| `outlrpc` | Stand-ins for OUTLRPC.DLL, Outlook's table of running MAPI objects. |
| `pages` | Which pages a program has run code in, so that stores to the others needn't look for translated code. |
| `processes` | Other processes on the emulated machine. |
| `propsheet` | Property sheets and wizards (COMCTL32's PropertySheetA), driven by a script instead of a user. |
| `realmapi` | Windows Messaging's own MAPI run in the emulator (outlook97.install_mapi): MAPI32.DLL, with the Personal Folders store MSPST32.DLL and the Outlook Address Book CONTAB32.DLL, in place of the Python stand-ins of mapi.py and mapistore.py. |
| `regions` | GDI regions as Windows keeps them: sets of pixels, stored as y-banded lists of non-overlapping rectangles. |
| `registry` | The Windows registry (ADVAPI32's Reg… calls), kept in Python. |
| `richedit` | Rich Edit 2.0 (RICHED20.DLL), which Outlook loads for its edit boxes and message text: loading it registers its window classes, RichEdit20A and RichEdit20W. |
| `rpcrt4` | Windows NT 4.0's RPC run-time (RPCRT4.DLL): bindings to servers on the machine's network, and calls through the interpreted NDR stubs MIDL generates (NdrClientCall) or through the helpers its inline stubs call (ndr.py). |
| `rtf` | Rich Text Format as a plain-text control needs it: text written as RTF by the real Rich Edit 2.0 (the CD's RICHED20.DLL, run in an emulator of its own), and the text read back out of RTF. |
| `rtfcomp` | Compressed RTF, as PR_RTF_COMPRESSED holds it ([MS-OXRTFCP]): a 16-byte header (the size after the first field, the raw size, the type, a CRC) and then either the RTF itself ("MELA") or LZFu tokens that copy from a 4096-byte dictionary which starts with a fixed run of RTF text. |
| `ruleswiz` | Outlook 97's Rules Wizard (RULESWIZ.DLL, 97.04.30), run headless. |
| `rwzparity` | Parity fuzzing: the OutlookRulesReader library against Outlook 97's own Rules Wizard. |
| `rwzversions` | Rules files through the load and save functions of Outlook 2000 to Microsoft 365, to compare with the OutlookRulesReader library. |
| `outlook2002_run` to `outlook365_run` | Outlook 2002 to Microsoft 365's own functions that run rules on a message, without starting Outlook. `rulemessages` makes the messages, and `mailaccounts` a made-up mail account. |
| `nicknames` | Outlook 2000 to Microsoft 365's own functions that load and save the autocomplete list (the .NICK file, the .NK2 file and the stream), without starting Outlook. |
| `serverrules` | Outlook 2002 to Microsoft 365's own functions that write rules to an Exchange server and read them back, without starting Outlook, on a rules table kept in memory. |
| `security` | Windows NT's security calls (ADVAPI32): access tokens, SIDs, security descriptors and ACLs, for one interactive user. |
| `seh` | Windows structured exception handling, so a program's own exception handlers run. |
| `seh64` | Exception handling on 64-bit Windows, from each module's unwind data. |
| `shell32` | SHELL32: the shell namespace over the emulated disk, file information, icons, dropped files, and starting documents (which only records what was asked: nothing else runs). |
| `smallblocks` | Where a 64-bit program's heap keeps its small blocks' sizes and its lists of freed ones: in the machine's memory, for `leaf64`'s HeapAlloc and HeapFree. |
| `system` | Stand-ins for Windows' kernel objects (events, mutexes, semaphores and the rest) and the security descriptor calls. |
| `threads` | Threads, run one at a time on the one emulated CPU. |
| `treeview` | COMCTL32's tree view (SysTreeView32), as comctl32 4.7x behaves. |
| `typelib` | Type libraries (OLEAUT32's LoadTypeLib, RegisterTypeLib, ITypeLib and ITypeInfo), read from the MSFT format. |
| `user16` | USER for a 16-bit program (`win16`): windows, messages, dialogs, menus, rectangles and the rest, headless. |
| `user32` | A small window system for running ORGCHART.EXE headless. |
| `vbscript` | VBScript (VBSCRIPT.DLL), which Outlook loads at start-up to see that it is installed and registered. |
| `win16` | Run a 16-bit Windows program (an NE executable) headless, as `emu` runs a 32-bit one: Org Plus for Windows 3.0's `OPW.EXE` (OrgPlusChartReader's `orgharness.orgplus3`), with the DLLs on its disc. |
| `win64` | What differs in 64-bit Windows' functions. |
| `winapi` | Python stand-ins for the Win32 calls ORGCHART.EXE makes. |

## Lower level

```python
from windowsharness.emu import Emulator

emu = Emulator()                       # ORGCHART.EXE, unless a path to another program is given
result = emu.call(0x4C0880, buf, size, p_sum, p_rotxor)   # one of the program's own routines
```

- `emu.call(address, *args, budget=…)` calls a cdecl or stdcall function and returns EAX. A run fails with `EmuError` when it hits an import with no stub, makes a bad memory access, runs past its budget (blocks of code, `budget.py`: 40 million by default, about 200 million instructions, shared by nested calls), or (at the message loop) has nothing left to do. The error's `kind` says which.
- `emu.snapshot()` and `emu.restore()` save and roll back memory, registers and the stubs' state.
- `checkpoint.Checkpoint(emu, server, …)` saves a whole running setup: every emulator it reaches (memory, registers, hooks, file-mapping views) and the contents of every Python object reachable from it, including closures and the Exchange server. `restore()` puts those contents back into the same objects, as often as needed, so a started Outlook comes back in about 0.01 s. `unchanged()` says whether anything differs.
- `checkpoint.reuse(key, make)` makes a setup once per process and puts it back as made for each later caller. `outlook97.start()` on such an emulator, with nothing changed but the steps `drive()` queued, starts from a checkpoint at Outlook's first idle in its main message loop, made the first time; `outlook97.resume()` carries on a run that stopped idle there. `HARNESS_NO_REUSE=1` turns reuse off, for comparison.
- `emu.new_memory = 0xCD` fills the memory that Windows gives out without saying what is in it (`HeapAlloc` without `HEAP_ZERO_MEMORY`, `GlobalAlloc` without `GMEM_ZEROINIT`, `malloc`, `CoTaskMemAlloc`, and what a block grows by) with that byte instead of zeros. A result that changes depends on memory the program never set. `WINDOWSHARNESS_NEW_MEMORY=0xCD` sets it in every emulator from the start.
- With `emu.hardware_exceptions` on, a bad pointer that the program passes to a Windows function is an access violation inside the call, as it is on Windows: the program's exception handlers get it, and if none takes it the run ends with an `EmuError` of kind `exception` that names the function. `emu.events` gets a `FaultInCall` entry with the function, its caller and the line of Python. `lstrcpyA` and similar functions catch it themselves and return NULL, and `ReadFile` and `WriteFile` return an error. A bad pointer to most USER32, GDI32 and ADVAPI32 functions still ends the run as `stub-error`, because the system checks those pointers and the errors it returns aren't modelled (`user_mode.py`).
- `emu.watch(address, fn)` runs `fn(emu)` whenever execution reaches an address.
- `emu.watch_writes(begin, end, fn)` calls `fn(pc, address, data, stub)` for every write to a range, both the program's own stores and the writes stubs such as `SetRect` make for it (with the stub's name and caller), which Unicorn's own hooks miss; it returns a function that stops watching. It finds which code sets a field: Org Chart's stack frame rectangle was traced to `0x436D89` this way.
- `emu.files` is the virtual disk, keyed by upper-case path.
- `emu.messages` holds the text of every message box. `emu.api_log` lists every Win32 call with its arguments, except GlobalLock, GlobalUnlock, GlobalFlags and GlobalSize (and their Local twins) while x86 routines answer them: they do while no probe observes the stubs and no second thread exists, and `emu.fast_routines = False` sends them to Python. `emu.gdi_log` lists every drawing call.
- `gdi32.metafile_dcs(emu)` gives the metafile DCs open now, and `gdi32.is_metafile(emu, hdc)` says whether a DC is one. A program may paint its windows while it records a metafile, so a hook on its drawing code tells the two apart by the DC it draws into, not by when it runs.
- Nothing is drawn into a bitmap, but a bitmap keeps the pixels it was made with or given (a DIB, `CreateBitmap`'s bits, `SetBitmapBits`, `SetDIBits`), and `GetDIBits` and `GetBitmapBits` give them back in the format asked for. `gdi32.device_bitmap(emu, dib, depth)` and `gdi32.new_palette(emu, entries)` make the objects a program would put on the clipboard as `CF_BITMAP` and `CF_PALETTE`, which the clipboard holds as handles. `gdi32.new_metafile(emu, wmf)` makes a metafile holding a WMF's bytes, for a `METAFILEPICT` on the clipboard; `GetMetaFileBitsEx` gives them back unchanged.
- `EnumFontFamiliesExA` lists a TrueType font once for each character set its `OS/2` code-page bits cover, lowest bit first as Wine does (`fonts.charsets`), each with its script name; given a character set, it lists the fonts that cover it. `EnumFontsA` and `EnumFontFamiliesA` list each face once, in its first character set.
- In the mapping modes other than MM_TEXT, `LPtoDP` and `DPtoLP` (and `gdi32.to_device` and `from_device`, which work out a logged call's device coordinates) round to the nearest unit, a half up, as GDI does.
- `emu.strings` holds the string resources.

The executable is mapped at its preferred base (`0x400000`), so the addresses in OrgPlusChartReader's `docs/reverse-engineering/program.md` can be used as they are.

```bash
.venv/bin/python -m windowsharness.disasm 0x48B920 -n 100 --no-stop
.venv/bin/python -m windowsharness.disasm --callers 0x48B920
```

## Outlook 97's Rules Wizard

The emulator isn't tied to ORGCHART.EXE. `Emulator(path)` loads another 32-bit program, an executable or a DLL, at its preferred base, and `emu.dll_main()` runs a DLL's start-up (the C runtime, and the static constructors, such as MFC's application object). `emu.call(address, ..., this=object)` calls a C++ method. Imports by ordinal are named by DLL and number (`COMCTL32#17`, `MAPI32#135`).

The second program is Outlook 97's Rules Wizard, `RULESWIZ.DLL` 97.04.30, the Exchange client extension that reads and writes Outlook 97's rules. `binary.path("RULESWIZ.DLL")` extracts it from the Rules Wizard installer `RulesWiz.exe` (a cabinet) in the OutlookRulesReader repository next to this one, or from wherever `RULESWIZ_INSTALLER` points, and checks its SHA-256. The format and the addresses are in that repository's `spec/` (Rules.md, and Decompilation.md §3).

```python
from windowsharness.ruleswiz import RulesWizard, profile_stream

wizard = RulesWizard()                     # runs DllMain once, about 0.25 s
verdict = wizard.load(profile_stream(g0))  # Outlook 97's own loader; a load and save take about 0.02 s
verdict.messages, verdict.opened, verdict.deleted
saved = wizard.save()                      # and its own saver
```

How it works:

1. **Boot.** `DllMain` runs and builds the extension's application object, which holds the rules. That state is saved.
2. **Load.** Each `load` restores it and calls the loader (`0x10001D13`) with a fake MAPI session. The loader asks the session for its profile section, gets the profile's name from it, and reads `C:\WINDOWS\<profile>.RWZ` from the virtual disk; only if there is no such file does it read the profile's own copy (property `0x60030102`; `load(data, where="profile")`).
3. **Verdict.** The stream must be a G1 stream at version 960706–970102. For anything else, Outlook 97 throws an MFC `CArchiveException`, catches it, deletes the rules file, resets its settings and shows "There was an error reading your rules: your rules contains an incorrect schema." `verdict.messages` has the message and `verdict.deleted` the file.
4. **Save.** `save()` calls the saver (`0x1003E031`), which writes the rules back to the file and never to the profile. It writes the stored timestamp again, as every save but the Rules Wizard window's own does.
5. **The dialog.** `open_dialog()` opens the Rules Wizard dialog (template `0x8FC`) over the loaded rules, as the "Rules Wizard..." command does, but modeless: MFC creates and initialises it, and no message loop runs. `import_rules(data)` and `export_rules()` then run its Import Rules and Export Rules, with the file dialog answered with a path on the virtual disk.

```python
wizard.load(profile_stream(b"\x00\x00"))  # no rules
wizard.open_dialog()
wizard.import_rules(g0).messages           # Outlook 97's Import Rules
exported = wizard.export_rules()           # and Export Rules
```

Import Rules reads only exports (G0): a stream with a version stamp is refused as "improper format".

The dialog checks every folder a rule moves or copies to, against the message stores in the profile: it opens the store and the folder by their entry IDs, needs write access to the folder, and takes the folder's display name (or the store's, for the top of the store's folders). A folder it can't find or can't change is emptied, and the rule is disabled and marked as failed. Loading Outlook 97's own copy checks nothing. The profile's stores are `wizard.stores`, none by default:

```python
from windowsharness.mapi import StoreSpec

wizard.stores = [StoreSpec(store_entry_id, "Personal Folders", {folder_entry_id: "Personal Folders"})]
```

A `StoreSpec` gives a store's entry ID and display name, its folders by entry ID, optionally the entry ID of the top of its folders (`subtree`), folders the user can only read (`read_only`), and whether it is the default store.

The Office Assistant is left out: Outlook gives the extension the Assistant's interface, which the harness doesn't fake, so the application's link to it (`+0xEC`) is cleared at boot. Every use of the link checks for none, and messages then go to plain message boxes.

The FPU control word is Windows' (`emu.windows_fpu()`, `0x027F`), so the C runtime doesn't raise floating-point exceptions for inexact results. ORGCHART.EXE still runs with Unicorn's 0, which some of its results depend on.

The Outlook 97 samples are exports (G0: the rule count and the rules, nothing else), so `profile_stream()` puts them in the G1 layout Outlook 97 keeps for itself: version stamp, eight header fields, the rules, the footer. `tests/test_ruleswiz.py` loads every Outlook 97 sample that way and checks that Outlook 97 saves it back byte for byte, and that it accepts exactly the versions 960706–970102.

What the stubs do:

- **`mapi`**: MAPI32's memory and property calls (`MAPIAllocateBuffer`, `HrGetOneProp`, `ScCopyProps`, `ScRelocProps`, `LPropCompareProp`, ...), and fake MAPI objects with real vtables: a session, its profile section (properties kept in Python), its message stores and their folders, its message-stores table and the `IExchExtCallback` a host gives an extension. With no default store there are no server rules to update. A method that isn't implemented is recorded in `emu.events` and returns `MAPI_E_NO_SUPPORT`. On x86, MAPI packs a property block with no padding, as Outlook 97's address blocks show.
- **`seh`**: `RaiseException` calls the handlers on the `fs:[0]` chain, and `RtlUnwind` unwinds the frames above the one that handles it. The handlers run in the same run as the code that raised the exception, so a C++ `catch` continues as it would on Windows.
- **`winapi`** and **`user32`** gained what MFC 4 and its C runtime use: the process heap, thread-local storage, critical sections, resources, file times, locale tables, `FormatMessageA` for strings, `GetDateFormatA`, window hooks and registered messages.
- **MFC's windows.** `WH_CBT` hooks are called as each window and dialog is created, which is how MFC attaches its objects to them. A window of a Python class reports a stub as its window procedure, so the program can subclass it (`SetWindowLongA(GWL_WNDPROC)`, `CallWindowProcA`). `CreateDialogIndirectParamA` builds a modeless dialog from a template in memory, with the template's font for `WM_GETFONT`. An owner-drawn list box without `LBS_HASSTRINGS` keeps item data, not strings.
- **File dialogs** answer with the paths in `emu.state["file_dialog_paths"]`, in order, and are cancelled when there are none.

## 16-bit programs: Org Plus for Windows 3.0

`windowsharness.win16` runs a 16-bit Windows program, an NE executable, as `emu` runs a 32-bit one. The program it runs is Banner Blue's `OPW.EXE` from the Org Plus for Windows 3.0 disc (OrgPlusChartReader's `orgharness.orgplus3`, set `ORGPLUS3_ISO`). OrgPlusChartReader's `orgharness.opw` boots it once and opens and saves charts in it:

```python
from orgharness.opw import OrgPlus, DEFINE_LABELS

opw = OrgPlus()                            # boots OPW.EXE and its DLLs to its message loop, about 0.5 s
verdict = opw.open(data, save=True)        # OPW's own reader and writer; about 1 s for a disc sample
verdict.accepted, verdict.code, verdict.shown, verdict.saved
opw.command(DEFINE_LABELS, {"DEFINEFIELDS": define, "AMOUNTSOPTIONS": options})   # a menu command, its dialogs scripted
opw.import_picture(bmp)                    # File > Import Picture..., through IMAGEMAN and IMGBMP.DIL
```

How it works:

1. **The machine.** Unicorn runs the program's code in 16-bit protected mode at ring 3, with an LDT as Windows 3.1 enhanced mode sets one up. Each of the program's segments is a global memory block with its own selector, and its relocations are applied. Each `GlobalAlloc` gets a selector too: a moveable block's handle is its selector less one, `GlobalLock` returns selector:0, and a block over 64 KB gets a run of selectors 8 apart (`__AHINCR`). DGROUP holds the static data, the stack and the local heap, with the instance header InitTask fills. Floating point is the program's own x87 code.
2. **Modules.** The program and every DLL on the disk are NE modules, loaded as Windows loads them (`load_module`): each segment a block with its own selector, a DGROUP of its own for a library, relocations applied, and the exported routines' `mov ax, ds; nop` prologues patched to `mov ax, DGROUP`. A module the program imports is loaded first when its file is there, and libraries start (their entry point, with DS, DI and CX set as Windows sets them) on the task's stack before the program does. `LoadLibrary`, `GetProcAddress` and `FreeLibrary` work on them, and the last `FreeLibrary` unloads a library through its WEP, so the next load starts it afresh. `OrgPlus` installs the disc's DLLs where its installer puts them: `CTL3DV2.DLL` in `C:\WINDOWS\SYSTEM`, `IMAGEMAN.DLL` and its BMP driver `IMGBMP.DIL` beside `OPW.EXE`. They run as they are: CTL3D's CBT hook subclasses every dialog and its controls, and IMAGEMAN finds its drivers with `int 21h` find-first and reads pictures with them. `BBDISP.DLL`, which only the installer uses, loads with `w.load_library(b"BBDISP.DLL")`.
3. **Windows's own modules.** Each import of KERNEL, USER, GDI and the rest is a thunk, `int 0xF0; retf N`. The interrupt hook only notes the interrupt and stops Unicorn. The run loop then calls the import's Python handler (registered with `api16`), which reads the Pascal arguments off the stack and returns AX or DX:AX, and the program goes on with the `retf`. `int 21h` takes the same path to the DOS calls. A handler that calls back into the program (a window procedure, a dialog procedure, an enumeration callback) does so outside Unicorn, so Unicorn is never re-entered: re-entering it from its interrupt hook crashes it. An import without a handler stops the run with its name.
4. **The message loop.** When `GetMessage` finds the queue empty, the loop is parked and the run returns. A later `call` runs below the parked frame, and `resume` lets the loop take the next message.
5. **Snapshots.** `snapshot()` and `restore()` save and restore memory, registers and the handlers' state, so every `open` starts from the booted program.

What the handlers do, by module:

- **`kernel16`**: memory (global blocks as selectors, a local heap in each module's DGROUP), files on the virtual disk (`w.files`, `OpenFile`, `_lread`…, and the DOS calls through `int 21h` and `DOS3Call`, find-first and the current directory among them), atoms, modules and their resources, and profiles. Profiles are INI text in `w.files`. The default `C:\WINDOWS\WIN.INI` has the `[intl]` section Windows 3.1 Setup writes for the United States, which OPW's amount fields format with.
- **`user16`**: window classes and windows, window properties, hooks (the CBT hook's window creation is called), messages, MDI, the standard controls (subclassable through their class procedures, as CTL3D does), menus from the program's resources, message boxes (answered with their default button unless `w.state["message_box_answer"]` says otherwise) and modal dialogs, built from their templates and driven by scripts in `w.state["dialog_scripts"]` with the same calls as `dialogs.Dialog` (`select_text`, `check`, `click`, `ok`…). An unscripted dialog is cancelled.
- **`gdi16`**: GDI with `gdi32`'s model of DCs, objects and mapping, Win16's calling conventions and structures, text measured with the same TrueType fonts. Drawing calls go to `w.gdi_log`.
- **`opw16`** (in OrgPlusChartReader): the program's other DLLs. `WIN87EM` (its floating-point calls are logged; the x87 code itself runs), `KEYBOARD`, `SHELL` (a registry in Python), `OLESVR` (registration only: OPW is never an OLE server here), `COMMDLG` (file dialogs answered from `w.state["file_dialog"]`; ChooseFont and PrintDlg cancelled), and the two DLLs OPW expects that aren't on its disc: `OPWFEN`, Banner Blue's object-store file table, implemented from how OPW uses it, and `IMGX`.

OrgPlusChartReader's `python -m orgharness.win16check` checks every handler's declared arguments against the bytes pushed at each call site, in OPW and in the four DLLs. A wrong size leaves the stack unbalanced after the `retf`, so the check runs in the tests.
