"""More Outlook 97 corpus cases (windowsharness.o97corpus): Export Rules and the Windows file dialogs (Save As for the
export, Open for a reply template and a sound), and the "Document or Form Properties" dialog of `0x00DF` ("with
selected properties of documents or forms").

The file dialog is the harness's model of COMDLG32's Explorer-style dialog (windowsharness.comdlg32), worked by the steps
as a user works it: File name typed and Enter, "Files of type", a file clicked in the list, Cancel or Escape. Each
case where Outlook refuses what was typed goes on to give a value it takes, so that the case still makes both files;
the messages Outlook showed are kept with the case.

The forms besides o97corpus's are installed in the local forms registry by EMSUIX32's own InstallForm, from .cfg
files written as MAPI's form configuration file format describes them (the [Property.<name>] and [Enum1.<name>]
sections), as the case's first step.
"""

from __future__ import annotations

import struct
from typing import Callable, List, Optional, Sequence, Tuple

from . import user32
from .mapi import FormSpec
from .o97corpus import (ADD_TO_LIST, CONDITION, DELETE_IT, DOWN, ENTER, ESC, EXPENSE, EXPORT_RULES, FIELD,
                        FORMS_FOLDER, HOME, IDCANCEL, IDOK, IDYES, LONG, NAME, NEW, OPTIONS, RULES_WIZARD,
                        SENT_DIRECTLY, TEMPLATES, VACATION, Built, Case, RuleSpec, Value, _click_list_item, _control,
                        _page_steps, answer_file_dialog, choose_forms, click, click_new_value, file_path, keys, people,
                        replace_text, scroll_to_new, tick)

IDNO = 7

# ----- the file dialog (windowsharness.comdlg32, Windows' control ids from dlgs.h) -------------------------------------

FILE_NAME, FILE_TYPES, FILE_LIST = 0x480, 0x470, 0x461  # edt1, cmb1, lst2


def save_as(path: str) -> List[Callable]:
    """Steps in the file dialog: the path typed into File name over what it holds, then Enter."""
    return replace_text(FILE_NAME, path) + [keys(ENTER)]


def file_type(index: int):
    """A step: "Files of type" (or "Save as type") picked from its list."""
    return lambda emu: user32.pick_from_combo(emu, _control(emu, FILE_TYPES), index)


def click_file(name: str):
    """A step: the file named `name` clicked in the dialog's list of the folder's contents."""
    def step(emu):
        from . import listview

        hwnd = _control(emu, FILE_LIST)
        win = user32.windows(emu)[hwnd]
        names = [row[0].decode("cp1252").upper() for row in listview.rows(emu, win)]
        left, top, right, bottom = listview.item_rect(emu, win, names.index(name.upper()))
        user32.click(emu, hwnd, left + 20, (top + bottom) // 2)
    return step


def put_file(path: str, data: bytes = b"x", read_only: bool = False):
    """A step: a file on the disk, before the user goes looking for it (read-only, with FILE_ATTRIBUTE_READONLY)."""
    def step(emu):
        from . import filesystem

        full = filesystem.full_path(emu, path)
        emu.files[full] = bytearray(data)
        emu.state.setdefault("file_spelling", {})[full] = path  # the name as it was made
        if read_only:
            filesystem._attributes(emu)[full] = filesystem.FILE_ATTRIBUTE_READONLY
    return step


def make_folder(path: str):
    def step(emu):
        from . import filesystem

        filesystem.create_directory(emu, path)
    return step


def export_dialog(*steps: Callable) -> List[Callable]:
    """Options, Export Rules, and `steps` in the Save As dialog it opens (no stand-in answers it); then the Options
    dialog's Cancel."""
    return [click(OPTIONS), answer_file_dialog(), click(EXPORT_RULES), *steps, click(IDCANCEL)]


def file_is(path: str, data: Optional[bytes] = None, same_as_export: bool = False, message: Optional[str] = None):
    """A check: `path` holds `data` (or the export, byte for byte), and Outlook showed a message with `message`."""
    def check(emu, built: Built) -> List[str]:
        problems = []
        got = emu.files.get(path.upper())
        want = built.export if same_as_export else data
        if want is not None and (got is None or bytes(got) != want):
            problems.append(f"{path} holds {bytes(got)[:16] if got is not None else None!r}..., not what was expected")
        if message is not None and not any(message in m for m in built.messages):
            problems.append(f"no message with {message!r}: {built.messages}")
        return problems
    return check


# ----- rules worked otherwise than page by page ---------------------------------------------------------------------

def _rule(pages: Sequence[List[Callable]], name: str) -> List[Callable]:
    """New..., "Build as I go" (the list's second entry), then each page's steps after Next, the name, and Finish."""
    steps: List[Callable] = [click(NEW), click(TEMPLATES), keys(HOME), keys(DOWN)]
    for page in pages:
        steps += [click(text=b"&Next >")] + page
    return steps + [click(text=b"&Next >")] + replace_text(NAME, name) + [click(text=b"Finish")]


def value_again(element: int, first: Value, *later: Value, name: str = "Value") -> RuleSpec:
    """A rule with `element` (and "sent directly to me" or "delete it" on the other pages), whose value is set with
    `first`, then its underlined value clicked again and set with each of `later` in turn: the file holds the last."""
    state: dict = {}
    steps = tick(element, state) + first.before + [scroll_to_new(state), click_new_value(state)] + first.steps
    for value in later:
        steps += value.before + [click_new_value(state)] + value.steps
    final = later[-1] if later else first
    page = 0 if element < 0x12C else 1 if element < 0x1F4 else 2
    specs: List[list] = [[SENT_DIRECTLY], [DELETE_IT], []]
    specs[page] = [(element, final)]
    pages: List[List[Callable]] = [_page_steps(s) for s in specs]
    pages[page] = steps
    return RuleSpec(*specs, name=name, steps=_rule(pages, name))


# ----- the Document or Form Properties dialog (dialog 2311) --------------------------------------------------------

CRITERIA, REMOVE = 2101, 2102
TEXT_BOX, SHORT_BOX, LONG_BOX, CHOICE_BOX, DATE_BOX = 2109, 2110, 2111, 2112, 2113  # the value box for each type
TYPED_BOXES = (TEXT_BOX, SHORT_BOX, LONG_BOX, DATE_BOX)


def _visible(emu, ident: int) -> bool:
    h = user32.GetDlgItem(emu, user32.GetActiveWindow(emu), ident)
    return bool(h) and user32.windows(emu)[h].visible


def _shown_box(emu) -> int:
    return next(i for i in TYPED_BOXES if _visible(emu, i))


def field_menu(path: str):
    """A step: the Field button's menu answered with the item at `path` (submenus by name, joined by "/"); the items
    of each menu passed through are kept in emu.state["eg_menus"]."""
    def choose(emu, items):
        menus = emu.state.setdefault("eg_menus", [])
        parts = path.split("/")
        for k, part in enumerate(parts):
            texts = [i["text"].decode("cp1252").replace("&", "") for i in items]
            menus.append(texts)
            if part not in texts:
                raise LookupError(f"no {part!r} in the menu: {texts}")
            item = items[texts.index(part)]
            if k == len(parts) - 1:
                return item["id"]
            items = user32.menus(emu)[item["sub"]]
    return lambda emu: emu.state.__setitem__("popup_menu_choice", lambda items: choose(emu, items))


def criterion(path: str, condition: Optional[int], value=None, add: bool = True) -> List[Callable]:
    """Steps for one criterion: the field from the Field button's menu, its condition, its value (text typed into
    the box its type shows, or an int, the entry picked from the list of choices), and Add to List."""
    steps: List[Callable] = [field_menu(path), click(FIELD)]
    if condition is not None:
        steps.append(lambda emu, c=condition: user32.pick_from_combo(emu, _control(emu, CONDITION), c))
    if isinstance(value, int):
        steps.append(lambda emu, v=value: user32.pick_from_combo(emu, _control(emu, CHOICE_BOX), v))
    elif value is not None:
        steps += replace_text(_shown_box, value)
    if add:
        steps.append(click(ADD_TO_LIST))
    return steps


def mark(emu) -> None:
    """A step: what Outlook shows from now on is what the next if_shown looks at."""
    emu.state["eg_mark"] = len(emu.messages)


def if_shown(fragment: str, steps: List[Callable]):
    """A step: if Outlook showed a message with `fragment` since the last mark, the user takes `steps` next."""
    def step(emu):
        if any(fragment in m for m in emu.messages[emu.state.get("eg_mark", 0):]):
            getattr(emu.on_idle, "steps", [])[0:0] = list(steps)
    return step


def refused_then(path: str, condition: int, text: str, fragment: str, valid: str) -> List[Callable]:
    """A criterion whose value Outlook may refuse with a message holding `fragment`: if it does, `valid` is typed
    over it and Add to List pressed again."""
    return ([mark] + criterion(path, condition, text)
            + [if_shown(fragment, replace_text(_shown_box, valid) + [click(ADD_TO_LIST)])])


def properties_dialog(steps: List[Callable], forms: Sequence[FormSpec] = ()) -> Value:
    """The dialog worked with `steps`, then OK."""
    names = "; ".join(f.name for f in forms).split(";")
    return Value(steps + [click(IDOK)], {"forms": names} if forms else {})


def forms_chosen(*forms: FormSpec) -> List[Callable]:
    """Forms... from the Field button's menu, and the forms added in MAPI's Select Forms dialog."""
    return [field_menu("Forms..."), click(FIELD)] + choose_forms(forms)


# What a 0x00DF parameter holds, read back from the export for the checks: each criterion's field, property tag,
# string, number values (PT_I2's first, PT_LONG's second, spec §8.9) and date.

def _string(data: bytes, p: int) -> Tuple[str, int]:
    """An MFC CString as CArchive writes it: a BYTE length, or 0xFF and a WORD length (0xFFFF and a DWORD)."""
    n, p = data[p], p + 1
    if n == 0xFF:
        n, p = struct.unpack_from("<H", data, p)[0], p + 2
        if n == 0xFFFF:
            n, p = struct.unpack_from("<I", data, p)[0], p + 4
    return data[p:p + n].decode("cp1252"), p + n


def _criteria(data: bytes) -> List[dict]:
    """The document properties of the file's 0x00DF elements: a FormParameter (Reserved, Forms, a WORD count and
    each property), found after the element's ID and the DWORD after it."""
    out = []
    at = 0
    while True:
        at = data.find(struct.pack("<I", 0xDF), at)
        if at < 0:
            return out
        p = at + 4 + 8  # the element's ID, a DWORD (1), then the parameter's Reserved
        at += 4
        try:
            _forms, p = _string(data, p)
            count = struct.unpack_from("<H", data, p)[0]
            p += 2
            found = []
            for _ in range(count):
                field_name, p = _string(data, p)
                tag, _match = struct.unpack_from("<II", data, p)
                p += 8
                text, p = _string(data, p)
                _nmatch, v1, v2, _bmatch, _u1, _dmatch = struct.unpack_from("<IiiIII", data, p)
                p += 24
                date = struct.unpack_from("<d", data, p + 4)[0]  # a COleDateTime: its status, then the date
                p += 12 + 4
                found.append({"field": field_name, "tag": tag, "text": text, "v1": v1, "v2": v2, "date": date})
            if count and found:
                out += found
        except (IndexError, struct.error, UnicodeDecodeError):
            continue


def criteria_are(*wanted: Tuple[str, str, object]):
    """A check: the export's criteria, each (field, what, value) with what "text", "number" (the value its type
    compares: the first for PT_I2, else the second), "date", or "fields" (the list of fields, in order, each
    once)."""
    def check(emu, built: Built) -> List[str]:
        if built.export is None:
            return []
        found = _criteria(built.export)
        problems = []
        for name, what, value in wanted:
            if what == "fields":
                names = list(dict.fromkeys(c["field"] for c in found))
                if names != value:
                    problems.append(f"the criteria's fields are {names}, not {value}")
                continue
            mine = [c for c in found if c["field"] == name]
            if not mine:
                problems.append(f"no criterion on {name!r}: {[c['field'] for c in found]}")
            for c in mine:
                got = {"text": c["text"], "date": c["date"],
                       "number": c["v1"] if c["tag"] & 0xFFFF == 2 else c["v2"]}[what]
                if got != value:
                    problems.append(f"{name}'s {what} is {got!r}, not {value!r}")
        return problems
    return check


def every(*checks: Callable):
    return lambda emu, built: [p for c in checks for p in c(emu, built)]


def menus_offer(menu: str, present: Sequence[str], absent: Sequence[str]):
    """A check: the Field button's submenu `menu`, as last shown, has `present` and not `absent`."""
    def check(emu, built: Built) -> List[str]:
        shown = [m for m in emu.state.get("eg_menus", []) if any(p in m for p in present) or menu in m]
        items = next((m for m in reversed(shown) if any(p in m for p in present)), None)
        if items is None:
            return [f"the {menu} menu wasn't shown with {present}: {emu.state.get('eg_menus')}"]
        problems = [f"{p!r} isn't in the {menu} menu: {items}" for p in present if p not in items]
        problems += [f"{a!r} is in the {menu} menu: {items}" for a in absent if a in items]
        return problems
    return check


# ----- forms besides o97corpus's -------------------------------------------------------------------------------------
# Each field is (section name, display name, the .cfg lines of its [Property.x] section besides DisplayName, and
# any further sections).

PS_PUBLIC_STRINGS = "{00020329-0000-0000-C000-000000000046}"
STATUS = FormSpec("Status Report", "IPM.Note.Status", [])
EMPTY = FormSpec("Empty Form", "IPM.Note.Empty", [])
STATUS_FIELDS = [
    # an enumerated property (SpecialType=1): its values listed in [Enum1.<name>], with the PT_I4 index property
    ("Priority", ["Type=30", f"NmidPropset={PS_PUBLIC_STRINGS}", "NmidString=Priority", "SpecialType=1",
                  "Enum1=Priority"],
     ["[Enum1.Priority]", f"NmidPropset={PS_PUBLIC_STRINGS}", "NmidString=PriorityIndex", "EnumCount=3",
      "Val.1.Display=Low", "Val.1.Index=1", "Val.2.Display=Normal", "Val.2.Index=2", "Val.3.Display=High",
      "Val.3.Index=3", ""]),
    # a MAPI property: NmidInteger below 0x8000 with no NmidPropset is in PS_MAPI, here PR_SUBJECT's ID (0x0037)
    ("Topic", ["Type=30", "NmidInteger=55", "SpecialType=0"], []),
    ("Notes", ["Type=31", f"NmidPropset={PS_PUBLIC_STRINGS}", "NmidString=Notes", "SpecialType=0"], []),  # PT_UNICODE
    ("Tags", ["Type=4126", f"NmidPropset={PS_PUBLIC_STRINGS}", "NmidString=Tags", "SpecialType=0"], []),  # PT_MV_STRING8
    ("Counts", ["Type=4099", f"NmidPropset={PS_PUBLIC_STRINGS}", "NmidString=Counts", "SpecialType=0"], []),  # PT_MV_LONG
    ("Ratio", ["Type=5", f"NmidPropset={PS_PUBLIC_STRINGS}", "NmidString=Ratio", "SpecialType=0"], []),  # PT_DOUBLE
    ("Cost", ["Type=6", f"NmidPropset={PS_PUBLIC_STRINGS}", "NmidString=Cost", "SpecialType=0"], []),  # PT_CURRENCY
]
MORE_FORMS = [(STATUS, "Report progress", STATUS_FIELDS), (EMPTY, "A form with no fields", [])]


def _form_cfg(spec: FormSpec, comment: str, fields) -> bytes:
    """A form configuration file, as o97corpus.form_cfg writes one, with each field's own [Property.x] lines."""
    lines = ["[Description]", f"MessageClass={spec.message_class}",
             "DesignerRuntimeGuid={0006F020-0000-0000-C000-000000000046}",
             "CLSID={00061033-0000-0000-C000-000000000046}", f"DisplayName={spec.name}", "Category=Standard",
             "Subcategory=Form", f"Comment={comment}", "LargeIcon=ipml.ico", "SmallIcon=ipms.ico", "VersionMajor=1",
             "VersionMinor=0", "Locale=enu", "Hidden=0", "Owner=Kim Ellis", "ComposeInFolder=0", "",
             "[Platforms]", "Platform2=NTx86", "Platform9=Chicago", "", "[Platform.NTx86]", "CPU=ix86",
             "OSVersion=WinNT3.5", "", "[Platform.Chicago]", "CPU=ix86", "OSVersion=Win95", "", "[Properties]"]
    lines += [f"Property{k}={name}" for k, (name, _, _) in enumerate(fields, 1)] + [""]
    for name, keys_, more in fields:
        lines += [f"[Property.{name}]"] + keys_ + [f"DisplayName={name}", ""] + more
    lines += ["[Verbs]", "Verb1=1", "", "[Verb.1]", "DisplayName=&Open", "Code=0", "Flags=0", "Attribs=2", ""]
    return "\r\n".join(lines).encode("cp1252")


def install_more_forms(emu) -> None:
    """A step: MORE_FORMS installed in the local forms registry by EMSUIX32's own InstallForm, as a form's setup
    does, with Outlook running."""
    from . import binary, outlook97

    paths = []
    for spec, comment, fields in MORE_FORMS:
        folder = f"{FORMS_FOLDER}\\{spec.message_class.rsplit('.', 1)[-1].upper()}"
        for icon in ("ipml.ico", "ipms.ico"):
            with open(binary.path(icon), "rb") as f:
                emu.files[f"{folder}\\{icon}".upper()] = bytearray(f.read())
        emu.files[f"{folder}\\FORM.CFG"] = bytearray(_form_cfg(spec, comment, fields))
        paths.append(f"{folder}\\FORM.CFG")
    results = outlook97.install_forms(emu, paths)
    if any(result for _, result in results):
        raise RuntimeError(f"installing the forms failed: {[(n, hex(r & 0xFFFFFFFF)) for n, r in results]}")


WITH_FORMS = [install_more_forms] + RULES_WIZARD


# ----- the cases ------------------------------------------------------------------------------------------------------

A = RuleSpec([SENT_DIRECTLY], [DELETE_IT], name="First")
LONG_EXPORT = "C:\\EXPORTS\\" + "E" * 241 + ".rwz"  # 256 characters: more than Outlook's 255, within MAX_PATH


def _export_cases() -> List[Case]:
    return [
        Case("Export_Cancel", "Options", "Export Rules, and Cancel in the Save As dialog: nothing is written; then "
             "Export Rules again", [A], export_dialog(click(IDCANCEL))),
        Case("Export_Escape", "Options", "Export Rules, and Escape in the Save As dialog", [A],
             export_dialog(keys(ESC))),
        Case("Export_ReadOnly", "Options", "Export Rules to a read-only file: Yes to replace it, then \"Unable to "
             "write to C:\\LOCKED.RWZ; it is read-only or opened by someone else.\", and the file is unchanged",
             [A], [put_file("C:\\LOCKED.RWZ", b"locked", read_only=True)] + export_dialog(*save_as("C:\\LOCKED.RWZ")),
             answers={"already exists": IDYES},
             check=file_is("C:\\LOCKED.RWZ", b"locked", message="it is read-only or opened by someone else")),
        Case("Export_LongName", "Options", "Export Rules to a 256-character path: \"The filename you entered is too "
             "long.\", the dialog stays, and a shorter one is typed", [A],
             [make_folder("C:\\EXPORTS")] + export_dialog(*save_as(LONG_EXPORT), *save_as("C:\\EXPORTS\\Short.rwz")),
             check=file_is("C:\\EXPORTS\\Short.rwz", same_as_export=True, message="The filename you entered is too long")),
        Case("Export_Overwrite", "Options", "Export Rules to a file that exists: Yes to \"already exists. Do you "
             "want to replace it?\"", [A], [put_file("C:\\OLD.RWZ", b"old")] + export_dialog(*save_as("C:\\OLD.RWZ")),
             answers={"already exists": IDYES}, check=file_is("C:\\OLD.RWZ", same_as_export=True,
                                                              message="already exists")),
        Case("Export_Overwrite_No", "Options", "Export Rules to a file that exists: No to replacing it, and another "
             "name typed", [A], [put_file("C:\\OLD.RWZ", b"old")]
             + export_dialog(*save_as("C:\\OLD.RWZ"), *save_as("C:\\NEW.RWZ")),
             answers={"already exists": IDNO},
             check=every(file_is("C:\\OLD.RWZ", b"old", message="already exists"),
                         file_is("C:\\NEW.RWZ", same_as_export=True))),
        Case("Export_UNC", "Options", "Export Rules to a network path (\\\\SERVER\\SHARE)", [A],
             [put_file("\\\\SERVER\\SHARE\\README.TXT")] + export_dialog(*save_as("\\\\SERVER\\SHARE\\Rules.rwz")),
             check=file_is("\\\\SERVER\\SHARE\\Rules.rwz", same_as_export=True)),
    ]


SOUND, TEMPLATE = 0x136, 0x12F


def _file_value_cases() -> List[Case]:
    def ready(*paths: str):
        return [put_file(p) for p in paths]

    ding, chimes = "C:\\WINDOWS\\MEDIA\\Ding.wav", "C:\\WINDOWS\\MEDIA\\Chimes.mid"
    reply, other = "C:\\TEMPLATES\\Reply.oft", "C:\\TEMPLATES\\Other.oft"
    return [
        Case("Sound_Cancel", "Values", "Play a sound: Escape in \"Select a Sound to Play\" leaves the value unset; "
             "then a sound chosen", [value_again(SOUND, Value([keys(ESC)], before=[answer_file_dialog()]),
                                                 file_path(ding))]),
        Case("Template_Cancel", "Values", "Reply using: Cancel in \"Select a Reply Template\" leaves the value unset; "
             "then a template chosen", [value_again(TEMPLATE, Value([], before=[answer_file_dialog(None)]),
                                                    file_path(reply))]),
        Case("Template_Reopen", "Values", "Reply using: a template chosen, then the value clicked again (the dialog "
             "opens in the template's folder) and another chosen",
             [value_again(TEMPLATE, file_path(reply), file_path(other))]),
        Case("Template_Reopen_Cancel", "Values", "Reply using: a template chosen, then the value clicked again and "
             "Cancel: the template is kept",
             [value_again(TEMPLATE, file_path(reply), Value([], {"path": reply}, [answer_file_dialog(None)]))]),
        Case("Sound_AllFiles", "Values", "Play a sound: \"All Files (*.*)\" picked from \"Files of type\", and a "
             "file that isn't a .wav clicked in the list, then Open",
             [value_again(SOUND, Value(save_as("C:\\WINDOWS\\MEDIA") + [file_type(1), click_file("Chimes.mid"),
                                                                       click(IDOK)],
                                       {"path": chimes}, ready(ding, chimes) + [answer_file_dialog()]))]),
    ]


PAGES, AUTHOR, CREATED = "Document fields/Pages", "Document fields/Author", "Document fields/Creation Time"
INVALID_NUMBER, INVALID_DATE = "numeric value out of range", "Please enter a valid date."


def _one(value: Value, name: str = "Value") -> RuleSpec:
    return RuleSpec([(0xDF, value)], [DELETE_IT], name=name)


def _property_cases() -> List[Case]:
    cases: List[Case] = []

    def add(name, covers, value, check=None, answers=None, start=None, rule=None):
        cases.append(Case(name, "Values", covers, [rule or _one(value)], check=check, answers=answers or {},
                          start=start))

    add("Property_Remove", "Document properties: two criteria added, the first selected and Removed",
        properties_dialog(criterion(AUTHOR, 0, "Kim") + criterion(PAGES, 3, "10")
                          + [lambda emu: _click_list_item(emu, _control(emu, CRITERIA), 0), click(REMOVE)]),
        check=criteria_are(("", "fields", ["Pages"])))
    add("Property_NotAdded_Yes", "Document properties: OK with a criterion not added to the list, and Yes to "
        "\"You have a partially-specified criterion...\": Outlook puts back the value box as it last took it "
        "(empty), so the value is typed again, Add to List, then OK",
        Value(criterion(AUTHOR, 0, "Kim", add=False) + [click(IDOK)] + replace_text(TEXT_BOX, "Kim")
              + [click(ADD_TO_LIST), click(IDOK)]),
        check=criteria_are(("Author", "text", "Kim")), answers={"partially-specified": IDYES})
    add("Property_NotAdded_No", "Document properties: one criterion added, a second not, and No to \"You have a "
        "partially-specified criterion...\": the dialog closes with the first",
        Value(criterion(PAGES, 3, "10") + criterion(AUTHOR, 0, "Kim", add=False) + [click(IDOK)]),
        check=criteria_are(("", "fields", ["Pages"])), answers={"partially-specified": IDNO})
    cases.append(Case("Property_Reopen", "Values", "Document properties: one criterion, then the value clicked again "
                      "and a second added", [value_again(0xDF, properties_dialog(criterion(AUTHOR, 0, "Kim")),
                                                         properties_dialog(criterion(PAGES, 3, "10")))],
                      check=criteria_are(("", "fields", ["Author", "Pages"]))))
    cases.append(Case("Property_FormReopen", "Values", "Document properties: a form's field, then the value clicked "
                      "again and OK", [value_again(0xDF, properties_dialog(
                          forms_chosen(VACATION) + criterion("Vacation Request/Days", 0, "5"), (VACATION,)),
                          properties_dialog([], (VACATION,)))],
                      check=criteria_are(("Days", "number", 5))))
    # Dates: refused with "Please enter a valid date.", then 3/15/97
    for name, text in [("Invalid", "notadate"), ("Weekday", "Sat 3/15/97"), ("Trailing", "3/15/97 xyz")]:
        add(f"Property_Date_{name}", f"Document properties: the date \"{text}\" (refused or not), then 3/15/97 "
            "if refused", properties_dialog(refused_then(CREATED, 0, text, INVALID_DATE, "3/15/97")),
            check=criteria_are(("Creation Time", "date", 35504.0)))
    # Numbers on Pages (PT_LONG): refused with "Invalid property value(s); numeric value out of range", then 7
    for name, text in [("0", "0"), ("Letters", "abc"), ("3000000000", "3000000000"), ("26Digits", "1" * 26),
                       ("2pow54", "18014398509481983"), ("1e-400", "1e-400"), ("1e400", "1e400"),
                       ("1e5000", "1e5000"), ("1e-5000", "1e-5000"), ("1e6000", "1e6000"), ("1e-6000", "1e-6000"),
                       ("2pow64", "18446744073709551615")]:
        add(f"Property_Number_{name}", f"Document properties: Pages \"{text}\" refused, then 7",
            properties_dialog(refused_then(PAGES, 0, text, INVALID_NUMBER, "7")),
            check=criteria_are(("Pages", "number", 7)))
    # ... and taken, saved as atoi's value
    for name, text, saved in [("Minus", "-7", -7), ("Plus", "+7", 7), ("Space", " 7", 7), ("Decimal", "1.1", 1),
                              ("1e3", "1e3", 1), ("1e-320", "1e-320", 1), ("Max", "2147483647", 2147483647),
                              ("Min", "-2147483648", -2147483648),
                              # atof rounds it up to 1, which isn't 0, and atoi takes the 0 before the point
                              ("AlmostOne", "0.99999999999999999999", 0)]:
        add(f"Property_Number_{name}", f"Document properties: Pages \"{text}\", saved as {saved}",
            properties_dialog(refused_then(PAGES, 0, text, INVALID_NUMBER, "7")),
            check=criteria_are(("Pages", "number", saved)))
    # A form's short (PT_I2) and long (PT_LONG) fields
    for field, kind in [("Days", "Short"), ("Total", "Long")]:
        for name, text, saved in [("0", "0", 7), ("Minus", "-7", -7), ("40000", "40000", 40000),
                                  ("3000000000", "3000000000", 7)]:
            add(f"Property_Form{kind}_{name}", f"A form's {kind.lower()} field {field}: \"{text}\", then 7 if refused",
                properties_dialog(forms_chosen(VACATION)
                                  + refused_then(f"Vacation Request/{field}", 0, text, INVALID_NUMBER, "7"),
                                  (VACATION,)),
                check=criteria_are((field, "number", saved)))
    # Fields of other types
    add("Property_FormYesNo", "A form's yes/no field (Approved, PT_BOOLEAN): its Condition list is Yes and No, "
        "and No is picked", properties_dialog(forms_chosen(VACATION) + criterion("Vacation Request/Approved", 1),
                                              (VACATION,)),
        check=criteria_are(("", "fields", ["Approved"])))
    add("Property_FormEnum", "A form's enumerated field (SpecialType=1, Low/Normal/High), High picked from the "
        "list", properties_dialog(forms_chosen(STATUS) + criterion("Status Report/Priority", None, 2), (STATUS,)),
        start=WITH_FORMS, check=criteria_are(("", "fields", ["Priority"])))
    add("Property_FormMapiField", "A form's field that is a MAPI property (NmidInteger 0x0037 in PS_MAPI)",
        properties_dialog(forms_chosen(STATUS) + criterion("Status Report/Topic", 0, "Weekly"), (STATUS,)),
        start=WITH_FORMS, check=criteria_are(("Topic", "text", "Weekly")))
    add("Property_FormTypes", "A form's Unicode, multi-valued text and multi-valued number fields; its double and "
        "currency fields aren't offered",
        properties_dialog(forms_chosen(STATUS) + criterion("Status Report/Notes", 0, "draft")
                          + criterion("Status Report/Tags", 0, "urgent") + criterion("Status Report/Counts", 0, "3"),
                          (STATUS,)),
        start=WITH_FORMS, check=every(criteria_are(("", "fields", ["Notes", "Tags", "Counts"])),
                                      menus_offer("Status Report", ["Notes", "Tags", "Counts"], ["Ratio", "Cost"])))
    # The Forms... chooser
    add("Property_FormNoFields", "A form with no fields chosen, then a document field",
        properties_dialog(forms_chosen(EMPTY) + criterion(AUTHOR, 0, "Kim"), (EMPTY,)), start=WITH_FORMS,
        check=criteria_are(("Author", "text", "Kim")))
    add("Property_FormsNone", "Forms... and Close with no form chosen, then a document field",
        properties_dialog(forms_chosen() + criterion(AUTHOR, 0, "Kim")), check=criteria_are(("Author", "text", "Kim")))
    add("Property_FormsCancel", "Forms... and Escape in the Select Forms dialog, then a document field",
        properties_dialog([field_menu("Forms..."), click(FIELD), keys(ESC)] + criterion(AUTHOR, 0, "Kim")),
        check=criteria_are(("Author", "text", "Kim")))
    add("Property_FormsTwice", "Forms... twice: Vacation Request, then Expense Report added",
        properties_dialog(forms_chosen(VACATION) + forms_chosen(EXPENSE) + criterion("Expense Report/Amount", 0, "9"),
                          (VACATION, EXPENSE)), check=criteria_are(("Amount", "number", 9)))
    # Many criteria, and a long value
    add("Property_Many", "Document properties: 33 criteria",
        properties_dialog([s for i in range(33) for s in criterion(AUTHOR, 0, f"Kim {i}")]),
        check=lambda emu, built: ([] if built.export is None or len(_criteria(built.export)) >= 33
                                  else [f"{len(_criteria(built.export))} criteria, not 33"]))
    add("Property_LongValue", "Document properties: a text value of 3001 characters",
        properties_dialog(criterion("Document fields/Title", 0, "v" * 3001)),
        check=criteria_are(("Title", "text", "v" * 3001)))
    return cases


def _long_description_cases() -> List[Case]:
    """A rule description line longer than the 3000 characters Outlook measures of it: "from" with twelve
    255-character names."""
    return [Case("From_TwelveLong", "Values", "From: the 255-character name twelve times, a description line of over "
                 "3000 characters", [RuleSpec([(0xCB, people(*[LONG] * 12))], [DELETE_IT], name="Value")])]


def cases() -> List[Case]:
    return _export_cases() + _file_value_cases() + _property_cases() + _long_description_cases()
