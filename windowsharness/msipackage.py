"""A Windows Installer package (.msi) read as data, and what installing it leaves on a machine. No setup code runs:
the package's own tables say which files go where, what goes in the registry and what is published, and `install`
does the same to an emulator. Custom actions (code in the package) aren't run.

    package = Package(open("DATA1.MSI", "rb").read(), {"VersionNT": 400, "AdminUser": 1, ...})
    package.install(emu, features=(...), read=lambda file: ...)

The database is an OLE compound file (cfb.py). Its streams' names pack two characters into each code unit from 0x3800;
the tables are arrays of columns, whose strings are numbers in the string pool (as Wine's msi/table.c and msi/string.c
read them). The tables are those the Windows Installer SDK documents: Directory, Component, File, Feature,
FeatureComponents, Registry, Class, ProgId, Extension, Verb, TypeLib, IniFile and PublishComponent."""

from __future__ import annotations

import re
import struct
from collections import defaultdict
from typing import Callable, Dict, Iterable, List, Optional, Sequence, Tuple

from . import cfb

FAVOR_ADVERTISE = 4  # msidbFeatureAttributesFavorAdvertise, in a Feature row's Attributes

_NAME_CHARACTERS = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz._"


def _stream_name(name: str) -> str:
    out = []
    for ch in name:
        c = ord(ch)
        if 0x3800 <= c < 0x4800:
            out.append(_NAME_CHARACTERS[(c - 0x3800) & 63] + _NAME_CHARACTERS[(c - 0x3800) >> 6])
        elif 0x4800 <= c < 0x4840:
            out.append(_NAME_CHARACTERS[c - 0x4800])
        elif c == 0x4840:  # starts the name of a table's stream
            out.append("!")
        else:
            out.append(ch)
    return "".join(out)


class Package:
    """A package's tables, and its properties: the Property table's, with `properties` (what the machine and the user
    set) over them."""

    def __init__(self, data: bytes, properties: Optional[Dict[str, object]] = None):
        root = cfb.read(data)
        self._streams = {_stream_name(e.name): e for e in root.children.values()}
        self._strings, self._string_size = self._read_strings()
        self._columns = self._read_columns()
        self._tables: Dict[str, List[dict]] = {}
        self.properties: Dict[str, object] = {r["Property"]: r["Value"] for r in self.table("Property")}
        self.properties.update(properties or {})
        self.directories = {r["Directory"]: r for r in self.table("Directory")}
        self.components = {r["Component"]: r for r in self.table("Component")}
        self.files = {r["File"]: r for r in self.table("File")}
        self.components_of = defaultdict(list)  # {feature: its components}
        for row in self.table("FeatureComponents"):
            self.components_of[row["Feature_"]].append(row["Component_"])
        self.files_of = defaultdict(list)  # {component: its files}
        for row in self.files.values():
            self.files_of[row["Component_"]].append(row["File"])
        self._set_properties()

    # ----- the database ----------------------------------------------------------------------------------------
    def _stream(self, name: str) -> bytes:
        return bytes(self._streams[name].data)

    def _read_strings(self) -> Tuple[List[str], int]:
        pool, data = self._stream("!_StringPool"), self._stream("!_StringData")
        codepage, flags = struct.unpack_from("<HH", pool, 0)
        encoding = f"cp{codepage}" if codepage else "cp1252"
        strings, at, pos = [""], 4, 0
        while at + 4 <= len(pool):
            size, references = struct.unpack_from("<HH", pool, at)
            at += 4
            if size == 0 and references:  # a string of 64 KB or more: its size is the next entry, low half first
                low, _ = struct.unpack_from("<HH", pool, at)
                at += 4
                size = (references << 16) + low
            strings.append(data[pos:pos + size].decode(encoding, "replace"))
            pos += size
        return strings, 3 if flags & 0x8000 else 2

    def _read_columns(self) -> Dict[str, List[Tuple[str, int]]]:
        size = self._string_size
        found = defaultdict(list)
        for table, number, name, kind in zip(*self._split(self._stream("!_Columns"), (size, 2, size, 2))):
            found[self._strings[table]].append((number ^ 0x8000, self._strings[name], kind ^ 0x8000))
        return {table: [(name, kind) for _, name, kind in sorted(columns)] for table, columns in found.items()}

    @staticmethod
    def _split(raw: bytes, widths: Sequence[int]) -> List[List[int]]:
        rows, columns, at = len(raw) // sum(widths), [], 0
        for width in widths:
            columns.append([int.from_bytes(raw[at + i * width:at + (i + 1) * width], "little") for i in range(rows)])
            at += rows * width
        return columns

    def table(self, name: str) -> List[dict]:
        """A table's rows, {column: a string, an int, or None for a NULL int}. A binary column gives the number of its
        stream."""
        if name in self._tables:
            return self._tables[name]
        rows: List[dict] = []
        if "!" + name in self._streams:
            columns = self._columns[name]
            string = [bool(kind & 0x0800) for _, kind in columns]
            widths = [self._string_size if s else (4 if kind & 0xFF == 4 else 2)
                      for s, (_, kind) in zip(string, columns)]
            for values in zip(*self._split(self._stream("!" + name), widths)):
                row = {}
                for value, is_string, width, (column, _) in zip(values, string, widths, columns):
                    if is_string:
                        row[column] = self._strings[value]
                    else:
                        row[column] = None if value == 0 else value - (1 << (8 * width - 1))
                rows.append(row)
        self._tables[name] = rows
        return rows

    def _set_properties(self) -> None:
        """Run the custom actions that set a property (type 51) or a folder (type 35), those that come before
        InstallValidate in the install sequence and whose condition holds, in order. The package's other custom
        actions run code of setup's, which is left out."""
        actions = {row["Action"]: row for row in self.table("CustomAction")}
        steps = {row["Action"]: row["Sequence"] or 0 for row in self.table("InstallExecuteSequence")}
        for row in sorted(self.table("InstallExecuteSequence"), key=lambda row: row["Sequence"] or 0):
            action = actions.get(row["Action"])
            if action is None or not 0 < (row["Sequence"] or 0) < steps.get("InstallValidate", 0):
                continue
            if (action["Type"] or 0) & 0x3F in (35, 51) and self.holds(row["Condition"]):
                self.properties[action["Source"]] = self.formatted(action["Target"])

    # ----- conditions, folders and formatted text -----------------------------------------------------------------
    def holds(self, condition: str) -> bool:
        """Whether a condition is true, by the Installer SDK's conditional statement syntax: properties, integers and
        quoted strings compared (~ first for no case), joined with NOT, AND, OR, XOR, EQV and IMP. An empty one is."""
        return not condition.strip() or _Condition(self, condition).value()

    def folder(self, directory: str) -> str:
        """Where a Directory row is on the machine: its property if one is set, else its name in its parent."""
        if directory in self.properties:
            return str(self.properties[directory]).rstrip("\\")
        row = self.directories.get(directory)
        if row is None:
            raise KeyError(f"the package has no folder {directory}")
        name = row["DefaultDir"].split(":")[0].split("|")[-1]
        if not row["Directory_Parent"] or row["Directory_Parent"] == directory:
            raise KeyError(f"the package's {directory} has no parent and isn't set")
        parent = self.folder(row["Directory_Parent"])
        return parent if name == "." else parent + "\\" + name

    def source(self, file: str) -> str:
        """Where a File row's file is on the disc, by its short names, with "/" between, in the upper case an
        ISO 9660 disc has; a file with the Compressed
        attribute (0x4000) is in the package's cabinet instead, under its key."""
        row = self.files[file]
        if (row["Attributes"] or 0) & 0x4000:
            return file

        def folder(directory: str) -> List[str]:
            entry = self.directories[directory]
            name = entry["DefaultDir"].split(":")[-1].split("|")[0]
            parent = entry["Directory_Parent"]
            above = folder(parent) if parent and parent != directory else []
            return above + ([] if name in (".", "SourceDir") or not parent else [name])
        return "/".join(folder(self.components[row["Component_"]]["Directory_"]) + [row["FileName"].split("|")[0]]).upper()

    def compressed(self, file: str) -> bool:
        return bool((self.files[file]["Attributes"] or 0) & 0x4000)

    def path(self, file: str) -> str:
        """Where a File row's file goes, by its long name."""
        row = self.files[file]
        return self.folder(self.components[row["Component_"]]["Directory_"]) + "\\" + row["FileName"].split("|")[-1]

    def key_path(self, component: str) -> str:
        """A component's key path: its key file's path, or its folder when it has none."""
        row = self.components[component]
        if row["KeyPath"] in self.files and not (row["Attributes"] or 0) & 4:  # 4: a registry value
            return self.path(row["KeyPath"])
        return self.folder(row["Directory_"]) + "\\"

    def formatted(self, text: str) -> str:
        """Formatted text: [Property] and [Folder] (a folder with its last "\\"), [#file] and [!file] a file's path
        (the short one for "!", which is the same here), [$component] a component's folder, and [\\x] the character."""
        def one(match) -> str:
            name = match.group(1)
            if name.startswith("\\"):
                return name[1:2]
            if name[0] in "#!":
                return self.path(name[1:]) if name[1:] in self.files else ""
            if name[0] == "$":
                return self.folder(self.components[name[1:]]["Directory_"]) + "\\"
            if name == "~":
                return "\0"
            if name in self.directories:
                try:
                    return self.folder(name) + "\\"
                except KeyError:
                    return ""
            return str(self.properties.get(name, ""))
        return re.sub(r"\[(\\.|[^\[\]]+)\]", one, text)

    # ----- installing -----------------------------------------------------------------------------------------------
    def default_features(self) -> Tuple[Tuple[str, ...], Tuple[str, ...]]:
        """(the features a default installation puts on the disk, those it advertises): the features whose level, by
        the Condition table for this machine, is at most the package's INSTALLLEVEL, except any below one that isn't
        installed."""
        found, advertised = [], []
        limit = int(self.properties["INSTALLLEVEL"])
        parents = {row["Feature"]: row["Feature_Parent"] for row in self.table("Feature")}
        conditions = self.table("Condition")
        for row in self.table("Feature"):
            level = row["Level"] or 0
            for condition in conditions:
                if condition["Feature_"] == row["Feature"] and self.holds(condition["Condition"]):
                    level = condition["Level"] or 0
            if 0 < level <= limit:
                (advertised if (row["Attributes"] or 0) & FAVOR_ADVERTISE else found).append(row["Feature"])
        while True:
            kept = [f for f in found if not parents[f] or parents[f] in found]
            if kept == found:
                return tuple(found), tuple(advertised)
            found = kept

    def installed_components(self, features: Iterable[str]) -> List[str]:
        """The components that installing `features` puts on the machine: those whose condition holds."""
        found = []
        for feature in features:
            for component in self.components_of[feature]:
                if component not in found and self.holds(self.components[component]["Condition"]):
                    found.append(component)
        return found

    def install(self, emu, features: Sequence[str], read: Callable[[str], Optional[bytes]],
                advertised: Sequence[str] = (), user: Optional[Tuple[str, str, str]] = None) -> List[str]:
        """Install `features`: copy their components' files (`read(file)` gives a File row's bytes, or None to leave
        it out), then write the registry, the classes, file types and type libraries, and the .ini values, and record
        the product, its features (`advertised` those to be installed on first use, the rest absent), the `user` it
        is registered to (a name, an organization and a product ID) and the components it publishes with Windows
        Installer (msi.py). Returns the components installed."""
        from . import msi

        features = list(features)
        components = self.installed_components(features)
        for component in components:
            for file in self.files_of[component]:
                data = read(file)
                if data is not None:
                    path = self.path(file)
                    emu.files[path.upper()] = bytearray(data)
                    emu.state.setdefault("file_spelling", {})[path.upper()] = path
        users: Dict[str, int] = {}  # {component: how many of the features need it}
        for feature in features:
            for component in self.components_of[feature]:
                users[component] = users.get(component, 0) + 1
        own = {feature: tuple(self.path(f) for c in self.components_of[feature] if users[c] == 1 and c in components
                              for f in self.files_of[c]) for feature in features}
        self._write_registry(emu, set(components))
        self._write_ini(emu, set(components))
        msi.install_product(emu, str(self.properties["ProductCode"]), {
            self.components[c]["ComponentId"]: self.key_path(c) for c in components
            if self.components[c]["ComponentId"]}, tuple(features),
            {row["Feature"]: msi.INSTALLSTATE_ADVERTISED if row["Feature"] in advertised else msi.INSTALLSTATE_ABSENT
             for row in self.table("Feature") if row["Feature"] not in features},
            {"ProductName": str(self.properties["ProductName"]),
             "VersionString": str(self.properties["ProductVersion"])}, user, own)
        for row in self.table("PublishComponent"):
            if row["Component_"] in components:
                msi.publish(emu, row["ComponentId"], row["Qualifier"], self.key_path(row["Component_"]),
                            row["AppData"])
        return components

    _ROOTS = {0: 0x80000000, 1: 0x80000001, 2: 0x80000002, 3: 0x80000003, -1: 0x80000002}

    def _write_registry(self, emu, components: set) -> None:
        classes, machine = 0x80000000, 0x80000002
        for row in self.table("Registry"):
            if row["Component_"] not in components:
                continue
            key = self._ROOTS[row["Root"]], self.formatted(row["Key"])
            name = self.formatted(row["Name"])
            if name in ("+", "-", "*") and not row["Value"]:  # the key alone, made or removed with the component
                _write(emu, *key)
                continue
            _write(emu, *key, name, *self._value(row["Value"]))
        for row in self.table("Class"):
            if row["Component_"] not in components:
                continue
            key = "CLSID\\" + row["CLSID"]
            _write(emu, classes, key, "", *_text(row["Description"]))
            server = self.key_path(row["Component_"])
            if row["Argument"]:
                server += " " + self.formatted(row["Argument"]).strip()
            _write(emu, classes, key + "\\" + row["Context"], "", *_text(server))
            if row["ProgId_Default"]:
                _write(emu, classes, key + "\\ProgID", "", *_text(row["ProgId_Default"]))
            if row["AppId_"]:
                _write(emu, classes, key, "AppID", *_text(row["AppId_"]))
        class_components = {r["CLSID"]: r["Component_"] for r in self.table("Class")}
        for row in self.table("ProgId"):
            parent, clsid = row, row["Class_"]
            while not clsid and parent["ProgId_Parent"]:
                parent = next(r for r in self.table("ProgId") if r["ProgId"] == parent["ProgId_Parent"])
                clsid = parent["Class_"]
            if class_components.get(clsid) not in components:
                continue
            _write(emu, classes, row["ProgId"], "", *_text(row["Description"]))
            _write(emu, classes, row["ProgId"] + "\\CLSID", "", *_text(clsid))
            if row["ProgId_Parent"]:
                _write(emu, classes, row["ProgId"] + "\\CurVer", "", *_text(row["ProgId_Parent"]))
                _write(emu, classes, f"CLSID\\{clsid}\\VersionIndependentProgID", "", *_text(row["ProgId"]))
        for row in self.table("Extension"):
            if row["Component_"] not in components:
                continue
            if row["ProgId_"]:
                _write(emu, classes, "." + row["Extension"], "", *_text(row["ProgId_"]))
            if row["MIME_"]:
                _write(emu, classes, "." + row["Extension"], "Content Type", *_text(row["MIME_"]))
            for verb in self.table("Verb"):
                if verb["Extension_"] == row["Extension"] and row["ProgId_"]:
                    shell = f"{row['ProgId_']}\\shell\\{verb['Verb']}"
                    command = f"\"{self.key_path(row['Component_'])}\" {self.formatted(verb['Argument'])}".strip()
                    _write(emu, classes, shell, "", *_text(verb["Command"]))
                    _write(emu, classes, shell + "\\command", "", *_text(command))
        _write(emu, machine, "Software\\Microsoft\\Windows\\CurrentVersion\\Uninstall\\"
               + str(self.properties["ProductCode"]), "DisplayName", *_text(str(self.properties["ProductName"])))

    def _value(self, text: str) -> Tuple[int, bytes]:
        """A Registry row's value: "#n" a DWORD, "#xhex" binary (an odd number
        of digits has a zero in front, as in Wine's msi/action.c), "#%text" an expandable string, text with [~] a list
        of strings, else a string ("##" starting one with "#")."""
        from . import registry

        if text.startswith("#x"):
            digits = self.formatted(text[2:])
            return registry.REG_BINARY, bytes.fromhex("0" * (len(digits) % 2) + digits)
        if text.startswith("#%"):
            return registry.REG_EXPAND_SZ, (self.formatted(text[2:]) + "\0").encode("cp1252", "replace")
        if text.startswith("#") and not text.startswith("##"):
            digits = self.formatted(text[1:]).strip()
            return registry.REG_DWORD, struct.pack("<I", int(digits or 0) & 0xFFFFFFFF)
        value = self.formatted(text[1:] if text.startswith("##") else text)
        if "[~]" in text:
            return registry.REG_MULTI_SZ, (value.strip("\0") + "\0\0").encode("cp1252", "replace")
        return registry.REG_SZ, (value + "\0").encode("cp1252", "replace")

    def _write_ini(self, emu, components: set) -> None:
        from . import kernel

        for row in self.table("IniFile"):
            if row["Component_"] not in components or row["Action"] not in (0, 1):
                continue
            path = row["FileName"].split("|")[-1]  # with no folder of its own, in the Windows folder
            if row["DirProperty"]:
                path = self.folder(row["DirProperty"]) + "\\" + path
            kernel.write_profile_string(emu, kernel.ini_path(emu, path), self.formatted(row["Section"]),
                                        self.formatted(row["Key"]), self.formatted(row["Value"]))


def install_cached(emu, package: Package, features: Sequence[str], path: Callable[[str], Optional[str]],
                   advertised: Sequence[str] = (), user: Optional[Tuple[str, str, str]] = None) -> List[str]:
    """Package.install with the files that are cached on this computer (`path(file)` gives where a File row's file is,
    or None for one to leave out), and the installed DLLs and programs made ones the emulator may load and run.
    Returns the components installed."""

    def read(file: str) -> Optional[bytes]:
        cached = path(file)
        if cached is None:
            return None
        with open(cached, "rb") as f:
            return f.read()
    components = package.install(emu, features, read, advertised, user)
    libraries = emu.__dict__.setdefault("libraries", {})
    programs = emu.__dict__.setdefault("programs", set())
    for component in components:
        for file in package.files_of[component]:
            cached = path(file)
            name = package.path(file).rsplit("\\", 1)[-1].upper()
            if cached is None:
                continue
            if name.endswith((".DLL", ".CPL")):
                libraries.setdefault(name, cached)
                libraries[package.path(file).upper()] = cached  # one name can be in two folders (EXSEC32.DLL)
            elif name.endswith(".EXE"):
                programs.add(name)
    return components


def _text(value: str) -> Tuple[int, bytes]:
    from . import registry

    return registry.REG_SZ, (value + "\0").encode("cp1252", "replace")


def _write(emu, root: int, path: str, name: Optional[str] = None, kind: int = 1, data: bytes = b"") -> None:
    from . import registry

    key = root, registry._norm(path)
    values = registry.table(emu)
    key = registry._find(emu, key) or key
    entry = values.setdefault(key, {})
    if name is not None:
        same = next((n for n in entry if n.lower() == name.lower()), name)
        entry[same] = (kind, data)


class _Condition:
    _TOKEN = re.compile(r'\s*("[^"]*"|~?(?:<>|<=|>=|><|<<|>>|=|<|>)|[()]|-?\d+|[%$?&!]?[A-Za-z_][\w.]*)')

    def __init__(self, package: Package, text: str):
        self.package, self.tokens, at = package, [], 0
        text = text.strip()
        while at < len(text):
            match = self._TOKEN.match(text, at)
            if not match:
                raise ValueError(f"the condition {text!r} isn't understood at {text[at:]!r}")
            self.tokens.append(match.group(1))
            at = match.end()

    def _next(self) -> Optional[str]:
        return self.tokens[0] if self.tokens else None

    def value(self) -> bool:
        result = self._or()
        if self.tokens:
            raise ValueError(f"the condition has {self.tokens} after its end")
        return result

    def _word(self) -> str:
        return (self._next() or "").upper()

    def _or(self) -> bool:
        left = self._and()
        while self._word() in ("OR", "XOR", "EQV", "IMP"):
            word = self.tokens.pop(0).upper()
            right = self._and()
            left = {"OR": left or right, "XOR": left != right, "EQV": left == right,
                    "IMP": not left or right}[word]
        return left

    def _and(self) -> bool:
        left = self._not()
        while self._word() == "AND":
            self.tokens.pop(0)
            right = self._not()
            left = left and right
        return left

    def _not(self) -> bool:
        if self._word() == "NOT":
            self.tokens.pop(0)
            return not self._not()
        if self._next() == "(":
            self.tokens.pop(0)
            inner = self._or()
            self.tokens.pop(0)  # ")"
            return inner
        left = self._operand()
        if self._next() and self._next().lstrip("~") in ("=", "<>", "<", ">", "<=", ">=", "><", "<<", ">>"):
            return self._compare(left, self.tokens.pop(0), self._operand())
        return left not in ("", 0, None)

    def _operand(self):
        token = self.tokens.pop(0)
        if token.startswith('"'):
            return token[1:-1]
        if re.fullmatch(r"-?\d+", token):
            return int(token)
        value = self.package.properties.get(token, "")
        return value

    @staticmethod
    def _compare(left, operator: str, right) -> bool:
        def number(v):
            return int(v) if re.fullmatch(r"-?\d+", str(v).strip()) else None

        if operator.startswith("~"):
            operator, left, right = operator[1:], str(left).lower(), str(right).lower()
        a, b = number(left), number(right)
        if isinstance(left, int) or isinstance(right, int):
            if a is None or b is None:  # an integer and text that isn't one: only <> holds
                return operator == "<>"
            left, right = a, b
        else:
            left, right = str(left), str(right)
        if operator in ("><", "<<", ">>"):
            left, right = str(left), str(right)
            return {"><": right in left, "<<": left.startswith(right), ">>": left.endswith(right)}[operator]
        return {"=": left == right, "<>": left != right, "<": left < right, ">": left > right,
                "<=": left <= right, ">=": left >= right}[operator]
