"""Comparing strings as Windows NT does (CompareString, and lstrcmp and lstrcmpi, which call it), for the ANSI code
page 1252.

Windows compares by sort keys made from each character's weights: its script member and alphabetic weight (the
primary level), its diacritic weight and its case weight. Punctuation (script member 6: the hyphen, the apostrophe,
the soft hyphen and the control characters) is set apart under word sort, the default: it adds nothing to the
primary level, and goes, with its place, into a last, special level. A few characters expand into two (Æ into AE,
ß into ss, þ into th, Œ into OE). The levels are compared in turn: primary, diacritic, case, special. NORM_IGNORECASE
masks the case weight's case bits, 3 and 4 (CASE_UPPER_MASK 0xE7 in [MS-UCODEREF] 3.1.5.2.4, GetWindowsSortKey), so
the bits 1 and 2 of a superscript (case weight 14) or of ª and º stay: ² is not 2.

WEIGHTS holds each byte's weights, (script member, alphabetic, diacritic, case), or the two bytes it expands to, from
Microsoft's "Windows NT 4.0 through Windows Server 2003 Sorting Weight Table.txt" (Microsoft Download Center, id
10921). `python -m windowsharness.collation TABLE` prints this list from that file. The algorithm, the levels and the
special level's encoding follow Wine (dlls/kernelbase/locale.c), whose tests run against Windows.
"""
import functools
import re
import sys
from typing import List, Optional, Tuple

NORM_IGNORECASE, NORM_IGNORENONSPACE, NORM_IGNORESYMBOLS, SORT_STRINGSORT = 0x1, 0x2, 0x4, 0x1000
CSTR_LESS_THAN, CSTR_EQUAL, CSTR_GREATER_THAN = 1, 2, 3

# The case weight's bits in this table: 0x01 full width, 0x02 full size, 0x04 and 0x08 sub- and superscript (a
# subscript is 0x04, a superscript 0x0E), 0x10 upper case, 0x20 hiragana.
CASE_UPPER_MASK = 0xE7  # [MS-UCODEREF] 3.1.5.2.4: zero out the case bits

SCRIPT_UNSORTABLE, SCRIPT_NONSPACE_MARK, SCRIPT_PUNCTUATION, SCRIPT_DIGIT = 0, 1, 6, 12

WEIGHTS: List[Optional[tuple]] = [
    None,  # 0x00: ends the string
    (6, 3, 2, 2),  # 0x01 U+0001
    (6, 4, 2, 2),  # 0x02 U+0002
    (6, 5, 2, 2),  # 0x03 U+0003
    (6, 6, 2, 2),  # 0x04 U+0004
    (6, 7, 2, 2),  # 0x05 U+0005
    (6, 8, 2, 2),  # 0x06 U+0006
    (6, 9, 2, 2),  # 0x07 U+0007
    (6, 10, 2, 2),  # 0x08 U+0008
    (7, 5, 2, 2),  # 0x09 U+0009
    (7, 6, 2, 2),  # 0x0a U+000A
    (7, 7, 2, 2),  # 0x0b U+000B
    (7, 8, 2, 2),  # 0x0c U+000C
    (7, 9, 2, 2),  # 0x0d U+000D
    (6, 11, 2, 2),  # 0x0e U+000E
    (6, 12, 2, 2),  # 0x0f U+000F
    (6, 13, 2, 2),  # 0x10 U+0010
    (6, 14, 2, 2),  # 0x11 U+0011
    (6, 15, 2, 2),  # 0x12 U+0012
    (6, 16, 2, 2),  # 0x13 U+0013
    (6, 17, 2, 2),  # 0x14 U+0014
    (6, 18, 2, 2),  # 0x15 U+0015
    (6, 19, 2, 2),  # 0x16 U+0016
    (6, 20, 2, 2),  # 0x17 U+0017
    (6, 21, 2, 2),  # 0x18 U+0018
    (6, 22, 2, 2),  # 0x19 U+0019
    (6, 23, 2, 2),  # 0x1a U+001A
    (6, 24, 2, 2),  # 0x1b U+001B
    (6, 25, 2, 2),  # 0x1c U+001C
    (6, 26, 2, 2),  # 0x1d U+001D
    (6, 27, 2, 2),  # 0x1e U+001E
    (6, 28, 2, 2),  # 0x1f U+001F
    (7, 2, 2, 2),  # 0x20 U+0020
    (7, 28, 2, 2),  # 0x21 U+0021
    (7, 29, 2, 2),  # 0x22 U+0022
    (7, 31, 2, 2),  # 0x23 U+0023
    (7, 33, 2, 2),  # 0x24 U+0024
    (7, 35, 2, 2),  # 0x25 U+0025
    (7, 37, 2, 2),  # 0x26 U+0026
    (6, 128, 2, 2),  # 0x27 U+0027
    (7, 39, 2, 2),  # 0x28 U+0028
    (7, 42, 2, 2),  # 0x29 U+0029
    (7, 45, 2, 2),  # 0x2a U+002A
    (8, 3, 2, 2),  # 0x2b U+002B
    (7, 47, 2, 2),  # 0x2c U+002C
    (6, 130, 2, 2),  # 0x2d U+002D
    (7, 51, 2, 2),  # 0x2e U+002E
    (7, 53, 2, 2),  # 0x2f U+002F
    (12, 3, 2, 2),  # 0x30 U+0030
    (12, 33, 2, 2),  # 0x31 U+0031
    (12, 51, 2, 2),  # 0x32 U+0032
    (12, 70, 2, 2),  # 0x33 U+0033
    (12, 88, 2, 2),  # 0x34 U+0034
    (12, 106, 2, 2),  # 0x35 U+0035
    (12, 125, 2, 2),  # 0x36 U+0036
    (12, 144, 2, 2),  # 0x37 U+0037
    (12, 162, 2, 2),  # 0x38 U+0038
    (12, 180, 2, 2),  # 0x39 U+0039
    (7, 55, 2, 2),  # 0x3a U+003A
    (7, 58, 2, 2),  # 0x3b U+003B
    (8, 14, 2, 2),  # 0x3c U+003C
    (8, 18, 2, 2),  # 0x3d U+003D
    (8, 20, 2, 2),  # 0x3e U+003E
    (7, 60, 2, 2),  # 0x3f U+003F
    (7, 62, 2, 2),  # 0x40 U+0040
    (14, 2, 2, 18),  # 0x41 U+0041
    (14, 9, 2, 18),  # 0x42 U+0042
    (14, 10, 2, 18),  # 0x43 U+0043
    (14, 26, 2, 18),  # 0x44 U+0044
    (14, 33, 2, 18),  # 0x45 U+0045
    (14, 35, 2, 18),  # 0x46 U+0046
    (14, 37, 2, 18),  # 0x47 U+0047
    (14, 44, 2, 18),  # 0x48 U+0048
    (14, 50, 2, 18),  # 0x49 U+0049
    (14, 53, 2, 18),  # 0x4a U+004A
    (14, 54, 2, 18),  # 0x4b U+004B
    (14, 72, 2, 18),  # 0x4c U+004C
    (14, 81, 2, 18),  # 0x4d U+004D
    (14, 112, 2, 18),  # 0x4e U+004E
    (14, 124, 2, 18),  # 0x4f U+004F
    (14, 126, 2, 18),  # 0x50 U+0050
    (14, 137, 2, 18),  # 0x51 U+0051
    (14, 138, 2, 18),  # 0x52 U+0052
    (14, 145, 2, 18),  # 0x53 U+0053
    (14, 153, 2, 18),  # 0x54 U+0054
    (14, 159, 2, 18),  # 0x55 U+0055
    (14, 162, 2, 18),  # 0x56 U+0056
    (14, 164, 2, 18),  # 0x57 U+0057
    (14, 166, 2, 18),  # 0x58 U+0058
    (14, 167, 2, 18),  # 0x59 U+0059
    (14, 169, 2, 18),  # 0x5a U+005A
    (7, 63, 2, 2),  # 0x5b U+005B
    (7, 65, 2, 2),  # 0x5c U+005C
    (7, 66, 2, 2),  # 0x5d U+005D
    (7, 67, 2, 2),  # 0x5e U+005E
    (7, 68, 2, 2),  # 0x5f U+005F
    (7, 72, 2, 2),  # 0x60 U+0060
    (14, 2, 2, 2),  # 0x61 U+0061
    (14, 9, 2, 2),  # 0x62 U+0062
    (14, 10, 2, 2),  # 0x63 U+0063
    (14, 26, 2, 2),  # 0x64 U+0064
    (14, 33, 2, 2),  # 0x65 U+0065
    (14, 35, 2, 2),  # 0x66 U+0066
    (14, 37, 2, 2),  # 0x67 U+0067
    (14, 44, 2, 2),  # 0x68 U+0068
    (14, 50, 2, 2),  # 0x69 U+0069
    (14, 53, 2, 2),  # 0x6a U+006A
    (14, 54, 2, 2),  # 0x6b U+006B
    (14, 72, 2, 2),  # 0x6c U+006C
    (14, 81, 2, 2),  # 0x6d U+006D
    (14, 112, 2, 2),  # 0x6e U+006E
    (14, 124, 2, 2),  # 0x6f U+006F
    (14, 126, 2, 2),  # 0x70 U+0070
    (14, 137, 2, 2),  # 0x71 U+0071
    (14, 138, 2, 2),  # 0x72 U+0072
    (14, 145, 2, 2),  # 0x73 U+0073
    (14, 153, 2, 2),  # 0x74 U+0074
    (14, 159, 2, 2),  # 0x75 U+0075
    (14, 162, 2, 2),  # 0x76 U+0076
    (14, 164, 2, 2),  # 0x77 U+0077
    (14, 166, 2, 2),  # 0x78 U+0078
    (14, 167, 2, 2),  # 0x79 U+0079
    (14, 169, 2, 2),  # 0x7a U+007A
    (7, 74, 2, 2),  # 0x7b U+007B
    (7, 76, 2, 2),  # 0x7c U+007C
    (7, 78, 2, 2),  # 0x7d U+007D
    (7, 80, 2, 2),  # 0x7e U+007E
    (6, 29, 2, 2),  # 0x7f U+007F
    (10, 251, 2, 2),  # 0x80 U+20AC
    (6, 31, 2, 2),  # 0x81 U+0081
    (7, 123, 2, 2),  # 0x82 U+201A
    (14, 35, 123, 2),  # 0x83 U+0192
    (7, 127, 2, 2),  # 0x84 U+201E
    (10, 21, 2, 2),  # 0x85 U+2026
    (10, 15, 2, 2),  # 0x86 U+2020
    (10, 16, 2, 2),  # 0x87 U+2021
    (7, 67, 3, 2),  # 0x88 U+02C6
    (10, 22, 2, 2),  # 0x89 U+2030
    (14, 145, 20, 18),  # 0x8a U+0160
    (7, 136, 2, 2),  # 0x8b U+2039
    (0x4f, 0x45),  # 0x8c U+0152: expands to OE
    (6, 43, 2, 2),  # 0x8d U+008D
    (14, 169, 20, 18),  # 0x8e U+017D
    (6, 45, 2, 2),  # 0x8f U+008F
    (6, 46, 2, 2),  # 0x90 U+0090
    (7, 121, 2, 2),  # 0x91 U+2018
    (7, 122, 2, 2),  # 0x92 U+2019
    (7, 125, 2, 2),  # 0x93 U+201C
    (7, 126, 2, 2),  # 0x94 U+201D
    (10, 17, 2, 2),  # 0x95 U+2022
    (6, 137, 2, 2),  # 0x96 U+2013
    (6, 139, 2, 2),  # 0x97 U+2014
    (7, 93, 2, 2),  # 0x98 U+02DC
    (14, 156, 2, 18),  # 0x99 U+2122
    (14, 145, 20, 2),  # 0x9a U+0161
    (7, 137, 2, 2),  # 0x9b U+203A
    (0x6f, 0x65),  # 0x9c U+0153: expands to oe
    (6, 59, 2, 2),  # 0x9d U+009D
    (14, 169, 20, 2),  # 0x9e U+017E
    (14, 167, 19, 18),  # 0x9f U+0178
    (7, 4, 2, 2),  # 0xa0 U+00A0
    (7, 81, 2, 2),  # 0xa1 U+00A1
    (10, 2, 2, 2),  # 0xa2 U+00A2
    (10, 3, 2, 2),  # 0xa3 U+00A3
    (10, 4, 2, 2),  # 0xa4 U+00A4
    (10, 5, 2, 2),  # 0xa5 U+00A5
    (7, 82, 2, 2),  # 0xa6 U+00A6
    (10, 6, 2, 2),  # 0xa7 U+00A7
    (7, 83, 2, 2),  # 0xa8 U+00A8
    (10, 7, 2, 2),  # 0xa9 U+00A9
    (14, 2, 3, 14),  # 0xaa U+00AA
    (8, 24, 2, 2),  # 0xab U+00AB
    (10, 8, 2, 2),  # 0xac U+00AC
    (6, 131, 2, 2),  # 0xad U+00AD
    (10, 9, 2, 2),  # 0xae U+00AE
    (7, 84, 2, 2),  # 0xaf U+00AF
    (10, 10, 2, 2),  # 0xb0 U+00B0
    (8, 23, 2, 2),  # 0xb1 U+00B1
    (12, 51, 2, 14),  # 0xb2 U+00B2
    (12, 70, 2, 14),  # 0xb3 U+00B3
    (7, 85, 2, 2),  # 0xb4 U+00B4
    (10, 11, 2, 2),  # 0xb5 U+00B5
    (10, 12, 2, 2),  # 0xb6 U+00B6
    (10, 13, 2, 2),  # 0xb7 U+00B7
    (7, 86, 2, 2),  # 0xb8 U+00B8
    (12, 33, 2, 14),  # 0xb9 U+00B9
    (14, 124, 3, 14),  # 0xba U+00BA
    (8, 26, 2, 2),  # 0xbb U+00BB
    (12, 21, 2, 2),  # 0xbc U+00BC
    (12, 25, 2, 2),  # 0xbd U+00BD
    (12, 29, 2, 2),  # 0xbe U+00BE
    (7, 87, 2, 2),  # 0xbf U+00BF
    (14, 2, 15, 18),  # 0xc0 U+00C0
    (14, 2, 14, 18),  # 0xc1 U+00C1
    (14, 2, 18, 18),  # 0xc2 U+00C2
    (14, 2, 25, 18),  # 0xc3 U+00C3
    (14, 2, 19, 18),  # 0xc4 U+00C4
    (14, 2, 26, 18),  # 0xc5 U+00C5
    (0x41, 0x45),  # 0xc6 U+00C6: expands to AE
    (14, 10, 28, 18),  # 0xc7 U+00C7
    (14, 33, 15, 18),  # 0xc8 U+00C8
    (14, 33, 14, 18),  # 0xc9 U+00C9
    (14, 33, 18, 18),  # 0xca U+00CA
    (14, 33, 19, 18),  # 0xcb U+00CB
    (14, 50, 15, 18),  # 0xcc U+00CC
    (14, 50, 14, 18),  # 0xcd U+00CD
    (14, 50, 18, 18),  # 0xce U+00CE
    (14, 50, 19, 18),  # 0xcf U+00CF
    (14, 26, 104, 18),  # 0xd0 U+00D0
    (14, 112, 25, 18),  # 0xd1 U+00D1
    (14, 124, 15, 18),  # 0xd2 U+00D2
    (14, 124, 14, 18),  # 0xd3 U+00D3
    (14, 124, 18, 18),  # 0xd4 U+00D4
    (14, 124, 25, 18),  # 0xd5 U+00D5
    (14, 124, 19, 18),  # 0xd6 U+00D6
    (8, 28, 2, 2),  # 0xd7 U+00D7
    (14, 124, 33, 18),  # 0xd8 U+00D8
    (14, 159, 15, 18),  # 0xd9 U+00D9
    (14, 159, 14, 18),  # 0xda U+00DA
    (14, 159, 18, 18),  # 0xdb U+00DB
    (0x55, 0x45),  # 0xdc U+00DC: expands to UE
    (14, 167, 14, 18),  # 0xdd U+00DD
    (0x54, 0x48),  # 0xde U+00DE: expands to TH
    (0x73, 0x73),  # 0xdf U+00DF: expands to ss
    (14, 2, 15, 2),  # 0xe0 U+00E0
    (14, 2, 14, 2),  # 0xe1 U+00E1
    (14, 2, 18, 2),  # 0xe2 U+00E2
    (14, 2, 25, 2),  # 0xe3 U+00E3
    (14, 2, 19, 2),  # 0xe4 U+00E4
    (14, 2, 26, 2),  # 0xe5 U+00E5
    (0x61, 0x65),  # 0xe6 U+00E6: expands to ae
    (14, 10, 28, 2),  # 0xe7 U+00E7
    (14, 33, 15, 2),  # 0xe8 U+00E8
    (14, 33, 14, 2),  # 0xe9 U+00E9
    (14, 33, 18, 2),  # 0xea U+00EA
    (14, 33, 19, 2),  # 0xeb U+00EB
    (14, 50, 15, 2),  # 0xec U+00EC
    (14, 50, 14, 2),  # 0xed U+00ED
    (14, 50, 18, 2),  # 0xee U+00EE
    (14, 50, 19, 2),  # 0xef U+00EF
    (14, 26, 104, 2),  # 0xf0 U+00F0
    (14, 112, 25, 2),  # 0xf1 U+00F1
    (14, 124, 15, 2),  # 0xf2 U+00F2
    (14, 124, 14, 2),  # 0xf3 U+00F3
    (14, 124, 18, 2),  # 0xf4 U+00F4
    (14, 124, 25, 2),  # 0xf5 U+00F5
    (14, 124, 19, 2),  # 0xf6 U+00F6
    (8, 29, 2, 2),  # 0xf7 U+00F7
    (14, 124, 33, 2),  # 0xf8 U+00F8
    (14, 159, 15, 2),  # 0xf9 U+00F9
    (14, 159, 14, 2),  # 0xfa U+00FA
    (14, 159, 18, 2),  # 0xfb U+00FB
    (0x75, 0x65),  # 0xfc U+00FC: expands to ue
    (14, 167, 14, 2),  # 0xfd U+00FD
    (0x74, 0x68),  # 0xfe U+00FE: expands to th
    (14, 167, 19, 2),  # 0xff U+00FF
]


@functools.lru_cache(maxsize=8192)
def sort_key(text: bytes, flags: int = 0) -> Tuple[bytes, bytes, bytes, bytes]:
    """The four levels of a string's sort key: primary, diacritic, case and special. Kept for the strings last
    asked for: programs compare the same names again and again (lstrcmpiA)."""
    primary, diacritic, case, special = bytearray(), bytearray(), bytearray(), bytearray()
    case_mask = CASE_UPPER_MASK if flags & NORM_IGNORECASE else 0xFF

    def add(byte: int) -> None:
        w = WEIGHTS[byte]
        if w is None:
            return
        if len(w) == 2:  # an expansion
            add(w[0])
            add(w[1])
            return
        script, alpha, dw, cw = w
        if flags & NORM_IGNORENONSPACE:
            dw = 2
        if script == SCRIPT_UNSORTABLE:
            return
        if script == SCRIPT_NONSPACE_MARK:
            if diacritic:
                diacritic[-1] = (diacritic[-1] + dw) & 0xFF
            else:
                diacritic.append(dw)
            return
        if SCRIPT_PUNCTUATION <= script < SCRIPT_DIGIT and flags & NORM_IGNORESYMBOLS:
            return
        if script == SCRIPT_PUNCTUATION and not flags & SORT_STRINGSORT:
            place = (-(len(primary) // 2) - 1) & 0xFFFF
            special.extend((place >> 8, place & 0xFF, alpha, ((cw & case_mask) | (dw << 3)) & 0xFF))
            return
        primary.extend((script, alpha))
        diacritic.append(dw)
        case.append(cw & case_mask)

    for byte in text:
        add(byte)
    for level in (diacritic, case):  # trailing minimum weights say nothing
        while level and level[-1] <= 2:
            level.pop()
    return bytes(primary), bytes(diacritic), bytes(case), bytes(special)


def compare(a: bytes, b: bytes, flags: int = 0) -> int:
    """CompareStringA's result: CSTR_LESS_THAN, CSTR_EQUAL or CSTR_GREATER_THAN."""
    for x, y in zip(sort_key(a, flags), sort_key(b, flags)):
        if x != y:
            return CSTR_LESS_THAN if x < y else CSTR_GREATER_THAN
    return CSTR_EQUAL


def build(path: str) -> str:
    """WEIGHTS's entries, from Microsoft's sorting weight table."""
    table, expansions, state = {}, {}, ""
    for line in open(path, encoding="latin-1"):
        s = line.strip()
        if s.startswith(("SORTKEY", "ENDSORTKEY", "EXPANSION", "COMPATIBILITY")):
            state = s.split()[0]
            continue
        if state == "SORTKEY" and (m := re.match(r"0x([0-9a-f]{4})\s+(\d+)\s+(\d+)\s+(\d+)\s+(\d+)", line, re.I)):
            table[int(m[1], 16)] = tuple(map(int, m.groups()[1:]))
        elif state == "EXPANSION" and (m := re.match(r"0x([0-9a-f]{4})\s+0x([0-9a-f]{4})\s+0x([0-9a-f]{4})", line, re.I)):
            expansions[int(m[1], 16)] = (int(m[2], 16), int(m[3], 16))
    out = []
    for byte in range(256):
        try:
            u = ord(bytes([byte]).decode("cp1252"))
        except UnicodeDecodeError:  # undefined in code page 1252: Windows maps it to the C1 control
            u = byte
        if byte == 0:
            out.append("    None,  # 0x00: ends the string")
        elif u in expansions:
            a, c = expansions[u]
            out.append(f"    ({a:#04x}, {c:#04x}),  # {byte:#04x} U+{u:04X}: expands to {chr(a)}{chr(c)}")
        else:
            out.append(f"    {table[u]!r},  # {byte:#04x} U+{u:04X}")
    return "\n".join(out)


if __name__ == "__main__":
    print(build(sys.argv[1]))
