"""Draw a phase's drawing calls as SVG: the program's own picture of a chart.

    python -m orgharness.svg CHART.opx OUT.svg [--metafile]

The calls (Verdict.drawing, or emu.gdi_log) are replayed in device
coordinates, using the transform logged with each call. That is the chart
window's pixels for the paint phase, and the metafile's own units for the
metafile, the picture an OLE host prints. It is a reference rendering to
compare a renderer of our own against. The shapes are drawn as GDI would
draw them (pens, brushes, text alignment), not prettied up.

Pictures (StretchDIBits) are embedded as images. Not drawn: BitBlt (the
program copying its own cached bitmaps) and selection feedback (InvertRect,
DrawFocusRect).
"""

from __future__ import annotations

import argparse
import html
import sys
from typing import Iterable, List, Optional

from . import gdi32

UNITS = "device"  # set by render(): "device", or "logical" for a metafile


def to_device(transform, x, y):
    """Where a logged point goes in the picture. In "logical" units (a metafile, whose
    viewport the program never sets) only the window origin applies, which still
    places each box drawn with its own origin."""
    if UNITS == "logical" and transform is not None:
        return x - transform[1][0], y - transform[1][1]
    return gdi32.to_device(transform, x, y)

TA_RIGHT, TA_CENTER, TA_BASELINE, TA_BOTTOM = 2, 6, 24, 8


def colour(ref: int) -> str:
    """A COLORREF (0x00BBGGRR; the high byte flags a palette colour) as #rrggbb."""
    ref &= 0xFFFFFF
    return f"#{ref & 0xFF:02x}{(ref >> 8) & 0xFF:02x}{(ref >> 16) & 0xFF:02x}"


def _stroke(pen: Optional[dict]) -> str:
    if not pen or pen.get("style", 0) & 0xF == 5:  # PS_NULL
        return 'stroke="none"'
    width = max(1, pen.get("width", 0) or 1)
    dash = {1: "6,2", 2: "1,2", 3: "6,2,1,2", 4: "6,2,1,2,1,2"}.get(pen.get("style", 0) & 0xF)
    out = f'stroke="{colour(pen.get("colour", 0))}" stroke-width="{width}"'
    if width > 1:
        out += ' stroke-linecap="round" stroke-linejoin="round"'  # a wide GDI pen has round ends and joins'
    return out + (f' stroke-dasharray="{dash}"' if dash else "")


def _fill(brush: Optional[dict]) -> str:
    if not brush or brush.get("style") == 1:  # BS_NULL
        return 'fill="none"'
    return f'fill="{colour(brush.get("colour", 0))}"'


def _points(transform, pts) -> str:
    return " ".join(f"{x},{y}" for x, y in (to_device(transform, px, py) for px, py in pts))


def _rect(transform, l, t, r, b):
    (x1, y1), (x2, y2) = to_device(transform, l, t), to_device(transform, r, b)
    return min(x1, x2), min(y1, y2), abs(x2 - x1), abs(y2 - y1)


def elements(calls: Iterable[tuple]) -> List[str]:
    """The calls as SVG elements. A call made with a clip rectangle (IntersectClipRect, SelectClipRgn) is
    wrapped in a group clipped to it, as the program draws a dotted or dashed line one clipped dash at a time."""
    out = []
    for name, hdc, args, transform in calls:
        before = len(out)
        _element(out, name, args, transform)
        clip = transform[5] if transform and len(transform) > 5 else None
        if clip and len(out) > before:
            x, y, w, h = _rect(transform, *clip)
            cid = f"clip{len(out)}"
            out[-1] = (f'<g clip-path="url(#{cid})"><clipPath id="{cid}"><rect x="{x}" y="{y}" width="{w}" '
                       f'height="{h}"/></clipPath>{out[-1]}</g>')
    return out


def _element(out: List[str], name: str, args, transform) -> None:
    if True:
        if name in ("Rectangle", "RoundRect"):
            coords, pen, brush = args
            x, y, w, h = _rect(transform, *coords[:4])
            r = ""
            if name == "RoundRect":
                r = f' rx="{abs(coords[4]) // 2}" ry="{abs(coords[5]) // 2}"'
            out.append(f'<rect x="{x}" y="{y}" width="{w}" height="{h}"{r} {_fill(brush)} {_stroke(pen)}/>')
        elif name == "Polygon":
            pts, pen, brush = args
            out.append(f'<polygon points="{_points(transform, pts)}" {_fill(brush)} {_stroke(pen)}/>')
        elif name == "Polyline":
            pts, pen = args
            out.append(f'<polyline points="{_points(transform, pts)}" fill="none" {_stroke(pen)}/>')
        elif name == "Line":
            start, end, pen = args
            (x1, y1), (x2, y2) = to_device(transform, *start), to_device(transform, *end)
            out.append(f'<line x1="{x1}" y1="{y1}" x2="{x2}" y2="{y2}" {_stroke(pen)}/>')
        elif name in ("PatBlt", "FillRect", "PaintRgn"):
            if name == "PatBlt":
                (x, y, w, h), rop, brush = args
                x, y, w, h = _rect(transform, x, y, x + w, y + h)
            elif name == "FillRect":
                coords, brush = args
                x, y, w, h = _rect(transform, *coords)
            else:
                return  # a region painted with the current brush: rare, and not logged with its brush
            out.append(f'<rect x="{x}" y="{y}" width="{w}" height="{h}" {_fill(brush)}/>')
        elif name == "FrameRect":
            coords, brush = args
            x, y, w, h = _rect(transform, *coords)
            out.append(f'<rect x="{x}" y="{y}" width="{w}" height="{h}" fill="none" '
                       f'stroke="{colour((brush or {}).get("colour", 0))}"/>')
        elif name == "Text":
            (x, y), text, font = args
            x, y = to_device(transform, x, y)
            align = font.get("align", 0)
            anchor = "middle" if align & TA_CENTER == TA_CENTER else "end" if align & TA_RIGHT else "start"
            baseline = ("alphabetic" if align & TA_BASELINE == TA_BASELINE else
                        "text-after-edge" if align & TA_BOTTOM else "text-before-edge")
            size = abs(font.get("height", 13)) or 13
            if UNITS == "device" and transform is not None and transform[0] != 1 and transform[2][1]:
                size = size * abs(transform[4][1]) / abs(transform[2][1])
            weight = ' font-weight="bold"' if font.get("weight", 400) >= 600 else ""
            italic = ' font-style="italic"' if font.get("italic") else ""
            face = html.escape(font.get("face", b"").decode("cp1252", "replace") or "Arial")
            out.append(f'<text x="{x}" y="{y}" font-family="{face}" font-size="{size:g}"{weight}{italic} '
                       f'fill="{colour(font.get("colour", 0))}" text-anchor="{anchor}" dominant-baseline="{baseline}">'
                       f'{html.escape(text.decode("cp1252", "replace"))}</text>')
        elif name == "StretchDIBits":
            (x, y, w, h), rop = args[:2]
            bmp = args[2] if len(args) > 2 else b""
            x, y, w, h = _rect(transform, x, y, x + w, y + h)
            if bmp:
                import base64

                data = base64.b64encode(bmp).decode()
                out.append(f'<image x="{x}" y="{y}" width="{w}" height="{h}" preserveAspectRatio="none" '
                           f'href="data:image/bmp;base64,{data}"/>')
            else:
                out.append(f'<rect x="{x}" y="{y}" width="{w}" height="{h}" fill="none" stroke="#999" '
                           f'stroke-dasharray="2,2"><title>picture</title></rect>')


def render(calls: Iterable[tuple], margin: int = 4, units: str = "device") -> str:
    """An SVG of the calls. units is "device" (the screen: the window's pixels) or
    "logical" (a metafile: the units the program drew in)."""
    global UNITS
    UNITS = units
    calls = list(calls)
    items = elements(calls)
    xs, ys = [], []
    for name, hdc, args, transform in calls:
        for value in args:
            if isinstance(value, tuple) and len(value) == 2 and all(isinstance(v, int) for v in value):
                x, y = to_device(transform, *value)
                xs.append(x)
                ys.append(y)
            elif isinstance(value, tuple) and value and isinstance(value[0], tuple):
                for p in value:
                    x, y = to_device(transform, *p)
                    xs.append(x)
                    ys.append(y)
            elif isinstance(value, tuple) and len(value) >= 4 and all(isinstance(v, int) for v in value[:4]):
                for x, y in ((value[0], value[1]), (value[2], value[3])):
                    x, y = to_device(transform, x, y)
                    xs.append(x)
                    ys.append(y)
    left, top = (min(xs) - margin, min(ys) - margin) if xs else (0, 0)
    width, height = ((max(xs) - left + margin), (max(ys) - top + margin)) if xs else (100, 100)
    body = "\n  ".join(items)
    return (f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="{left} {top} {width} {height}" '
            f'width="{width}" height="{height}">\n  {body}\n</svg>\n')


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(prog="orgharness.svg", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("chart")
    ap.add_argument("out")
    ap.add_argument("--metafile", action="store_true", help="draw the metafile instead of the screen")
    args = ap.parse_args(argv)
    from .app import WHOLE_CHART, OrgChart

    with open(args.chart, "rb") as f:
        data = f.read()
    verdict = OrgChart().open(data, paint=not args.metafile, metafile=args.metafile, area=WHOLE_CHART)
    if not verdict.accepted:
        print(verdict, file=sys.stderr)
        return 1
    with open(args.out, "w") as f:
        if args.metafile:
            f.write(render(verdict.drawing["metafile"], units="logical"))
        else:
            f.write(render(verdict.drawing["paint"]))
    return 0


if __name__ == "__main__":
    sys.exit(main())
