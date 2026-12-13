"""GDI regions as Windows keeps them: sets of pixels, stored as y-banded lists of non-overlapping rectangles.

A rectangle (left, top, right, bottom) covers the pixels left <= x < right, top <= y < bottom. Polygons and
ellipses are turned into pixel rows, which is what a region made from them holds on Windows too (to within the
rasteriser's rounding at the edges).
"""

from __future__ import annotations

from typing import List, Sequence, Tuple

Rect = Tuple[int, int, int, int]
NULLREGION, SIMPLEREGION, COMPLEXREGION = 1, 2, 3
RGN_AND, RGN_OR, RGN_XOR, RGN_DIFF, RGN_COPY = 1, 2, 3, 4, 5
ALTERNATE, WINDING = 1, 2


def normalise(rects: Sequence[Rect]) -> List[Rect]:
    """The same pixels as y-bands of x-sorted, merged rectangles, with equal neighbouring bands joined."""
    rects = [r for r in rects if r[0] < r[2] and r[1] < r[3]]
    if not rects:
        return []
    ys = sorted({r[1] for r in rects} | {r[3] for r in rects})
    bands: List[Tuple[int, int, List[Tuple[int, int]]]] = []
    for top, bottom in zip(ys, ys[1:]):
        spans = sorted((r[0], r[2]) for r in rects if r[1] <= top and r[3] >= bottom)
        merged: List[Tuple[int, int]] = []
        for left, right in spans:
            if merged and left <= merged[-1][1]:
                merged[-1] = (merged[-1][0], max(merged[-1][1], right))
            else:
                merged.append((left, right))
        if not merged:
            continue
        if bands and bands[-1][1] == top and bands[-1][2] == merged:
            bands[-1] = (bands[-1][0], bottom, merged)
        else:
            bands.append((top, bottom, merged))
    return [(l, t, r, b) for t, b, spans in bands for l, r in spans]


def combine(a: Sequence[Rect], b: Sequence[Rect], mode: int) -> List[Rect]:
    if mode == RGN_COPY:
        return list(a)
    if mode == RGN_OR:
        return normalise(list(a) + list(b))
    xs = sorted({v for r in list(a) + list(b) for v in (r[0], r[2])})
    ys = sorted({v for r in list(a) + list(b) for v in (r[1], r[3])})
    cells = []
    for top, bottom in zip(ys, ys[1:]):
        for left, right in zip(xs, xs[1:]):
            inside_a = any(r[0] <= left and r[2] >= right and r[1] <= top and r[3] >= bottom for r in a)
            inside_b = any(r[0] <= left and r[2] >= right and r[1] <= top and r[3] >= bottom for r in b)
            keep = {RGN_AND: inside_a and inside_b, RGN_XOR: inside_a != inside_b,
                    RGN_DIFF: inside_a and not inside_b}[mode]
            if keep:
                cells.append((left, top, right, bottom))
    return normalise(cells)


def box(rects: Sequence[Rect]) -> Rect:
    if not rects:
        return (0, 0, 0, 0)
    return (min(r[0] for r in rects), min(r[1] for r in rects), max(r[2] for r in rects), max(r[3] for r in rects))


def complexity(rects: Sequence[Rect]) -> int:
    return NULLREGION if not rects else SIMPLEREGION if len(rects) == 1 else COMPLEXREGION


def contains(rects: Sequence[Rect], x: int, y: int) -> bool:
    return any(r[0] <= x < r[2] and r[1] <= y < r[3] for r in rects)


def overlaps(rects: Sequence[Rect], rect: Rect) -> bool:
    l, t, r, b = rect
    return any(q[0] < r and l < q[2] and q[1] < b and t < q[3] for q in rects)


def offset(rects: Sequence[Rect], dx: int, dy: int) -> List[Rect]:
    return [(l + dx, t + dy, r + dx, b + dy) for l, t, r, b in rects]


def polygon(points: Sequence[Tuple[int, int]], mode: int = ALTERNATE) -> List[Rect]:
    """The pixels whose centres are inside the polygon, by the fill mode's rule."""
    if len(points) < 3:
        return []
    ys = [p[1] for p in points]
    rows = []
    edges = list(zip(points, points[1:] + points[:1]))
    for y in range(min(ys), max(ys)):
        cy = y + 0.5
        crossings = []
        for (x1, y1), (x2, y2) in edges:
            if (y1 <= cy < y2) or (y2 <= cy < y1):
                x = x1 + (cy - y1) * (x2 - x1) / (y2 - y1)
                crossings.append((x, 1 if y2 > y1 else -1))
        crossings.sort()
        if mode == ALTERNATE:
            for k in range(0, len(crossings) - 1, 2):
                left, right = int(round(crossings[k][0])), int(round(crossings[k + 1][0]))
                rows.append((left, y, right, y + 1))
        else:
            winding = 0
            for k, (x, d) in enumerate(crossings):
                before = winding
                winding += d
                if before == 0 and winding != 0:
                    start = x
                elif before != 0 and winding == 0:
                    rows.append((int(round(start)), y, int(round(x)), y + 1))
    return normalise(rows)


def ellipse(left: int, top: int, right: int, bottom: int) -> List[Rect]:
    """The pixels inside the ellipse that fits the rectangle."""
    rows = []
    a, b = (right - left) / 2, (bottom - top) / 2
    cx, cy = (left + right) / 2, (top + bottom) / 2
    if a <= 0 or b <= 0:
        return []
    for y in range(top, bottom):
        dy = (y + 0.5 - cy) / b
        if abs(dy) >= 1:
            continue
        half = a * (1 - dy * dy) ** 0.5
        rows.append((int(round(cx - half)), y, int(round(cx + half)), y + 1))
    return normalise(rows)


def round_rect(left: int, top: int, right: int, bottom: int, w: int, h: int) -> List[Rect]:
    w, h = min(w, right - left), min(h, bottom - top)
    if w <= 0 or h <= 0:
        return normalise([(left, top, right, bottom)])
    corners = ellipse(left, top, left + w, top + h)
    rows = []
    for y in range(top, bottom):
        if y < top + h // 2:
            ey = y
        elif y >= bottom - (h - h // 2):
            ey = top + h - (bottom - y)
        else:
            rows.append((left, y, right, y + 1))
            continue
        span = [r for r in corners if r[1] <= ey < r[3]]
        if not span:
            continue
        inset = span[0][0] - left
        rows.append((left + inset, y, right - inset, y + 1))
    return normalise(rows)
