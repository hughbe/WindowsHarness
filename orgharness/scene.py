"""The program's printed picture of a chart as plain shapes in page coordinates.

The metafile phase (OrgChart.open(..., metafile=True)) logs GDI calls in the
program's logical units, with the window origin moved for each box. Scene
undoes the origin so every shape is in page view units (1/144 inch), which is
what a layout model of our own has to reproduce:

    scene = Scene.of(chart.open(data, metafile=True))
    scene.boxes      # outlined rectangles: (left, top, right, bottom)
    scene.lines      # straight segments: ((x1, y1), (x2, y2))
    scene.texts      # Text(x, y, text, font)

The pen and clip rectangle of each line (scene.line_pens, scene.line_clips)
and the pen and brush of each box (scene.box_pens, scene.box_brushes) are kept
in lists parallel to those. The program draws a dotted or dashed line as one
clipped line per dash, so its clip says which part is visible.

Boxes are the closed five-point polygons the box painter draws for a box's
border, so a box with no border has none.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import List, Optional, Tuple

Point = Tuple[int, int]
Rect = Tuple[int, int, int, int]


UNBOUNDED = 1 << 26  # a clip reaching this far every way clips nothing


@dataclass
class Text:
    x: int
    y: int
    text: str
    font: dict


@dataclass
class Scene:
    boxes: List[Rect] = field(default_factory=list)
    lines: List[Tuple[Point, Point]] = field(default_factory=list)
    texts: List[Text] = field(default_factory=list)
    polygons: List[List[Point]] = field(default_factory=list)  # other filled shapes (arrowheads, shadows)
    rectangles: List[Rect] = field(default_factory=list)  # Rectangle and FillRect calls
    line_pens: List[dict] = field(default_factory=list)  # the pen of each of lines
    line_clips: List[Optional[Rect]] = field(default_factory=list)  # each line's clip rectangle, or None
    box_pens: List[dict] = field(default_factory=list)  # the pen and brush of each of boxes
    fills: List[Tuple[Rect, Optional[dict], Optional[dict]]] = field(default_factory=list)  # every rectangle drawn, with its pen and brush, repeats included
    box_brushes: List[dict] = field(default_factory=list)
    polygon_brushes: List[dict] = field(default_factory=list)  # the brush of each of polygons
    polygon_pens: List[dict] = field(default_factory=list)  # the pen of each of polygons (an octagonal box's outline)
    round_rects: List[Tuple[int, int, int, int, int, int]] = field(default_factory=list)  # RoundRect: bounds, ellipse
    round_rect_brushes: List[dict] = field(default_factory=list)
    arcs: List[Tuple[int, ...]] = field(default_factory=list)  # Arc: the ellipse's bounds, then start and end points
    arc_pens: List[dict] = field(default_factory=list)
    arc_clips: List[Optional[Rect]] = field(default_factory=list)

    @classmethod
    def of(cls, verdict, phase: str = "metafile") -> "Scene":
        scene = cls()
        for name, _, args, transform in verdict.drawing.get(phase, []):
            ox, oy = transform[1] if transform else (0, 0)

            def at(x, y):
                return x - ox, y - oy

            clip = transform[5] if transform and len(transform) > 5 else None
            if clip is not None and clip[0] <= -UNBOUNDED and clip[1] <= -UNBOUNDED and clip[2] >= UNBOUNDED and clip[3] >= UNBOUNDED:
                clip = None  # a region the program selects after some shadows, which clips nothing
            if clip is not None:
                clip = (*at(clip[0], clip[1]), *at(clip[2], clip[3]))

            if name == "Line":
                scene.lines.append((at(*args[0]), at(*args[1])))
                scene.line_pens.append(args[2] if len(args) > 2 else None)
                scene.line_clips.append(clip)
            elif name == "Polyline":
                pts = [at(*p) for p in args[0]]
                scene.lines.extend(zip(pts, pts[1:]))
                scene.line_pens.extend([args[1] if len(args) > 1 else None] * (len(pts) - 1))
                scene.line_clips.extend([clip] * (len(pts) - 1))
            elif name == "Polygon":
                pts = [at(*p) for p in args[0]]
                pen = args[1] if len(args) > 1 else None
                brush = args[2] if len(args) > 2 else None
                if len(pts) == 5 and pts[0] == pts[-1] and _is_rect(pts):
                    xs, ys = zip(*pts)
                    rect = (min(xs), min(ys), max(xs), max(ys))
                    # A box's fill over a shadow drawn at the same rectangle is a second fill, not the same box
                    if (rect, pen, brush) not in scene.fills:
                        scene.fills.append((rect, pen, brush))
                    if rect not in scene.boxes:
                        scene.boxes.append(rect)
                        scene.box_pens.append(pen)
                        scene.box_brushes.append(brush)
                else:
                    scene.polygons.append(pts)
                    scene.polygon_brushes.append(brush)
                    scene.polygon_pens.append(pen)
            elif name in ("Rectangle", "RoundRect"):
                l, t, r, b = args[0][:4]
                scene.rectangles.append((*at(l, t), *at(r, b)))
                if name == "RoundRect":
                    scene.round_rects.append((*at(l, t), *at(r, b), *args[0][4:6]))
                    scene.round_rect_brushes.append(args[2] if len(args) > 2 else None)
            elif name == "Arc":
                a = args[0]
                scene.arcs.append((*at(a[0], a[1]), *at(a[2], a[3]), *at(a[4], a[5]), *at(a[6], a[7])))
                scene.arc_pens.append(args[1] if len(args) > 1 else None)
                scene.arc_clips.append(clip)
            elif name == "Text":
                (x, y), text, font = args
                scene.texts.append(Text(*at(x, y), text.decode("cp1252", "replace"), font))
        return scene

    def text_at(self, text: str) -> List[Text]:
        return [t for t in self.texts if t.text == text]

    def horizontal(self) -> List[Tuple[Point, Point]]:
        return [l for l in self.lines if l[0][1] == l[1][1] and l[0][0] != l[1][0]]

    def vertical(self) -> List[Tuple[Point, Point]]:
        return [l for l in self.lines if l[0][0] == l[1][0] and l[0][1] != l[1][1]]


def _is_rect(pts) -> bool:
    return all(a[0] == b[0] or a[1] == b[1] for a, b in zip(pts, pts[1:]))
