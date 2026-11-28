"""The program's printed picture of a chart as plain shapes in page coordinates.

The metafile phase (OrgChart.open(..., metafile=True)) logs GDI calls in the
program's logical units, with the window origin moved for each box. Scene
undoes the origin so every shape is in page view units (1/144 inch), which is
what a layout model of our own has to reproduce:

    scene = Scene.of(chart.open(data, metafile=True))
    scene.boxes      # outlined rectangles: (left, top, right, bottom)
    scene.lines      # straight segments: ((x1, y1), (x2, y2))
    scene.texts      # Text(x, y, text, font)

Boxes are the closed five-point polygons the box painter draws for a box's
border, so a box with no border has none.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import List, Tuple

Point = Tuple[int, int]
Rect = Tuple[int, int, int, int]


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

    @classmethod
    def of(cls, verdict, phase: str = "metafile") -> "Scene":
        scene = cls()
        for name, _, args, transform in verdict.drawing.get(phase, []):
            ox, oy = transform[1] if transform else (0, 0)

            def at(x, y):
                return x - ox, y - oy

            if name == "Line":
                scene.lines.append((at(*args[0]), at(*args[1])))
            elif name == "Polyline":
                pts = [at(*p) for p in args[0]]
                scene.lines.extend(zip(pts, pts[1:]))
            elif name == "Polygon":
                pts = [at(*p) for p in args[0]]
                if len(pts) == 5 and pts[0] == pts[-1] and _is_rect(pts):
                    xs, ys = zip(*pts)
                    rect = (min(xs), min(ys), max(xs), max(ys))
                    if rect not in scene.boxes:
                        scene.boxes.append(rect)
                else:
                    scene.polygons.append(pts)
            elif name in ("Rectangle", "RoundRect"):
                l, t, r, b = args[0][:4]
                scene.rectangles.append((*at(l, t), *at(r, b)))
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
