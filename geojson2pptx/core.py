"""Draw GeoJSON polygons as editable PowerPoint freeform shapes.

Each feature becomes one freeform shape (exterior + interior rings, so holes stay holes).
Projection: equirectangular, with the x axis scaled by cos(middle latitude) so mid-latitude
regions keep their proportions. Polygons are clipped to the requested lon/lat box.
"""
from __future__ import annotations

import json
import math
from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterable

from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Cm, Pt

BBox = tuple[float, float, float, float]   # lon_min, lon_max, lat_min, lat_max


# ---------------------------------------------------------------- geometry helpers
def polygons(geom: dict) -> list[list[list]]:
    """Return a list of polygons, each a list of rings (first = exterior)."""
    if not geom:
        return []
    t = geom.get("type")
    if t == "Polygon":
        return [geom["coordinates"]]
    if t == "MultiPolygon":
        return list(geom["coordinates"])
    if t == "GeometryCollection":
        return [p for g in geom.get("geometries", []) for p in polygons(g)]
    return []


def ring_area(ring) -> float:
    return abs(sum(ring[i][0] * ring[i - 1][1] - ring[i - 1][0] * ring[i][1] for i in range(len(ring)))) / 2


def clip_ring(ring, bbox: BBox) -> list[tuple[float, float]]:
    """Sutherland–Hodgman clipping of one ring against a lon/lat rectangle."""
    lon0, lon1, lat0, lat1 = bbox

    def cut(pts, inside, inter):
        out = []
        for i in range(len(pts)):
            a, b = pts[i - 1], pts[i]
            if inside(b):
                if not inside(a):
                    out.append(inter(a, b))
                out.append(b)
            elif inside(a):
                out.append(inter(a, b))
        return out

    def at_x(x0):
        return lambda a, b: (x0, a[1] + (b[1] - a[1]) * (x0 - a[0]) / ((b[0] - a[0]) or 1e-12))

    def at_y(y0):
        return lambda a, b: (a[0] + (b[0] - a[0]) * (y0 - a[1]) / ((b[1] - a[1]) or 1e-12), y0)

    pts = [(float(p[0]), float(p[1])) for p in ring]
    for inside, inter in ((lambda p: p[0] >= lon0, at_x(lon0)), (lambda p: p[0] <= lon1, at_x(lon1)),
                          (lambda p: p[1] >= lat0, at_y(lat0)), (lambda p: p[1] <= lat1, at_y(lat1))):
        if not pts:
            break
        pts = cut(pts, inside, inter)
    return pts


def feature_bbox(features: Iterable[dict]) -> BBox:
    xs, ys = [], []
    for f in features:
        for poly in polygons(f.get("geometry")):
            for p in poly[0]:
                xs.append(p[0])
                ys.append(p[1])
    if not xs:
        raise ValueError("no polygon coordinates found")
    return min(xs), max(xs), min(ys), max(ys)


def load_features(path: str | Path) -> list[dict]:
    data = json.loads(Path(path).read_text(encoding="utf-8"))
    if data.get("type") == "FeatureCollection":
        return data["features"]
    if data.get("type") == "Feature":
        return [data]
    return [{"type": "Feature", "properties": {}, "geometry": data}]


def hex_rgb(h: str) -> RGBColor:
    return RGBColor.from_string(h.lstrip("#").upper())


# ---------------------------------------------------------------- map drawing
@dataclass
class Style:
    fill: str = "D9DEE6"
    line: str | None = "FFFFFF"
    line_width: float = 0.5           # pt
    label_size: float = 10            # pt
    label_color: str = "1A1A1A"
    font: str = "Calibri"


@dataclass
class MapCanvas:
    """Fit a lon/lat box into a rectangle (cm) on a slide and draw features into it."""
    slide: object
    x: float
    y: float
    w: float
    h: float
    bbox: BBox
    cos_correction: bool = True
    shapes: list = field(default_factory=list)

    def __post_init__(self):
        lon0, lon1, lat0, lat1 = self.bbox
        self.kx = math.cos(math.radians((lat0 + lat1) / 2)) if self.cos_correction else 1.0
        sw, sh = (lon1 - lon0) * self.kx, (lat1 - lat0)
        self.scale = min(self.w / sw, self.h / sh)
        self.ox = self.x + (self.w - sw * self.scale) / 2
        self.oy = self.y + (self.h - sh * self.scale) / 2

    def project(self, lon: float, lat: float) -> tuple[float, float]:
        lon0, _, _, lat1 = self.bbox
        return self.ox + (lon - lon0) * self.kx * self.scale, self.oy + (lat1 - lat) * self.scale

    def draw_feature(self, feature: dict, style: Style, fill: str | None = None, name: str | None = None,
                     min_area: float = 0.0, step: int = 1):
        """One feature -> one freeform shape. Returns the shape or None if nothing is inside the box."""
        contours = []
        for poly in polygons(feature.get("geometry")):
            if ring_area(poly[0]) < min_area:
                continue
            for ring in poly:                       # exterior + holes in the same shape
                c = clip_ring(ring[::max(step, 1)] if step > 1 else ring, self.bbox)
                if len(c) >= 3:
                    contours.append([self.project(*p) for p in c])
        if not contours:
            return None
        fb = None
        for pts in contours:
            if fb is None:
                fb = self.slide.shapes.build_freeform(Cm(pts[0][0]), Cm(pts[0][1]), scale=1.0)
            else:
                fb.move_to(Cm(pts[0][0]), Cm(pts[0][1]))
            fb.add_line_segments([(Cm(a), Cm(b)) for a, b in pts[1:]], close=True)
        sh = fb.convert_to_shape()
        sh.shadow.inherit = False
        sh.fill.solid()
        sh.fill.fore_color.rgb = hex_rgb(fill or style.fill)
        if style.line:
            sh.line.color.rgb = hex_rgb(style.line)
            sh.line.width = Pt(style.line_width)
        else:
            sh.line.fill.background()
        if name:
            sh.name = str(name)[:255]
        self.shapes.append(sh)
        return sh

    def label_point(self, feature: dict) -> tuple[float, float] | None:
        """Average of the largest exterior ring (simple, good enough for compact shapes)."""
        rings = [p[0] for p in polygons(feature.get("geometry"))]
        if not rings:
            return None
        r = max(rings, key=ring_area)
        return self.project(sum(p[0] for p in r) / len(r), sum(p[1] for p in r) / len(r))

    def add_label(self, text: str, cx: float, cy: float, style: Style, width: float = 3.0):
        tb = self.slide.shapes.add_textbox(Cm(cx - width / 2), Cm(cy - 0.3), Cm(width), Cm(0.6))
        tf = tb.text_frame
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.word_wrap = False
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = text
        r.font.size = Pt(style.label_size)
        r.font.bold = True
        r.font.name = style.font
        r.font.color.rgb = hex_rgb(style.label_color)
        self.shapes.append(tb)
        return tb

    def group(self, name: str = "map"):
        live = [s for s in self.shapes if s._element.getparent() is not None]
        if len(live) < 2:
            return None
        g = self.slide.shapes.add_group_shape(live)
        g.name = name
        return g
