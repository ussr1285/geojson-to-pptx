"""Command line: GeoJSON -> PowerPoint slide with one editable freeform shape per feature.

    geojson2pptx countries.geojson -o map.pptx
    geojson2pptx countries.geojson -o europe.pptx --bbox=-11,45,35,62 \\
        --key ADM0_A3 --color FRA=6FA3DF --color DEU=6FA3DF --label FRA=France --label DEU=Germany
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

from pptx import Presentation
from pptx.util import Cm

from .core import MapCanvas, Style, feature_bbox, load_features


def _pairs(items: list[str], what: str) -> dict[str, str]:
    out = {}
    for it in items or []:
        if "=" not in it:
            sys.exit(f"--{what} expects KEY=VALUE, got {it!r}")
        k, v = it.split("=", 1)
        out[k] = v
    return out


def build(args) -> Path:
    features = load_features(args.input)
    if args.filter:
        k, v = args.filter.split("=", 1)
        allowed = set(v.split(","))
        features = [f for f in features if str((f.get("properties") or {}).get(k)) in allowed]
        if not features:
            sys.exit(f"--filter {args.filter} matched no features")
    bbox = tuple(float(x) for x in args.bbox.split(",")) if args.bbox else feature_bbox(features)
    if len(bbox) != 4:
        sys.exit("--bbox expects lon_min,lon_max,lat_min,lat_max")

    colors, labels = _pairs(args.color, "color"), _pairs(args.label, "label")
    style = Style(fill=args.fill, line=None if args.no_outline else args.outline, line_width=args.outline_width,
                  label_size=args.label_size, font=args.font)

    prs = Presentation()
    prs.slide_width, prs.slide_height = Cm(args.width), Cm(args.height)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    m = MapCanvas(slide, args.margin, args.margin, args.width - 2 * args.margin, args.height - 2 * args.margin,
                  bbox, cos_correction=not args.no_cos)

    # draw plain features first, highlighted ones on top
    def key_of(f):
        return str((f.get("properties") or {}).get(args.key, "")) if args.key else ""

    ordered = sorted(features, key=lambda f: key_of(f) in colors)
    for f in ordered:
        k = key_of(f)
        name = (f.get("properties") or {}).get(args.name_field or args.key or "", None) if (args.name_field or args.key) else None
        m.draw_feature(f, style, fill=colors.get(k), name=name, min_area=args.min_area, step=args.step)
    for f in features:
        k = key_of(f)
        text = labels.get(k)
        if text is None and args.label_field:
            text = (f.get("properties") or {}).get(args.label_field)
        if text:
            pt = m.label_point(f)
            if pt:
                m.add_label(str(text), *pt, style)
    if not args.no_group:
        m.group(Path(args.input).stem)
    out = Path(args.output)
    prs.save(out)
    return out


def main(argv=None):
    ap = argparse.ArgumentParser(prog="geojson2pptx",
                                 description="Convert GeoJSON polygons to editable PowerPoint freeform shapes.")
    ap.add_argument("input", help="GeoJSON file (FeatureCollection, Feature or bare geometry)")
    ap.add_argument("-o", "--output", default="map.pptx")
    ap.add_argument("--bbox", help="lon_min,lon_max,lat_min,lat_max (default: extent of the data)")
    ap.add_argument("--filter", help="keep only features whose PROPERTY is in a list, e.g. adm0_a3=KOR,JPN")
    ap.add_argument("--key", help="feature property used by --color / --label (e.g. ADM0_A3, name)")
    ap.add_argument("--color", action="append", help="KEY=HEX fill for one feature (repeatable)")
    ap.add_argument("--label", action="append", help="KEY=TEXT label for one feature (repeatable)")
    ap.add_argument("--label-field", help="label every feature with this property")
    ap.add_argument("--name-field", help="property used as the PowerPoint shape name (default: --key)")
    ap.add_argument("--fill", default="D9DEE6", help="default fill (hex)")
    ap.add_argument("--outline", default="FFFFFF", help="outline color (hex)")
    ap.add_argument("--outline-width", type=float, default=0.5, help="outline width in pt")
    ap.add_argument("--no-outline", action="store_true")
    ap.add_argument("--width", type=float, default=20.0, help="slide width in cm")
    ap.add_argument("--height", type=float, default=12.0, help="slide height in cm")
    ap.add_argument("--margin", type=float, default=0.3, help="margin in cm")
    ap.add_argument("--min-area", type=float, default=0.0, help="skip polygons smaller than this (deg^2)")
    ap.add_argument("--step", type=int, default=1, help="keep every n-th vertex (simplify)")
    ap.add_argument("--label-size", type=float, default=10)
    ap.add_argument("--font", default="Calibri")
    ap.add_argument("--no-cos", action="store_true", help="plain equirectangular (no cos(lat) x scaling)")
    ap.add_argument("--no-group", action="store_true", help="leave shapes ungrouped")
    args = ap.parse_args(argv)
    print(build(args))


if __name__ == "__main__":
    main()
