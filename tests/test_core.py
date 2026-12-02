import json

from pptx import Presentation

from geojson2pptx.cli import main
from geojson2pptx.core import clip_ring, feature_bbox, polygons

SQUARE = [[0, 0], [10, 0], [10, 10], [0, 10], [0, 0]]
HOLE = [[3, 3], [7, 3], [7, 7], [3, 7], [3, 3]]


def fc(*features):
    return {"type": "FeatureCollection", "features": list(features)}


def feat(name, coords):
    return {"type": "Feature", "properties": {"name": name}, "geometry": {"type": "Polygon", "coordinates": coords}}


def test_clip_inside_unchanged():
    assert len(clip_ring(SQUARE, (-1, 11, -1, 11))) == len(SQUARE)


def test_clip_cuts_to_box():
    pts = clip_ring(SQUARE, (0, 5, 0, 5))
    assert max(p[0] for p in pts) <= 5 and max(p[1] for p in pts) <= 5


def test_clip_outside_is_empty():
    assert clip_ring(SQUARE, (20, 30, 20, 30)) == []


def test_polygons_multipolygon():
    g = {"type": "MultiPolygon", "coordinates": [[SQUARE], [HOLE]]}
    assert len(polygons(g)) == 2


def test_bbox():
    assert feature_bbox([feat("a", [SQUARE])]) == (0, 10, 0, 10)


def test_cli_writes_one_shape_per_feature(tmp_path):
    src = tmp_path / "in.geojson"
    src.write_text(json.dumps(fc(feat("A", [SQUARE, HOLE]), feat("B", [[[12, 0], [15, 0], [15, 3], [12, 0]]]))))
    out = tmp_path / "out.pptx"
    main([str(src), "-o", str(out), "--key", "name", "--color", "A=FF0000", "--label", "A=Alpha", "--no-group"])
    shapes = list(Presentation(str(out)).slides[0].shapes)
    names = [s.name for s in shapes]
    assert "A" in names and "B" in names
    assert any(s.has_text_frame and s.text_frame.text == "Alpha" for s in shapes)
