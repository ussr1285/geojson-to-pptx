"""geojson2pptx: GeoJSON polygons -> editable PowerPoint freeform shapes."""
from .core import MapCanvas, Style, clip_ring, feature_bbox, load_features, polygons

__all__ = ["MapCanvas", "Style", "clip_ring", "feature_bbox", "load_features", "polygons"]
__version__ = "0.1.0"
