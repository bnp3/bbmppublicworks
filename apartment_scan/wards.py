"""Load GBA ward boundaries and turn them into polygons the Aggregate API accepts.

Input: a GeoJSON FeatureCollection in WGS84 (EPSG:4326) with one feature per ward,
e.g. the final GBA delimitation (369 wards, 5 corporations, notified 19 Nov 2025).
Convert KML first if needed:  ogr2ogr -f GeoJSON wards.geojson wards.kml

API rules handled here (Places Aggregate "customArea"):
  * counter-clockwise exterior ring, first == last vertex, no self-intersections
  * <= 7000 vertices, no holes, area >= 1556.86 m^2
  * MultiPolygons are split into separate parts (each part queried on its own)
"""
from __future__ import annotations

import json
import math
from dataclasses import dataclass

from shapely import make_valid
from shapely.geometry import MultiPolygon, Polygon, shape
from shapely.geometry.polygon import orient

from .common import AGG_MAX_VERTICES, AGG_MIN_AREA_M2

# Bengaluru is ~13N; metres per degree for a quick local area estimate.
_M_PER_DEG_LAT = 110_574.0
_M_PER_DEG_LON = 111_320.0 * math.cos(math.radians(12.97))


def area_m2(poly: Polygon) -> float:
    return poly.area * _M_PER_DEG_LAT * _M_PER_DEG_LON


@dataclass
class WardPart:
    ward_no: str
    ward_name: str
    corporation: str
    part: int
    geom: Polygon


def _clean(poly: Polygon, tol_deg: float) -> Polygon | None:
    poly = Polygon(poly.exterior)                      # drop holes (API takes outer ring only)
    poly = make_valid(poly)
    if isinstance(poly, MultiPolygon):                 # make_valid can split a bow-tie
        poly = max(poly.geoms, key=lambda g: g.area)
    if not isinstance(poly, Polygon) or poly.is_empty:
        return None
    t = tol_deg
    while len(poly.exterior.coords) > AGG_MAX_VERTICES:
        poly = poly.simplify(t, preserve_topology=True)
        t *= 2
    poly = orient(poly, sign=1.0)                      # counter-clockwise exterior
    return poly if area_m2(poly) >= AGG_MIN_AREA_M2 else None


def load_wards(path: str, no_key: str = "ward_no", name_key: str = "ward_name",
               corp_key: str = "corporation", simplify_m: float = 5.0) -> list[WardPart]:
    with open(path, encoding="utf-8") as f:
        fc = json.load(f)
    tol = simplify_m / _M_PER_DEG_LAT
    out: list[WardPart] = []
    for feat in fc["features"]:
        p = feat.get("properties") or {}
        g = shape(feat["geometry"])
        if tol > 0:
            g = g.simplify(tol, preserve_topology=True)
        parts = list(g.geoms) if isinstance(g, MultiPolygon) else [g]
        for i, part in enumerate(parts):
            cp = _clean(part, tol or 1e-6)
            if cp is not None:
                out.append(WardPart(str(p.get(no_key, "")), str(p.get(name_key, "")),
                                    str(p.get(corp_key, "")), i, cp))
    return out


def to_api_polygon(poly: Polygon) -> dict:
    """shapely Polygon -> {"polygon": {"coordinates": [{latitude, longitude}, ...]}}"""
    coords = []
    prev = None
    for lon, lat in poly.exterior.coords:              # shapely is (x=lon, y=lat)
        pt = (round(lat, 7), round(lon, 7))
        if pt != prev:                                  # collapse consecutive duplicates
            coords.append({"latitude": pt[0], "longitude": pt[1]})
        prev = pt
    if coords[0] != coords[-1]:
        coords.append(coords[0])
    return {"polygon": {"coordinates": coords}}
