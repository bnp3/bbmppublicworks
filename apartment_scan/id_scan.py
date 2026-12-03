"""ID-only scan: every housing place ID in every GBA ward, via the Places Aggregate API.

Stores ONLY place IDs plus counts (the one Places field the Maps terms let you
keep indefinitely). Names are fetched live later with name_resolver.py.

Algorithm (per ward polygon x per housing type):
  1. computeInsights(INSIGHT_COUNT + INSIGHT_PLACES) on the polygon.
  2. count <= leaf_max  -> leaf: keep the returned IDs.
     count  > leaf_max  -> cut the polygon's bbox into 4 quadrants, intersect with
                           the polygon, recurse on each piece.
  3. A piece smaller than the API minimum area (1556.86 m^2) is replaced by a box
     of that minimum size around it (overlap is fine: IDs are de-duplicated).
leaf_max defaults to 60 so each leaf can later be name-resolved with <= 3 Text
Search pages (Text Search caps at 60 results). Use 100 if you'll resolve names
with Place Details only.

Usage:
  export GMP_API_KEY=...
  python -m apartment_scan.id_scan wards.geojson out/ --qpm 1000 --workers 16
  python -m apartment_scan.id_scan wards.geojson out/ --mock 30000   # offline dry run
"""
from __future__ import annotations

import argparse
import csv
import json
import math
import os
import random
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field

import httpx
from shapely.geometry import GeometryCollection, MultiPolygon, Point, Polygon, box
from shapely.geometry.polygon import orient

from .common import (AGG_MAX_IDS, AGG_MIN_AREA_M2, AGG_QPM, AGGREGATE_URL, HOUSING_TYPES,
                     RateLimiter, api_key)
from .wards import WardPart, area_m2, load_wards, to_api_polygon

MAX_DEPTH = 14


@dataclass
class Leaf:
    key: str
    bbox: tuple[float, float, float, float]
    count: int
    ids: list[str]
    complete: bool


@dataclass
class TaskResult:
    ward: WardPart
    ptype: str
    root_count: int = 0
    calls: int = 0
    leaves: list[Leaf] = field(default_factory=list)


# --------------------------------------------------------------------------- API
class AggregateClient:
    def __init__(self, qpm: float):
        self.limiter = RateLimiter(qpm)
        self.http = httpx.Client(timeout=30, headers={"X-Goog-Api-Key": api_key(),
                                                      "Content-Type": "application/json"})

    def insights(self, poly: Polygon, ptype: str) -> tuple[int, list[str]]:
        body = {
            "insights": ["INSIGHT_COUNT", "INSIGHT_PLACES"],
            "filter": {
                "locationFilter": {"customArea": to_api_polygon(poly)},
                "typeFilter": {"includedTypes": [ptype]},
                "operatingStatus": ["OPERATING_STATUS_OPERATIONAL"],
            },
        }
        for attempt in range(6):
            self.limiter.wait()
            r = self.http.post(AGGREGATE_URL, json=body)
            if r.status_code == 200:
                j = r.json()
                ids = [p["place"].split("/", 1)[1] for p in j.get("placeInsights", [])]
                return int(j.get("count", 0)), ids
            if r.status_code in (429, 500, 502, 503, 504):
                time.sleep(min(60, 2 ** attempt + random.random()))
                continue
            raise RuntimeError(f"Aggregate {r.status_code}: {r.text[:300]}")
        raise RuntimeError("Aggregate: retries exhausted")


class MockAggregate:
    """Offline stand-in: clustered synthetic places, same 100-ID rule as the API."""

    def __init__(self, n: int, bounds: tuple[float, float, float, float], seed: int = 7):
        rnd = random.Random(seed)
        minx, miny, maxx, maxy = bounds
        centres = [(rnd.uniform(minx, maxx), rnd.uniform(miny, maxy)) for _ in range(120)]
        self.pts: dict[str, list[tuple[str, float, float]]] = {t: [] for t in HOUSING_TYPES}
        weights = {"apartment_complex": .45, "apartment_building": .35,
                   "condominium_complex": .05, "housing_complex": .15}
        for i in range(n):
            t = rnd.choices(list(weights), list(weights.values()))[0]
            if rnd.random() < 0.75:                     # 75% clustered (dense localities)
                cx, cy = rnd.choice(centres)
                x, y = rnd.gauss(cx, 0.012), rnd.gauss(cy, 0.012)
            else:
                x, y = rnd.uniform(minx, maxx), rnd.uniform(miny, maxy)
            self.pts[t].append((f"mock{i}", x, y))
        self.lock = threading.Lock()

    def insights(self, poly: Polygon, ptype: str) -> tuple[int, list[str]]:
        minx, miny, maxx, maxy = poly.bounds
        hit = [pid for pid, x, y in self.pts[ptype]
               if minx <= x <= maxx and miny <= y <= maxy and poly.covers(Point(x, y))]
        return len(hit), (hit if len(hit) <= AGG_MAX_IDS else [])


# ---------------------------------------------------------------------- geometry
def _polys(g) -> list[Polygon]:
    if isinstance(g, Polygon):
        return [g]
    if isinstance(g, (MultiPolygon, GeometryCollection)):
        return [p for p in g.geoms if isinstance(p, Polygon)]
    return []


def _min_box_around(p: Polygon) -> Polygon:
    side_deg = math.sqrt(AGG_MIN_AREA_M2 * 1.2) / 110_000
    c = p.centroid
    return box(c.x - side_deg, c.y - side_deg, c.x + side_deg, c.y + side_deg)


def split4(poly: Polygon) -> list[Polygon]:
    minx, miny, maxx, maxy = poly.bounds
    mx, my = (minx + maxx) / 2, (miny + maxy) / 2
    out = []
    for q in (box(minx, miny, mx, my), box(mx, miny, maxx, my),
              box(minx, my, mx, maxy), box(mx, my, maxx, maxy)):
        for piece in _polys(poly.intersection(q)):
            if piece.is_empty:
                continue
            if area_m2(piece) < AGG_MIN_AREA_M2:
                piece = _min_box_around(piece)
            out.append(orient(piece, 1.0))
    return out


# ------------------------------------------------------------------------- scan
def scan_task(client, ward: WardPart, ptype: str, leaf_max: int) -> TaskResult:
    res = TaskResult(ward, ptype)
    stack = [("r", ward.geom, 0)]
    while stack:
        key, poly, depth = stack.pop()
        n, ids = client.insights(poly, ptype)
        res.calls += 1
        if key == "r":
            res.root_count = n
        if n == 0:
            continue
        can_split = depth < MAX_DEPTH and area_m2(poly) >= 4 * AGG_MIN_AREA_M2
        if n <= leaf_max or not can_split:
            complete = len(ids) == n
            res.leaves.append(Leaf(key, poly.bounds, n, ids, complete))
            continue
        for i, piece in enumerate(split4(poly)):
            stack.append((f"{key}{i}", piece, depth + 1))
    return res


def run(wards_path: str, out_dir: str, qpm: float, workers: int, leaf_max: int,
        types: list[str], mock: int | None, ward_keys: dict) -> None:
    os.makedirs(out_dir, exist_ok=True)
    wards = load_wards(wards_path, **ward_keys)
    if mock:
        from shapely.ops import unary_union
        client = MockAggregate(mock, unary_union([w.geom for w in wards]).bounds)
    else:
        client = AggregateClient(qpm)

    done_path = os.path.join(out_dir, "done.jsonl")
    done = set()
    if os.path.exists(done_path):
        with open(done_path) as f:
            done = {json.loads(l)["task"] for l in f}
    tasks = [(w, t) for w in wards for t in types
             if f"{w.ward_no}|{w.part}|{t}" not in done]
    print(f"{len(wards)} ward parts x {len(types)} types; {len(tasks)} tasks to run "
          f"({len(done)} already done)", file=sys.stderr)

    ids_f = open(os.path.join(out_dir, "ward_place_ids.csv"), "a", newline="")
    cnt_f = open(os.path.join(out_dir, "ward_counts.csv"), "a", newline="")
    done_f = open(done_path, "a")
    ids_w, cnt_w = csv.writer(ids_f), csv.writer(cnt_f)
    if ids_f.tell() == 0:
        ids_w.writerow(["ward_no", "ward_name", "corporation", "part", "type", "place_id",
                        "leaf_key", "minx", "miny", "maxx", "maxy"])
    if cnt_f.tell() == 0:
        cnt_w.writerow(["ward_no", "ward_name", "corporation", "part", "type", "root_count",
                        "unique_ids", "calls", "leaves", "incomplete_leaves"])
    lock = threading.Lock()
    t0, total_calls, total_ids = time.time(), 0, 0

    with ThreadPoolExecutor(max_workers=workers) as ex:
        futs = {ex.submit(scan_task, client, w, t, leaf_max): (w, t) for w, t in tasks}
        for k, fut in enumerate(as_completed(futs), 1):
            w, t = futs[fut]
            try:
                r = fut.result()
            except Exception as e:  # keep going; the task is retried on the next run
                print(f"FAILED ward {w.ward_no} part {w.part} {t}: {e}", file=sys.stderr)
                continue
            seen = set()
            with lock:
                for lf in r.leaves:
                    for pid in lf.ids:
                        if pid in seen:
                            continue
                        seen.add(pid)
                        ids_w.writerow([w.ward_no, w.ward_name, w.corporation, w.part, t, pid,
                                        lf.key, *(round(v, 7) for v in lf.bbox)])
                cnt_w.writerow([w.ward_no, w.ward_name, w.corporation, w.part, t, r.root_count,
                                len(seen), r.calls, len(r.leaves),
                                sum(not lf.complete for lf in r.leaves)])
                done_f.write(json.dumps({"task": f"{w.ward_no}|{w.part}|{t}"}) + "\n")
                ids_f.flush(); cnt_f.flush(); done_f.flush()
                total_calls += r.calls
                total_ids += len(seen)
            if k % 50 == 0 or k == len(futs):
                el = time.time() - t0
                print(f"[{k}/{len(futs)}] calls={total_calls} ids={total_ids} "
                      f"elapsed={el:.0f}s ({total_calls / max(el, 1e-9) * 60:.0f} calls/min)",
                      file=sys.stderr)
    for f in (ids_f, cnt_f, done_f):
        f.close()


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("wards_geojson")
    ap.add_argument("out_dir")
    ap.add_argument("--qpm", type=float, default=AGG_QPM * 0.85, help="stay under the 1200 QPM quota")
    ap.add_argument("--workers", type=int, default=16)
    ap.add_argument("--leaf-max", type=int, default=60, choices=range(1, AGG_MAX_IDS + 1),
                    metavar="1..100")
    ap.add_argument("--types", nargs="+", default=list(HOUSING_TYPES))
    ap.add_argument("--mock", type=int, help="offline dry run with N synthetic places")
    ap.add_argument("--ward-no-key", default="ward_no")
    ap.add_argument("--ward-name-key", default="ward_name")
    ap.add_argument("--corp-key", default="corporation")
    a = ap.parse_args(argv)
    run(a.wards_geojson, a.out_dir, a.qpm, a.workers, a.leaf_max, a.types, a.mock,
        dict(no_key=a.ward_no_key, name_key=a.ward_name_key, corp_key=a.corp_key))


if __name__ == "__main__":
    main()
