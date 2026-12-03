"""On-the-fly place-ID -> name resolution, built for speed.

The scan stores only IDs (allowed indefinitely). Names (`displayName`, a
Place Details *Pro* field) are fetched when a ward is viewed and kept only in a
short-lived in-memory cache.

Two strategies:
  details : one Place Details (New) GET per ID, field mask "displayName".
            Simple and exact; speed = min(concurrency / latency, QPM quota / 60).
  leaf    : one Text Search (New) call per scan leaf (rectangle + includedType,
            field mask places.id,places.displayName) -> up to 20 names per call,
            max 3 pages (60). Matched by ID; any ID not returned falls back to
            `details`. ~10x fewer calls -> faster and cheaper on big wards.

Commands:
  python -m apartment_scan.name_resolver bench out/ward_place_ids.csv --sample 200 \
        --concurrency 1 5 10 25 50
  python -m apartment_scan.name_resolver ward  out/ward_place_ids.csv --ward 112 --strategy leaf
  add --mock to either command to exercise the code with simulated latency (no key, no cost).
"""
from __future__ import annotations

import argparse
import asyncio
import csv
import json
import random
import statistics
import sys
import time
from collections import defaultdict, deque
from dataclasses import dataclass, field

import httpx

from .common import DETAILS_URL, TEXT_SEARCH_URL

TYPE_QUERY = {  # textQuery sent with includedType + strictTypeFiltering
    "apartment_complex": "apartment",
    "apartment_building": "apartment",
    "condominium_complex": "condominium",
    "housing_complex": "housing",
}


# ------------------------------------------------------------------ utilities
class AsyncRateLimiter:
    """Sliding 60 s window. Google enforces quota per minute, so a single ward can
    burst (limited only by concurrency) as long as the minute's budget lasts."""

    def __init__(self, per_minute: float):
        self.limit = int(per_minute)
        self.sent: deque[float] = deque()
        self._lock = asyncio.Lock()

    async def wait(self):
        async with self._lock:
            while True:
                now = time.monotonic()
                while self.sent and now - self.sent[0] >= 60:
                    self.sent.popleft()
                if len(self.sent) < self.limit:
                    self.sent.append(now)
                    return
                await asyncio.sleep(self.sent[0] + 60 - now + 0.01)


class TTLCache:
    """Process-local, short-lived. Do not persist names to disk/DB (Maps terms)."""

    def __init__(self, ttl_s: float = 3600):
        self.ttl, self.d = ttl_s, {}

    def get(self, k):
        v = self.d.get(k)
        if v and v[1] > time.monotonic():
            return v[0]
        self.d.pop(k, None)

    def put(self, k, v):
        self.d[k] = (v, time.monotonic() + self.ttl)


@dataclass
class Stats:
    lat: list[float] = field(default_factory=list)
    calls: dict = field(default_factory=lambda: defaultdict(int))
    http429: int = 0
    errors: int = 0

    def summary(self) -> str:
        if not self.lat:
            return "no calls"
        q = statistics.quantiles(self.lat, n=20) if len(self.lat) > 1 else [self.lat[0]] * 19
        return (f"calls={dict(self.calls)} p50={statistics.median(self.lat)*1000:.0f}ms "
                f"p95={q[18]*1000:.0f}ms 429s={self.http429} errors={self.errors}")


# ------------------------------------------------------------------ resolver
class NameResolver:
    def __init__(self, key: str, concurrency: int = 25, details_qpm: float = 600,
                 search_qpm: float = 600, cache_ttl_s: float = 3600,
                 transport: httpx.AsyncBaseTransport | None = None):
        self.http = httpx.AsyncClient(
            timeout=20, transport=transport, headers={"X-Goog-Api-Key": key},
            limits=httpx.Limits(max_connections=concurrency, max_keepalive_connections=concurrency),
            http2=False)
        self.sem = asyncio.Semaphore(concurrency)
        self.details_rl = AsyncRateLimiter(details_qpm)
        self.search_rl = AsyncRateLimiter(search_qpm)
        self.cache = TTLCache(cache_ttl_s)
        self.stats = Stats()

    async def close(self):
        await self.http.aclose()

    async def _call(self, kind: str, rl: AsyncRateLimiter, method: str, url: str, **kw):
        for attempt in range(5):
            await rl.wait()
            async with self.sem:
                t = time.perf_counter()
                try:
                    r = await self.http.request(method, url, **kw)
                except httpx.HTTPError:
                    self.stats.errors += 1
                    await asyncio.sleep(0.5 * 2 ** attempt)
                    continue
                self.stats.lat.append(time.perf_counter() - t)
                self.stats.calls[kind] += 1
            if r.status_code == 200:
                return r.json()
            if r.status_code == 429 or r.status_code >= 500:
                self.stats.http429 += r.status_code == 429
                await asyncio.sleep(min(30, 0.5 * 2 ** attempt + random.random()))
                continue
            if r.status_code == 404:          # stale / removed place ID
                return None
            self.stats.errors += 1
            return None
        return None

    # -- strategy 1: one Place Details call per ID
    async def details(self, pid: str) -> str | None:
        if (n := self.cache.get(pid)) is not None:
            return n
        j = await self._call("details", self.details_rl, "GET", DETAILS_URL.format(pid=pid),
                             headers={"X-Goog-FieldMask": "displayName"})
        name = (j or {}).get("displayName", {}).get("text")
        if name:
            self.cache.put(pid, name)
        return name

    async def resolve_details(self, ids: list[str]) -> dict[str, str | None]:
        names = await asyncio.gather(*(self.details(p) for p in ids))
        return dict(zip(ids, names))

    # -- strategy 2: Text Search over each scan leaf, Details for leftovers
    async def _leaf_search(self, ptype: str, bbox: tuple[float, float, float, float]) -> dict[str, str]:
        minx, miny, maxx, maxy = bbox
        body = {"textQuery": TYPE_QUERY.get(ptype, "apartment"), "includedType": ptype,
                "strictTypeFiltering": True, "pageSize": 20,
                "locationRestriction": {"rectangle": {
                    "low": {"latitude": miny, "longitude": minx},
                    "high": {"latitude": maxy, "longitude": maxx}}}}
        hdr = {"X-Goog-FieldMask": "places.id,places.displayName,nextPageToken"}
        found: dict[str, str] = {}
        for _ in range(3):
            j = await self._call("text_search", self.search_rl, "POST", TEXT_SEARCH_URL,
                                 json=body, headers=hdr)
            if not j:
                break
            for p in j.get("places", []):
                found[p["id"]] = p.get("displayName", {}).get("text")
            if not (tok := j.get("nextPageToken")):
                break
            body = {**body, "pageToken": tok}
        return found

    async def resolve_leaves(self, rows: list[dict]) -> dict[str, str | None]:
        """rows: ward_place_ids.csv rows (place_id, type, leaf_key, minx..maxy)."""
        want = {r["place_id"] for r in rows}
        out = {p: n for p in want if (n := self.cache.get(p)) is not None}
        leaves = defaultdict(set)
        for r in rows:
            if r["place_id"] not in out:
                leaves[(r["type"], r["leaf_key"], tuple(float(r[k]) for k in
                        ("minx", "miny", "maxx", "maxy")))].add(r["place_id"])
        results = await asyncio.gather(*(self._leaf_search(t, bb) for t, _, bb in leaves))
        for found in results:
            for pid, name in found.items():
                if pid in want and name:
                    out[pid] = name
                    self.cache.put(pid, name)
        missing = [p for p in want if p not in out]
        out.update(await self.resolve_details(missing))
        return out


# ------------------------------------------------------------------ mock API
def mock_transport(median_ms=180.0, sigma=0.35, qpm_limit=600.0, leaf_index=None,
                   search_recall=0.9):
    """Simulated Places API: lognormal latency + server-side QPM enforcement (429).

    leaf_index: {(type, minx, miny, maxx, maxy) rounded to 7dp: [ids]} so mock Text
    Search returns the leaf's real IDs (each kept with prob. `search_recall`)."""
    window: list[float] = []
    leaf_index = leaf_index or {}

    async def handler(req: httpx.Request) -> httpx.Response:
        now = time.monotonic()
        window[:] = [t for t in window if now - t < 60]
        if len(window) >= qpm_limit:
            return httpx.Response(429, json={"error": "RESOURCE_EXHAUSTED"})
        window.append(now)
        await asyncio.sleep(random.lognormvariate(0, sigma) * median_ms / 1000)
        if req.method == "GET":
            pid = req.url.path.rsplit("/", 1)[-1]
            return httpx.Response(200, json={"displayName": {"text": f"Name of {pid}"}})
        b = json.loads(req.content)
        rect = b["locationRestriction"]["rectangle"]
        k = (b["includedType"], *(round(v, 7) for v in (
            rect["low"]["longitude"], rect["low"]["latitude"],
            rect["high"]["longitude"], rect["high"]["latitude"])))
        rnd = random.Random(str(k))                     # same recall draw on every page
        pool = [p for p in leaf_index.get(k, []) if rnd.random() < search_recall][:60]
        start = int(b.get("pageToken", 0))
        page = pool[start:start + 20]
        j = {"places": [{"id": p, "displayName": {"text": f"Name of {p}"}} for p in page]}
        if start + 20 < len(pool):
            j["nextPageToken"] = str(start + 20)
        return httpx.Response(200, json=j)
    return httpx.MockTransport(handler)


def _leaf_index(rows):
    idx = defaultdict(list)
    for r in rows:
        idx[(r["type"], *(round(float(r[c]), 7) for c in ("minx", "miny", "maxx", "maxy")))].append(
            r["place_id"])
    return idx


# ------------------------------------------------------------------ CLI
def _load(csv_path):
    with open(csv_path, newline="") as f:
        return list(csv.DictReader(f))


async def bench(a):
    rows = _load(a.ids_csv)
    ids = list({r["place_id"] for r in rows})
    random.seed(1)
    print(f"{len(ids)} unique IDs in file; sampling {a.sample} per run; "
          f"details_qpm={a.details_qpm}")
    print(f"{'conc':>5} {'names/s':>8} {'p50 ms':>7} {'p95 ms':>7} {'429s':>5} "
          f"{'100-ID ward':>12} {'300-ID ward':>12}")
    for c in a.concurrency:
        r = NameResolver(a.key, concurrency=c, details_qpm=a.details_qpm, cache_ttl_s=0,
                         transport=mock_transport(qpm_limit=a.details_qpm) if a.mock else None)
        sample = random.sample(ids, min(a.sample, len(ids)))
        t = time.perf_counter()
        await r.resolve_details(sample)
        el = time.perf_counter() - t
        await r.close()
        rate = len(sample) / el
        lat = sorted(r.stats.lat)
        p95 = lat[int(0.95 * (len(lat) - 1))]
        print(f"{c:>5} {rate:>8.1f} {statistics.median(lat)*1000:>7.0f} {p95*1000:>7.0f} "
              f"{r.stats.http429:>5} {100/rate:>11.1f}s {300/rate:>11.1f}s")
        await asyncio.sleep(a.pause)


async def ward(a):
    rows = [r for r in _load(a.ids_csv) if r["ward_no"] == a.ward]
    if not rows:
        sys.exit(f"ward {a.ward} not in file")
    ids = list({r["place_id"] for r in rows})
    r = NameResolver(a.key, concurrency=a.concurrency[0], details_qpm=a.details_qpm,
                     search_qpm=a.search_qpm,
                     transport=mock_transport(qpm_limit=max(a.details_qpm, a.search_qpm),
                                              leaf_index=_leaf_index(rows)) if a.mock else None)
    t = time.perf_counter()
    out = await (r.resolve_leaves(rows) if a.strategy == "leaf" else r.resolve_details(ids))
    el = time.perf_counter() - t
    t = time.perf_counter()
    await (r.resolve_leaves(rows) if a.strategy == "leaf" else r.resolve_details(ids))
    warm = time.perf_counter() - t
    await r.close()
    got = sum(1 for v in out.values() if v)
    print(f"ward {a.ward}: {len(ids)} IDs, {got} named, cold {el:.2f}s, warm-cache {warm*1000:.0f}ms")
    print(r.stats.summary())


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("cmd", choices=["bench", "ward"])
    ap.add_argument("ids_csv")
    ap.add_argument("--ward")
    ap.add_argument("--strategy", choices=["details", "leaf"], default="leaf")
    ap.add_argument("--sample", type=int, default=200)
    ap.add_argument("--concurrency", type=int, nargs="+", default=[25])
    ap.add_argument("--details-qpm", type=float, default=600,
                    help="your project's Place Details (New) per-minute quota (Cloud console)")
    ap.add_argument("--search-qpm", type=float, default=600,
                    help="your project's Text Search (New) per-minute quota")
    ap.add_argument("--pause", type=float, default=5, help="seconds between bench runs")
    ap.add_argument("--mock", action="store_true", help="simulated API, no key, no cost")
    a = ap.parse_args(argv)
    if a.mock:
        a.key = "mock"
    else:
        from .common import api_key
        a.key = api_key()
    asyncio.run(bench(a) if a.cmd == "bench" else ward(a))


if __name__ == "__main__":
    main()
