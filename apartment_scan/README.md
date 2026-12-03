# Ward-wise apartment & community scan (Bengaluru, GBA wards)

Goal: for every GBA ward (369 wards across 5 corporations, final delimitation notified 19 Nov 2025),
list the apartment complexes and residential communities. Google is the source, and **only place
IDs are stored**. Names are looked up **on the fly** when a ward is viewed.

```
wards.geojson ──► id_scan.py (Places Aggregate) ──► ward_place_ids.csv + ward_counts.csv   (stored)
                                                          │
                     ward page / API request ──► name_resolver.py ──► names (in-memory, ≤1 h)
source_counts.py (OSM / RERA) ──► independent counts to size the scan & audit coverage
```

Requirements: Python ≥ 3.11, `shapely>=2`, `httpx>=0.27`, `requests`, `pandas`.
Tested with shapely 2.2.0, httpx 0.29.0, pandas 3.0.5. Run `python -m apartment_scan.common`
to print your installed versions.

---

## 1. How many apartment / community names exist? (sizing)

| Source | Count | Notes |
|---|---|---|
| **OSM** (run here, Overpass snapshot Jun 2026) | **5,284 unique names** (6,113 named features) in the Bengaluru bbox; **~4,400** inside a GBA-sized 707 km² core | 2,985 `building=apartments`, 1,844 `residential=*`, 964 `landuse=residential`, 320 `building=residential`. 8,827 apartment buildings in total, so **only about 1/3 are named**. OSM undercounts Bengaluru. |
| **Karnataka RERA**, Bengaluru Urban (district code 1251) | **~4,100–5,000 projects** | Taken from third-party RERA trackers ([rerainspector](https://www.rerainspector.com/state/karnataka) 4,130; [rerascore](https://rerascore.in/karnataka) 5,044). Covers only projects registered since 2017, includes plotted layouts and commercial projects, and counts each phase separately. rera.karnataka.gov.in refused connections from the cloud test machine, so run `source_counts.py rera` from India to get the exact figure. |
| DOSL (residential projects tracked) | 4,713 | [dosl.in](https://www.dosl.in/projects), as of 17 Nov 2026 |
| Bangalore Apartments' Federation | 1,400+ member RWAs | Lower bound for organised complexes |
| Press estimate | ~15,000 apartment complexes | [South First](https://thesouthfirst.com/news/vertical-limit-congress-sets-up-apartment-cell-to-win-over-17-of-bengalurus-city-population); source not given. Cross-check: ~19% of ~1.4 cr residents live in apartments ≈ 0.9 M households; at ~60 units per complex that is ≈ 15k complexes. |

**Planning range for Google housing places: 15k–60k.** That is roughly 15k complexes plus
`apartment_building` entries for small standalone buildings, which can double the total. The
call estimates below were simulated at 15k, 30k and 60k.

## 2. ID-only scan (`id_scan.py`)

* API: **Places Aggregate** `computeInsights`, `customArea` = ward polygon, one housing type per call
  (`apartment_complex`, `apartment_building`, `condominium_complex`, `housing_complex`).
* `INSIGHT_PLACES` returns IDs only when count ≤ 100. If a ward has more, the scan splits it into
  quadrants (quadtree) until every leaf has ≤ `--leaf-max` (default **60**, so each leaf can be
  name-resolved with ≤ 3 Text Search pages).
* Polygon rules from the docs are handled: counter-clockwise ring, ≤ 7,000 vertices, area ≥ 1,556.86 m²,
  MultiPolygons split into parts. Results are written as you go, and an interrupted run resumes
  where it stopped (`done.jsonl`).
* Output: `ward_place_ids.csv` (ward, type, place_id, leaf key and leaf bbox) and `ward_counts.csv`
  (Google's own count per ward and type, which shows whether the scan is complete).

Dry run on 373 synthetic wards over 707 km² (`--mock`, clustered points):

| places | Aggregate calls | IDs recovered | densest ward | p90 ward |
|---|---|---|---|---|
| ~11k | 1,492 | 100% | 90 | 49 |
| ~23k | 1,516 | 100% | 160 | 97 |
| ~46k | 2,296 | 100% | 309 | 194 |

**Cost: $0.** India pricing gives Places Aggregate 35,000 free calls a month, then $3.00 per 1,000.
**Time:** 1.5–2.5k calls at about 1,000 QPM (the quota is 1,200) is **about 2–3 minutes**. One
billing account is enough; do not create several accounts to stack free tiers.

## 3. ID → name on the fly (`name_resolver.py`)

`displayName` is a **Place Details Pro** field (India: 35k free a month, then $5.10 per 1,000).
There is no batch endpoint, so there are two strategies:

| strategy | calls for a ward of N IDs | how it works |
|---|---|---|
| `details` | N | One `GET places/{id}` per ID with `X-Goog-FieldMask: displayName` |
| `leaf` (default) | ≈ N/20 Text Search + leftovers | Per scan leaf: Text Search with `includedType` + `strictTypeFiltering` + `locationRestriction` = leaf bbox and mask `places.id,places.displayName`, 20 names per page, ≤ 3 pages. IDs not returned fall back to `details`. |

**Speed model:** names/s = min(concurrency ÷ latency, QPM quota ÷ 60). The quota is enforced
**per minute**, so a single ward can burst; only sustained traffic is capped at QPM ÷ 60.

Simulated (`--mock`: lognormal latency, median 180 ms / p95 ~320 ms, 600 QPM enforced by the mock
server, Text Search recall 90%):

| ward | strategy | concurrency | calls | cold time | warm cache |
|---|---|---|---|---|---|
| densest (309 IDs) | details | 10 / 25 / 50 | 309 | 6.1 s / 2.5 s / 1.5 s | ~2 ms |
| densest (309 IDs) | leaf | 10 / 25 / 50 | 17 TS + 42 PD | 1.4 s / 0.9 s / 1.0 s | <1 ms |
| p90 (194 IDs) | leaf | 25 | — | 0.8 s | <1 ms |
| median (115 IDs) | leaf | 25 | 7 TS + 11 PD | 1.1 s | <1 ms |

Sustained per-ID throughput (bench, smooth pacing): 600 QPM → **~10 names/s**; 6,000 QPM → **~90 names/s**
at concurrency 25–50. At concurrency 1 it is ~5 names/s whatever the quota, because each call waits ~180 ms.

**What this means**

* Use **`leaf` + concurrency 25**: **about 1 s for any ward** on a cold load, about 6× fewer calls than
  `details`, and roughly 5× cheaper.
* Capacity at the default ~600 QPM per method: `details` ≈ 5 median-ward cold loads a minute; `leaf`
  ≈ 30–45. Repeat views come from the in-memory cache and cost nothing.
* Cost per cold median-ward load (India pricing, beyond the free tier): `details` ≈ $0.59, `leaf` ≈ $0.12.
  The free tier covers about 300 cold loads a month with `details` and about 3,000 with `leaf`.
* For more speed, request a higher Place Details / Text Search quota in the Cloud console
  (Google Maps Platform → Quotas); the speed model above scales with it. Stream rows to the page as
  names arrive instead of waiting for the whole ward.

**Measure the real numbers** (the latency and recall above are simulated assumptions):

```bash
export GMP_API_KEY=...            # key restricted to Places API (New) + Places Aggregate API
python -m apartment_scan.name_resolver bench out/ward_place_ids.csv --sample 200 --concurrency 1 5 10 25 50 --details-qpm <your quota>
python -m apartment_scan.name_resolver ward  out/ward_place_ids.csv --ward <no> --strategy leaf
python -m apartment_scan.name_resolver ward  out/ward_place_ids.csv --ward <no> --strategy details
```

A sample of 200 costs ~$1 beyond the free tier; inside the 35k free calls it costs nothing.

## 4. Communities without a Table A type

Layouts, "nagar"s and row-house colonies are usually `neighborhood` / `sublocality` (Table B), which
cannot be used as a filter. Get them from OSM (`landuse=residential`, `place=neighbourhood`,
`residential=gated|villas` with `name`; ODbL, so they can be stored) and match them to wards with a
point-in-polygon join.

## 5. Terms of use

* Store **place IDs only** (allowed indefinitely). Do not write names, addresses or coordinates from
  Google into CSV or a database; `TTLCache` keeps names in memory only for ≤ 1 h by default.
* Show Google attribution where names are displayed.
* OSM-derived data is ODbL: attribute "© OpenStreetMap contributors".

## 6. Run order

```bash
python -m apartment_scan.common                                   # check package versions
python -m apartment_scan.source_counts osm out/osm_named.csv      # independent baseline (~5 min)
python -m apartment_scan.source_counts rera out/rera_blr.csv      # run from India
python -m apartment_scan.id_scan wards.geojson out/ --mock 30000  # dry run first
python -m apartment_scan.id_scan wards.geojson out/               # real scan (~3 min, $0)
python -m apartment_scan.name_resolver bench out/ward_place_ids.csv --concurrency 5 25 50
```

Ward GeoJSON: GBA / OpenCity / KGIS publication of the Nov 2025 final delimitation. Check the
property names and pass them with `--ward-no-key`, `--ward-name-key` and `--corp-key`. Also check the
later renaming and renumbering of 13 wards.
