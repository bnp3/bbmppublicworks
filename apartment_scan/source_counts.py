"""Independent counts of apartment / community names in Bengaluru (to size the Google scan
and later measure its coverage).

Sources
  osm  : OpenStreetMap via Overpass. Counts + de-duplicated names (ODbL: storable, cite OSM).
  rera : Karnataka RERA public project list, filtered to Bengaluru Urban (district code
         1251 inside the registration number, e.g. PRM/KA/RERA/1251/...).
         rera.karnataka.gov.in refused connections from our cloud test machine; run this
         from an Indian connection. Parsing is generic (pandas.read_html) because the
         page layout could not be checked from here: verify the column names on first run.

Usage
  python -m apartment_scan.source_counts osm  out/osm_named.csv
  python -m apartment_scan.source_counts rera out/rera_bengaluru.csv
"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import time

import requests

OVERPASS_MIRRORS = [
    "https://overpass.private.coffee/api/interpreter",
    "https://overpass-api.de/api/interpreter",
    "https://overpass.kumi.systems/api/interpreter",
]
BBOX = "12.83,77.45,13.15,77.79"  # S,W,N,E around the GBA area; clip to wards later

OSM_SETS = {
    "apartments_building": 'nwr["building"="apartments"]["name"]',
    "residential_tag": 'nwr["residential"~"apartments|gated|villas"]["name"]',
    "landuse_residential": 'nwr["landuse"="residential"]["name"]',
    "building_residential": 'nwr["building"="residential"]["name"]',
}

_NORM = re.compile(r"[^a-z0-9]+")


def norm_name(s: str) -> str:
    return _NORM.sub(" ", s.lower()).strip()


def overpass(query: str, timeout: int = 400, rounds: int = 3) -> dict:
    """Public mirrors rate-limit (429) and time out (504) under load: rotate + back off."""
    errors = []
    for attempt in range(rounds):
        for url in OVERPASS_MIRRORS:
            try:
                r = requests.post(url, data={"data": query}, timeout=timeout)
                if r.ok:
                    return r.json()
                errors.append(f"{url}: HTTP {r.status_code}")
            except requests.RequestException as e:
                errors.append(f"{url}: {type(e).__name__}")
        time.sleep(60 * (attempt + 1))
    raise RuntimeError("all Overpass mirrors failed:\n  " + "\n  ".join(errors))


def osm(out_csv: str) -> None:
    union = ";".join(OSM_SETS.values())
    q = f"[out:json][timeout:240][bbox:{BBOX}];({union};);out tags center;"
    els = overpass(q)["elements"]
    rows, names = [], set()
    for e in els:
        t = e.get("tags", {})
        c = e.get("center") or {"lat": e.get("lat"), "lon": e.get("lon")}
        kind = ("apartments_building" if t.get("building") == "apartments" else
                "residential_tag" if "residential" in t else
                "landuse_residential" if t.get("landuse") == "residential" else
                "building_residential")
        rows.append([f"{e['type']}/{e['id']}", t["name"], kind, c.get("lat"), c.get("lon")])
        names.add(norm_name(t["name"]))
    with open(out_csv, "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["osm_id", "name", "kind", "lat", "lon"])
        w.writerows(rows)
    by_kind: dict[str, int] = {}
    for r in rows:
        by_kind[r[2]] = by_kind.get(r[2], 0) + 1
    print(f"OSM named features: {len(rows)}  unique normalised names: {len(names)}")
    for k, v in sorted(by_kind.items(), key=lambda kv: -kv[1]):
        print(f"  {k:22s} {v}")


def rera(out_csv: str) -> None:
    import pandas as pd

    s = requests.Session()
    s.headers["User-Agent"] = "Mozilla/5.0 (research; ward-level housing census)"
    r = s.get("https://rera.karnataka.gov.in/viewAllProjects", timeout=120)
    r.raise_for_status()
    tables = pd.read_html(io.StringIO(r.text))
    df = max(tables, key=len)
    print("columns:", list(df.columns), file=sys.stderr)
    reg_col = next(c for c in df.columns if "reg" in str(c).lower())
    blr = df[df[reg_col].astype(str).str.contains(r"/1251/", regex=True)]
    blr.to_csv(out_csv, index=False)
    name_col = next((c for c in df.columns if "project" in str(c).lower() and "name" in str(c).lower()),
                    None)
    uniq = blr[name_col].astype(str).map(norm_name).nunique() if name_col else "n/a"
    print(f"RERA Karnataka rows: {len(df)}  Bengaluru Urban (1251): {len(blr)}  "
          f"unique project names: {uniq}")


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("source", choices=["osm", "rera"])
    ap.add_argument("out_csv")
    a = ap.parse_args(argv)
    (osm if a.source == "osm" else rera)(a.out_csv)


if __name__ == "__main__":
    main()
