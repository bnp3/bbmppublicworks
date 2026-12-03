"""Shared constants and helpers for the Bengaluru apartment ID scan.

Tested with: Python 3.13, shapely 2.2.0, httpx 0.29.0, pandas 3.0.5.
Check yours with:  python -m apartment_scan.common
"""
from __future__ import annotations

import os
import threading
import time
from importlib.metadata import PackageNotFoundError, version

# Table A "Housing" types (filterable in Aggregate, Nearby and Text Search).
HOUSING_TYPES = (
    "apartment_complex",
    "apartment_building",
    "condominium_complex",
    "housing_complex",
)

AGGREGATE_URL = "https://areainsights.googleapis.com/v1:computeInsights"
DETAILS_URL = "https://places.googleapis.com/v1/places/{pid}"
TEXT_SEARCH_URL = "https://places.googleapis.com/v1/places:searchText"

# Documented limits (developers.google.com, checked 2026-12-01).
AGG_MAX_IDS = 100          # INSIGHT_PLACES returns IDs only when count <= 100
AGG_MIN_AREA_M2 = 1556.86  # smaller custom areas -> INVALID_ARGUMENT
AGG_MAX_VERTICES = 7000
AGG_QPM = 1200             # Places Aggregate default quota
TEXT_SEARCH_MAX = 60       # Text Search (New) max results across all pages


def api_key() -> str:
    key = os.environ.get("GMP_API_KEY")
    if not key:
        raise SystemExit("Set GMP_API_KEY (a key restricted to Places API (New) + Places Aggregate API).")
    return key


class RateLimiter:
    """Thread-safe token bucket: at most `per_minute` calls per minute, smooth spacing."""

    def __init__(self, per_minute: float):
        self.interval = 60.0 / per_minute
        self._lock = threading.Lock()
        self._next = time.monotonic()

    def wait(self) -> None:
        with self._lock:
            now = time.monotonic()
            t = max(now, self._next)
            self._next = t + self.interval
        delay = t - time.monotonic()
        if delay > 0:
            time.sleep(delay)


def print_versions() -> None:
    for pkg in ("shapely", "httpx", "pandas", "requests", "beautifulsoup4", "lxml"):
        try:
            print(f"{pkg:15s} {version(pkg)}")
        except PackageNotFoundError:
            print(f"{pkg:15s} NOT INSTALLED")


if __name__ == "__main__":
    print_versions()
