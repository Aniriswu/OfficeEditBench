"""Freeze a bounded 2013 NYC flight sample from the CC0 nycflights13 R package.

Requires `rdata` only for this optional rebuild. The frozen JSON ships with the
benchmark, so users do not need R, rdata, or a live BTS download.
"""

from __future__ import annotations

import hashlib
import json
import os
from pathlib import Path

import pandas as pd
import rdata


ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "source"
UPSTREAM = ROOT / "build" / "upstream"
FLIGHTS_RDA = Path(os.environ.get("OFFICE_BENCH_FLIGHTS_RDA", str(UPSTREAM / "officeeditbench_nycflights13_flights.rda")))
AIRLINES_RDA = Path(os.environ.get("OFFICE_BENCH_AIRLINES_RDA", str(UPSTREAM / "officeeditbench_nycflights13_airlines.rda")))


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def main():
    flights = rdata.read_rda(FLIGHTS_RDA)["flights"]
    airlines = rdata.read_rda(AIRLINES_RDA)["airlines"]
    carrier_names = dict(zip(airlines["carrier"], airlines["name"]))
    picks = []
    already = set()

    def add(candidates, limit):
        for index in candidates:
            if len(picks) >= limit:
                break
            if index not in already:
                picks.append(index)
                already.add(index)

    add(flights.index[:1500].tolist(), 1500)
    add(flights.index[flights["arr_delay"] == 14].tolist(), 1550)
    add(flights.index[flights["arr_delay"] == 15].tolist(), 1600)
    add(flights.index[flights["dep_time"].isna()].tolist(), 1700)
    add(flights.index[flights["arr_delay"] >= 60].tolist(), 1750)
    add(flights.index[1500:].tolist(), 1800)
    rows = []
    for index in picks:
        # rdata preserves the R data.frame's 1-based row names as the index.
        record = flights.loc[index]
        delay = record["arr_delay"]
        rows.append({
            "source_row": int(index),
            "year": int(record["year"]),
            "month": int(record["month"]),
            "day": int(record["day"]),
            "carrier": str(record["carrier"]),
            "carrier_name": str(carrier_names.get(record["carrier"], record["carrier"])),
            "flight": int(record["flight"]),
            "origin": str(record["origin"]),
            "destination": str(record["dest"]),
            "scheduled_departure": None if pd.isna(record["sched_dep_time"]) else int(record["sched_dep_time"]),
            "actual_departure": None if pd.isna(record["dep_time"]) else int(record["dep_time"]),
            "arrival_delay_min": None if pd.isna(delay) else int(delay),
            "cancelled": bool(pd.isna(record["dep_time"])),
        })
    if len(rows) != 1800:
        raise RuntimeError(f"Expected 1,800 flight rows, got {len(rows)}")
    SOURCE.mkdir(parents=True, exist_ok=True)
    output = SOURCE / "nycflights13_2013_sample.json"
    output.write_text(json.dumps(rows, separators=(",", ":")) + "\n", encoding="utf-8")
    print("rows", len(rows), "sha256", digest(output), "flight RDA", digest(FLIGHTS_RDA), "airlines RDA", digest(AIRLINES_RDA))


if __name__ == "__main__":
    main()
