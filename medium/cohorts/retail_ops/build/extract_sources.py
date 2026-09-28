"""Freeze bounded public-data excerpts for OBM-011..020.

This is a read-only extractor for upstream XLSX/ZIP files. It does not modify
the frozen Office task inputs.
"""

from __future__ import annotations

import csv
import hashlib
import io
import json
import os
from pathlib import Path
import zipfile

import openpyxl


HERE = Path(__file__).resolve().parent
COHORT = HERE.parent
REPO = COHORT.parents[2]
SOURCE = COHORT / "source"
UPSTREAM = HERE / "upstream"

UCI_INPUT = REPO / "hard/fixtures/retail_operations/retail_operations.xlsx"
SEC_INPUT = REPO / "hard/fixtures/public_company_reporting/public_company_reporting.xlsx"
EPA_INPUT = REPO / "hard/fixtures/environmental_compliance/environmental_compliance.xlsx"
ED_INPUT = Path(os.environ.get("OFFICE_BENCH_ED_ZIP", str(UPSTREAM / "officeeditbench_medium_scorecard_2025.zip")))
EIA_INPUT = Path(os.environ.get("OFFICE_BENCH_EIA_XLSX", str(UPSTREAM / "officeeditbench_medium_eia_sales_revenue.xlsx")))
WB_INPUT = Path(os.environ.get("OFFICE_BENCH_WB_JSON", str(UPSTREAM / "officeeditbench_medium_wb_gdp_2015_2024.json")))
WB_COUNTRIES = Path(os.environ.get("OFFICE_BENCH_WB_COUNTRIES_JSON", str(UPSTREAM / "officeeditbench_medium_wb_countries.json")))
FLIGHTS_RDA = Path(os.environ.get("OFFICE_BENCH_FLIGHTS_RDA", str(UPSTREAM / "officeeditbench_nycflights13_flights.rda")))
AIRLINES_RDA = Path(os.environ.get("OFFICE_BENCH_AIRLINES_RDA", str(UPSTREAM / "officeeditbench_nycflights13_airlines.rda")))


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def save_json(name: str, data: object) -> tuple[str, int]:
    path = SOURCE / name
    path.write_text(json.dumps(data, ensure_ascii=False, separators=(",", ":")) + "\n", encoding="utf-8")
    return sha256(path), path.stat().st_size


def retail_sample() -> list[dict]:
    workbook = openpyxl.load_workbook(UCI_INPUT, read_only=True, data_only=True)
    sheet = workbook["Transactions"]
    quotas = {
        "2009-12": {"ordinary": 420, "cancelled": 20},
        "2010-01": {"ordinary": 420, "cancelled": 20},
        "2010-02": {"ordinary": 420, "cancelled": 20},
        "2010-03": {"ordinary": 420, "cancelled": 20},
    }
    result: list[dict] = []
    customers: dict[str, str] = {}
    for source_row, row in enumerate(sheet.values, 1):
        if source_row == 1:
            continue
        invoice, sku, description, quantity, date, price, customer, country, cancelled = row[:9]
        if not date or quantity is None or price is None:
            continue
        month = str(date)[:7]
        if month not in quotas:
            continue
        category = "cancelled" if cancelled or str(invoice).upper().startswith("C") else "ordinary"
        if quotas[month][category] <= 0:
            continue
        quotas[month][category] -= 1
        customer_key = str(customer) if customer not in (None, "") else ""
        if customer_key and customer_key not in customers:
            customers[customer_key] = f"C{len(customers) + 1:05d}"
        result.append({
            "source_row": source_row,
            "invoice": str(invoice),
            "sku": str(sku),
            "description": str(description or ""),
            "quantity": float(quantity),
            "invoice_date": str(date),
            "unit_price_gbp": float(price),
            "customer_key": customers.get(customer_key, ""),
            "country": str(country or ""),
            "cancelled": category == "cancelled",
        })
        if all(all(value == 0 for value in group.values()) for group in quotas.values()):
            break
    workbook.close()
    if len(result) < 1200:
        raise RuntimeError(f"Insufficient retail rows: {len(result)}; quotas: {quotas}")
    return result


def scorecard_sample() -> list[dict]:
    with zipfile.ZipFile(ED_INPUT) as archive:
        member = next(name for name in archive.namelist() if name.endswith(".csv"))
        with io.TextIOWrapper(archive.open(member), encoding="utf-8-sig", newline="") as stream:
            rows = csv.DictReader(stream)
            result = []
            for source_row, row in enumerate(rows, 2):
                if not row.get("UNITID") or not row.get("INSTNM"):
                    continue
                result.append({
                    "source_row": source_row,
                    "unitid": row["UNITID"],
                    "institution": row["INSTNM"],
                    "state": row.get("STABBR", ""),
                    "c150_4": row.get("C150_4", ""),
                    "c200_4": row.get("C200_4", ""),
                    "debt_mdn": row.get("DEBT_MDN", ""),
                })
                if len(result) >= 900:
                    break
    return result


def energy_sample() -> list[dict]:
    workbook = openpyxl.load_workbook(EIA_INPUT, read_only=True, data_only=True)
    sheet = workbook["Monthly-States"]
    result = []
    for source_row, row in enumerate(sheet.values, 1):
        if source_row <= 3 or row[0] != 2024 or not row[2]:
            continue
        result.append({
            "source_row": source_row,
            "year": int(row[0]),
            "month": int(row[1]),
            "state": str(row[2]),
            "status": str(row[3] or ""),
            "residential_mwh": row[5] if isinstance(row[5], (float, int)) else None,
            "commercial_mwh": row[9] if isinstance(row[9], (float, int)) else None,
            "industrial_mwh": row[13] if isinstance(row[13], (float, int)) else None,
            "total_mwh": row[21] if isinstance(row[21], (float, int)) else None,
            "residential_cents_per_kwh": row[7] if isinstance(row[7], (float, int)) else None,
        })
    workbook.close()
    if not 500 <= len(result) <= 700:
        raise RuntimeError(f"Unexpected 2024 EIA rows: {len(result)}")
    return result


def sec_sample() -> list[dict]:
    workbook = openpyxl.load_workbook(SEC_INPUT, read_only=True, data_only=True)
    sheet = workbook["Financial_Facts"]
    result = []
    for source_row, row in enumerate(sheet.values, 1):
        if source_row == 1:
            continue
        accession, cik, registrant, sic, country, form, fiscal_year, fiscal_period, filed, data_date, tag, taxonomy, quarters, unit, value = row[:15]
        if not tag or not isinstance(value, (int, float)) or unit != "USD":
            continue
        if str(fiscal_year) not in {"2024", "2025"}:
            continue
        result.append({
            "source_row": source_row,
            "accession": str(accession),
            "cik": str(cik),
            "registrant": str(registrant),
            "form": str(form),
            "fiscal_year": str(fiscal_year),
            "fiscal_period": str(fiscal_period),
            "data_date": str(data_date),
            "tag": str(tag),
            "quarters": str(quarters),
            "unit": str(unit),
            "value": float(value),
        })
        if len(result) >= 1100:
            break
    workbook.close()
    return result


def epa_sample() -> list[dict]:
    workbook = openpyxl.load_workbook(EPA_INPUT, read_only=True, data_only=True)
    sheet = workbook["Air_Emissions"]
    result = []
    for source_row, row in enumerate(sheet.values, 1):
        if source_row == 1:
            continue
        year, registry, program, program_id, pollutant, emission, unit = row[:7]
        result.append({
            "source_row": source_row,
            "year": str(year),
            "registry_id": str(registry),
            "program": str(program),
            "program_id": str(program_id),
            "pollutant": str(pollutant),
            "annual_emission": float(emission) if isinstance(emission, (int, float)) else None,
            "unit": str(unit or ""),
        })
        if len(result) >= 1000:
            break
    workbook.close()
    return result


def world_bank_sample() -> list[dict]:
    observations = json.loads(WB_INPUT.read_text(encoding="utf-8"))[1]
    metadata = json.loads(WB_COUNTRIES.read_text(encoding="utf-8"))[1]
    countries = {row["id"] for row in metadata if row["region"]["value"] != "Aggregates"}
    required = {"BRA", "IND", "SYR", "GUM"}
    selected = set(sorted(countries)[:100]) | required
    while len(selected) > 100:
        selected.remove(sorted(selected - required)[-1])
    result = []
    for item in observations:
        code = item["countryiso3code"]
        if code not in selected:
            continue
        result.append({
            "country_code": code,
            "country": item["country"]["value"],
            "year": int(item["date"]),
            "gdp_current_usd": item["value"],
        })
    result.sort(key=lambda item: (item["country_code"], item["year"]))
    if len(result) != len(selected) * 10:
        raise RuntimeError(f"Unexpected World Bank rows: {len(result)} for {len(selected)} countries")
    return result


def main() -> None:
    SOURCE.mkdir(parents=True, exist_ok=True)
    specs = [
        ("uci_retail_sample.json", retail_sample, UCI_INPUT, "https://archive.ics.uci.edu/dataset/502/online+retail+ii", "CC BY 4.0; Chen (2012), DOI 10.24432/C5CG6D", "Existing hard-benchmark retail fixture derived from UCI; not a fresh UCI download", "Bounded row selection across four months; original customer IDs replaced with stable pseudonyms; selected fields only"),
        ("scorecard_2025_sample.json", scorecard_sample, ED_INPUT, "https://ed-public-download.scorecard.network/downloads/Most-Recent-Cohorts-Institution_05192025.zip", "CC BY per Data.gov College Scorecard catalog", "Direct official 2025-05-19 ZIP download", "First 900 valid institution rows; UNITID, institution, state, C150_4, C200_4, DEBT_MDN selected"),
        ("eia_2024_sales_sample.json", energy_sample, EIA_INPUT, "https://www.eia.gov/electricity/data/eia861m/xls/sales_revenue.xlsx", "U.S. Government public domain; acknowledge EIA and source date", "Direct official EIA XLSX download on 2026-09-23", "All 2024 state-month rows; sales MWh, price and status fields selected"),
        ("sec_2025_sample.json", sec_sample, SEC_INPUT, "https://www.sec.gov/data-research/sec-markets-data/financial-statement-data-sets", "SEC public filing content free to access and reuse", "Existing hard-benchmark SEC fixture; not a fresh SEC ZIP download", "First 1,100 eligible USD 2024/2025 XBRL facts; selected fields only"),
        ("epa_air_emissions_sample.json", epa_sample, EPA_INPUT, "https://echo.epa.gov/tools/data-downloads", "U.S. EPA ECHO public/open air emissions data; see original dataset attribution", "Existing hard-benchmark EPA ECHO-derived fixture; not a fresh ECHO download", "First 1,000 TRIS air-emissions facts; registry, program, pollutant, emission and unit selected"),
    ]
    manifest = []
    for name, producer, source_path, url, license_note, upstream_material, transformation in specs:
        if not source_path.exists():
            raise FileNotFoundError(source_path)
        rows = producer()
        sample_sha, sample_bytes = save_json(name, rows)
        manifest.append({
            "sample_file": name,
            "sample_rows": len(rows),
            "sample_bytes": sample_bytes,
            "sample_sha256": sample_sha,
            "upstream_url": url,
            "upstream_material": upstream_material,
            "upstream_sha256": sha256(source_path),
            "license_note": license_note,
            "transformation": transformation,
        })
        print(name, len(rows), sample_sha)
    wb_rows = world_bank_sample()
    wb_name = "world_bank_gdp_sample.json"
    wb_sha, wb_bytes = save_json(wb_name, wb_rows)
    manifest.append({
        "sample_file": wb_name,
        "sample_rows": len(wb_rows),
        "sample_bytes": wb_bytes,
        "sample_sha256": wb_sha,
        "upstream_url": "https://api.worldbank.org/v2/country/all/indicator/NY.GDP.MKTP.CD?format=json&per_page=20000&date=2015:2024",
        "upstream_material": "Direct World Bank Indicators API JSON snapshot downloaded 2026-09-23; API metadata lastupdated=2026-07-13",
        "upstream_sha256": sha256(WB_INPUT),
        "auxiliary_country_metadata_sha256": sha256(WB_COUNTRIES),
        "license_note": "World Bank open data default CC BY 4.0; source attribution required",
        "transformation": "100 non-aggregate country/territory codes, 2015-2024 GDP (current US$); missing observations retained as null",
    })
    print(wb_name, len(wb_rows), wb_sha)
    flight_sample = SOURCE / "nycflights13_2013_sample.json"
    flights_rda = FLIGHTS_RDA
    airlines_rda = AIRLINES_RDA
    if flight_sample.is_file() and flights_rda.is_file() and airlines_rda.is_file():
        manifest.append({
            "sample_file": flight_sample.name,
            "sample_rows": 1800,
            "sample_bytes": flight_sample.stat().st_size,
            "sample_sha256": sha256(flight_sample),
            "upstream_url": "https://github.com/tidyverse/nycflights13/blob/main/data/flights.rda",
            "upstream_material": "nycflights13 2013 NYC departures, a CC0 R data package derived from BTS; downloaded 2026-09-23",
            "upstream_sha256": sha256(flights_rda),
            "auxiliary_airlines_sha256": sha256(airlines_rda),
            "license_note": "nycflights13 package CC0; original statistics from U.S. BTS",
            "transformation": "Bounded 1,800-flight sample emphasizing arrival-delay boundary and cancellation rows; cancellation inferred from missing departure time",
        })
    save_json("manifest.json", manifest)


if __name__ == "__main__":
    main()
