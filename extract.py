"""Extract civilian-firearm and intentional-homicide counts by country and emit data.json.

Sources:
  - Civilian firearms (2017): Small Arms Survey, "Estimating Global Civilian-Held
    Firearms Numbers" (June 2018), Annexe REV1.
    File: SAS-BP-Civilian-held-firearms-annexe-REV1.pdf
  - Intentional homicide victims: UNODC dataUNODC, "Intentional Homicide" dataset.
    File: homicide_2025-11.xlsx (downloaded from
      https://data.unodc.org/sites/dataportal.unodc.org/files/2025-11/data_cts_intentional_homicide.xlsx
    -- the page at https://data.unodc.org/datareport/hom-victim currently links to
    a 2026-04 release that is corrupted on the server; the prior 2025-11 release on
    the same server is byte-clean and used here.)
"""

from __future__ import annotations

import json
import re
from collections import defaultdict
from pathlib import Path

import openpyxl
import pdfplumber

ROOT = Path(__file__).resolve().parent
PDF_PATH = ROOT / "SAS-BP-Civilian-held-firearms-annexe-REV1.pdf"
XLSX_PATH = ROOT / "homicide_2025-11.xlsx"
OUT_PATH = ROOT / "data.json"
HTML_TEMPLATE = ROOT / "index.template.html"
HTML_OUT = ROOT / "index.html"

# x-coordinate boundaries of each PDF column, derived from the header row.
PDF_COLUMNS = [
    ("code", 50, 92),
    ("country", 92, 247),
    ("region", 247, 285),
    ("subregion", 285, 380),
    ("population", 380, 462),
    ("firearms", 462, 522),
    ("per100", 522, 583),
    ("method", 583, 669),
    ("registered", 669, 729),
    ("unregistered", 729, 820),
]


def parse_int(raw: str) -> int | None:
    """Parse SAS-style numbers like ``2 '911'000`` (apostrophe thousands sep)."""
    s = raw.replace("'", "").replace(" ", "").replace(",", "")
    if s in ("", "-", "N/A"):
        return None
    try:
        return int(s)
    except ValueError:
        return None


def cluster_words_into_rows(words, tol=4):
    """Group word boxes into rows using a vertical tolerance — needed because
    pdfplumber sometimes reports the digits of one logical row at slightly
    different `top` values."""
    words = sorted(words, key=lambda w: w["top"])
    rows = []
    current: list = []
    anchor: float | None = None
    for w in words:
        if anchor is None or abs(w["top"] - anchor) <= tol:
            current.append(w)
            anchor = w["top"] if anchor is None else anchor
        else:
            rows.append(current)
            current = [w]
            anchor = w["top"]
    if current:
        rows.append(current)
    return rows


def extract_firearms() -> list[dict]:
    out: list[dict] = []
    with pdfplumber.open(PDF_PATH) as pdf:
        for page in pdf.pages:
            for cluster in cluster_words_into_rows(page.extract_words(use_text_flow=False)):
                row = {name: [] for name, _, _ in PDF_COLUMNS}
                for w in sorted(cluster, key=lambda w: w["x0"]):
                    cx = (w["x0"] + w["x1"]) / 2
                    for name, lo, hi in PDF_COLUMNS:
                        if lo <= cx < hi:
                            row[name].append(w["text"])
                            break
                row = {k: " ".join(v).strip() for k, v in row.items()}
                if not re.fullmatch(r"[A-Z]{3}", row["code"]) or not row["country"]:
                    continue
                firearms = parse_int(row["firearms"])
                if firearms is None:
                    continue
                population = parse_int(row["population"])
                # per100 is a decimal like "12.0" — keep as float
                per100_raw = row["per100"].replace(" ", "").replace(",", ".")
                try:
                    per100 = float(per100_raw) if per100_raw else None
                except ValueError:
                    per100 = None
                out.append({
                    "iso3": row["code"],
                    "country": row["country"],
                    "region": row["region"] or None,
                    "subregion": row["subregion"] or None,
                    "firearms": firearms,
                    "population_2017": population,
                    "firearms_per_100": per100,
                })
    return out


def extract_homicides() -> dict[str, dict]:
    """Latest-year homicide-victim count per country (Total/Total/Total/Counts)."""
    latest: dict[str, dict] = {}
    wb = openpyxl.load_workbook(XLSX_PATH, read_only=True, data_only=True)
    ws = wb["data_cts_intentional_homicide"]
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i < 3:
            continue
        iso, country, region, subregion, indicator, dim, _cat, sex, age, year, unit, value = row[:12]
        if not iso or value is None:
            continue
        if indicator != "Victims of intentional homicide":
            continue
        if dim != "Total" or sex != "Total" or age != "Total" or unit != "Counts":
            continue
        try:
            year_i = int(year)
            value_i = int(value)
        except (TypeError, ValueError):
            continue
        prev = latest.get(iso)
        if prev is None or year_i > prev["year"]:
            latest[iso] = {
                "iso3": iso,
                "country": country,
                "region": region,
                "subregion": subregion,
                "homicides": value_i,
                "year": year_i,
            }
    return latest


def main():
    firearms_rows = extract_firearms()
    homicide_rows = extract_homicides()

    # Index firearms by iso3
    firearms_by_iso = {r["iso3"]: r for r in firearms_rows}

    # Outer-join on iso3 — keep every country present in either source
    isos = sorted(set(firearms_by_iso) | set(homicide_rows))
    combined = []
    for iso in isos:
        f = firearms_by_iso.get(iso)
        h = homicide_rows.get(iso)
        population = f["population_2017"] if f else None
        homicides = h["homicides"] if h else None
        homicides_per_100k = (
            round(homicides / population * 100000, 2)
            if population and homicides is not None and population > 0
            else None
        )
        # Prefer the SAS region/subregion when available — it's more granular
        # (e.g. "Caribbean" vs UNODC's "Latin America and the Caribbean"),
        # which makes regional grouping more useful. Fall back to UNODC.
        region = (f and f["region"]) or (h and h["region"])
        subregion = (f and f["subregion"]) or (h and h["subregion"])
        combined.append({
            "iso3": iso,
            "country": (f or h)["country"],
            "region": region,
            "subregion": subregion,
            "population_2017": population,
            "firearms_civilian_2017": f["firearms"] if f else None,
            "firearms_per_100": f["firearms_per_100"] if f else None,
            "homicides": homicides,
            "homicides_year": h["year"] if h else None,
            "homicides_per_100k": homicides_per_100k,
        })

    payload = {
        "sources": {
            "firearms": {
                "publisher": "Small Arms Survey",
                "title": "Estimating Global Civilian-Held Firearms Numbers — Annexe (REV1)",
                "year": 2018,
                "data_year": 2017,
                "url": "https://www.smallarmssurvey.org/sites/default/files/SAS-BP-Civilian-held-firearms-annexe-REV1.pdf",
                "field": "Estimate of firearms in civilian possession",
            },
            "homicides": {
                "publisher": "UNODC dataUNODC",
                "title": "Intentional Homicide — Victims",
                "release": "2025-11",
                "url_report_page": "https://data.unodc.org/datareport/hom-victim",
                "url_file": "https://data.unodc.org/sites/dataportal.unodc.org/files/2025-11/data_cts_intentional_homicide.xlsx",
                "filter": "indicator='Victims of intentional homicide', dimension/sex/age='Total', unit='Counts', latest year per country",
                "note": "The 2026-04 release linked from the report page is currently corrupted on UNODC's server (entropy ~8.0, no spreadsheet header); the prior 2025-11 release on the same server is byte-clean and used here.",
            },
            "per_capita_basis": "Per-capita rates use 2017 population from the Small Arms Survey annexe. Homicide year varies by country (latest reported), so the rate denominator and numerator may be from different years; this is an approximation.",
        },
        "countries": combined,
    }

    json_text = json.dumps(payload, indent=2, ensure_ascii=False)
    OUT_PATH.write_text(json_text)

    # Inline the JSON into the HTML so the page works from file:// (no fetch).
    # `</` inside the data would prematurely close our <script> tag, so escape it.
    safe_json = json_text.replace("</", "<\\/")
    template = HTML_TEMPLATE.read_text()
    HTML_OUT.write_text(template.replace("__DATA_JSON__", safe_json))

    matched = sum(1 for c in combined if c["firearms_civilian_2017"] is not None and c["homicides"] is not None)
    print(f"firearms rows: {len(firearms_rows)}")
    print(f"homicide rows (latest per country): {len(homicide_rows)}")
    print(f"combined countries: {len(combined)}  (with both metrics: {matched})")
    print(f"wrote {OUT_PATH}")
    print(f"wrote {HTML_OUT}")


if __name__ == "__main__":
    main()
