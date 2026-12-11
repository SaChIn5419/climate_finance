"""
Data extraction utilities for GCF Annex 11 EFA modeling:
1. Live World Bank Open Data API fetcher with local cache fallback (`wb_macro_cache.json`).
2. Optional PDF table extractor (NHB / MIDH Cost Norms, CEA CO2 Baseline) using `pdfplumber` if installed.
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import pandas as pd
import requests

CACHE_FILE = Path(__file__).with_name("wb_macro_cache.json")


def fetch_wb_indicator(country: str, indicator: str, mrv: int = 10) -> dict[str, Any]:
    """
    Fetches the most recent non-null value and multi-year series for a World Bank indicator.
    Docs: https://datahelpdesk.worldbank.org/knowledgebase/articles/889392
    """
    url = f"https://api.worldbank.org/v2/country/{country}/indicator/{indicator}"
    params = {"format": "json", "mrv": mrv}
    resp = requests.get(url, params=params, timeout=25)
    resp.raise_for_status()
    data = resp.json()

    if len(data) < 2 or not data[1]:
        return {"value": None, "year": None, "series": []}

    series = [
        {"year": entry["date"], "value": float(entry["value"])}
        for entry in data[1]
        if entry.get("value") is not None
    ]
    if not series:
        return {"value": None, "year": None, "series": []}

    return {
        "value": round(series[0]["value"], 4),
        "year": series[0]["year"],
        "series": series,
    }


def load_cached_benchmarks(cache_path: Path = CACHE_FILE) -> dict[str, Any]:
    """Loads verified macro and literature benchmarks from local JSON cache."""
    if not cache_path.exists():
        return {}
    return json.loads(cache_path.read_text(encoding="utf-8"))


def get_macro_benchmarks(country: str = "IND", prefer_live: bool = True) -> dict[str, Any]:
    """
    Retrieves India macro benchmarks from World Bank API, falling back to the verified
    local snapshot in `wb_macro_cache.json` if offline or rate-limited.
    """
    indicators = {
        "lending_rate_pct": "FR.INR.LEND",
        "fx_inr_per_usd": "PA.NUS.FCRF",
        "cpi_inflation_pct": "FP.CPI.TOTL.ZG",
    }
    cache = load_cached_benchmarks()
    cached_ind = cache.get("indicators", {})
    results: dict[str, Any] = {}

    for name, code in indicators.items():
        fetched = None
        if prefer_live:
            try:
                fetched = fetch_wb_indicator(country, code)
            except Exception:
                fetched = None

        if fetched and fetched.get("value") is not None:
            results[name] = {
                "value": fetched["value"],
                "year": fetched["year"],
                "series": fetched["series"],
                "origin": "live_api",
            }
        elif code in cached_ind:
            entry = cached_ind[code]
            results[name] = {
                "value": round(float(entry["latest_value"]), 4),
                "year": entry["latest_year"],
                "series": entry.get("series", []),
                "origin": "cached_wb_api",
            }
        else:
            results[name] = {"value": None, "year": "N/A", "series": [], "origin": "missing"}

    results["supplemental"] = cache.get("supplemental_public_benchmarks", {})
    return results


def extract_pdf_tables(pdf_path: str, page_numbers: list[int], output_csv: str) -> pd.DataFrame:
    """
    Extracts structured tables from specific pages of a downloaded PDF
    (e.g., MIDH Cost Norms or CEA CO2 Baseline Database). Requires `pdfplumber`.
    """
    try:
        import pdfplumber  # type: ignore
    except ImportError as exc:
        raise ImportError(
            "pdfplumber is required for PDF extraction. Install it via `pip install pdfplumber`."
        ) from exc

    rows: list[list[Any]] = []
    with pdfplumber.open(pdf_path) as pdf:
        for p in page_numbers:
            page = pdf.pages[p - 1]
            for table in page.extract_tables():
                rows.extend(table)

    df = pd.DataFrame(rows)
    df.to_csv(output_csv, index=False, header=False)
    print(f"[INFO] Extracted {len(df)} rows from {pdf_path} -> {output_csv}")
    return df


if __name__ == "__main__":
    benchmarks = get_macro_benchmarks("IND", prefer_live=False)
    print(json.dumps({k: v for k, v in benchmarks.items() if k != "supplemental"}, indent=2))
