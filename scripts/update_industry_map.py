#!/usr/bin/env python3
"""Update data/stock_industry_map.csv with optional akshare industry data.

Usage:
  python scripts/update_industry_map.py
  python scripts/update_industry_map.py --codes 600909,002747
"""

import argparse
import csv
import os
from datetime import date


ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
MAP_FILE = os.path.join(ROOT, "data", "stock_industry_map.csv")


def _read_existing():
    rows = {}
    if not os.path.exists(MAP_FILE):
        return rows
    with open(MAP_FILE, "r", encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            code = str(row.get("symbol", "")).zfill(6)
            if code and code != "000000":
                rows[code] = row
    return rows


def _candidate_codes(existing, explicit_codes):
    if explicit_codes:
        return [code.strip().zfill(6) for code in explicit_codes.split(",") if code.strip()]
    latest = sorted(
        [p for p in os.listdir(ROOT) if p.startswith("选股结果_") and p.endswith(".csv")],
        reverse=True,
    )
    codes = set(existing)
    if latest:
        with open(os.path.join(ROOT, latest[0]), "r", encoding="utf-8-sig", newline="") as f:
            for row in csv.DictReader(f):
                code = str(row.get("代码", "")).zfill(6)
                if code and code != "000000":
                    codes.add(code)
    return sorted(codes)


def _extract_info(df):
    name, industry = "", ""
    if df is None or df.empty:
        return name, industry
    if {"item", "value"}.issubset(df.columns):
        pairs = {str(r.get("item", "")): str(r.get("value", "")).strip() for _, r in df.iterrows()}
    elif {"项目", "值"}.issubset(df.columns):
        pairs = {str(r.get("项目", "")): str(r.get("值", "")).strip() for _, r in df.iterrows()}
    else:
        pairs = {}
    for key, value in pairs.items():
        if not value:
            continue
        if "简称" in key or "名称" in key:
            name = value
        if "行业" in key:
            industry = value
    return name, industry


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--codes", help="comma separated 6-digit stock codes")
    args = parser.parse_args()

    existing = _read_existing()
    codes = _candidate_codes(existing, args.codes)
    if not codes:
        print("no codes to update")
        return

    try:
        import akshare as ak
    except Exception as exc:
        raise SystemExit(f"akshare is required for online update: {exc}")

    today = date.today().isoformat()
    updated = dict(existing)
    for idx, code in enumerate(codes, 1):
        try:
            df = ak.stock_individual_info_em(symbol=code)
            name, industry = _extract_info(df)
            if industry:
                previous = updated.get(code, {})
                updated[code] = {
                    "symbol": code,
                    "name": name or previous.get("name", ""),
                    "industry": industry,
                    "sector": previous.get("sector", ""),
                    "source": "akshare",
                    "updated_at": today,
                }
        except Exception as exc:
            print(f"[WARN] {code}: {exc}")
        if idx % 50 == 0:
            print(f"updated {idx}/{len(codes)}")

    os.makedirs(os.path.dirname(MAP_FILE), exist_ok=True)
    with open(MAP_FILE, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=["symbol", "name", "industry", "sector", "source", "updated_at"])
        writer.writeheader()
        for code in sorted(updated):
            writer.writerow(updated[code])
    print(f"saved {len(updated)} rows to {MAP_FILE}")


if __name__ == "__main__":
    main()
