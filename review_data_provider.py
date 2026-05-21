#!/usr/bin/env python3
"""Generate data/review_panel.json for the A-share review guide.

The provider uses already fetched market data when called from stock_selector.py
and falls back to optional akshare calls when run standalone. Missing fields are
written as "—" instead of being treated as bad data.
"""

import json
import os
from datetime import datetime


ROOT = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(ROOT, "data")
REVIEW_PANEL_FILE = os.path.join(DATA_DIR, "review_panel.json")
REVIEW_AUDIT_FILE = os.path.join(DATA_DIR, "review_panel_audit.txt")

REVIEW_FIELDS = [
    "指数", "涨幅", "量能", "较上日", "绿盘家数", "红盘家数", "大盘股", "小盘股",
    "涨停", "跌停", "ETF", "沪深北两融", "南向指数", "主流", "次主流", "情绪", "最高板",
]


def _fmt_num(value, digits=2, suffix=""):
    try:
        value = float(value)
        return f"{value:.{digits}f}{suffix}"
    except Exception:
        return "—"


def _safe_panel_value(value):
    if value in (None, "", "-", "nan", "None"):
        return "—"
    return str(value)


def _counts_from_base_df(base_df):
    out = {}
    if base_df is None or getattr(base_df, "empty", True):
        return out
    try:
        chg = base_df["涨跌幅%"].astype(float)
        out["红盘家数"] = str(int((chg > 0).sum()))
        out["绿盘家数"] = str(int((chg < 0).sum()))
        amount = base_df["成交额亿"].astype(float).sum()
        out["量能"] = f"{amount:.0f}亿"
        if "总市值亿" in base_df.columns:
            mcap = base_df["总市值亿"].astype(float)
            out["大盘股"] = str(int((mcap >= 1000).sum()))
            out["小盘股"] = str(int((mcap < 100).sum()))
    except Exception:
        pass
    return out


def _fetch_spot_counts():
    try:
        import akshare as ak
        df = ak.stock_zh_a_spot_em()
        chg_col = next((c for c in ["涨跌幅", "涨跌幅%"] if c in df.columns), None)
        amount_col = next((c for c in ["成交额", "成交额亿"] if c in df.columns), None)
        mcap_col = next((c for c in ["总市值", "总市值亿"] if c in df.columns), None)
        out = {}
        if chg_col:
            chg = df[chg_col].astype(float)
            out["红盘家数"] = str(int((chg > 0).sum()))
            out["绿盘家数"] = str(int((chg < 0).sum()))
        if amount_col:
            amount = df[amount_col].astype(float).sum()
            if amount > 100000000:
                amount = amount / 100000000
            out["量能"] = f"{amount:.0f}亿"
        if mcap_col:
            mcap = df[mcap_col].astype(float)
            if mcap.max() > 100000000:
                mcap = mcap / 100000000
            out["大盘股"] = str(int((mcap >= 1000).sum()))
            out["小盘股"] = str(int((mcap < 100).sum()))
        return out
    except Exception:
        return {}


def _fetch_index_snapshot(market_env=None):
    if market_env:
        price = market_env.get("price")
        if price:
            return {"指数": f"上证指数 {float(price):.0f}", "涨幅": "—"}
    try:
        import akshare as ak
        df = ak.stock_zh_index_spot_em(symbol="上证系列指数")
        row = df[df.astype(str).apply(lambda s: s.str.contains("上证指数", na=False)).any(axis=1)].head(1)
        if row.empty:
            row = df.head(1)
        row = row.iloc[0]
        name = row.get("名称", "上证指数")
        close = row.get("最新价", row.get("收盘", ""))
        pct = row.get("涨跌幅", "")
        return {"指数": f"{name} {_fmt_num(close, 0)}", "涨幅": _fmt_num(pct, 2, "%")}
    except Exception:
        return {}


def _fetch_limit_counts(zt_pool=None):
    out = {}
    if zt_pool is not None:
        out["涨停"] = str(len(zt_pool))
    try:
        import akshare as ak
        zt = ak.stock_zt_pool_em(date=datetime.now().strftime("%Y%m%d"))
        out["涨停"] = str(len(zt)) if zt is not None else out.get("涨停", "—")
    except Exception:
        pass
    try:
        import akshare as ak
        dt = ak.stock_zt_pool_dtgc_em(date=datetime.now().strftime("%Y%m%d"))
        out["跌停"] = str(len(dt)) if dt is not None else "—"
    except Exception:
        out.setdefault("跌停", "—")
    return out


def _fetch_optional_flow_fields():
    # These fields need stable dedicated sources. Keep placeholders explicit.
    return {
        "ETF": "—",
        "沪深北两融": "—",
        "南向指数": "—",
        "较上日": "—",
        "主流": "—",
        "次主流": "—",
        "情绪": "—",
        "最高板": "—",
    }


def build_review_panel(base_df=None, market_env=None, zt_pool=None, write=True):
    panel = {field: "—" for field in REVIEW_FIELDS}
    sources = {}

    for key, value in _fetch_index_snapshot(market_env).items():
        panel[key] = _safe_panel_value(value)
        sources[key] = "tdxpy market_env" if market_env else "akshare index spot"

    for key, value in (_counts_from_base_df(base_df) or _fetch_spot_counts()).items():
        panel[key] = _safe_panel_value(value)
        sources[key] = "当前行情DataFrame" if base_df is not None else "akshare A股实时行情"

    for key, value in _fetch_limit_counts(zt_pool).items():
        panel[key] = _safe_panel_value(value)
        sources[key] = "东财涨停池/akshare"

    for key, value in _fetch_optional_flow_fields().items():
        panel.setdefault(key, value)

    auto_fields = [field for field in REVIEW_FIELDS if panel.get(field) != "—"]
    manual_fields = [field for field in REVIEW_FIELDS if panel.get(field) == "—"]
    status = {
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "auto_fields": auto_fields,
        "manual_fields": manual_fields,
        "sources": sources,
    }

    if write:
        os.makedirs(DATA_DIR, exist_ok=True)
        with open(REVIEW_PANEL_FILE, "w", encoding="utf-8") as f:
            json.dump(panel, f, ensure_ascii=False, indent=2)
        with open(REVIEW_AUDIT_FILE, "w", encoding="utf-8") as f:
            f.write(f"生成时间：{status['generated_at']}\n")
            f.write(f"自动抓取字段：{'、'.join(auto_fields) if auto_fields else '无'}\n")
            f.write(f"仍需手动字段：{'、'.join(manual_fields) if manual_fields else '无'}\n")
            f.write("字段来源：\n")
            for field in auto_fields:
                f.write(f"- {field}: {sources.get(field, 'unknown')}\n")
    return panel, status


if __name__ == "__main__":
    panel, status = build_review_panel()
    print(json.dumps({"panel": panel, "status": status}, ensure_ascii=False, indent=2))
