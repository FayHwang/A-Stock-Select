#!/usr/bin/env python3
"""Probe Tushare Pro capabilities without printing or persisting the token.

The script reads only ``TUSHARE_TOKEN`` from the process environment.  It writes
sanitized status reports to ``data/tushare_capability.txt`` and
``data/tushare_capability.json``.
"""

from __future__ import annotations

import json
import os
import socket
from datetime import date, timedelta
from pathlib import Path
from typing import Any, Callable


ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = ROOT / "data"
TXT_OUT = DATA_DIR / "tushare_capability.txt"
JSON_OUT = DATA_DIR / "tushare_capability.json"

TEST_CODE = "000001.SZ"

FIELD_COVERAGE = {
    "daily": ["open", "high", "low", "close", "volume", "amount", "pct_chg", "trade_date"],
    "pro_bar": ["open", "high", "low", "close", "ma5(derived)", "ma20(derived)", "ma60(derived)"],
    "stock_basic": ["industry", "sector/market", "list_date", "market", "exchange", "name", "ts_code"],
    "fina_indicator": ["revenue_growth", "deducted_profit_growth", "roe", "gross_margin", "net_margin", "ocf_to_profit", "debt_to_asset"],
    "fina_indicator_vip": ["revenue_growth", "deducted_profit_growth", "roe", "gross_margin", "net_margin", "ocf_to_profit", "debt_to_asset"],
    "balancesheet": ["accounts_receivable_growth", "inventory_growth", "debt_to_asset", "goodwill_risk", "total_assets", "total_liab"],
    "balancesheet_vip": ["accounts_receivable_growth", "inventory_growth", "debt_to_asset", "goodwill_risk", "total_assets", "total_liab"],
    "cashflow": ["operating_cashflow_to_profit", "free_cashflow", "n_cashflow_act"],
    "cashflow_vip": ["operating_cashflow_to_profit", "free_cashflow", "n_cashflow_act"],
    "stk_factor_pro": ["ma5", "ma20", "ma60", "macd", "rsi", "turnover_rate", "volume_ratio"],
    "cyq_chips": ["chip_concentration", "chip_pressure", "profit_pressure"],
    "report_rc": ["earnings_forecast", "forecast_revenue", "forecast_net_profit", "forecast_eps", "forecast_roe", "forecast_pe", "report_rating"],
    "broker_recommend": ["broker_gold_stock", "institution_attention"],
    "margin": ["margin_change"],
    "margin_detail": ["margin_change"],
    "top_list": ["dragon_tiger", "institution_buy_sell"],
    "moneyflow": ["moneyflow_signal"],
    "pledge_stat": ["pledge_ratio"],
    "stk_holdernumber": ["shareholder_count_change"],
    "index_daily": ["index trend", "market environment"],
}

FIELD_LIMIT_NOTES = {
    "需要10000积分以上或更高权限实测确认": [
        "stk_factor_pro",
        "cyq_chips",
        "fina_indicator_vip",
        "balancesheet_vip",
        "cashflow_vip",
        "部分 report_rc / broker_recommend 字段",
    ],
    "不能直接依赖Tushare": [
        "产业唯一性",
        "卖水人/铲子股",
        "核心客户认证壁垒",
        "订单真实性",
        "产能释放节奏",
        "核心逻辑是否证伪",
    ],
}


def _date_window(days: int = 20) -> tuple[str, str]:
    end = date.today()
    start = end - timedelta(days=days)
    return start.strftime("%Y%m%d"), end.strftime("%Y%m%d")


def _status_from_error(exc: Exception) -> str:
    text = str(exc).lower()
    if isinstance(exc, (socket.timeout, TimeoutError, ConnectionError)):
        return "网络异常"
    if any(k in text for k in ("permission", "权限", "积分", "抱歉", "没有访问", "not allowed", "forbidden")):
        return "权限不足"
    if any(k in text for k in ("parameter", "param", "参数", "必需", "不能为空", "invalid")):
        return "参数异常"
    if any(k in text for k in ("network", "timeout", "timed out", "connection", "ssl", "dns", "http")):
        return "网络异常"
    if any(k in text for k in ("has no attribute", "not found", "不存在", "no api")):
        return "接口不存在或SDK版本不支持"
    return "参数异常"


def _row_count(value: Any) -> int:
    try:
        return int(len(value))
    except Exception:
        return 0


def _probe(name: str, fn: Callable[[], Any], token_present: bool) -> dict[str, Any]:
    if not token_present:
        return {
            "api": name,
            "status": "未配置token",
            "rows": 0,
            "fields_can_fill": FIELD_COVERAGE.get(name, []),
            "error": "",
        }
    try:
        data = fn()
        cols = []
        try:
            cols = [str(c) for c in getattr(data, "columns", [])]
        except Exception:
            cols = []
        return {
            "api": name,
            "status": "可用",
            "rows": _row_count(data),
            "columns": cols[:50],
            "fields_can_fill": FIELD_COVERAGE.get(name, []),
            "error": "",
        }
    except AttributeError as exc:
        return {
            "api": name,
            "status": "接口不存在或SDK版本不支持",
            "rows": 0,
            "fields_can_fill": FIELD_COVERAGE.get(name, []),
            "error": str(exc)[:300],
        }
    except Exception as exc:
        return {
            "api": name,
            "status": _status_from_error(exc),
            "rows": 0,
            "fields_can_fill": FIELD_COVERAGE.get(name, []),
            "error": str(exc)[:300],
        }


def main() -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    token = os.getenv("TUSHARE_TOKEN", "").strip()
    token_present = bool(token)

    ts = None
    pro = None
    sdk_error = ""
    if token_present:
        try:
            import tushare as ts  # type: ignore

            ts.set_token(token)
            pro = ts.pro_api()
        except Exception as exc:
            sdk_error = str(exc)[:300]

    start, end = _date_window()
    month = end[:6]

    probes: dict[str, Callable[[], Any]] = {}
    if pro is not None and ts is not None:
        probes = {
            "daily": lambda: pro.daily(ts_code=TEST_CODE, start_date=start, end_date=end),
            "pro_bar": lambda: ts.pro_bar(ts_code=TEST_CODE, start_date=start, end_date=end, adj="qfq"),
            "stock_basic": lambda: pro.stock_basic(ts_code=TEST_CODE, fields="ts_code,symbol,name,area,industry,market,exchange,list_date"),
            "fina_indicator": lambda: pro.fina_indicator(ts_code=TEST_CODE, limit=1),
            "fina_indicator_vip": lambda: pro.fina_indicator_vip(ts_code=TEST_CODE, limit=1),
            "balancesheet": lambda: pro.balancesheet(ts_code=TEST_CODE, limit=1),
            "balancesheet_vip": lambda: pro.balancesheet_vip(ts_code=TEST_CODE, limit=1),
            "cashflow": lambda: pro.cashflow(ts_code=TEST_CODE, limit=1),
            "cashflow_vip": lambda: pro.cashflow_vip(ts_code=TEST_CODE, limit=1),
            "stk_factor_pro": lambda: pro.stk_factor_pro(ts_code=TEST_CODE, start_date=start, end_date=end, limit=5),
            "cyq_chips": lambda: pro.cyq_chips(ts_code=TEST_CODE, start_date=start, end_date=end, limit=5),
            "report_rc": lambda: pro.report_rc(ts_code=TEST_CODE, start_date=start, end_date=end, limit=5),
            "broker_recommend": lambda: pro.broker_recommend(month=month, limit=5),
            "margin": lambda: pro.margin(start_date=start, end_date=end),
            "margin_detail": lambda: pro.margin_detail(ts_code=TEST_CODE, start_date=start, end_date=end),
            "top_list": lambda: pro.top_list(trade_date=end, limit=5),
            "moneyflow": lambda: pro.moneyflow(ts_code=TEST_CODE, start_date=start, end_date=end),
            "pledge_stat": lambda: pro.pledge_stat(ts_code=TEST_CODE),
            "stk_holdernumber": lambda: pro.stk_holdernumber(ts_code=TEST_CODE, limit=5),
            "index_daily": lambda: pro.index_daily(ts_code="000001.SH", start_date=start, end_date=end),
        }

    ordered = [
        "daily",
        "pro_bar",
        "stock_basic",
        "fina_indicator",
        "fina_indicator_vip",
        "balancesheet",
        "balancesheet_vip",
        "cashflow",
        "cashflow_vip",
        "stk_factor_pro",
        "cyq_chips",
        "report_rc",
        "broker_recommend",
        "margin",
        "margin_detail",
        "top_list",
        "moneyflow",
        "pledge_stat",
        "stk_holdernumber",
        "index_daily",
    ]
    results = []
    for name in ordered:
        if sdk_error and token_present:
            item = {
                "api": name,
                "status": "网络异常" if "network" in sdk_error.lower() else "参数异常",
                "rows": 0,
                "fields_can_fill": FIELD_COVERAGE.get(name, []),
                "error": sdk_error,
            }
        else:
            item = _probe(name, probes.get(name, lambda: None), token_present)
        results.append(item)

    available = [r["api"] for r in results if r["status"] == "可用"]
    unavailable = [r["api"] for r in results if r["status"] != "可用"]
    connected_fields = sorted({f for r in results if r["status"] == "可用" for f in r.get("fields_can_fill", [])})
    missing_fields = sorted({f for r in results if r["status"] != "可用" for f in r.get("fields_can_fill", [])})

    payload = {
        "generated_at": date.today().isoformat(),
        "token_configured": token_present,
        "token_policy": "read_from_environment_only; token_not_printed; token_not_persisted",
        "assumed_points": 8000,
        "results": results,
        "available_interfaces": available,
        "unavailable_interfaces": unavailable,
        "connected_fields_by_tushare": connected_fields,
        "still_missing_or_unconfirmed_fields": missing_fields,
        "field_limit_notes": FIELD_LIMIT_NOTES,
    }
    JSON_OUT.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    lines = [
        "Tushare 8000积分接口实测结果",
        f"生成日期: {payload['generated_at']}",
        f"token是否配置: {'是' if token_present else '否'}",
        "",
        "当前8000积分实测可用接口:",
        "、".join(available) if available else "无",
        "",
        "当前不可用接口:",
        "、".join(unavailable) if unavailable else "无",
        "",
        "接口明细:",
    ]
    for item in results:
        fields = "、".join(item.get("fields_can_fill") or [])
        err = item.get("error") or ""
        lines.append(f"- {item['api']}: {item['status']}；行数={item.get('rows', 0)}；可补字段={fields}")
        if err:
            lines.append(f"  错误摘要: {err}")
    lines.extend(
        [
            "",
            "已经可由Tushare补齐/校验的字段:",
            "、".join(connected_fields) if connected_fields else "无",
            "",
            "仍缺失或需要继续确认的字段:",
            "、".join(missing_fields) if missing_fields else "无",
            "",
            "可能需要10000积分以上或更高权限的字段/接口:",
            "、".join(FIELD_LIMIT_NOTES["需要10000积分以上或更高权限实测确认"]),
            "",
            "不能依赖Tushare直接解决、需人工或代理计算的字段:",
            "、".join(FIELD_LIMIT_NOTES["不能直接依赖Tushare"]),
            "",
            "字段接入说明:",
            "已接入字段以主程序运行后的 data_source_audit.json 为准；本报告只记录接口实测能力。",
        ]
    )
    TXT_OUT.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(json.dumps({"txt": str(TXT_OUT), "json": str(JSON_OUT), "available_count": len(available), "unavailable_count": len(unavailable)}, ensure_ascii=False))


if __name__ == "__main__":
    main()
