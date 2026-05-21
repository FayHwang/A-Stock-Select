#!/usr/bin/env python3
"""Audit data coverage for the A-share stock selector.

Outputs:
  data/data_source_audit.txt
  data/data_source_audit.json
"""

import csv
import glob
import json
import os
from datetime import datetime


ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA_DIR = os.path.join(ROOT, "data")
TXT_OUT = os.path.join(DATA_DIR, "data_source_audit.txt")
JSON_OUT = os.path.join(DATA_DIR, "data_source_audit.json")

FIELD_GROUPS = {
    "基础信息": {
        "symbol": ["代码", "symbol"],
        "name": ["名称", "name"],
        "industry": ["industry", "行业"],
        "sector": ["sector", "板块"],
        "list_date": ["上市日期", "list_date"],
    },
    "行情技术": {
        "close": ["收盘价", "现价", "close"],
        "turnover": ["成交额亿", "成交额", "turnover"],
        "volume": ["成交量", "volume"],
        "turnover_rate": ["换手率%", "turnover_rate"],
        "pct_chg": ["涨跌幅%", "pct_chg"],
        "ma5": ["ma5", "MA5"],
        "ma20": ["ma20", "MA20"],
        "ma60": ["ma60", "MA60"],
        "macd": ["MACD状态", "macd"],
        "rsi": ["RSI14", "rsi"],
        "rps": ["_rps_pct", "RPS", "rps"],
    },
    "财务成长": {
        "revenue_growth": ["营收同比%", "revenue_growth"],
        "deducted_profit_growth": ["扣非净利润增速%", "deducted_profit_growth"],
        "roe": ["ROE%", "roe"],
        "gross_margin_change": ["毛利率变化%", "gross_margin_change"],
        "net_margin_change": ["净利率变化%", "net_margin_change"],
    },
    "财务质量": {
        "operating_cashflow_to_profit": ["经营现金流/净利润", "经营现金流健康", "operating_cashflow_to_profit"],
        "accounts_receivable_growth": ["应收账款增速%", "accounts_receivable_growth"],
        "inventory_growth": ["存货增速%", "inventory_growth"],
        "debt_to_asset": ["资产负债率%", "debt_to_asset"],
        "goodwill_risk": ["商誉风险", "goodwill_risk"],
    },
    "筹码风险": {
        "shareholder_count_change": ["股东户数环比%", "shareholder_count_change"],
        "chip_concentration": ["20日主力净流入万", "5日主力净流入万", "chip_concentration"],
        "dragon_tiger": ["近30日上榜次数", "dragon_tiger"],
        "institution_buy_sell": ["近5日机构净买入万", "institution_buy_sell"],
        "pledge_ratio": ["大股东质押率%", "pledge_ratio"],
        "reduction_risk": ["未来30日解禁%", "减持公告", "reduction_risk"],
    },
    "市场复盘": {
        "index_value": ["指数"],
        "index_pct_chg": ["涨幅"],
        "market_turnover": ["量能"],
        "up_count": ["红盘家数"],
        "down_count": ["绿盘家数"],
        "limit_up_count": ["涨停"],
        "limit_down_count": ["跌停"],
        "etf_flow": ["ETF"],
        "margin_balance": ["沪深北两融"],
        "southbound_flow": ["南向指数"],
        "main_theme": ["主流"],
        "secondary_theme": ["次主流"],
        "emotion": ["情绪"],
        "highest_board": ["最高板"],
    },
    "事件催化": {
        "announcement": ["公告", "announcement"],
        "order_event": ["订单验证", "order_event"],
        "policy_event": ["政策催化", "policy_event"],
        "price_increase": ["涨价催化", "price_increase"],
        "capacity_release": ["产能验证", "capacity_release"],
        "inquiry_letter": ["问询函", "inquiry_letter"],
        "reduction_announcement": ["减持公告", "reduction_announcement"],
    },
}

DIMENSIONS = {
    "产业空间评分": ["industry", "sector", "main_theme", "policy_event"],
    "公司唯一性评分": ["roe", "gross_margin_change", "net_margin_change", "debt_to_asset"],
    "业绩验证评分": ["revenue_growth", "deducted_profit_growth", "operating_cashflow_to_profit"],
    "筹码位置评分": ["shareholder_count_change", "chip_concentration", "dragon_tiger", "pledge_ratio"],
    "可拿住程度评分": ["ma20", "ma60", "macd", "rsi", "rps"],
}

TAG_FIELD_DEPENDENCIES = {
    "现金流健康": ["operating_cashflow_to_profit"],
    "现金流背离": ["operating_cashflow_to_profit"],
    "毛利率改善": ["gross_margin_change"],
    "毛利率承压": ["gross_margin_change"],
    "财报疑点": ["accounts_receivable_growth", "inventory_growth", "operating_cashflow_to_profit"],
    "商誉风险": ["goodwill_risk"],
    "减持风险": ["reduction_announcement"],
    "庄股嫌疑": ["chip_concentration", "shareholder_count_change"],
    "杀猪盘嫌疑": ["announcement"],
    "政策催化": ["policy_event"],
    "订单催化": ["order_event"],
    "产能释放": ["capacity_release"],
    "涨价催化": ["price_increase"],
}

TUSHARE_FIELDS = {
    "industry", "sector", "list_date", "gross_margin_change", "net_margin_change",
    "accounts_receivable_growth", "inventory_growth", "debt_to_asset", "goodwill_risk",
    "operating_cashflow_to_profit", "shareholder_count_change", "pledge_ratio",
    "reduction_announcement", "announcement", "policy_event", "order_event",
    "capacity_release", "price_increase", "inquiry_letter",
}

MISSING_TEXT = {"", "-", "—", "nan", "none", "null", "无数据", "待确认", "行业待补充", "待补充行业"}


def _latest_candidate_file():
    files = sorted(glob.glob(os.path.join(ROOT, "选股结果_*.csv")), key=os.path.getmtime, reverse=True)
    return files[0] if files else ""


def _read_csv(path):
    if not path:
        return []
    for enc in ("utf-8-sig", "utf-8", "gbk"):
        try:
            with open(path, "r", encoding=enc, newline="") as f:
                return list(csv.DictReader(f))
        except Exception:
            continue
    return []


def _read_review_panel():
    path = os.path.join(DATA_DIR, "review_panel.json")
    if not os.path.exists(path):
        return {}
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def _has_value(row, columns):
    for col in columns:
        val = row.get(col)
        if val is None:
            continue
        text = str(val).strip()
        if text.lower() not in MISSING_TEXT:
            return True
    return False


def _coverage(rows, columns):
    if not rows:
        return 0.0
    return round(sum(1 for row in rows if _has_value(row, columns)) / len(rows) * 100, 1)


def _flatten_fields():
    mapping = {}
    for group, fields in FIELD_GROUPS.items():
        for field, columns in fields.items():
            mapping[field] = {"group": group, "columns": columns}
    return mapping


def _with_review_rows(candidate_rows, review_panel):
    review_row = {key: value for key, value in review_panel.items()}
    return candidate_rows, [review_row] if review_row else []


def audit():
    os.makedirs(DATA_DIR, exist_ok=True)
    candidate_file = _latest_candidate_file()
    candidate_rows = _read_csv(candidate_file)
    review_panel = _read_review_panel()
    candidate_rows, review_rows = _with_review_rows(candidate_rows, review_panel)
    field_map = _flatten_fields()

    field_coverage = {}
    for field, meta in field_map.items():
        rows = review_rows if meta["group"] == "市场复盘" else candidate_rows
        field_coverage[field] = {
            "label": field,
            "group": meta["group"],
            "coverage": _coverage(rows, meta["columns"]),
            "columns": meta["columns"],
        }

    connected = [k for k, v in field_coverage.items() if v["coverage"] >= 90]
    partial = [k for k, v in field_coverage.items() if 0 < v["coverage"] < 90]
    missing = [k for k, v in field_coverage.items() if v["coverage"] == 0]
    dimension_coverage = {}
    conservative_fields = []
    for dim, fields in DIMENSIONS.items():
        vals = [field_coverage.get(f, {}).get("coverage", 0) for f in fields]
        dimension_coverage[dim] = round(sum(vals) / len(vals), 1) if vals else 0.0
        conservative_fields.extend([f for f in fields if field_coverage.get(f, {}).get("coverage", 0) == 0])

    paused_tags = []
    for tag, fields in TAG_FIELD_DEPENDENCIES.items():
        if any(field_coverage.get(f, {}).get("coverage", 0) == 0 for f in fields):
            paused_tags.append(tag)

    tushare_token_present = bool(os.getenv("TUSHARE_TOKEN") or os.getenv("TUSHARE_API_TOKEN"))
    tushare_blocked = sorted([f for f in missing if f in TUSHARE_FIELDS])
    mapping_issues = []
    if candidate_rows and field_coverage.get("industry", {}).get("coverage", 0) == 0:
        mapping_issues.append("industry/行业 字段未覆盖，需检查 stock_industry_map.csv 或原始字段映射。")
    if candidate_rows and field_coverage.get("sector", {}).get("coverage", 0) == 0:
        mapping_issues.append("sector/板块 字段缺失，当前行业展示不应回退为股票名称。")

    cache_issues = []
    latest_review_audit = os.path.join(DATA_DIR, "review_panel_audit.txt")
    if not os.path.exists(latest_review_audit):
        cache_issues.append("review_panel_audit.txt 不存在，复盘数据 provider 可能尚未运行。")
    if not candidate_file:
        cache_issues.append("未找到 选股结果_*.csv，无法审计当前候选池。")

    priority_sources = [
        "Tushare fina_indicator：补齐毛利率变化、净利率变化、ROE等财务指标。",
        "Tushare balancesheet：补齐应收、存货、资产负债率、商誉风险。",
        "Tushare cashflow：补齐经营现金流/净利润和自由现金流。",
        "Tushare stock_basic 或 akshare 行业：补齐行业、板块、上市日期。",
        "巨潮资讯/交易所公告：补齐减持、问询、订单、产能、政策催化。",
        "东方财富/龙虎榜/股东户数：补齐筹码与事件风险。",
    ]

    result = {
        "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "candidate_file": candidate_file,
        "candidate_count": len(candidate_rows),
        "connected_fields": connected,
        "partial_fields": partial,
        "missing_fields": missing,
        "field_coverage": field_coverage,
        "dimension_coverage": dimension_coverage,
        "conservative_neutral_fields": sorted(set(conservative_fields)),
        "paused_tags_due_to_missing_data": paused_tags,
        "tushare_token_present": tushare_token_present,
        "tushare_missing_fields": tushare_blocked,
        "mapping_issues": mapping_issues,
        "cache_issues": cache_issues,
        "priority_sources": priority_sources,
        "conclusion": "缺数据不等于差；缺失字段应进入待确认和保守中性分，不应直接触发风险标签。",
    }

    with open(JSON_OUT, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)

    with open(TXT_OUT, "w", encoding="utf-8") as f:
        f.write(f"生成时间：{result['generated_at']}\n")
        f.write(f"候选股数量：{len(candidate_rows)}\n")
        f.write(f"候选池文件：{candidate_file or '未找到'}\n\n")
        f.write("已接入字段：\n")
        f.write(("、".join(connected) if connected else "无") + "\n\n")
        f.write("部分接入字段：\n")
        f.write(("、".join(partial) if partial else "无") + "\n\n")
        f.write("缺失字段：\n")
        f.write(("、".join(missing) if missing else "无") + "\n\n")
        f.write("每个字段覆盖率：\n")
        for field, meta in field_coverage.items():
            f.write(f"- {meta['group']} / {field}: {meta['coverage']}%\n")
        f.write("\n每个评分维度的数据完整率：\n")
        for dim, pct in dimension_coverage.items():
            f.write(f"- {dim}: {pct}%\n")
        f.write("\n评分维度受影响字段：\n")
        for dim, fields in DIMENSIONS.items():
            missing_in_dim = [field for field in fields if field_coverage.get(field, {}).get("coverage", 0) == 0]
            f.write(f"- {dim}: {('、'.join(missing_in_dim) if missing_in_dim else '无')}\n")
        f.write("\n因缺失导致保守中性分字段：\n")
        f.write(("、".join(sorted(set(conservative_fields))) if conservative_fields else "无") + "\n")
        f.write("\n因缺数据暂停自动触发的标签：\n")
        f.write(("、".join(paused_tags) if paused_tags else "无") + "\n")
        f.write("\nTushare状态：\n")
        if tushare_token_present:
            f.write("Tushare token 已配置（未输出 token 内容）。\n")
        else:
            f.write("Tushare未配置，以下字段无法自动补齐：行业、财务指标、资产负债表、现金流量表、股东人数、质押、部分公告事件。\n")
        f.write("Tushare相关缺失字段：\n")
        f.write(("、".join(tushare_blocked) if tushare_blocked else "无") + "\n")
        f.write("\n字段映射问题：\n")
        f.write(("\n".join(mapping_issues) if mapping_issues else "未发现明显字段映射错误。") + "\n")
        f.write("\n本地缓存/产物问题：\n")
        f.write(("\n".join(cache_issues) if cache_issues else "未发现明显本地缓存缺失。") + "\n")
        f.write("\n推荐优先接入的数据源：\n")
        for item in priority_sources:
            f.write(f"- {item}\n")
        f.write("\n当前结论：\n")
        f.write(result["conclusion"] + "\n")
    return result


if __name__ == "__main__":
    data = audit()
    print(json.dumps({
        "generated_at": data["generated_at"],
        "candidate_count": data["candidate_count"],
        "connected_count": len(data["connected_fields"]),
        "missing_count": len(data["missing_fields"]),
        "txt": TXT_OUT,
        "json": JSON_OUT,
    }, ensure_ascii=False, indent=2))
