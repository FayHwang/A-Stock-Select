#!/usr/bin/env python3
"""Generate structured tag definitions for the stock selector."""

from __future__ import annotations

import json
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "data" / "tag_definitions.json"

PALETTE_TYPE = {
    "技术量价标签": "技术信号",
    "成长标签": "成长信号",
    "质量标签": "质量信号",
    "资产负债标签": "资产负债信号",
    "筹码标签": "筹码信号",
    "资金行为标签": "资金行为信号",
    "机构预期标签": "机构预期信号",
}

GROUPS = {
    "技术量价标签": [
        ("海龟突破", "加分", 4, "筹码位置", "收盘价突破近20日高点并有成交额确认。", "close/high/amount"),
        ("RPS强势", "加分", 5, "筹码位置", "横向相对强度处于市场前列。", "_rps_pct/_rps_high"),
        ("均线多头", "加分", 3, "可拿住程度", "MA20向上且价格位于关键均线之上。", "ma20/ma60/_ma20_up"),
        ("放量突破", "加分", 3, "筹码位置", "价格突破同时量比放大。", "volume_ratio/pct_chg"),
        ("缩量整理", "加分", 1, "可拿住程度", "趋势内缩量回踩，抛压暂不强。", "volume_ratio/pct_chg"),
        ("趋势回踩", "中性", 1, "可拿住程度", "趋势股回踩关键均线附近。", "ma20/close"),
        ("量价强势", "加分", 3, "筹码位置", "价格与成交活跃度同步增强。", "pct_chg/volume_ratio/amount"),
        ("量价背离", "减分", -2, "筹码位置", "放量但价格表现弱，承接需要复核。", "pct_chg/volume_ratio"),
        ("波动收敛", "中性", 1, "可拿住程度", "短期振幅收窄，等待方向选择。", "high/low/close"),
        ("高位钝化", "风险提示", -2, "筹码位置", "涨幅较大后RSI或量能过热。", "ret20/rsi/volume_ratio"),
        ("超买警戒", "风险提示", -2, "可拿住程度", "RSI明显偏高，追高性价比下降。", "RSI14"),
        ("超跌修复", "中性", 1, "筹码位置", "短期超跌后出现修复信号。", "RSI14/pct_chg"),
    ],
    "成长标签": [
        ("营收放量", "加分", 3, "业绩验证", "收入端增速较快，需求或产能释放已有体现。", "营收同比%"),
        ("利润弹性", "加分", 3, "业绩验证", "利润增速明显快于收入，经营杠杆改善。", "营收同比%/扣非净利润增速%"),
        ("成长加速", "加分", 4, "业绩验证", "收入和扣非利润同步较快增长。", "营收同比%/扣非净利润增速%"),
        ("成长失速", "减分", -4, "业绩验证", "收入或扣非利润明显转弱。", "营收同比%/扣非净利润增速%"),
        ("业绩拐点", "加分", 3, "业绩验证", "低位收入或利润出现改善迹象。", "营收同比%/扣非净利润增速%"),
        ("扣非改善", "加分", 3, "业绩验证", "扣非利润增长改善，质量优于单看净利润。", "扣非净利润增速%"),
        ("ROE改善", "加分", 2, "业绩验证", "ROE达到较好水平或随利润改善。", "ROE%"),
        ("ROE承压", "减分", -2, "业绩验证", "ROE偏低，盈利效率不足。", "ROE%"),
    ],
    "质量标签": [
        ("现金流健康", "加分", 3, "可拿住程度", "经营现金流对利润有支撑。", "经营现金流/净利润"),
        ("现金流背离", "减分", -4, "业绩验证", "利润与经营现金流背离。", "经营现金流/净利润"),
        ("盈利质量良好", "加分", 3, "业绩验证", "ROE和扣非利润共同支持盈利质量。", "ROE%/扣非净利润增速%"),
        ("盈利质量存疑", "减分", -3, "业绩验证", "ROE或扣非利润表现偏弱。", "ROE%/扣非净利润增速%"),
        ("毛利率改善", "加分", 2, "业绩验证", "毛利率环比或同比改善。", "毛利率变化%"),
        ("毛利率承压", "减分", -2, "业绩验证", "毛利率下滑，价格或成本压力需要复核。", "毛利率变化%"),
        ("净利率改善", "加分", 2, "业绩验证", "净利率改善，费用或产品结构改善。", "净利率变化%"),
        ("费用压力", "减分", -2, "业绩验证", "净利率承压，费用或价格压力需复核。", "净利率变化%"),
    ],
    "资产负债标签": [
        ("应收压力", "风险提示", -2, "业绩验证", "应收账款占资产比例偏高。", "accounts_receiv/total_assets"),
        ("存货压力", "风险提示", -2, "业绩验证", "存货占资产比例偏高。", "inventories/total_assets"),
        ("负债承压", "风险提示", -3, "可拿住程度", "资产负债率偏高。", "资产负债率%"),
        ("商誉风险", "风险提示", -3, "可拿住程度", "商誉占比偏高或存在商誉风险字段。", "goodwill/total_assets"),
        ("资产结构健康", "加分", 2, "可拿住程度", "负债率较低或资产结构较稳。", "资产负债率%"),
        ("营运效率改善", "加分", 2, "业绩验证", "应收、存货或现金周转改善。", "accounts_receiv/inventories/cashflow"),
        ("报表疑点", "风险提示", -4, "业绩验证", "多个财务质量字段共同异常。", "cashflow/balancesheet/fina_indicator"),
    ],
    "筹码标签": [
        ("筹码集中", "加分", 3, "筹码位置", "股东户数下降或筹码集中代理改善。", "cyq_chips/stk_holdernumber"),
        ("筹码分散", "风险提示", -3, "筹码位置", "股东户数增加或筹码集中代理转弱。", "cyq_chips/stk_holdernumber"),
        ("低位筹码锁定", "加分", 3, "筹码位置", "筹码集中度支持低位锁定。", "cyq_chips"),
        ("高位筹码松动", "风险提示", -3, "筹码位置", "高位放量、股东扩散或上影线提示筹码松动。", "ret20/volume_ratio/holdernumber"),
        ("套牢盘压力", "风险提示", -2, "筹码位置", "上方筹码或成本压力较大。", "cyq_chips"),
        ("获利盘压力", "风险提示", -2, "筹码位置", "获利盘比例较高或高位放量滞涨。", "cyq_chips/volume_ratio"),
        ("筹码上移", "中性", 1, "筹码位置", "筹码成本随价格上移，需要观察承接。", "cyq_chips"),
        ("质押风险", "风险提示", -3, "筹码位置", "大股东质押比例偏高。", "pledge_stat"),
        ("股东户数下降", "加分", 2, "筹码位置", "股东户数下降，筹码趋于集中。", "stk_holdernumber"),
        ("股东户数上升", "风险提示", -2, "筹码位置", "股东户数上升，筹码趋于分散。", "stk_holdernumber"),
    ],
    "资金行为标签": [
        ("融资买入增强", "加分", 2, "筹码位置", "融资买入或融资余额增加。", "margin/margin_detail"),
        ("融资拥挤", "风险提示", -2, "筹码位置", "融资扩张过快或转弱，交易拥挤。", "margin/margin_detail"),
        ("资金净流入", "加分", 2, "筹码位置", "主力或资金流字段净流入。", "moneyflow"),
        ("资金流出", "风险提示", -2, "筹码位置", "资金流字段净流出。", "moneyflow"),
        ("游资介入", "中性", 1, "筹码位置", "龙虎榜或短线资金活跃。", "top_list"),
        ("机构净买", "加分", 3, "筹码位置", "龙虎榜或机构席位净买入。", "top_list"),
        ("机构净卖", "风险提示", -3, "筹码位置", "龙虎榜或机构席位净卖出。", "top_list"),
        ("榜单异动", "中性", 1, "筹码位置", "近期龙虎榜上榜，需要复核席位质量。", "top_list"),
    ],
    "机构预期标签": [
        ("盈利预测上修", "加分", 2, "可拿住程度", "盈利预测或机构预期改善。", "report_rc"),
        ("盈利预测下修", "风险提示", -2, "可拿住程度", "盈利预测下修或预期走弱。", "report_rc"),
        ("机构预期改善", "加分", 2, "可拿住程度", "机构预测、评级或关注度改善。", "report_rc/broker_recommend"),
        ("机构预期分歧", "风险提示", -2, "可拿住程度", "机构预期分歧或下修。", "report_rc/broker_recommend"),
        ("券商金股", "加分", 2, "公司唯一性", "券商推荐或金股池覆盖。", "broker_recommend"),
        ("一致预期偏满", "风险提示", -2, "可拿住程度", "估值或预期兑现压力偏高。", "report_rc/valuation"),
        ("盈利兑现压力", "风险提示", -2, "可拿住程度", "预期较满但业绩兑现需验证。", "report_rc/fina_indicator"),
    ],
}


def missing_policy(effect: str) -> str:
    if effect in {"风险提示", "减分"}:
        return "缺少真实数据时不触发该风险标签，不直接扣分，相关评分项按字段权重50%中性处理。"
    return "缺少真实数据时不触发该加分标签，相关评分项按字段权重50%中性处理并标记待确认。"


def main() -> None:
    definitions = {}
    for category, items in GROUPS.items():
        for name, effect, score_impact, dimension, explanation, data_required in items:
            definitions[name] = {
                "name": name,
                "category": category,
                "type": PALETTE_TYPE[category],
                "effect": effect,
                "score_impact": score_impact,
                "dimension": dimension,
                "explanation": explanation,
                "trigger_condition": f"由 {data_required} 满足系统阈值后触发。",
                "position_impact": "提升对应仓位优先级。" if score_impact > 0 else ("降低仓位优先级或要求复核。" if score_impact < 0 else "仅作观察提示，不直接决定仓位。"),
                "data_required": [part.strip() for part in data_required.split("/")],
                "missing_data_policy": missing_policy(effect),
            }
    definitions["分散"] = {
        "name": "分散",
        "category": "待定义",
        "type": "数据缺失 / 待确认",
        "effect": "隐藏",
        "score_impact": 0,
        "dimension": "待确认",
        "explanation": "历史页面曾出现的裸标签，来源不明确时不展示。",
        "trigger_condition": "未知来源不得触发展示。",
        "position_impact": "无。",
        "data_required": [],
        "missing_data_policy": "无法判断来源时写入 unknown_tag，不在页面展示。",
    }
    OUT.write_text(json.dumps(definitions, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"wrote {OUT} ({len(definitions)} tags)")


if __name__ == "__main__":
    main()
