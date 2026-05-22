"""Local A-share factor tags inspired by UZI-Skill research screens.

The module records the source as ``uzi_factor`` internally, but all display
labels are local Chinese strategy labels. It does not run any UZI workflow.
"""

from math import isnan


TAG_SOURCE = "uzi_factor"

POSITION_AND_LEVEL_TAGS = {
    "刺客仓", "卫星仓", "核心仓", "观察仓", "观察", "剔除", "风险剔除",
    "短线趋势股", "趋势成长股", "核心成长股", "备选观察",
}

NO_DISPLAY_TAGS = {"", "无策略触发", "无明显风险", "普通量能"}

LOCAL_TAG_MAP = {
    "旗形整理": "高紧旗形",
    "金叉放量": "均线多头",
    "错杀低吸": "趋势回踩",
    "筹码风险": "高位筹码松动",
    "定增利好": "产能释放",
    "分散": "",
}

TECH_TAGS = {
    "海龟突破", "RPS强势", "均线多头", "放量突破", "缩量整理", "趋势回踩",
    "量价强势", "量价背离", "波动收敛", "高位钝化", "超买警戒", "超跌修复",
    "高紧旗形", "涨停洗盘",
}

CATALYST_TAGS = {
    "财报催化", "政策催化", "订单催化", "产能释放", "涨价催化", "逻辑未证伪",
}


def _num(row, key, default=None):
    try:
        value = row.get(key, default)
        if value in (None, "", "-", "nan", "None"):
            return default
        value = float(value)
        if isnan(value):
            return default
        return value
    except Exception:
        return default


def _text(row, key):
    value = row.get(key, "")
    if value is None:
        return ""
    return str(value).strip()


def _split_tags(value):
    if value is None:
        return []
    text = str(value)
    for sep in ("；", ";", "|", "，", ","):
        text = text.replace(sep, "+")
    return [part.strip() for part in text.split("+") if part.strip()]


def _add(target, label):
    label = LOCAL_TAG_MAP.get(str(label).strip(), str(label).strip())
    if label in NO_DISPLAY_TAGS or label in POSITION_AND_LEVEL_TAGS:
        return
    if label not in target:
        target.append(label)


def _has_all(*values):
    return all(value is not None for value in values)


def _chip_risk_triggered(row):
    ret20 = _num(row, "近20日涨幅%")
    vol_ratio = _num(row, "量比_K", _num(row, "量比"))
    chg = _num(row, "涨跌幅%")
    turnover = _num(row, "换手率%")
    ma20_pct = _num(row, "距MA20%")
    high = _num(row, "最高")
    open_ = _num(row, "开盘")
    close = _num(row, "收盘价", _num(row, "现价"))

    if _has_all(ret20, vol_ratio, chg) and ret20 > 30 and vol_ratio > 2 and chg <= 0.5:
        return True
    if _has_all(ret20, vol_ratio, turnover) and ret20 > 25 and turnover > 18 and vol_ratio > 1.8:
        return True
    if _has_all(ma20_pct, vol_ratio, chg) and ma20_pct < -3 and vol_ratio > 1.8 and chg < -2:
        return True
    if _has_all(ret20, high, open_, close, vol_ratio):
        upper_shadow = high > max(open_, close) * 1.045
        if ret20 > 25 and vol_ratio > 1.5 and upper_shadow:
            return True
    return False


def generate_factor_tags(row):
    """Return local strategy/risk labels for one stock row.

    Missing data is treated as unknown, not as a risk trigger.
    """
    strategy_tags = []
    risk_tags = []
    unknown_tags = []

    for label in _split_tags(_text(row, "策略信号")):
        mapped = LOCAL_TAG_MAP.get(label, label)
        if label == "分散" and not mapped:
            unknown_tags.append("分散")
            continue
        if mapped in TECH_TAGS or mapped in CATALYST_TAGS:
            _add(strategy_tags, mapped)

    phase = _text(row, "量能阶段")
    if phase in ("平台突破量", "主升加速量"):
        _add(strategy_tags, "放量突破")
    elif phase == "缩量回踩":
        _add(strategy_tags, "趋势回踩")
        _add(strategy_tags, "缩量整理")

    if bool(row.get("_above_ma20", False)) and bool(row.get("_ma20_up", False)):
        _add(strategy_tags, "均线多头")
    if bool(row.get("_ma_all_bull", False)) and _num(row, "量比_K", _num(row, "量比")) is not None and _num(row, "量比_K", _num(row, "量比")) >= 1.3:
        _add(strategy_tags, "量价强势")

    pe = _num(row, "市盈率")
    pb = _num(row, "市净率")
    revenue = _num(row, "营收同比%")
    kxf = _num(row, "扣非净利润增速%")
    roe = _num(row, "ROE%")
    gross_delta = _num(row, "毛利率变化%")
    net_margin_delta = _num(row, "净利率变化%")
    ocf_to_profit = _num(row, "经营现金流/净利润")
    debt_ratio = _num(row, "资产负债率%")

    if _has_all(pe, pb):
        if pe > 100 or pb > 12:
            _add(risk_tags, "估值透支")
        elif pe > 60 or pb > 8:
            _add(risk_tags, "估值偏贵")
        elif pe < 30 and pb < 3:
            _add(strategy_tags, "估值安全垫")
        if _has_all(revenue) and pe < 20 and pb < 2 and revenue >= 0:
            _add(strategy_tags, "低估修复")
    elif _has_all(pe) and pe > 80:
        _add(risk_tags, "安全边际不足")

    if _has_all(revenue, kxf):
        if revenue >= 30 and kxf >= 30:
            _add(strategy_tags, "成长加速")
        if kxf >= revenue + 10 and kxf >= 25:
            _add(strategy_tags, "利润弹性")
        if kxf >= 15:
            _add(strategy_tags, "扣非改善")
        if revenue < 0 or kxf < -10:
            _add(risk_tags, "成长失速")
    if _has_all(revenue) and revenue >= 20:
        _add(strategy_tags, "营收放量")
    if _has_all(revenue, kxf) and 0 <= revenue < 10 and kxf >= 30:
        _add(strategy_tags, "业绩拐点")

    if _has_all(roe, kxf):
        if roe >= 15 and kxf >= 15:
            _add(strategy_tags, "盈利质量良好")
            _add(strategy_tags, "ROE改善")
        elif roe < 5 or kxf < 0:
            _add(risk_tags, "盈利质量存疑")
    if _has_all(roe) and roe < 5:
        _add(risk_tags, "ROE承压")

    cash_flow = _text(row, "经营现金流健康")
    if ocf_to_profit is not None:
        if ocf_to_profit >= 0.8:
            _add(strategy_tags, "现金流健康")
        elif ocf_to_profit < 0.3:
            _add(risk_tags, "现金流背离")
    elif cash_flow and cash_flow not in ("无数据", "nan", "None"):
        if any(word in cash_flow for word in ("健康", "良好", "充足")):
            _add(strategy_tags, "现金流健康")
        elif any(word in cash_flow for word in ("危险", "背离", "恶化")):
            _add(risk_tags, "现金流背离")

    if gross_delta is not None:
        if gross_delta > 1:
            _add(strategy_tags, "毛利率改善")
        elif gross_delta < -1:
            _add(risk_tags, "毛利率承压")
    if net_margin_delta is not None:
        if net_margin_delta > 1:
            _add(strategy_tags, "净利率改善")
        elif net_margin_delta < -1:
            _add(risk_tags, "费用压力")

    if debt_ratio is not None:
        if debt_ratio >= 70:
            _add(risk_tags, "负债承压")
        elif debt_ratio <= 45:
            _add(strategy_tags, "资产结构健康")
    accounts = _num(row, "accounts_receiv")
    inventories = _num(row, "inventories")
    total_assets = _num(row, "total_assets")
    if _has_all(accounts, total_assets) and total_assets > 0 and accounts / total_assets > 0.25:
        _add(risk_tags, "应收压力")
    if _has_all(inventories, total_assets) and total_assets > 0 and inventories / total_assets > 0.25:
        _add(risk_tags, "存货压力")

    ret20 = _num(row, "近20日涨幅%")
    rsi = _num(row, "RSI14", _num(row, "_rsi14"))
    vol_ratio = _num(row, "量比_K", _num(row, "量比"))
    chg = _num(row, "涨跌幅%")
    amount = _num(row, "成交额亿")
    turnover = _num(row, "换手率%")

    if _chip_risk_triggered(row):
        _add(risk_tags, "高位筹码松动")
    if _has_all(ret20, rsi, vol_ratio) and ret20 > 35 and rsi > 75 and vol_ratio > 1.8:
        _add(risk_tags, "高位钝化")
    if _has_all(ret20, vol_ratio, chg) and ret20 > 30 and vol_ratio > 2 and chg <= 0:
        _add(risk_tags, "获利盘压力")
    if _has_all(amount) and amount < 1:
        _add(risk_tags, "流动性陷阱")
    elif _has_all(turnover, amount) and turnover < 0.5 and amount < 2:
        _add(risk_tags, "流动性陷阱")

    lockup = _num(row, "未来30日解禁%")

    goodwill = _text(row, "商誉风险")
    goodwill_value = _num(row, "goodwill")
    assets_value = _num(row, "total_assets")
    if _has_all(goodwill_value, assets_value) and assets_value > 0 and goodwill_value / assets_value > 0.1:
        _add(risk_tags, "商誉风险")
    elif goodwill and goodwill not in ("无数据", "nan", "None", "0"):
        _add(risk_tags, "商誉风险")

    holder_change = _num(row, "股东户数环比%", _num(row, "shareholder_count_change"))
    if holder_change is not None:
        if holder_change <= -3:
            _add(strategy_tags, "股东户数下降")
            _add(strategy_tags, "筹码集中")
        elif holder_change > 3:
            _add(risk_tags, "股东户数上升")
            _add(risk_tags, "筹码分散")
    chip_concentration = _num(row, "chip_concentration")
    if chip_concentration is not None:
        if chip_concentration > 0.02:
            _add(strategy_tags, "低位筹码锁定")
        elif chip_concentration < -0.01:
            _add(risk_tags, "筹码分散")
    profit_pressure = _num(row, "profit_pressure")
    if profit_pressure is not None and profit_pressure > 0.8:
        _add(risk_tags, "获利盘压力")
    pledge = _num(row, "大股东质押率%", _num(row, "pledge_ratio"))
    if pledge is not None and pledge > 50:
        _add(risk_tags, "质押风险")

    moneyflow = _num(row, "moneyflow_signal")
    if moneyflow is not None:
        if moneyflow > 0:
            _add(strategy_tags, "资金净流入")
        elif moneyflow < 0:
            _add(risk_tags, "资金流出")
    margin_change = _num(row, "margin_change")
    if margin_change is not None:
        if margin_change > 0:
            _add(strategy_tags, "融资买入增强")
        elif margin_change < 0:
            _add(risk_tags, "融资拥挤")
    inst = _num(row, "institution_buy_sell", _num(row, "近5日机构净买入万"))
    if inst is not None:
        if inst > 0:
            _add(strategy_tags, "机构净买")
        elif inst < 0:
            _add(risk_tags, "机构净卖")
    top_count = _num(row, "近30日上榜次数")
    if top_count is not None and top_count > 0:
        _add(strategy_tags, "榜单异动")

    forecast_profit = _num(row, "forecast_net_profit", _num(row, "forecast_eps"))
    if forecast_profit is not None:
        if forecast_profit > 0:
            _add(strategy_tags, "盈利预测上修")
            _add(strategy_tags, "机构预期改善")
        elif forecast_profit < 0:
            _add(risk_tags, "盈利预测下修")
            _add(risk_tags, "机构预期分歧")

    source_map = {tag: TAG_SOURCE for tag in strategy_tags + risk_tags}
    return {
        "strategy_tags": strategy_tags,
        "risk_tags": risk_tags,
        "source": source_map,
        "unknown_tags": unknown_tags,
    }
