#!/usr/bin/env python3
"""
风控模块 v3.1 — 刺客仓仓位纪律增强
"""
import os, json
from datetime import date, timedelta, datetime

_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
TRADE_LOG = os.path.join(_SCRIPT_DIR, "trade_log.json")

def load_trade_log():
    if not os.path.exists(TRADE_LOG): return []
    with open(TRADE_LOG,"r",encoding="utf-8") as f:
        return json.load(f)

def check_assassin_consecutive_losses(log=None):
    """只检查刺客仓的连续亏损"""
    if log is None: log = load_trade_log()
    assassin_trades = [t for t in log if t.get("pool")=="刺客仓"]
    if len(assassin_trades) < 2:
        return 0, False  # (连续亏损笔数, 是否停止开仓)
    last_n = []
    for t in reversed(assassin_trades):
        last_n.append(t)
        if len(last_n) >= 3: break
    consecutive = 0
    for t in last_n:
        if t.get("pnl",0) < 0: consecutive += 1
        else: break
    halt = consecutive >= 3
    return consecutive, halt

def assassin_position_size(short_composite, consecutive_losses):
    """
    刺客仓单票仓位计算
    默认3%，综合≥85提至8%，连亏2笔减半，上限10%
    """
    base = 3.0
    if short_composite >= 85:
        base = 8.0
    if consecutive_losses >= 2:
        base = base / 2
    return min(base, 10.0)

def speculation_phase(zt_perf, above_ma60, zha_ban_rate):
    if zt_perf > 3 and above_ma60 and zha_ban_rate < 30:
        return "沸腾"
    elif zt_perf < 0 or zha_ban_rate > 45:
        return "低迷"
    return "正常"

def position_limits(phase, assassin_halted):
    limits = {
        "沸腾": {"核心仓":50,"卫星仓":35,"刺客仓":20,"总仓位":90},
        "正常": {"核心仓":40,"卫星仓":25,"刺客仓":10,"总仓位":70},
        "低迷": {"核心仓":30,"卫星仓":15,"刺客仓":0,"总仓位":40},
    }
    lim = limits.get(phase, limits["正常"])
    if assassin_halted:
        lim["刺客仓"] = 0
        lim["总仓位"] = min(lim["总仓位"], lim["核心仓"]+lim["卫星仓"])
    return lim

def generate_risk_report(selection_result):
    df = selection_result.get("df")
    zt_perf = selection_result.get("zt_perf", 0)
    zha_ban_rate = selection_result.get("zha_ban_rate", 0)
    above_ma60 = selection_result.get("above_ma60", True)
    cat_counts = selection_result.get("cat_counts", {})
    main_sectors = selection_result.get("main_sectors", [])

    log = load_trade_log()
    cons_loss, halted = check_assassin_consecutive_losses(log)
    phase = speculation_phase(zt_perf, above_ma60, zha_ban_rate)
    limits = position_limits(phase, halted)

    report = f"""
{'='*60}
  风控简报 v3.1  {date.today().strftime("%Y-%m-%d")}
{'='*60}

【市场投机环境】
  昨日涨停表现: {zt_perf:+.2f}%
  炸板率: {zha_ban_rate:.1f}%
  上证MA60: {'多头' if above_ma60 else '空头'}
  投机周期: {phase}
  主线板块: {', '.join(s['板块名'] for s in main_sectors) if main_sectors else '无'}

【刺客仓账户状态】
  刺客仓连续亏损: {cons_loss} 笔
  刺客仓状态: {'🔴 停止开仓' if halted else '🟢 正常'}

【仓位上限】
  核心成长仓: {limits['核心仓']}%
  趋势卫星仓: {limits['卫星仓']}%
  短线刺客仓: {limits['刺客仓']}%
  当日总仓位: {limits['总仓位']}%

【选股统计】
  核心仓: {cat_counts.get('核心仓',0)} 只
  卫星仓: {cat_counts.get('卫星仓',0)} 只
  刺客仓: {cat_counts.get('刺客仓',0)} 只
  观察池: {cat_counts.get('观察',0)} 只

【操作纪律·刺客仓】
  单票默认3%，综合≥85提至8%，上限10%
  连亏2笔：下一笔仓位减半
  连亏3笔：刺客仓停止开仓，复盘3天
  放量滞涨/板块退潮/高位暴量 → 减仓或退出
{'='*60}
"""
    return report

def save_risk_report(report, directory=None):
    path = os.path.join(directory or _SCRIPT_DIR, f"风控简报_{date.today().strftime('%Y%m%d')}.txt")
    with open(path,"w",encoding="utf-8") as f:
        f.write(report)
    return path