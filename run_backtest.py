#!/usr/bin/env python3
"""
选股系统增强回测  v2.0
======================
- 5 / 10 / 20 交易日实际涨跌（tdxpy K线定位）
- 分三仓统计胜率、平均收益、最大回撤
- 输出 backtest_report.csv（累积，每次追加/更新）
- 财务数据按公告日对齐（eval_date 参数）
"""

import sys, io, os, glob, time, warnings, threading
import urllib.request
import requests
import pandas as pd
import numpy as np
from datetime import date, datetime, timedelta
from concurrent.futures import ThreadPoolExecutor, as_completed

if sys.platform == "win32":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace", line_buffering=True)
    else:
        sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace", line_buffering=True)
warnings.filterwarnings("ignore")

_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
UA = "Mozilla/5.0"
TDX_SERVER = "110.41.147.114"
TDX_PORT   = 7709
MAX_WORKERS = 8
REPORT_CSV = os.path.join(_SCRIPT_DIR, "backtest_report.csv")
TODAY = date.today().strftime("%Y-%m-%d")

TIERS = ["核心仓", "卫星仓", "刺客仓", "观察"]
HOLD_DAYS = [5, 10, 20]


# ──────────────────────────────────────────────────────────────
# 工具
# ──────────────────────────────────────────────────────────────
def _f(v, d=0.0):
    try: return float(v) if v not in (None, "-", "", "nan") else d
    except: return d


def _pfx(code: str) -> str:
    return f"sh{code}" if code.startswith(("6", "9")) else f"sz{code}"


def _market(code: str) -> int:
    return 1 if code.startswith(("6", "9")) else 0


def _bar_date(bar) -> str:
    """从 tdxpy bar 中提取日期字符串 YYYY-MM-DD"""
    dt = bar.get("datetime", "")
    if dt:
        return str(dt)[:10]
    return ""


# ──────────────────────────────────────────────────────────────
# tdxpy 连接（线程本地）
# ──────────────────────────────────────────────────────────────
_local = threading.local()

def _get_tdx():
    if not hasattr(_local, "api") or _local.api is None:
        from tdxpy.hq import TdxHq_API
        api = TdxHq_API(raise_exception=False)
        for _ in range(3):
            try:
                api.connect(TDX_SERVER, TDX_PORT, time_out=10)
                break
            except:
                time.sleep(2)
        _local.api = api
    return _local.api


# ──────────────────────────────────────────────────────────────
# 历史 K 线收益率
# ──────────────────────────────────────────────────────────────
def fetch_kline_returns(code: str, pick_date: str,
                        n_ahead_list=(5, 10, 20)) -> dict:
    """
    用 tdxpy 获取日线，定位 pick_date 对应 bar，
    取其后 N 个交易日收盘价，计算相对涨跌幅 %。
    返回 {5: pct|None, 10: pct|None, 20: pct|None, "entry": price|None}
    """
    result = {n: None for n in n_ahead_list}
    result["entry"] = None
    try:
        api = _get_tdx()
        mkt = _market(code)
        # 抓 80 根日线（覆盖约 3 个月，足够 pick_date±20 天）
        bars = api.get_security_bars(9, mkt, code, 0, 80)
        if not bars or len(bars) < 5:
            return result
        # 建立日期→close 映射
        date_to_close = {}
        date_list = []
        for b in bars:
            d = _bar_date(b)
            if d:
                date_to_close[d] = _f(b.get("close", 0))
                date_list.append(d)
        date_list.sort()
        if pick_date not in date_to_close:
            # pick_date 可能是周末/节假日，找最近的下一个交易日
            later = [d for d in date_list if d >= pick_date]
            if not later:
                return result
            pick_date = later[0]
        pick_idx = date_list.index(pick_date)
        entry_price = date_to_close[pick_date]
        if entry_price <= 0:
            return result
        result["entry"] = entry_price
        for n in n_ahead_list:
            exit_idx = pick_idx + n
            if exit_idx < len(date_list):
                exit_price = date_to_close[date_list[exit_idx]]
                if exit_price > 0:
                    result[n] = round((exit_price - entry_price) / entry_price * 100, 2)
    except Exception:
        pass
    return result


def batch_kline_returns(records: list) -> dict:
    """
    并行获取多支股票多周期收益。
    records: [(code, pick_date), ...]
    返回 {(code, pick_date): {5:.., 10:.., 20:.., "entry":..}}
    """
    out = {}
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as ex:
        fmap = {ex.submit(fetch_kline_returns, code, pdate): (code, pdate)
                for code, pdate in records}
        done = 0
        for fut in as_completed(fmap):
            key = fmap[fut]
            try:
                out[key] = fut.result()
            except:
                out[key] = {n: None for n in HOLD_DAYS}
                out[key]["entry"] = None
            done += 1
            if done % 20 == 0:
                print(f"  K线进度 {done}/{len(records)}")
    return out


# ──────────────────────────────────────────────────────────────
# 加载历史选股 CSV
# ──────────────────────────────────────────────────────────────
def load_all_picks() -> pd.DataFrame:
    pattern = os.path.join(_SCRIPT_DIR, "选股结果_*.csv")
    files = sorted(glob.glob(pattern))
    if not files:
        return pd.DataFrame()
    dfs = []
    for fp in files:
        date_str = os.path.basename(fp).replace("选股结果_", "").replace(".csv", "")
        # 只保留 YYYY-MM-DD 格式（排除含时间戳的重试文件）
        if len(date_str) != 10:
            continue
        try:
            df = pd.read_csv(fp, encoding="utf-8-sig", dtype={"代码": str})
            df["代码"] = df["代码"].str.zfill(6)
            df["_pick_date"] = date_str
            dfs.append(df)
        except Exception as e:
            print(f"  [WARN] 无法读取 {os.path.basename(fp)}: {e}")
    return pd.concat(dfs, ignore_index=True) if dfs else pd.DataFrame()


# ──────────────────────────────────────────────────────────────
# 加载/更新累积报告
# ──────────────────────────────────────────────────────────────
def load_report() -> pd.DataFrame:
    if os.path.exists(REPORT_CSV):
        try:
            return pd.read_csv(REPORT_CSV, encoding="utf-8-sig", dtype={"代码": str})
        except:
            pass
    return pd.DataFrame()


def merge_report(old: pd.DataFrame, new_rows: pd.DataFrame) -> pd.DataFrame:
    """合并旧报告与新行，以 (代码, _pick_date) 为主键去重，新数据优先"""
    if old.empty:
        return new_rows
    combined = pd.concat([old, new_rows], ignore_index=True)
    combined = combined.drop_duplicates(subset=["代码", "_pick_date"], keep="last")
    return combined.reset_index(drop=True)


# ──────────────────────────────────────────────────────────────
# 统计计算
# ──────────────────────────────────────────────────────────────
def max_drawdown(series) -> float:
    """序列最大回撤（相对于前期峰值）"""
    s = pd.Series(series).dropna()
    if s.empty:
        return 0.0
    peak = s.cummax()
    dd = (s - peak)
    return round(float(dd.min()), 2)


def tier_stats(df: pd.DataFrame, hold_col: str) -> dict:
    """对单个持仓周期计算各仓位统计"""
    stats = {}
    valid = df[df[hold_col].notna()].copy()
    for tier in TIERS:
        grp = valid[valid["仓位类型"] == tier]
        if grp.empty:
            stats[tier] = None
            continue
        ret = grp[hold_col].astype(float)
        win = (ret > 0).sum()
        mdd = max_drawdown(ret.tolist())
        stats[tier] = {
            "count":    len(grp),
            "win_rate": round(win / len(grp) * 100, 1),
            "avg_ret":  round(ret.mean(), 2),
            "max_ret":  round(ret.max(), 2),
            "min_ret":  round(ret.min(), 2),
            "mdd":      mdd,
        }
    return stats


# ──────────────────────────────────────────────────────────────
# 打印统计表
# ──────────────────────────────────────────────────────────────
def print_tier_stats(all_stats: dict):
    print()
    print(f"{'仓位':<6}  {'周期':>4}  {'样本':>4}  {'胜率':>7}  {'均收益':>8}  "
          f"{'最大盈':>8}  {'最大亏':>8}  {'最大回撤':>8}")
    print("-" * 68)
    for hold in HOLD_DAYS:
        col = f"收益_{hold}d%"
        stats = all_stats.get(col, {})
        for tier in TIERS:
            s = stats.get(tier)
            if s is None:
                continue
            print(f"{tier:<6}  {hold:>3}d  {s['count']:>4}  "
                  f"{s['win_rate']:>6.1f}%  {s['avg_ret']:>+8.2f}%  "
                  f"{s['max_ret']:>+8.2f}%  {s['min_ret']:>+8.2f}%  "
                  f"{s['mdd']:>+8.2f}%")
    print()


def print_top_picks(df: pd.DataFrame, hold_col: str, n: int = 10):
    valid = df[df[hold_col].notna()].copy()
    if valid.empty:
        return
    valid[hold_col] = valid[hold_col].astype(float)
    print(f"\n  --- Top{n} 最佳 ({hold_col}) ---")
    cols = ["_pick_date", "代码", "名称", "仓位类型", "综合评分", hold_col]
    cols = [c for c in cols if c in valid.columns]
    top = valid.nlargest(n, hold_col)[cols]
    for _, r in top.iterrows():
        sc = f"{_f(r.get('综合评分')):.0f}" if "综合评分" in r.index else "--"
        ret = _f(r[hold_col])
        sign = "▲" if ret >= 0 else "▼"
        print(f"    {r.get('_pick_date',''):<12} {str(r.get('代码','')):<8} "
              f"{str(r.get('名称',''))[:8]:<10} [{r.get('仓位类型','')}]  "
              f"评分:{sc}  {sign}{abs(ret):.2f}%")


# ──────────────────────────────────────────────────────────────
# 主回测流程
# ──────────────────────────────────────────────────────────────
def run_backtest(update_kline: bool = True):
    print()
    print("=" * 70)
    print(f"  选股系统增强回测   {TODAY}   v2.0")
    print("=" * 70)

    # 1. 加载历史选股
    print("\n[DATA] 加载历史选股结果...")
    all_picks = load_all_picks()
    if all_picks.empty:
        print("[ERROR] 未找到选股结果文件，请先运行 stock_selector.py")
        return
    dates = sorted(all_picks["_pick_date"].unique())
    print(f"  共 {len(dates)} 个选股日：{', '.join(dates)}")
    print(f"  总记录数: {len(all_picks)}")

    # 只保留有效仓位（排除剔除）
    if "仓位类型" in all_picks.columns:
        valid_picks = all_picks[all_picks["仓位类型"].isin(TIERS)].copy()
    else:
        valid_picks = all_picks.copy()
        valid_picks["仓位类型"] = "观察"
    print(f"  有效候选（非剔除）: {len(valid_picks)} 条")

    # 2. 加载旧报告
    old_report = load_report()
    print(f"\n[DATA] 旧回测报告: {len(old_report)} 条")

    # 3. 判断哪些记录需要更新 K 线（持仓期已过且尚无数据）
    if update_kline and not valid_picks.empty:
        # 只对有足够历史数据的记录拉取 K 线（pick_date + 20 交易日 ≈ 28 自然日）
        cutoff = (datetime.today() - timedelta(days=28)).strftime("%Y-%m-%d")
        need_update = valid_picks[valid_picks["_pick_date"] <= cutoff].copy()

        # 若旧报告中已有完整数据，跳过
        if not old_report.empty and "收益_20d%" in old_report.columns:
            have_keys = set(
                zip(old_report["代码"].astype(str),
                    old_report["_pick_date"].astype(str))
            ) - set(
                zip(old_report[old_report["收益_20d%"].isna()]["代码"].astype(str),
                    old_report[old_report["收益_20d%"].isna()]["_pick_date"].astype(str))
            )
            mask = need_update.apply(
                lambda r: (str(r["代码"]), str(r["_pick_date"])) not in have_keys, axis=1
            )
            need_update = need_update[mask]

        if need_update.empty:
            print("[DATA] 无需更新 K 线数据（已全部完成或持仓期未到）")
            new_rows = pd.DataFrame()
        else:
            print(f"\n[NET] 拉取 {len(need_update)} 条历史 K 线（多周期收益）...")
            pairs = list(zip(need_update["代码"], need_update["_pick_date"]))
            kline_data = batch_kline_returns(pairs)
            print(f"  K 线获取完成")

            # 填入收益列
            for col in [f"收益_{n}d%" for n in HOLD_DAYS]:
                need_update[col] = None
            need_update["K线入场价"] = None

            for _, row in need_update.iterrows():
                key = (row["代码"], row["_pick_date"])
                rd = kline_data.get(key, {})
                idx = row.name
                need_update.at[idx, "K线入场价"] = rd.get("entry")
                for n in HOLD_DAYS:
                    need_update.at[idx, f"收益_{n}d%"] = rd.get(n)

            new_rows = need_update.copy()
    else:
        new_rows = pd.DataFrame()

    # 4. 也把今日选股的当前价格（无历史区间的近期选股）用腾讯拉一次
    recent_cutoff = (datetime.today() - timedelta(days=27)).strftime("%Y-%m-%d")
    recent_picks = valid_picks[valid_picks["_pick_date"] > recent_cutoff].copy()
    if not recent_picks.empty:
        print(f"\n[NET] 拉取 {len(recent_picks)} 只近期选股最新价格...")
        codes = recent_picks["代码"].unique().tolist()
        cur_prices = _fetch_tencent_prices(codes)
        recent_picks["当前价"] = recent_picks["代码"].map(cur_prices)
        recent_picks["浮动盈亏%"] = None
        buy_col = "现价" if "现价" in recent_picks.columns else None
        if buy_col:
            recent_picks["_buy"] = pd.to_numeric(recent_picks[buy_col], errors="coerce")
            mask = recent_picks["当前价"].notna() & recent_picks["_buy"].notna() & (recent_picks["_buy"] > 0)
            recent_picks.loc[mask, "浮动盈亏%"] = (
                (recent_picks.loc[mask, "当前价"] - recent_picks.loc[mask, "_buy"])
                / recent_picks.loc[mask, "_buy"] * 100
            ).round(2)
        print(f"  获取到价格: {recent_picks['当前价'].notna().sum()} 只")

        print(f"\n  --- 近期选股浮动盈亏（{recent_cutoff} 后）---")
        print(f"  {'日期':<12} {'代码':<8} {'名称':<10} {'仓位':<6} "
              f"{'买入':>7} {'现价':>7} {'浮动':>8}")
        print("  " + "-" * 58)
        for _, r in recent_picks.sort_values(["_pick_date", "仓位类型"]).iterrows():
            buy = _f(r.get(buy_col, 0)) if buy_col else 0
            cur = _f(r.get("当前价", 0))
            fl = r.get("浮动盈亏%")
            fl_s = f"{_f(fl):+.2f}%" if fl is not None and pd.notna(fl) else "  —   "
            sign = "▲" if fl is not None and _f(fl) >= 0 else "▼"
            if fl is not None and pd.notna(fl):
                fl_s = f"{sign}{abs(_f(fl)):.2f}%"
            print(f"  {r.get('_pick_date',''):<12} {str(r.get('代码','')):<8} "
                  f"{str(r.get('名称',''))[:8]:<10} {str(r.get('仓位类型',''))[:4]:<6} "
                  f"{buy:>7.2f} {cur:>7.2f} {fl_s:>8}")

    # 5. 合并报告
    all_for_report = new_rows if not new_rows.empty else pd.DataFrame()
    if not all_for_report.empty:
        report = merge_report(old_report, all_for_report)
        try:
            report.to_csv(REPORT_CSV, index=False, encoding="utf-8-sig")
            print(f"\n[FILE] 回测报告已更新: {REPORT_CSV}  ({len(report)} 条)")
        except Exception as e:
            print(f"[WARN] 保存报告失败: {e}")
    else:
        report = old_report
        if not report.empty:
            print(f"\n[DATA] 使用现有报告: {len(report)} 条记录")

    # 6. 统计分析
    if report.empty:
        print("\n[INFO] 回测报告为空，请等待选股后 4 周再运行以获取完整数据。")
        _print_summary_empty()
        return

    ret_cols = {f"收益_{n}d%": n for n in HOLD_DAYS if f"收益_{n}d%" in report.columns}
    if not ret_cols:
        print("\n[INFO] 报告中尚无多周期收益数据（持仓期未到）。")
        return

    for col in ret_cols:
        report[col] = pd.to_numeric(report[col], errors="coerce")

    print()
    print("=" * 70)
    print(f"  多周期收益统计（共 {len(report)} 条历史记录）")
    print("=" * 70)

    all_stats = {}
    for col in ret_cols:
        all_stats[col] = tier_stats(report, col)

    print_tier_stats(all_stats)

    # 7. 整体表现
    print("=" * 70)
    print("  整体表现（所有仓位合并）")
    print("=" * 70)
    for col, n in ret_cols.items():
        valid = report[col].dropna()
        if valid.empty:
            continue
        win = (valid > 0).sum()
        print(f"\n  {n}日持有  样本:{len(valid):4d}  "
              f"胜率:{win/len(valid)*100:.1f}%  "
              f"均收益:{valid.mean():+.2f}%  "
              f"最大盈:{valid.max():+.2f}%  最大亏:{valid.min():+.2f}%")
        if "综合评分" in report.columns:
            score = pd.to_numeric(report.loc[valid.index, "综合评分"], errors="coerce")
            corr = score.corr(valid)
            if pd.notna(corr):
                print(f"  评分↔{n}日收益相关性: {corr:.3f}")

    # 8. 各周期 Top 盈/亏
    for col, n in ret_cols.items():
        print_top_picks(report, col, n=5)

    # 9. 按选股日期汇总
    print(f"\n{'=' * 70}")
    print("  按选股日期汇总")
    print("=" * 70)
    first_col = list(ret_cols.keys())[0]
    for pdate, grp in report.groupby("_pick_date"):
        valid = grp[first_col].dropna()
        n_cols = {col: grp[col].dropna() for col in ret_cols}
        avg_parts = []
        for col, n in ret_cols.items():
            v = n_cols[col]
            if not v.empty:
                avg_parts.append(f"{n}d:{v.mean():+.2f}%")
        tier_cnt = grp["仓位类型"].value_counts().to_dict() if "仓位类型" in grp.columns else {}
        tier_s = " ".join(f"{k}×{v}" for k, v in tier_cnt.items() if k in TIERS)
        print(f"  {pdate}  {len(grp):2d}只  {tier_s:<20}  " + "  ".join(avg_parts))

    print(f"\n[DONE] 回测完成  {TODAY}")
    print(f"[FILE] {REPORT_CSV}")


# ──────────────────────────────────────────────────────────────
# 腾讯财经批量拉取最新价（用于近期浮动盈亏）
# ──────────────────────────────────────────────────────────────
def _fetch_tencent_prices(codes: list) -> dict:
    prices, batch = {}, 80
    for i in range(0, len(codes), batch):
        chunk = codes[i:i+batch]
        url = "https://qt.gtimg.cn/q=" + ",".join(_pfx(c) for c in chunk)
        try:
            req = urllib.request.Request(url, headers={"User-Agent": UA})
            raw = urllib.request.urlopen(req, timeout=15).read().decode("gbk")
        except:
            continue
        for line in raw.strip().split(";"):
            line = line.strip()
            if not line or "=" not in line or '"' not in line:
                continue
            try:
                key = line.split("=")[0].split("_")[-1]
                vals = line.split('"')[1].split("~")
                if len(vals) < 4:
                    continue
                code = key[2:]
                p = _f(vals[3])
                if p > 0:
                    prices[code] = p
            except:
                pass
        time.sleep(0.05)
    return prices


def _print_summary_empty():
    print()
    print("  回测说明：")
    print("  - 每次运行 stock_selector.py 会生成一份 选股结果_YYYY-MM-DD.csv")
    print("  - 选股后 5/10/20 个交易日，运行本脚本将自动计算实际涨跌幅")
    print("  - 结果累积保存到 backtest_report.csv，供长期胜率分析")


# ──────────────────────────────────────────────────────────────
# 入口
# ──────────────────────────────────────────────────────────────
if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description="选股系统增强回测")
    parser.add_argument("--no-update", action="store_true",
                        help="不拉取新的 K 线数据，仅展示现有报告统计")
    args = parser.parse_args()
    run_backtest(update_kline=not args.no_update)
