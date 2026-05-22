#!/usr/bin/env python3
"""
A股三层分级选股系统 v3.1 Final — 智能荐股版
=============================================
- 数据：AKShare + 东财 + tdxpy
- 输出：CSV + 白色主题HTML报告（雷达图/AI点评/体温计/风控简报）
- 使用：python stock_selector_v3.1_final.py  （盘后运行）
"""

import sys, io, os, time, math, json, csv, threading, warnings, requests, urllib.request
import pandas as pd
import numpy as np
from datetime import date, datetime, timedelta
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed
from html import escape

from uzi_factor_tags import generate_factor_tags

# ---------- 环境修复 ----------
if sys.platform == "win32":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    else:
        sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")
warnings.filterwarnings("ignore")

# ---------- 全局配置 ----------
TODAY = date.today().strftime("%Y-%m-%d")
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(SCRIPT_DIR, "data")
OUTPUT_CSV = os.path.join(SCRIPT_DIR, f"选股结果_{TODAY}.csv")
HTML_REPORT = os.path.join(SCRIPT_DIR, f"选股报告_{TODAY}.html")
OUTPUT_XLSX = os.path.join(SCRIPT_DIR, f"选股看板_{TODAY}.xlsx")
TRADE_LOG = os.path.join(SCRIPT_DIR, "trade_log.json")
PRIVATE_PLACEMENT_CACHE = os.path.join(SCRIPT_DIR, "private_placement_cache.json")
INDUSTRY_MAP_FILE = os.path.join(SCRIPT_DIR, "industry_map.json")
STOCK_INDUSTRY_MAP_FILE = os.path.join(DATA_DIR, "stock_industry_map.csv")
REVIEW_PANEL_FILE = os.path.join(DATA_DIR, "review_panel.json")
TAG_DEFINITION_FILE = os.path.join(DATA_DIR, "tag_definitions.json")
MANUAL_ALPHA_TAGS_FILE = os.path.join(DATA_DIR, "manual_alpha_tags.csv")

MIN_MCAP = 10          # 最小总市值（亿）
MAX_WORKERS = int(os.getenv("STOCK_SELECTOR_MAX_WORKERS", "12"))
PRE_N = int(os.getenv("STOCK_SELECTOR_PRE_N", "9999"))           # 初筛数量（默认全量进入趋势计算）
CHIP_N = int(os.getenv("STOCK_SELECTOR_CHIP_N", "1200"))          # 进入筹码计算的数量
BARS_N = 90            # K线根数
TOP_PER_SECTION = int(os.getenv("STOCK_SELECTOR_TOP_PER_SECTION", "5"))    # 每个仓位显示数量

# 外部数据源
TDX_SERVER, TDX_PORT = "110.41.147.114", 7709
DATACENTER = "https://datacenter-web.eastmoney.com/api/data/v1/get"
UA = "Mozilla/5.0"

PRIORITY_KW = [
    "算力","智算","GPU","大模型","芯片","半导体","存储","集成电路",
    "机器人","人形","减速器","谐波","执行器","电力","电网","特高压",
    "变压器","开关柜","新材料","碳纤维","钛","碳化硅","氮化镓",
    "铜","稀土","锂","钴","镍","光伏","储能","核电",
]

# ---------- 工具函数 ----------
def _f(v, default=0.0):
    try: return float(v) if v not in (None, "-", "", "nan") else default
    except: return default

def _clamp(v, lo, hi): return max(lo, min(hi, v))

def rating_color(score, thresholds=[80,60,40,20], labels=["优秀","良好","一般","警惕","危险"],
                 colors=["#27ae60","#2980b9","#f39c12","#e67e22","#e74c3c"]):
    for i, t in enumerate(thresholds):
        if score >= t:
            return labels[i], colors[i]
    return labels[-1], colors[-1]

MISSING_TEXT = {"", "-", "nan", "none", "null", "无数据", "待更新", "待补充", "待补充行业", "行业待补充"}

DATA_AUDIT_FIELDS = [
    {"name": "行业", "cols": ["industry", "行业"], "dimension": "产业空间", "source": "原始industry字段/stock_industry_map.csv/akshare", "external": "akshare行业、东财行业、申万行业"},
    {"name": "收盘价", "cols": ["收盘价", "现价"], "dimension": "行情基础", "source": "腾讯行情", "external": ""},
    {"name": "营收增速", "cols": ["营收同比%"], "dimension": "业绩验证", "source": "东财财务", "external": ""},
    {"name": "扣非净利润增速", "cols": ["扣非净利润增速%"], "dimension": "业绩验证", "source": "东财财务", "external": ""},
    {"name": "ROE", "cols": ["ROE%"], "dimension": "公司质量", "source": "东财财务", "external": ""},
    {"name": "毛利率变化", "cols": ["毛利率变化%"], "dimension": "公司质量", "source": "未接入", "external": "财务三表/利润表"},
    {"name": "经营现金流/净利润", "cols": ["经营现金流健康", "经营现金流/净利润"], "dimension": "公司质量", "source": "未完整接入", "external": "现金流量表"},
    {"name": "应收账款增速", "cols": ["应收账款增速%"], "dimension": "公司质量", "source": "未接入", "external": "资产负债表"},
    {"name": "存货增速", "cols": ["存货增速%"], "dimension": "公司质量", "source": "未接入", "external": "资产负债表"},
    {"name": "资产负债率", "cols": ["资产负债率%"], "dimension": "风险控制", "source": "未接入", "external": "资产负债表"},
    {"name": "商誉风险", "cols": ["商誉风险"], "dimension": "风险控制", "source": "未接入", "external": "资产负债表商誉/净资产"},
    {"name": "大股东质押风险", "cols": ["大股东质押率%"], "dimension": "风险控制", "source": "东财质押", "external": ""},
    {"name": "减持风险", "cols": ["减持公告", "未来30日解禁%"], "dimension": "风险控制", "source": "东财解禁/未接减持公告", "external": "交易所公告/巨潮资讯"},
    {"name": "股东人数变化", "cols": ["股东户数环比%"], "dimension": "筹码结构", "source": "东财股东户数", "external": ""},
    {"name": "筹码集中度", "cols": ["20日主力净流入万", "5日主力净流入万"], "dimension": "筹码结构", "source": "东财资金流", "external": "股东人数/筹码集中度"},
    {"name": "板块强度", "cols": ["板块强度"], "dimension": "产业空间", "source": "未接入", "external": "申万/同花顺板块行情"},
    {"name": "板块涨停家数", "cols": ["板块涨停家数"], "dimension": "短线情绪", "source": "未接入", "external": "涨停池行业归因"},
    {"name": "是否主线", "cols": ["是否主线"], "dimension": "短线情绪", "source": "未接入", "external": "题材主线库"},
    {"name": "海外映射", "cols": ["海外映射"], "dimension": "催化验证", "source": "未接入", "external": "海外同行/产业链映射"},
    {"name": "政策催化", "cols": ["政策催化"], "dimension": "催化验证", "source": "未接入", "external": "政策事件库"},
    {"name": "订单/产能/客户验证", "cols": ["订单验证", "产能验证", "客户验证"], "dimension": "催化验证", "source": "未接入", "external": "公告/研报/客户订单"},
]

SCORING_DIMENSIONS = {
    "产业空间": ["行业", "营收增速", "板块强度", "是否主线"],
    "公司质量": ["ROE", "毛利率变化", "经营现金流/净利润", "应收账款增速", "存货增速", "资产负债率"],
    "业绩验证": ["营收增速", "扣非净利润增速", "ROE"],
    "筹码结构": ["股东人数变化", "筹码集中度"],
    "催化验证": ["政策催化", "订单/产能/客户验证", "海外映射"],
}

AUTO_SCORE_FIELD_NAMES = {"行业", "收盘价", "营收增速", "扣非净利润增速", "ROE", "大股东质押风险", "股东人数变化", "筹码集中度"}

ADDITIONAL_DATA_AUDIT_FIELDS = [
    {"name": "上市日期", "cols": ["list_date"], "dimension": "产业空间", "source": "Tushare stock_basic", "external": ""},
    {"name": "市场板块", "cols": ["market_name", "sector", "exchange"], "dimension": "产业空间", "source": "Tushare stock_basic", "external": ""},
    {"name": "毛利率", "cols": ["毛利率%"], "dimension": "业绩验证", "source": "Tushare fina_indicator_vip/fina_indicator", "external": ""},
    {"name": "净利率", "cols": ["净利率%"], "dimension": "业绩验证", "source": "Tushare fina_indicator_vip/fina_indicator", "external": ""},
    {"name": "经营现金流/净利润", "cols": ["经营现金流/净利润"], "dimension": "业绩验证", "source": "Tushare fina_indicator/cashflow", "external": ""},
    {"name": "总资产", "cols": ["total_assets"], "dimension": "公司质量", "source": "Tushare balancesheet_vip/balancesheet", "external": ""},
    {"name": "总负债", "cols": ["total_liab"], "dimension": "公司质量", "source": "Tushare balancesheet_vip/balancesheet", "external": ""},
    {"name": "应收账款", "cols": ["accounts_receiv"], "dimension": "公司质量", "source": "Tushare balancesheet_vip/balancesheet", "external": ""},
    {"name": "存货", "cols": ["inventories"], "dimension": "公司质量", "source": "Tushare balancesheet_vip/balancesheet", "external": ""},
    {"name": "商誉", "cols": ["goodwill"], "dimension": "公司质量", "source": "Tushare balancesheet_vip/balancesheet", "external": ""},
    {"name": "经营现金流净额", "cols": ["n_cashflow_act"], "dimension": "公司质量", "source": "Tushare cashflow_vip/cashflow", "external": ""},
    {"name": "自由现金流", "cols": ["free_cashflow"], "dimension": "公司质量", "source": "Tushare cashflow_vip/cashflow", "external": ""},
    {"name": "筹码集中代理", "cols": ["chip_concentration"], "dimension": "筹码位置", "source": "Tushare cyq_chips", "external": ""},
    {"name": "获利盘压力", "cols": ["profit_pressure"], "dimension": "筹码位置", "source": "Tushare cyq_chips", "external": ""},
    {"name": "资金流", "cols": ["moneyflow_signal"], "dimension": "筹码位置", "source": "Tushare moneyflow", "external": ""},
    {"name": "融资变化", "cols": ["margin_change"], "dimension": "筹码位置", "source": "Tushare margin_detail", "external": ""},
    {"name": "机构买卖", "cols": ["institution_buy_sell", "近5日机构净买入万"], "dimension": "筹码位置", "source": "Tushare top_list/东财龙虎榜", "external": ""},
    {"name": "人工产业空间", "cols": ["产业空间标签"], "dimension": "产业空间", "source": "data/manual_alpha_tags.csv", "external": "人工维护"},
    {"name": "人工唯一性", "cols": ["唯一性标签", "卖水人标签", "铲子股标签", "关键材料标签", "关键设备标签", "资源矿权标签", "核心工艺标签"], "dimension": "公司唯一性", "source": "data/manual_alpha_tags.csv", "external": "人工维护"},
    {"name": "人工订单验证", "cols": ["订单验证", "产能释放", "核心客户"], "dimension": "可拿住程度", "source": "data/manual_alpha_tags.csv", "external": "人工维护"},
]

_existing_audit_names = {item["name"] for item in DATA_AUDIT_FIELDS}
DATA_AUDIT_FIELDS.extend([item for item in ADDITIONAL_DATA_AUDIT_FIELDS if item["name"] not in _existing_audit_names])

SCORING_DIMENSIONS = {
    "产业空间": ["行业", "市场板块", "营收增速", "人工产业空间"],
    "公司唯一性": ["人工唯一性", "毛利率", "机构买卖"],
    "业绩验证": ["营收增速", "扣非净利润增速", "ROE", "毛利率", "净利率", "经营现金流/净利润"],
    "筹码位置": ["筹码集中代理", "股东人数变化", "大股东质押风险", "资金流", "机构买卖"],
    "可拿住程度": ["趋势技术", "业绩验证", "经营现金流/净利润", "人工订单验证"],
}


def _is_missing_value(value):
    if value is None:
        return True
    try:
        if pd.isna(value):
            return True
    except Exception:
        pass
    text = str(value).strip()
    if text.lower() in MISSING_TEXT:
        return True
    return False


def _has_any_value(row, cols):
    for col in cols:
        if col in row and not _is_missing_value(row.get(col)):
            if col in ("industry", "行业") and not _valid_industry(row.get(col), row.get("名称", "")):
                continue
            return True
    return False


def _valid_industry(industry, name=""):
    text = str(industry or "").strip()
    if text.lower() in MISSING_TEXT:
        return False
    if name and text == str(name).strip():
        return False
    if text in {"-", "无", "其他"}:
        return False
    return True


def _safe_join(items, sep="；"):
    return sep.join(str(x) for x in items if str(x).strip())


def load_tag_definitions():
    try:
        with open(TAG_DEFINITION_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except Exception as e:
        print(f"  [WARN] 标签解释配置读取失败: {e}")
        return {}


TAG_EXPLANATIONS = load_tag_definitions()

TAG_TYPE_STYLES = {
    "技术信号": ("#E8F3FF", "#2563EB", "#BFDBFE"),
    "成长信号": ("#EAFBF1", "#16A34A", "#BBF7D0"),
    "质量信号": ("#E6FFFB", "#0891B2", "#A5F3FC"),
    "估值信号": ("#F3E8FF", "#7C3AED", "#DDD6FE"),
    "价值信号": ("#F3E8FF", "#7C3AED", "#DDD6FE"),
    "资产负债信号": ("#FEF9C3", "#A16207", "#FDE68A"),
    "筹码信号": ("#FFE4E6", "#BE123C", "#FDA4AF"),
    "资金行为信号": ("#ECFDF5", "#047857", "#A7F3D0"),
    "机构预期信号": ("#F5F3FF", "#6D28D9", "#C4B5FD"),
    "催化信号": ("#FFF4E6", "#EA580C", "#FED7AA"),
    "风险信号": ("#FFECEC", "#DC2626", "#FCA5A5"),
    "数据缺失 / 待确认": ("#F8FAFC", "#64748B", "#CBD5E1"),
    "数据审计": ("#F1F5F9", "#475569", "#CBD5E1"),
}


def _tag_type_style(label):
    info = TAG_EXPLANATIONS.get(str(label or "").strip(), {})
    bg, fg, border = TAG_TYPE_STYLES.get(info.get("type", ""), ("#EEF2F7", "#334155", "#CBD5E1"))
    return f"background:{bg};color:{fg};border:1px solid {border};"

# ======================== 股票代码（tdxpy TCP） ========================
SZ_PREFIX = ("000","001","002","003","300","301")
SH_PREFIX = ("600","601","603","605","688")

def fetch_stock_codes():
    from tdxpy.hq import TdxHq_API
    api = TdxHq_API(raise_exception=True)
    connected = False
    try:
        for _ in range(3):
            try:
                api.connect(TDX_SERVER, TDX_PORT, time_out=15)
                connected = True
                break
            except:
                time.sleep(3)
        if not connected:
            raise RuntimeError("tdx connect failed")
        codes = []
        for market, pfx in ((0, SZ_PREFIX), (1, SH_PREFIX)):
            start = 0
            while True:
                chunk = api.get_security_list(market, start)
                if not chunk: break
                for s in chunk:
                    c = str(s.get("code","")).zfill(6)
                    if c[:3] in pfx: codes.append((c, market))
                start += len(chunk)
                if len(chunk) < 1000: break
        if codes:
            return codes
    except Exception as e:
        print(f"  [WARN] tdxpy代码列表失败，切换akshare: {e}")
    finally:
        try:
            if connected: api.disconnect()
        except:
            pass
    return fetch_stock_codes_akshare()

def fetch_stock_codes_akshare():
    try:
        import akshare as ak
        try:
            df = ak.stock_info_a_code_name()
        except:
            df = ak.stock_zh_a_spot_em()
        code_col = next((c for c in ["code","代码","证券代码","股票代码"] if c in df.columns), None)
        if not code_col:
            return []
        codes = []
        for raw in df[code_col].astype(str):
            c = raw.strip()[-6:].zfill(6)
            if c[:3] in SZ_PREFIX:
                codes.append((c, 0))
            elif c[:3] in SH_PREFIX:
                codes.append((c, 1))
        codes = sorted(set(codes))
        print(f"  akshare代码 {len(codes)} 个")
        return codes
    except Exception as e:
        print(f"  [WARN] akshare代码列表失败: {e}")
        return []

# ======================== 腾讯财经行情 ========================
def _tpfx(code, market):
    return f"sh{code}" if (market==1 or code.startswith(("6","9"))) else f"sz{code}"

def fetch_tencent_batch(pairs, batch=80):
    result, n = {}, len(pairs)
    for i in range(0, n, batch):
        chunk = pairs[i:i+batch]
        if (i//batch+1) % 10 == 0 or i+batch >= n:
            print(f"  腾讯行情进度 {min(i+batch,n)}/{n}")
        url = "https://qt.gtimg.cn/q=" + ",".join(_tpfx(c,m) for c,m in chunk)
        try:
            req = urllib.request.Request(url, headers={"User-Agent": UA})
            raw = urllib.request.urlopen(req, timeout=15).read().decode("gbk")
        except: continue
        for line in raw.strip().split(";"):
            line = line.strip()
            if not line or "=" not in line or '"' not in line: continue
            try:
                key = line.split("=")[0].split("_")[-1]
                vals = line.split('"')[1].split("~")
                if len(vals) < 53: continue
                code = key[2:]
                result[code] = {
                    "名称": vals[1], "现价": _f(vals[3]), "市盈率": _f(vals[39]),
                    "市净率": _f(vals[46]), "总市值亿": _f(vals[44]),
                    "流通市值亿": _f(vals[45]), "换手率%": _f(vals[38]),
                    "涨跌幅%": _f(vals[32]), "成交额亿": _f(vals[37])/10000,
                    "量比": _f(vals[49]), "最高": _f(vals[41]), "最低": _f(vals[42]),
                    "开盘": _f(vals[5]), "收盘价": _f(vals[3]),
                }
            except: continue
        time.sleep(0.05)
    return result

def fetch_zt_pool(date_str=None):
    """获取涨停板股票池（东财push2ex）"""
    target = date_str or TODAY
    try:
        r = requests.get("https://push2ex.eastmoney.com/getTopicZTPool", params={
            "ut":"7eea3edcaed734becee043cd3520b4ea","cb":"",
            "PageSize":"500","PageIndex":"1","Date":target.replace("-","")
        }, headers={"User-Agent":UA}, timeout=10)
        pool = (r.json().get("data") or {}).get("pool") or []
        return [{"代码":str(i.get("c","")).zfill(6),"名称":i.get("n",""),
                 "连板数":int(i.get("lbc",0) or 0),"炸板次数":int(i.get("zbc",0) or 0),
                 "板块":i.get("hybk","")} for i in pool if i.get("c")]
    except Exception as e:
        print(f"  [WARN] 涨停池获取失败: {e}")
        return []

def build_base_df(codes_markets=None):
    """基于腾讯财经行情构建基础DataFrame，过滤ST/负PE/小市值"""
    if codes_markets is None:
        print("[NET] 获取全市场A股代码（tdxpy TCP）...")
        codes_markets = fetch_stock_codes()
        print(f"  A股代码 {len(codes_markets)} 个")
    print("[NET] 腾讯财经批量拉取行情...")
    spot = fetch_tencent_batch(codes_markets)
    rows = []
    for code, mkt_id in codes_markets:
        if code not in spot: continue
        q = spot[code].copy()
        q["代码"] = code
        q["market"] = mkt_id
        rows.append(q)
    df = pd.DataFrame(rows)
    if df.empty: return df
    mask = (
        ~df["名称"].str.contains("ST|退", na=False, regex=True) &
        (df["市盈率"] > 0) &
        (df["总市值亿"] >= MIN_MCAP) &
        (df["现价"] > 0)
    )
    before = len(df)
    df = df[mask].reset_index(drop=True)
    print(f"  行情 {before} -> 过滤后 {len(df)} 只（去ST/负PE/小市值）")
    return df

# ======================== 财务数据（东财） ========================
def fetch_financial_data(eval_date=None):
    COLS = "SECURITY_CODE,REPORTDATE,SJLTZ,YSTZ,WEIGHTAVG_ROE,BASIC_EPS"
    records, page = {}, 1
    while len(records) < 6000:
        for retry in range(3):
            try:
                r = requests.get(DATACENTER, params={
                    "reportName":"RPT_LICO_FN_CPD","columns":COLS,
                    "pageNumber":str(page),"pageSize":"300",
                    "sortColumns":"NOTICE_DATE","sortTypes":"-1",
                    "source":"WEB","client":"WEB"
                }, headers={"User-Agent":UA}, timeout=30)
                data = r.json().get("result") or {}
                rows = data.get("data") or []
                total_pages = data.get("pages", page)
                break
            except:
                time.sleep(2)
        else:
            if page > 30: break
            page += 1; continue
        for row in rows:
            code = str(row.get("SECURITY_CODE","")).zfill(6)
            if not code: continue
            rec = {
                "净利润同比%": _f(row.get("SJLTZ")), "营收同比%": _f(row.get("YSTZ")),
                "ROE%": _f(row.get("WEIGHTAVG_ROE")), "每股收益": _f(row.get("BASIC_EPS")),
                "REPORTDATE": row.get("REPORTDATE",""),
            }
            if eval_date and rec["REPORTDATE"] > eval_date: continue
            if code not in records: records[code] = [rec]
            elif len(records[code]) < 2: records[code].append(rec)
        if page >= total_pages: break
        page += 1; time.sleep(0.1)
    out = {}
    for code, recs in records.items():
        r0, r1 = recs[0], recs[1] if len(recs)>1 else None
        out[code] = {
            "营收同比%": _f(r0.get("营收同比%")), "净利润同比%": _f(r0.get("净利润同比%")),
            "扣非净利润增速%": _f(r0.get("净利润同比%")),  # 简化
            "ROE%": _f(r0.get("ROE%")), "每股收益": _f(r0.get("每股收益")),
            "毛利率%": 0, "资产负债率%": 0, "经营现金流健康": "无数据",
            "_cf_danger": False,
            "_declining": (_f(r0.get("净利润同比%"))<-5 and (r1 is None or _f(r1.get("净利润同比%"))<-5))
        }
    print(f"  财务覆盖 {len(out)} 只")
    return out

def fetch_pledge_data():
    try:
        r = requests.get(DATACENTER, params={
            "reportName":"RPT_PLEDGE_STAT","columns":"SECURITY_CODE,PLEDGE_RATIO",
            "pageNumber":"1","pageSize":"5000","source":"WEB","client":"WEB"
        }, headers={"User-Agent":UA}, timeout=20)
        rows = (r.json().get("result") or {}).get("data") or []
        return {str(r.get("SECURITY_CODE","")).zfill(6): _f(r.get("PLEDGE_RATIO")) for r in rows}
    except: return {}

# ======================== THS热点题材归因 ========================
def fetch_ths_hot_tags(date_str=None) -> dict:
    """同花顺热点题材归因，返回 {code: tags_str}"""
    d = (date_str or TODAY).replace("-","")
    url = (f"http://zx.10jqka.com.cn/event/api/getharden/"
           f"date/{d}/orderby/date/orderway/desc/charset/GBK/")
    try:
        r = requests.get(url, headers={"User-Agent": UA,
            "Referer":"http://zx.10jqka.com.cn/"}, timeout=10)
        raw = r.content.decode("gbk", errors="replace")
        data = json.loads(raw)
        if data.get("errocode", 0) != 0: return {}
        return {str(row.get("code","")).zfill(6): str(row.get("reason","")).strip()
                for row in (data.get("data") or []) if row.get("code")}
    except Exception as e:
        print(f"  [WARN] 同花顺热点: {e}")
        return {}

# ======================== 龙虎榜近30日 ========================
def fetch_dragon_tiger_30d(codes: list, trade_date: str) -> dict:
    """返回 {code: {count_30d: int, net_5d_wan: float}}"""
    start = (datetime.strptime(trade_date,"%Y-%m-%d")-timedelta(days=45)).strftime("%Y-%m-%d")
    five_ago = (datetime.strptime(trade_date,"%Y-%m-%d")-timedelta(days=7)).strftime("%Y-%m-%d")
    code_set = {str(c).zfill(6) for c in codes}
    try:
        r = requests.get(DATACENTER, params={
            "reportName":"RPT_DAILYBILLBOARD_DETAILSNEW",
            "columns":"SECURITY_CODE,TRADE_DATE,BILLBOARD_NET_AMT",
            "filter":f"(TRADE_DATE>='{start}')(TRADE_DATE<='{trade_date}')",
            "pageNumber":"1","pageSize":"3000","sortColumns":"TRADE_DATE","sortTypes":"-1",
            "source":"WEB","client":"WEB",
        }, headers={"User-Agent":UA}, timeout=20)
        rows = (r.json().get("result") or {}).get("data") or []
    except Exception as e:
        print(f"  [WARN] 龙虎榜: {e}"); return {}
    result = {}
    for row in rows:
        code = str(row.get("SECURITY_CODE","")).zfill(6)
        if code not in code_set: continue
        if code not in result: result[code] = {"count_30d":0,"net_5d_wan":0.0}
        result[code]["count_30d"] += 1
        tdate = str(row.get("TRADE_DATE",""))[:10]
        if tdate >= five_ago:
            result[code]["net_5d_wan"] += _f(row.get("BILLBOARD_NET_AMT",0))/10000
    return result

# ======================== 股东户数变化 ========================
def fetch_holder_change(codes: list) -> dict:
    """返回 {code: {change_ratio: float, declining_2: bool}}"""
    result = {}
    def _one(code):
        try:
            r = requests.get(DATACENTER, params={
                "reportName":"RPT_HOLDERNUMLATEST",
                "columns":"SECURITY_CODE,HOLDER_NUM,HOLDER_NUM_RATIO",
                "filter":f'(SECURITY_CODE="{code}")',
                "pageNumber":"1","pageSize":"4","sortColumns":"END_DATE","sortTypes":"-1",
                "source":"WEB","client":"WEB",
            }, headers={"User-Agent":UA}, timeout=10)
            rows = (r.json().get("result") or {}).get("data") or []
            if not rows: return code, {}
            r0 = rows[0]; r1 = rows[1] if len(rows)>1 else None
            ratio0 = _f(r0.get("HOLDER_NUM_RATIO",0))
            ratio1 = _f(r1.get("HOLDER_NUM_RATIO",0)) if r1 else 0
            return code, {"change_ratio":round(ratio0,2),"declining_2":ratio0<0 and ratio1<0}
        except: return code, {}
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as ex:
        for code, data in ex.map(_one, codes):
            if data: result[code] = data
    return result

# ======================== 解禁预警30日 ========================
def fetch_lockup_30d(codes: list, trade_date: str) -> dict:
    """返回 {code: ratio%}，ratio>20需硬排雷"""
    end_date = (datetime.strptime(trade_date,"%Y-%m-%d")+timedelta(days=30)).strftime("%Y-%m-%d")
    result = {}
    def _one(code):
        try:
            r = requests.get(DATACENTER, params={
                "reportName":"RPT_LIFT_STAGE",
                "columns":"SECURITY_CODE,FREE_DATE,FREE_RATIO",
                "filter":(f'(SECURITY_CODE="{code}")'
                          f"(FREE_DATE>='{trade_date}')(FREE_DATE<='{end_date}')"),
                "pageNumber":"1","pageSize":"10","sortColumns":"FREE_DATE","sortTypes":"1",
                "source":"WEB","client":"WEB",
            }, headers={"User-Agent":UA}, timeout=10)
            rows = (r.json().get("result") or {}).get("data") or []
            return code, round(sum(_f(row.get("FREE_RATIO",0)) for row in rows),2)
        except: return code, 0.0
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as ex:
        for code, ratio in ex.map(_one, codes):
            result[code] = ratio
    return result

# ======================== 评级体系 ========================
def rate_revenue(v) -> str:
    v = _f(v,-999)
    if v>30: return "优秀"
    if v>=15: return "良好"
    if v>=5: return "一般"
    if v>=0: return "警惕"
    return "危险"

def rate_kxf(v) -> str:
    v = _f(v,-999)
    if v>30: return "优秀"
    if v>=15: return "良好"
    if v>=5: return "一般"
    if v>=0: return "警惕"
    return "危险"

def rate_roe(v) -> str:
    v = _f(v,-999)
    if v>20: return "优秀"
    if v>=12: return "良好"
    if v>=8: return "一般"
    if v>=0: return "警惕"
    return "危险"

def rate_rsi(v) -> str:
    v = _f(v,0)
    if 50<=v<=70: return "优秀"
    if 70<v<=80: return "良好"
    if 80<v<=85: return "一般"
    if v>85: return "超买"
    return "危险"

def rate_vol_ratio(v) -> str:
    v = _f(v,0)
    if 1.5<=v<=3: return "良好"
    if 1.2<=v<1.5 or 3<v<=5: return "一般"
    if 1<=v<1.2: return "普通"
    if v>5: return "异常"
    return "警惕"

def calc_peg(pe_ttm, kxf_growth_pct):
    pe = _f(pe_ttm,-1); g = _f(kxf_growth_pct,-999)
    if pe<=0 or g<=0: return None, "PEG无效"
    peg = round(pe/g, 2)
    if peg<0.5: return peg, "低估"
    if peg<1.0: return peg, "合理"
    if peg<1.5: return peg, "偏贵"
    return peg, "高估"

# ======================== K线趋势（tdxpy） ========================
_local = threading.local()
def _get_tdx():
    if not hasattr(_local, "api"):
        from tdxpy.hq import TdxHq_API
        _local.api = TdxHq_API(raise_exception=False)
        _local.api.connect(TDX_SERVER, TDX_PORT, time_out=10)
    return _local.api

def fetch_market_env():
    from tdxpy.hq import TdxHq_API
    try:
        api = TdxHq_API(raise_exception=False)
        api.connect(TDX_SERVER, TDX_PORT, time_out=10)
        bars = api.get_index_bars(9, 1, "000001", 0, 90)
        if not bars: bars = api.get_security_bars(9, 1, "000001", 0, 90)
        api.disconnect()
        if bars and len(bars)>=60:
            closes = [float(b["close"]) for b in bars]
            price, ma60 = closes[-1], sum(closes[-60:])/60
            return {"price":price, "ma60":ma60, "above_ma60":price>ma60}
    except: pass
    return {"price":0, "ma60":0, "above_ma60":True}

def _rsi(closes, period=14):
    if len(closes)<period+1: return 50
    ch = [closes[i]-closes[i-1] for i in range(1,len(closes))]
    g, l = [max(c,0) for c in ch[-period:]], [abs(min(c,0)) for c in ch[-period:]]
    ag, al = sum(g)/period, sum(l)/period
    return round(100-100/(1+ag/al),1) if al else 100

def fetch_trend_v2(code, market):
    empty = {"趋势强度得分":0,"valid":False,"ma20":None,"ma60":None,
             "MA20状态":"不详","MACD状态":"不详","距MA20%":0,
             "近5日涨幅%":0,"近20日涨幅%":0,"RSI14":50,"量比_K":1.0,
             "_above_ma20":False,"_ma20_up":False,"_ma_all_bull":False,
             "_macd_golden":False,"_vol_ratio":1.0,"_rsi14":50,"_trend_valid":False,"_bars":[]}
    try:
        api = _get_tdx()
        bars = api.get_security_bars(9, market, code, 0, BARS_N)
        if not bars or len(bars)<30: return empty
        closes = [float(b["close"]) for b in bars]
        vols   = [float(b["vol"])   for b in bars]
        price  = closes[-1]
        if price<=0: return empty
        n = len(closes)
        ma20 = sum(closes[-20:])/20
        ma60 = sum(closes[-60:])/60 if n>=60 else None
        ma20_dir = "向上" if price > ma20 else "向下"
        ma20_pct = (price-ma20)/ma20*100
        rsi14 = _rsi(closes)
        vol5 = sum(vols[-5:])/5; vol20 = sum(vols[-20:])/20
        vol_ratio = vol5/vol20 if vol20 else 1.0
        ret5 = (price/closes[-6]-1)*100 if n>=6 else 0
        ret20 = (price/closes[-21]-1)*100 if n>=21 else 0
        # MACD简化
        above_ma20 = price>ma20
        ma_all_bull = above_ma20  # 简化
        score = 0.0
        if above_ma20: score+=30
        if 50<=rsi14<=70: score+=20
        if 1.2<=vol_ratio<=3: score+=20
        if ret20>0: score+=15
        if ret5>0: score+=5
        return {
            "趋势强度得分": min(score, 100), "valid":True,
            "ma20":round(ma20,2), "ma60":round(ma60,2) if ma60 else None,
            "MA20状态":ma20_dir, "MACD状态":"多头" if above_ma20 else "空头",
            "距MA20%":round(ma20_pct,1), "近5日涨幅%":round(ret5,1),
            "近20日涨幅%":round(ret20,1), "RSI14":rsi14, "量比_K":round(vol_ratio,2),
            "_above_ma20":above_ma20, "_ma20_up":ma20_dir=="向上",
            "_ma_all_bull":ma_all_bull, "_macd_golden":False, "_vol_ratio":vol_ratio, "_rsi14":rsi14,
            "_trend_valid": True, "_bars": bars,
        }
    except: return empty

def batch_trend(rows):
    results, done = {}, 0
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as ex:
        fmap = {ex.submit(fetch_trend_v2, c, m): c for c, m in rows}
        for fut in as_completed(fmap):
            c = fmap[fut]
            try: results[c] = fut.result()
            except: results[c] = {"趋势强度得分":0,"valid":False}
            done += 1
            if done % 200 == 0: print(f"  趋势进度 {done}/{len(rows)}")
    return results

# ======================== 筹码数据 ========================
def fetch_chip(code, float_mcap_yi):
    empty = {"筹码位置得分":50,"valid":False,"20日主力净流入万":None,"5日主力净流入万":None,
             "_net20":0,"_net5":0,"_ratio":0}
    try:
        mc = 1 if code.startswith("6") else 0
        r = requests.get(
            "https://push2his.eastmoney.com/api/qt/stock/fflow/daykline/get",
            params={"secid":f"{mc}.{code}","fields1":"f1,f2,f3,f7",
                    "fields2":"f51,f52,f53,f54,f55,f56","lmt":"25"},
            headers={"User-Agent":UA}, timeout=10)
        klines = (r.json().get("data") or {}).get("klines") or []
        if len(klines)<5: return empty
        nets = []
        for line in klines:
            parts = line.split(",")
            if len(parts)>=2 and parts[1] not in ("-",""): nets.append(float(parts[1]))
        if not nets: return empty
        net20 = sum(nets[-20:]) if len(nets)>=20 else sum(nets)
        net5 = sum(nets[-5:]) if len(nets)>=5 else sum(nets)
        fmcap = max(float_mcap_yi,0.01)*1e8
        ratio = net20/fmcap
        s = 50.0
        if ratio>0.02: s+=30
        elif ratio>0.01: s+=20
        elif ratio>0.005: s+=12
        elif ratio>0: s+=5
        elif ratio>-0.005: s-=5
        elif ratio>-0.01: s-=15
        else: s-=25
        if net5>0 and net20>0: s+=10
        return {"筹码位置得分":max(0,min(100,round(s,1))),"valid":True,
                "20日主力净流入万":round(net20/1e4,0),"5日主力净流入万":round(net5/1e4,0),
                "_net20":net20,"_net5":net5,"_ratio":ratio}
    except: return empty

def batch_chip(rows):
    results, done = {}, 0
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as ex:
        fmap = {ex.submit(fetch_chip, c, m): c for c, m in rows}
        for fut in as_completed(fmap):
            c = fmap[fut]
            try: results[c] = fut.result()
            except: results[c] = {"筹码位置得分":50,"valid":False,"_net20":0,"_net5":0,"_ratio":0}
            done += 1
            if done % 100 == 0: print(f"  筹码进度 {done}/{len(rows)}")
    return results

# ======================== 五维评分 ========================
def _score_numeric(value, rules, neutral=10):
    if _is_missing_value(value):
        return neutral
    val = _f(value, None)
    if val is None:
        return neutral
    for predicate, score in rules:
        try:
            if predicate(val):
                return score
        except Exception:
            continue
    return neutral


def _row_text(row, *cols):
    for col in cols:
        val = str(row.get(col, "") or "").strip()
        if val and val.lower() not in MISSING_TEXT:
            return val
    return ""


def _row_num(row, *cols):
    for col in cols:
        if col in row and not _is_missing_value(row.get(col)):
            return _f(row.get(col), None)
    return None


def _score_bucket(value, weight, rules, neutral_reason, item_name):
    neutral = weight * 0.5
    if value is None:
        return neutral, "neutral", f"{item_name}数据缺失，按中性分处理，不触发风险标签"
    for predicate, score_ratio, reason in rules:
        try:
            if predicate(value):
                score = _clamp(weight * score_ratio, 0, weight)
                kind = "bonus" if score > neutral else ("penalty" if score < neutral else "neutral")
                return score, kind, reason
        except Exception:
            continue
    return neutral, "neutral", neutral_reason


def _add_score_item(dim, name, weight, score, kind, reason):
    score = round(float(score), 2)
    item = {"name": name, "score": round(score - weight * 0.5, 2), "raw_score": score, "reason": reason}
    if kind == "bonus":
        dim["bonus_items"].append(item)
    elif kind == "penalty":
        dim["penalty_items"].append(item)
    else:
        dim["neutral_items"].append(item)
    dim["score"] += score


def _manual_positive(row, *cols):
    return any(_row_text(row, col) for col in cols)


def _dimension_status(name, score):
    if name == "产业空间":
        return "主线较强" if score >= 15 else ("主线待确认" if score >= 10 else "主线偏弱")
    if name == "公司唯一性":
        return "壁垒较强" if score >= 15 else ("壁垒待确认" if score >= 10 else "壁垒偏弱")
    if name == "业绩验证":
        return "财务验证强" if score >= 15 else ("财务待确认" if score >= 10 else "业绩承压")
    if name == "筹码位置":
        return "筹码较优" if score >= 15 else ("筹码待确认" if score >= 10 else "筹码承压")
    return "可拿住增强" if score >= 15 else ("持有待确认" if score >= 10 else "可拿住不足")


def _new_dimension(name):
    return {
        "score": 0.0,
        "max_score": 20,
        "net_bonus": 0.0,
        "status": "",
        "bonus_items": [],
        "penalty_items": [],
        "neutral_items": [],
    }


def score_five_dim(row):
    breakdown = {name: _new_dimension(name) for name in ["产业空间", "公司唯一性", "业绩验证", "筹码位置", "可拿住程度"]}
    name = str(row.get("名称", ""))
    industry = _row_text(row, "industry", "行业")
    topic_text = _row_text(row, "题材标签", "sector", "market_name")
    strategy_text = _row_text(row, "策略信号", "策略标签")

    # 产业空间 20
    dim = breakdown["产业空间"]
    industry_present = bool(industry and _valid_industry(industry, name))
    priority_hit = industry_present and any(kw in (name + industry + topic_text) for kw in PRIORITY_KW)
    rev = _row_num(row, "营收同比%", "revenue_growth")
    score = 6 if priority_hit or (rev is not None and rev >= 20) else (4 if industry_present else 3)
    _add_score_item(dim, "行业景气", 6, score, "bonus" if score > 3 else "neutral", "行业或营收数据支持景气度" if score > 3 else "行业景气数据待确认")
    topic_present = bool(topic_text)
    topic_hot = any(kw in topic_text for kw in PRIORITY_KW)
    _add_score_item(dim, "概念/题材热度", 3, 3 if topic_hot else (1.8 if topic_present else 1.5), "bonus" if topic_hot else "neutral", "题材命中当前优先方向" if topic_hot else "题材热度待确认")
    mainline = any(tag in strategy_text for tag in ("海龟突破", "RPS强势", "放量突破", "政策催化", "订单催化", "涨价催化"))
    _add_score_item(dim, "主流题材匹配", 2, 2 if mainline else 1, "bonus" if mainline else "neutral", "策略或题材形成主线共振" if mainline else "主线匹配待确认")
    for item_name, tag in [("政策催化", "政策催化"), ("订单催化", "订单催化"), ("涨价催化", "涨价催化")]:
        hit = tag in strategy_text or tag in topic_text
        weight = 2 if item_name != "涨价催化" else 1
        _add_score_item(dim, item_name, weight, weight if hit else weight * 0.5, "bonus" if hit else "neutral", f"{item_name}已触发" if hit else f"{item_name}数据缺失，待确认")
    manual_space = _manual_positive(row, "产业空间标签")
    _add_score_item(dim, "人工产业空间确认", 4, 4 if manual_space else 2, "bonus" if manual_space else "neutral", "人工确认产业空间" if manual_space else "人工产业空间标签缺失，按中性分处理")

    # 公司唯一性 20
    dim = breakdown["公司唯一性"]
    manual_unique = _manual_positive(row, "唯一性标签", "卖水人标签", "铲子股标签", "关键材料标签", "关键设备标签", "资源矿权标签", "核心工艺标签")
    _add_score_item(dim, "卖水人/铲子股", 3, 3 if _manual_positive(row, "卖水人标签", "铲子股标签") else 1.5, "bonus" if _manual_positive(row, "卖水人标签", "铲子股标签") else "neutral", "人工标记卖水人/铲子股" if _manual_positive(row, "卖水人标签", "铲子股标签") else "卖水人/铲子股待人工确认")
    _add_score_item(dim, "关键材料", 2, 2 if _manual_positive(row, "关键材料标签") else 1, "bonus" if _manual_positive(row, "关键材料标签") else "neutral", "人工标记关键材料" if _manual_positive(row, "关键材料标签") else "关键材料待确认")
    _add_score_item(dim, "关键设备", 2, 2 if _manual_positive(row, "关键设备标签") else 1, "bonus" if _manual_positive(row, "关键设备标签") else "neutral", "人工标记关键设备" if _manual_positive(row, "关键设备标签") else "关键设备待确认")
    _add_score_item(dim, "资源矿权", 1, 1 if _manual_positive(row, "资源矿权标签") else 0.5, "bonus" if _manual_positive(row, "资源矿权标签") else "neutral", "人工标记资源矿权" if _manual_positive(row, "资源矿权标签") else "资源矿权待确认")
    gross = _row_num(row, "毛利率%", "gross_margin")
    gross_score, kind, reason = _score_bucket(gross, 3, [(lambda v: v >= 35, 1, "毛利率较高，具备壁垒代理"), (lambda v: v >= 20, 0.75, "毛利率尚可"), (lambda v: v < 10, 0.25, "毛利率偏低，壁垒代理不足")], "毛利率数据待确认", "高毛利壁垒")
    _add_score_item(dim, "高毛利壁垒", 3, gross_score, kind, reason)
    _add_score_item(dim, "研发投入", 2, 1, "neutral", "研发投入字段暂缺，按中性分处理")
    customer_barrier = _manual_positive(row, "客户认证壁垒", "核心客户")
    _add_score_item(dim, "客户认证壁垒", 2, 2 if customer_barrier else 1, "bonus" if customer_barrier else "neutral", "人工确认客户认证壁垒" if customer_barrier else "客户认证壁垒待确认")
    inst = _row_num(row, "institution_buy_sell", "近5日机构净买入万")
    inst_score, kind, reason = _score_bucket(inst, 4, [(lambda v: v > 0, 1, "机构资金净买入或覆盖增强"), (lambda v: v < 0, 0.35, "机构资金净卖出或覆盖偏弱")], "机构覆盖/调研数据待确认", "机构覆盖/调研")
    _add_score_item(dim, "机构覆盖/调研", 4, inst_score, kind, reason)
    scarce = priority_hit or manual_unique
    _add_score_item(dim, "细分概念稀缺性", 3, 3 if scarce else 1.5, "bonus" if scarce else "neutral", "细分方向或人工唯一性支持稀缺性" if scarce else "细分稀缺性待确认")

    # 业绩验证 20
    dim = breakdown["业绩验证"]
    for item_name, weight, value, rules in [
        ("营收增速", 4, rev, [(lambda v: v >= 30, 1, "营收放量"), (lambda v: v >= 15, 0.8, "营收增长较快"), (lambda v: v < 0, 0.2, "成长失速")]),
        ("扣非净利润增速", 5, _row_num(row, "扣非净利润增速%"), [(lambda v: v >= 30, 1, "扣非改善"), (lambda v: v >= 10, 0.75, "扣非利润增长"), (lambda v: v < 0, 0.2, "扣非承压")]),
        ("ROE", 3, _row_num(row, "ROE%"), [(lambda v: v >= 15, 1, "ROE改善"), (lambda v: v >= 8, 0.7, "ROE尚可"), (lambda v: v < 5, 0.25, "ROE承压")]),
        ("毛利率变化", 3, _row_num(row, "毛利率变化%", "gross_margin_change"), [(lambda v: v > 1, 1, "毛利率改善"), (lambda v: v >= -1, 0.5, "毛利率平稳"), (lambda v: v < -1, 0.25, "毛利率承压")]),
        ("现金流/净利润", 3, _row_num(row, "经营现金流/净利润", "ocf_to_profit"), [(lambda v: v >= 0.8, 1, "现金流健康"), (lambda v: v >= 0.3, 0.55, "现金流待观察"), (lambda v: v < 0.3, 0.2, "现金流背离")]),
        ("净利率变化", 2, _row_num(row, "净利率变化%", "net_margin_change"), [(lambda v: v > 1, 1, "净利率改善"), (lambda v: v >= -1, 0.5, "净利率平稳"), (lambda v: v < -1, 0.25, "净利率承压")]),
    ]:
        item_score, kind, reason = _score_bucket(value, weight, rules, f"{item_name}数据缺失，按中性分处理", item_name)
        _add_score_item(dim, item_name, weight, item_score, kind, reason)
    if rev is not None and _row_num(row, "扣非净利润增速%") is not None and rev >= 0 and _row_num(row, "扣非净利润增速%") >= rev + 10:
        dim["bonus_items"].append({"name": "利润弹性", "score": 0, "raw_score": 0, "reason": "扣非利润增速快于收入"})
    else:
        dim["neutral_items"].append({"name": "利润弹性", "score": 0, "raw_score": 0, "reason": "利润弹性待确认"})

    # 筹码位置 20
    dim = breakdown["筹码位置"]
    trend_score = 2.5
    trend_reason = "趋势位置待确认"
    trend_kind = "neutral"
    if _f(row.get("_rps_pct"), 0) >= 90 or bool(row.get("_ma_all_bull", False)):
        trend_score, trend_kind, trend_reason = 5, "bonus", "RPS强势或均线多头"
    elif _row_num(row, "近20日涨幅%") is not None and _row_num(row, "近20日涨幅%") < -10:
        trend_score, trend_kind, trend_reason = 1.5, "penalty", "趋势位置偏弱"
    _add_score_item(dim, "趋势位置", 5, trend_score, trend_kind, trend_reason)
    volume_health = _row_num(row, "成交额亿")
    vol_score, kind, reason = _score_bucket(volume_health, 4, [(lambda v: v >= 5, 1, "成交额健康"), (lambda v: v >= 2, 0.75, "成交额尚可"), (lambda v: v < 1, 0.25, "流动性不足")], "成交额/换手健康度待确认", "成交额/换手健康度")
    _add_score_item(dim, "成交额/换手健康度", 4, vol_score, kind, reason)
    chip = _row_num(row, "chip_concentration")
    ratio = _row_num(row, "_ratio")
    chip_value = chip if chip is not None else ratio
    chip_score, kind, reason = _score_bucket(chip_value, 5, [(lambda v: v > 0.02, 1, "筹码集中"), (lambda v: v >= 0, 0.65, "筹码未明显发散"), (lambda v: v < -0.01, 0.2, "筹码分散")], "缺 cyq_chips/筹码代理数据，不触发筹码集中或筹码分散", "筹码集中度")
    _add_score_item(dim, "筹码集中", 5, chip_score, kind, reason)
    holder = _row_num(row, "股东户数环比%", "shareholder_count_change")
    holder_score, kind, reason = _score_bucket(holder, 3, [(lambda v: v <= -3, 1, "股东户数下降"), (lambda v: v <= 3, 0.5, "股东户数平稳"), (lambda v: v > 3, 0.2, "股东户数上升")], "缺股东户数变化，不触发股东户数相关标签", "股东户数变化")
    _add_score_item(dim, "股东户数变化", 3, holder_score, kind, reason)
    pledge = _row_num(row, "大股东质押率%", "pledge_ratio")
    inst = _row_num(row, "institution_buy_sell", "近5日机构净买入万")
    pledge_inst_score = 1.5
    pledge_kind = "neutral"
    pledge_reason = "质押/龙虎榜/机构买卖待确认"
    if pledge is not None and pledge > 50:
        pledge_inst_score, pledge_kind, pledge_reason = 0.5, "penalty", "质押风险"
    elif inst is not None and inst > 0:
        pledge_inst_score, pledge_kind, pledge_reason = 3, "bonus", "机构净买"
    elif inst is not None and inst < 0:
        pledge_inst_score, pledge_kind, pledge_reason = 1, "penalty", "机构净卖"
    _add_score_item(dim, "质押/龙虎榜/机构买卖", 3, pledge_inst_score, pledge_kind, pledge_reason)

    # 可拿住程度 20
    dim = breakdown["可拿住程度"]
    _add_score_item(dim, "趋势稳定", 4, 4 if bool(row.get("_ma20_up", False)) else 2, "bonus" if bool(row.get("_ma20_up", False)) else "neutral", "趋势稳定" if bool(row.get("_ma20_up", False)) else "趋势稳定待确认")
    perf_score = breakdown["业绩验证"]["score"]
    _add_score_item(dim, "业绩验证强", 5, 5 if perf_score >= 15 else (2.5 if perf_score >= 10 else 1.5), "bonus" if perf_score >= 15 else ("neutral" if perf_score >= 10 else "penalty"), "业绩验证强" if perf_score >= 15 else "业绩验证待确认")
    cf_value = _row_num(row, "经营现金流/净利润", "ocf_to_profit")
    cf_score, kind, reason = _score_bucket(cf_value, 4, [(lambda v: v >= 0.8, 1, "现金流质量好"), (lambda v: v >= 0.3, 0.5, "现金流质量待观察"), (lambda v: v < 0.3, 0.2, "现金流质量承压")], "缺现金流质量数据，按中性分处理，不触发现金流背离", "现金流质量")
    _add_score_item(dim, "现金流质量", 4, cf_score, kind, reason)
    risk_count = _risk_label_count(row.get("风险标签", ""))
    risk_score = 3 if risk_count == 0 else (1.5 if risk_count <= 2 else 0.5)
    _add_score_item(dim, "风险标签数量", 3, risk_score, "bonus" if risk_count == 0 else ("neutral" if risk_count <= 2 else "penalty"), "风险标签少" if risk_count == 0 else f"风险标签数量 {risk_count}")
    forecast = _row_num(row, "forecast_net_profit", "forecast_eps")
    forecast_score, kind, reason = _score_bucket(forecast, 2, [(lambda v: v > 0, 1, "盈利预测上修或为正"), (lambda v: v < 0, 0.2, "盈利预测下修")], "缺 report_rc，不触发盈利预测上修/下修", "盈利预测上修/下修")
    _add_score_item(dim, "盈利预测上修/下修", 2, forecast_score, kind, reason)
    complete_hint = 1 if not _is_missing_value(row.get("tushare_fields")) else 0.5
    _add_score_item(dim, "数据完整率", 1, complete_hint, "bonus" if complete_hint > 0.5 else "neutral", "Tushare字段已补齐部分数据" if complete_hint > 0.5 else "数据完整率待提升")
    logic_ok = _manual_positive(row, "人工备注", "订单验证", "产能释放")
    _add_score_item(dim, "核心逻辑未证伪", 1, 1 if logic_ok else 0.5, "bonus" if logic_ok else "neutral", "人工备注或订单/产能验证支持" if logic_ok else "核心逻辑待人工复核")

    for dim_name, dim_data in breakdown.items():
        dim_data["score"] = round(_clamp(dim_data["score"], 0, dim_data["max_score"]), 1)
        dim_data["net_bonus"] = round(dim_data["score"] - dim_data["max_score"] * 0.5, 1)
        dim_data["status"] = _dimension_status(dim_name, dim_data["score"])

    dimension_scores = {k: v["score"] for k, v in breakdown.items()}
    bonus_reasons = [f"{dim}:{item['name']} {item['score']:+g}" for dim, data in breakdown.items() for item in data["bonus_items"] if item.get("score", 0)]
    penalty_reasons = [f"{dim}:{item['name']} {item['score']:+g}" for dim, data in breakdown.items() for item in data["penalty_items"] if item.get("score", 0)]
    neutral_reasons = [f"{dim}:{item['name']} - {item['reason']}" for dim, data in breakdown.items() for item in data["neutral_items"]]
    total = round(sum(dimension_scores.values()), 1)
    return pd.Series({
        "产业空间得分": dimension_scores["产业空间"],
        "公司唯一性得分": dimension_scores["公司唯一性"],
        "业绩验证得分": dimension_scores["业绩验证"],
        "筹码位置得分": dimension_scores["筹码位置"],
        "可拿住程度得分": dimension_scores["可拿住程度"],
        "综合评分": total,
        "score_breakdown": json.dumps(breakdown, ensure_ascii=False),
        "bonus_reasons": _safe_join(bonus_reasons),
        "penalty_reasons": _safe_join(penalty_reasons),
        "neutral_score_reasons": _safe_join(neutral_reasons),
        "dimension_scores": json.dumps(dimension_scores, ensure_ascii=False),
        "dimension_score_explanation": json.dumps({k: v["status"] for k, v in breakdown.items()}, ensure_ascii=False),
    })

# ======================== 策略信号加分 ========================
def _bar_values(bars, key):
    if not isinstance(bars, (list, tuple)):
        return []
    vals = []
    for b in bars:
        try:
            vals.append(float(b.get(key, 0) or 0))
        except:
            vals.append(0.0)
    return vals

def compute_rps_maps(df):
    """基于本次已拉取K线计算横向强度；BARS_N不足120时使用可用窗口。"""
    returns, highs = {}, {}
    for _, row in df.iterrows():
        code = str(row.get("代码","")).zfill(6)
        bars = row.get("_bars")
        closes = _bar_values(bars, "close")
        high_vals = _bar_values(bars, "high")
        if len(closes) < 30 or len(high_vals) < 30:
            continue
        lookback = min(120, len(closes) - 1)
        base = closes[-lookback-1]
        if base <= 0:
            continue
        returns[code] = closes[-1] / base - 1
        highs[code] = max(high_vals[-lookback:])
    if not returns:
        return {}, {}
    rps = (pd.Series(returns).rank(pct=True) * 100).to_dict()
    return rps, highs

def fetch_private_placement_codes_cached():
    """定增监控：每日最多调用一次 akshare.stock_qbzf_em()，结果落盘缓存。"""
    if os.path.exists(PRIVATE_PLACEMENT_CACHE):
        try:
            with open(PRIVATE_PLACEMENT_CACHE, "r", encoding="utf-8") as f:
                cache = json.load(f)
            if cache.get("date") == TODAY:
                return set(str(c).zfill(6) for c in cache.get("codes", []))
        except:
            pass

    codes = []
    try:
        import akshare as ak
        df = ak.stock_qbzf_em()
        if df is not None and not df.empty:
            if "发行方式" in df.columns:
                df = df[df["发行方式"].astype(str).str.contains("定向增发", na=False)]
            date_col = next((c for c in ["公告日期","发行日期","董事会公告日","增发上市日"] if c in df.columns), None)
            if date_col:
                cutoff = date.today() - timedelta(days=7)
                df[date_col] = pd.to_datetime(df[date_col], errors="coerce")
                df = df.dropna(subset=[date_col])
                df = df[df[date_col].dt.date >= cutoff]
            code_col = next((c for c in ["股票代码","代码","证券代码"] if c in df.columns), None)
            if code_col:
                codes = (df[code_col].astype(str)
                         .str.extract(r"(\d{6})")[0]
                         .dropna().drop_duplicates().tolist())
    except Exception as e:
        print(f"  [WARN] 定增监控获取失败: {e}")

    try:
        with open(PRIVATE_PLACEMENT_CACHE, "w", encoding="utf-8") as f:
            json.dump({"date": TODAY, "codes": codes}, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"  [WARN] 定增缓存写入失败: {e}")
    return set(str(c).zfill(6) for c in codes)

def load_manual_industry_map():
    """Load maintainable industry maps from CSV first, then legacy JSON."""
    result = {}
    if os.path.exists(INDUSTRY_MAP_FILE):
        try:
            with open(INDUSTRY_MAP_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            for code, industry in data.items():
                code = str(code).zfill(6)
                if _valid_industry(industry):
                    result[code] = {"industry": str(industry).strip(), "sector": "", "source": "industry_map.json"}
        except Exception as e:
            print(f"  [WARN] legacy行业映射读取失败: {e}")
    if os.path.exists(STOCK_INDUSTRY_MAP_FILE):
        try:
            with open(STOCK_INDUSTRY_MAP_FILE, "r", encoding="utf-8-sig", newline="") as f:
                for row in csv.DictReader(f):
                    code = str(row.get("symbol", "")).zfill(6)
                    industry = str(row.get("industry", "")).strip()
                    name = str(row.get("name", "")).strip()
                    if code and _valid_industry(industry, name):
                        result[code] = {
                            "industry": industry,
                            "sector": str(row.get("sector", "")).strip(),
                            "source": str(row.get("source", "")).strip() or "stock_industry_map.csv",
                        }
        except Exception as e:
            print(f"  [WARN] CSV行业映射读取失败: {e}")
    return result

def _extract_industry_from_info(df):
    if df is None or df.empty:
        return ""
    try:
        if {"item", "value"}.issubset(df.columns):
            for _, row in df.iterrows():
                item = str(row.get("item", ""))
                if "行业" in item:
                    return str(row.get("value", "")).strip()
        if {"项目", "值"}.issubset(df.columns):
            for _, row in df.iterrows():
                item = str(row.get("项目", ""))
                if "行业" in item:
                    return str(row.get("值", "")).strip()
        for col in df.columns:
            if "行业" in str(col):
                val = str(df[col].dropna().astype(str).head(1).iloc[0]).strip()
                if val:
                    return val
    except:
        return ""
    return ""

def fetch_industry_map(codes, source_df=None):
    """返回 {code: {industry, sector, source}}，不使用股票名称冒充行业。"""
    manual = load_manual_industry_map()
    codes = [str(c).zfill(6) for c in codes]
    result = {}

    if source_df is not None and not source_df.empty:
        src = source_df.copy()
        if "代码" in src.columns:
            src["代码"] = src["代码"].astype(str).str.zfill(6)
            for _, row in src.drop_duplicates("代码").iterrows():
                code = str(row.get("代码", "")).zfill(6)
                if code not in codes:
                    continue
                name = str(row.get("名称", "")).strip()
                for col in ("industry", "sector", "行业", "所属行业"):
                    if col in row and _valid_industry(row.get(col), name):
                        result[code] = {"industry": str(row.get(col)).strip(), "sector": "", "source": f"原始字段:{col}"}
                        break

    for code in codes:
        if code not in result and code in manual:
            result[code] = manual[code]
    missing = [c for c in codes if c not in result]
    if not missing:
        return result

    try:
        import akshare as ak
    except Exception as e:
        print(f"  [WARN] akshare不可用，行业字段使用占位: {e}")
        return {c: result.get(c) or {"industry": "行业待补充", "sector": "", "source": "missing"} for c in codes}

    def _one(code):
        try:
            df = ak.stock_individual_info_em(symbol=code)
            industry = _extract_industry_from_info(df)
            if _valid_industry(industry):
                return code, {"industry": industry, "sector": "", "source": "akshare.stock_individual_info_em"}
            return code, {"industry": "行业待补充", "sector": "", "source": "missing"}
        except:
            return code, {"industry": "行业待补充", "sector": "", "source": "missing"}

    with ThreadPoolExecutor(max_workers=min(MAX_WORKERS, 8)) as ex:
        for code, info in ex.map(_one, missing):
            result[code] = info
    return {c: result.get(c) or {"industry": "行业待补充", "sector": "", "source": "missing"} for c in codes}


def ensure_manual_alpha_tags_file():
    if os.path.exists(MANUAL_ALPHA_TAGS_FILE):
        return
    os.makedirs(DATA_DIR, exist_ok=True)
    headers = [
        "symbol", "name", "产业空间标签", "唯一性标签", "卖水人标签", "铲子股标签",
        "关键材料标签", "关键设备标签", "资源矿权标签", "核心工艺标签", "客户认证壁垒",
        "订单验证", "产能释放", "核心客户", "人工备注", "updated_at",
    ]
    with open(MANUAL_ALPHA_TAGS_FILE, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(headers)


def load_manual_alpha_tags():
    ensure_manual_alpha_tags_file()
    out = {}
    try:
        with open(MANUAL_ALPHA_TAGS_FILE, "r", encoding="utf-8-sig", newline="") as f:
            for row in csv.DictReader(f):
                code = str(row.get("symbol", "")).strip()
                if not code:
                    continue
                code = code[-6:].zfill(6)
                out[code] = {k: str(v or "").strip() for k, v in row.items()}
    except Exception as e:
        print(f"  [WARN] 人工Alpha标签读取失败: {e}")
    return out


def attach_manual_alpha_tags(df, manual_map=None):
    out = df.copy()
    if out.empty:
        return out
    manual_map = manual_map or load_manual_alpha_tags()
    fields = [
        "产业空间标签", "唯一性标签", "卖水人标签", "铲子股标签", "关键材料标签",
        "关键设备标签", "资源矿权标签", "核心工艺标签", "客户认证壁垒",
        "订单验证", "产能释放", "核心客户", "人工备注", "updated_at",
    ]
    out["代码"] = out["代码"].astype(str).str.zfill(6)
    for field in fields:
        if field not in out.columns:
            out[field] = ""
        out[field] = out.apply(lambda r: manual_map.get(str(r.get("代码", "")).zfill(6), {}).get(field, r.get(field, "")), axis=1)
    return out


def enrich_with_tushare(df, include_slow=True):
    out = df.copy()
    status = {"token_configured": False, "fields_from_tushare": [], "calls": {}, "errors": {}}
    if out.empty:
        return out, status
    try:
        from data_providers.tushare_provider import TushareProvider
        provider = TushareProvider()
        out, status = provider.enrich_frame(out, include_slow=include_slow)
        if status.get("token_configured"):
            fields = status.get("fields_from_tushare") or []
            print(f"  [TUSHARE] 已补齐/校验字段 {len(fields)} 个")
        else:
            print("  [TUSHARE] 未配置 TUSHARE_TOKEN，跳过Tushare补齐")
    except Exception as e:
        status["errors"]["enrich"] = str(e)[:300]
        print(f"  [WARN] Tushare补齐失败，保留原数据继续: {e}")
    return out, status

def compute_strategy_signals(row, private_codes):
    labels, bonus = [], 0

    def hit(label, points):
        nonlocal bonus
        labels.append(label)
        bonus += points

    bars = row.get("_bars")
    opens = _bar_values(bars, "open")
    highs = _bar_values(bars, "high")
    lows = _bar_values(bars, "low")
    closes = _bar_values(bars, "close")
    vols = _bar_values(bars, "vol")
    code = str(row.get("代码","")).zfill(6)

    if len(closes) >= 2 and highs:
        price = closes[-1]
        rps_high = _f(row.get("_rps_high"), 0)
        if _f(row.get("_rps_pct"), 0) >= 90 and rps_high > 0 and price >= rps_high * 0.90:
            hit("RPS强势", 5)

    if len(closes) >= 21 and len(vols) >= 20:
        prev_ma5 = np.mean(closes[-6:-1])
        prev_ma20 = np.mean(closes[-21:-1])
        ma5 = np.mean(closes[-5:])
        ma20 = np.mean(closes[-20:])
        vol_ma20 = np.mean(vols[-20:])
        if prev_ma5 <= prev_ma20 and ma5 > ma20 and vol_ma20 > 0 and vols[-1] > vol_ma20 * 1.5:
            hit("金叉放量", 4)

    if len(closes) >= 3 and len(opens) >= 1 and len(lows) >= 1 and len(vols) >= 2:
        yesterday_limit_up = closes[-2] >= closes[-3] * 1.095
        bearish_today = closes[-1] < opens[-1]
        support_hold = lows[-1] >= closes[-2]
        volume_surge = vols[-2] > 0 and vols[-1] > vols[-2] * 2.0
        if yesterday_limit_up and bearish_today and support_hold and volume_surge:
            hit("涨停洗盘", 5)

    if len(closes) >= 41 and len(highs) >= 10 and len(lows) >= 10 and len(vols) >= 20:
        ret40 = (closes[-1] / closes[-41] - 1) * 100 if closes[-41] else 0
        amp10 = (max(highs[-10:]) / min(lows[-10:]) - 1) * 100 if min(lows[-10:]) else 999
        vol_ma20 = np.mean(vols[-20:])
        if ret40 > 60 and amp10 < 15 and vol_ma20 > 0 and vols[-1] < vol_ma20 * 0.6:
            hit("旗形整理", 5)

    if len(closes) >= 61 and len(vols) >= 20:
        ma20 = np.mean(closes[-20:])
        ma60 = np.mean(closes[-60:])
        vol_ma20 = np.mean(vols[-20:])
        limit_down = closes[-1] <= closes[-2] * 0.905 if len(closes) >= 2 else False
        if ma20 > ma60 and limit_down and vol_ma20 > 0 and vols[-1] > vol_ma20 * 2.0:
            hit("错杀低吸", 4)

    if len(closes) >= 21 and len(highs) >= 21 and len(opens) >= 1:
        prev20_high = max(highs[-21:-1])
        amount = _f(row.get("成交额亿"), 0)
        if closes[-1] > prev20_high and amount > 2 and closes[-1] > opens[-1]:
            hit("海龟突破", 4)

    if code in private_codes:
        hit("定增利好", 3)

    bonus = min(bonus, 20)
    return pd.Series({"策略信号":"+".join(labels), "策略加分":bonus, "策略信号得分":bonus})

def growth_score_prelim(row):
    py, ry, roe = row.get("净利润同比%",0) or 0, row.get("营收同比%",0) or 0, row.get("ROE%",0) or 0
    s = 0.0
    if py>=150: s+=50
    elif py>=80: s+=42
    elif py>=50: s+=34
    elif py>=30: s+=26
    elif py>=20: s+=19
    elif py>=10: s+=12
    if ry>=80: s+=30
    elif ry>=50: s+=24
    elif ry>=30: s+=18
    elif ry>=20: s+=13
    elif ry>=10: s+=8
    if roe>=30: s+=20
    elif roe>=25: s+=17
    elif roe>=20: s+=13
    elif roe>=15: s+=9
    elif roe>=10: s+=5
    return min(s,100)

# ======================== 硬排雷 ========================
def _hard_check(row, pledge_map):
    tags, keep = [], True
    if row.get("_declining",False):
        keep = False; tags.append("连续下滑")
    pledge = pledge_map.get(str(row.get("代码","")),0)
    if pledge>70: keep = False
    elif pledge>50: tags.append(f"质押{pledge:.0f}%")
    rv, pe = row.get("营收同比%",0) or 0, row.get("市盈率",0) or 0
    if rv<-50 and pe>200:
        keep = False; tags.append("无收入概念")
    return pd.Series({"防坑标签":"|".join(tags),"_keep":keep})

def apply_hard_filters(df, pledge_map):
    tmp = df.apply(lambda r:_hard_check(r, pledge_map), axis=1)
    df["防坑标签"] = tmp["防坑标签"]; df["_keep"] = tmp["_keep"]
    return df[df["_keep"]].drop(columns=["_keep"]).reset_index(drop=True)

# ======================== 短线势能与量能（用于刺客仓） ========================
def compute_short_power(row, main_sectors, zt_pool, zha_ban_rate):
    score = 0.0
    sec = str(row.get("名称",""))[:2]
    if any(s["板块名"]==sec for s in (main_sectors or [])): score+=15
    if zha_ban_rate>40: score-=15
    chg = row.get("涨跌幅%",0) or 0
    if chg>sec_score(row, main_sectors)+2: score+=10  # 简化
    # 龙头识别简化
    lb = 0
    for z in (zt_pool or []):
        if z["代码"]==row["代码"]: lb = z.get("连板数",0); break
    if lb>=2: score+=5
    return min(score,100)

def sec_score(row, main_sectors):
    """获取板块平均涨幅（简化）"""
    sec = str(row.get("名称",""))[:2]
    for s in (main_sectors or []):
        if s["板块名"]==sec: return s["平均涨幅"]
    return 0

def classify_volume_phase(row):
    vol_ratio = row.get("量比_K",1) or 1
    chg = row.get("涨跌幅%",0) or 0
    ret20 = row.get("近20日涨幅%",0) or 0
    turnover = row.get("换手率%",0) or 0
    if ret20>30 and vol_ratio>2 and abs(chg)<1: return "高位滞涨量",-25
    if turnover>15 and chg>3: return "分歧换手量",10
    if vol_ratio>1.5 and chg>5: return "主升加速量",15
    if vol_ratio>1.8 and chg>3: return "平台突破量",15
    if vol_ratio<0.7 and chg<0: return "缩量回踩",10
    return "普通量能",0

def score_volume(row, phase, adj):
    s = 50.0 + adj
    amt = row.get("成交额亿",0) or 0
    if amt>5: s+=20
    elif amt>2: s+=10
    vol_ratio = row.get("量比_K",1) or 1
    if 1.8<=vol_ratio<=5: s+=15
    return _clamp(s,0,100)

# ======================== 分层逻辑 ========================
def classify_position(row, above_ma60):
    """返回仓位类型：核心仓/卫星仓/刺客仓/观察/剔除"""
    sc = row.get("综合评分",0) or 0
    rv = row.get("营收同比%",0) or 0
    kxf = row.get("扣非净利润增速%",0) or 0
    roe = row.get("ROE%",0) or 0
    cf = str(row.get("经营现金流健康",""))
    ma20_up = bool(row.get("_ma20_up",False))
    ma_all_bull = bool(row.get("_ma_all_bull",False))

    # 核心仓（阈值降至75）
    if sc>=75 and rv>=15 and kxf>=15 and roe>=12 and cf!="危险":
        return "核心仓"

    # 卫星仓（阈值降至65）
    if sc>=65 and ma20_up and ma_all_bull and rv>=15 and roe>=10:
        return "卫星仓"

    # 刺客仓：读取预计算的短线综合评分
    short_comp = _f(row.get("短线综合评分", 0))
    amount = row.get("成交额亿",0) or 0
    turnover = row.get("换手率%",0) or 0
    if short_comp>=65 and above_ma60 and amount>=3 and 5<=turnover<=20:
        return "刺客仓"

    if sc>=65: return "卫星仓"
    if sc>=50: return "观察"
    return "剔除"

# ======================== AI点评生成 ========================
def ai_comment(row):
    name = row.get("名称","")
    sector = str(row.get("名称",""))[:2]
    rv = row.get("营收同比%",0) or 0
    roe = row.get("ROE%",0) or 0
    rsi = row.get("RSI14",50) or 50
    phase = row.get("量能阶段","")
    pos = row.get("仓位类型","")
    chg = row.get("涨跌幅%",0) or 0

    parts = []
    # 基本面亮点
    if rv>20: parts.append(f"营收高增{rv:.0f}%")
    elif rv>0: parts.append(f"营收增长{rv:.0f}%")
    if roe>20: parts.append(f"ROE {roe:.0f}%")
    # 技术面
    if 50<=rsi<=70: parts.append(f"RSI {rsi:.0f} 多头健康")
    elif rsi>70: parts.append(f"RSI {rsi:.0f} 偏热")
    # 量能阶段
    if phase=="平台突破量": parts.append("放量突破平台")
    elif phase=="分歧换手量": parts.append("分歧转一致")
    elif phase=="主升加速量": parts.append("主升加速")
    elif phase=="缩量回踩": parts.append("缩量回踩企稳")
    # 操作建议
    if pos=="刺客仓": parts.append("可刺客仓参与")
    elif pos=="卫星仓": parts.append("可卫星仓分批")
    elif pos=="核心仓": parts.append("可核心仓建仓")
    else: parts.append("建议观察等待")

    return f"{name}：{'，'.join(parts)}。"

TAG_EXPLANATIONS = {
    "危险": {"why":"评分或风控指标落入高风险区间。", "conditions":"基本面/技术温度低于系统阈值，或出现明显风险标签。", "logic":"用于提醒先排雷再研究，避免只看单一高分。", "position":"降低仓位优先级，通常不作为主动买入依据。", "effect":"风险提示/减分项"},
    "良好": {"why":"指标处于可接受但未到极强的区间。", "conditions":"基本面或技术评分达到良好阈值。", "logic":"说明该维度支持入池，但仍需结合趋势、量能和风险标签。", "position":"可作为对应仓位的辅助确认。", "effect":"加分项"},
    "优秀": {"why":"指标处于系统定义的强势区间。", "conditions":"基本面或技术评分达到优秀阈值。", "logic":"表示该维度质量较高，增强候选优先级。", "position":"有助于提升核心仓/卫星仓配置权重。", "effect":"加分项"},
    "一般": {"why":"指标没有明显优势，也未触发重大风险。", "conditions":"评分落在中性区间。", "logic":"作为中性提示，需要等待更多确认。", "position":"适合观察，不宜单独作为建仓依据。", "effect":"中性提示"},
    "警惕": {"why":"部分指标接近风险阈值。", "conditions":"评分偏低、估值/量能/趋势不够稳。", "logic":"提醒降低预期并继续核实。", "position":"降低仓位或等待二次确认。", "effect":"风险提示"},
    "核心仓": {"why":"股票满足核心成长股筛选或由观察池补位进入核心展示区。", "conditions":"重点看营收、ROE、扣非增速和综合评分。", "logic":"偏基本面和长期成长质量。", "position":"对应3-12个月配置思路。", "effect":"仓位分类"},
    "卫星仓": {"why":"股票满足趋势成长筛选或由观察池补位进入卫星展示区。", "conditions":"重点看MA20向上、近20日涨幅、趋势强度。", "logic":"跟随中期趋势，同时保留成长筛选。", "position":"对应1-3个月趋势跟踪。", "effect":"仓位分类"},
    "刺客仓": {"why":"股票满足短线活跃度筛选或由观察池补位进入刺客展示区。", "conditions":"重点看换手率、量比、成交额和短线综合评分。", "logic":"捕捉3-7日短线弹性。", "position":"小仓位、快进快出、严格止损。", "effect":"仓位分类"},
    "短线趋势股": {"why":"短线成交活跃，适合按刺客仓观察。", "conditions":"换手率5%-20%、量比>1.5、成交额>2亿等。", "logic":"从短线势能和量能确认交易弹性。", "position":"建议仓位类型：刺客仓。", "effect":"候选层级"},
    "趋势成长股": {"why":"中期趋势处于上行阶段。", "conditions":"MA20向上、近20日涨幅10%-35%等。", "logic":"用趋势强度筛出1-3个月跟踪标的。", "position":"建议仓位类型：卫星仓。", "effect":"候选层级"},
    "核心成长股": {"why":"基本面质量满足核心成长要求。", "conditions":"营收>15%、ROE>12%、扣非>15%。", "logic":"用财务质量和综合评分筛长期候选。", "position":"建议仓位类型：核心仓。", "effect":"候选层级"},
    "观察": {"why":"达到最低观察分，但未满足三仓核心条件。", "conditions":"综合评分达到观察阈值或进入补充池。", "logic":"保留跟踪，不直接视为买入信号。", "position":"等待趋势、量能或基本面进一步确认。", "effect":"中性提示"},
    "剔除": {"why":"未达到候选要求或触发硬风险。", "conditions":"评分不足、连续下滑、解禁/质押等风险可能触发。", "logic":"用于减少高风险样本进入交易池。", "position":"不建议进入当日操作池。", "effect":"风险提示"},
    "海龟突破": {"why":"收盘价突破前20日高点并有成交额确认。", "conditions":"收盘价>前20日最高点、成交额>2亿、实体阳线。", "logic":"经典突破跟随逻辑，过滤无量假突破。", "position":"卫星仓/核心仓加分，也可作为突破观察。", "effect":"加分项"},
    "RPS强势": {"why":"横向涨幅排名靠前且接近阶段高点。", "conditions":"可用K线窗口涨幅排名前10%，收盘价在窗口高点90%以上。", "logic":"寻找市场相对强势股。", "position":"刺客仓/卫星仓加分。", "effect":"加分项"},
    "定增利好": {"why":"近期存在定向增发公告。", "conditions":"akshare定增数据近7日内命中。", "logic":"跟踪资本运作或项目融资事件。", "position":"核心仓/卫星仓加分，仍需核实公告质量。", "effect":"加分项"},
    "金叉放量": {"why":"短均线上穿中期均线且量能确认。", "conditions":"MA5上穿MA20，成交量>20日均量1.5倍。", "logic":"趋势拐点叠加资金活跃。", "position":"卫星仓加分。", "effect":"加分项"},
    "涨停洗盘": {"why":"涨停后回落但关键支撑未破。", "conditions":"昨日涨停，今日收阴不破昨收，且放量。", "logic":"强势股分歧整理后的短线观察信号。", "position":"刺客仓加分。", "effect":"加分项"},
    "旗形整理": {"why":"大涨后高位窄幅缩量整理。", "conditions":"40日涨幅>60%，近10日振幅<15%，今日缩量。", "logic":"强趋势后的整理延续形态。", "position":"刺客仓/卫星仓加分。", "effect":"加分项"},
    "错杀低吸": {"why":"上升趋势中出现放量跌停。", "conditions":"MA20>MA60，今日跌停且成交量>20日均量2倍。", "logic":"识别趋势内极端杀跌后的左侧观察机会。", "position":"候选池加分，左侧低吸需严格风控。", "effect":"加分项/风险提示"},
    "筹码危险": {"why":"高位放量滞涨、放量跌破均线或连续冲高回落。", "conditions":"需要近20日涨幅、量比、涨跌幅、距MA20和K线结构共同确认。", "logic":"缺少筹码或量能字段时不触发，避免默认打风险标签。", "position":"降低仓位或等待风险释放。", "effect":"风险提示"},
    "放量突破": {"why":"量能阶段显示突破或加速。", "conditions":"量比放大且涨幅/平台突破条件成立。", "logic":"用成交量确认价格突破有效性。", "position":"刺客仓/卫星仓的辅助加分信号。", "effect":"加分项"},
    "趋势回踩": {"why":"趋势中出现缩量回调。", "conditions":"缩量回踩或价格接近关键均线。", "logic":"观察趋势股回踩后的低吸机会。", "position":"适合等待确认后小仓试错。", "effect":"中性偏机会"},
    "高位滞涨量": {"why":"涨幅较高后放量但价格不再上攻。", "conditions":"近20日涨幅较大、量比高、当日涨幅弱。", "logic":"可能出现分歧或派发。", "position":"刺客仓需降权或回避。", "effect":"风险提示"},
    "分歧换手量": {"why":"高换手伴随上涨，资金分歧较大。", "conditions":"换手率高且涨幅较强。", "logic":"短线资金换手充分，但波动会放大。", "position":"仅适合短线仓位。", "effect":"机会/风险并存"},
    "主升加速量": {"why":"价格和量能同步加速。", "conditions":"量比>1.5且涨幅>5%。", "logic":"主升段动量确认。", "position":"刺客仓优先，注意追高风险。", "effect":"加分项"},
    "平台突破量": {"why":"价格突破平台且量能放大。", "conditions":"量比>1.8且涨幅>3%。", "logic":"平台突破需要成交确认。", "position":"刺客仓/卫星仓辅助加分。", "effect":"加分项"},
    "缩量回踩": {"why":"下跌或回调时成交缩小。", "conditions":"量比<0.7且当日下跌。", "logic":"抛压减轻，等待企稳确认。", "position":"观察或低吸候选。", "effect":"中性偏机会"},
    "普通量能": {"why":"未触发显著放量或缩量结构。", "conditions":"量比和涨跌幅处于普通区间。", "logic":"量能没有提供额外确认。", "position":"仓位不因量能上调。", "effect":"中性提示"},
    "无明显风险": {"why":"当前未触发系统风险标签。", "conditions":"防坑标签为空、筹码危险未触发。", "logic":"仅表示系统未识别明显风险，不代表无风险。", "position":"仍需人工复核公告和基本面。", "effect":"中性提示"},
}
TAG_EXPLANATIONS = load_tag_definitions()

def _tag_button(label, cls="tag-chip", context="", text=None, style=""):
    label = str(label or "").strip()
    if not label:
        return ""
    data_tag = escape(label, quote=True)
    data_context = escape(str(context or ""), quote=True)
    title = escape(f"点击查看「{label}」解释", quote=True)
    if not style and label in TAG_EXPLANATIONS:
        style = _tag_type_style(label)
    style_attr = f' style="{style}"' if style else ""
    return (f'<button type="button" class="{cls}" data-tag="{data_tag}" '
            f'data-context="{data_context}" title="{title}"{style_attr}>{escape(str(text or label))}</button>')


def tag_context_for_row(row, label):
    parts = []
    for col in ("营收同比%", "扣非净利润增速%", "ROE%", "市盈率", "市净率", "近20日涨幅%", "量比_K", "成交额亿"):
        if col in row and not _is_missing_value(row.get(col)):
            val = row.get(col)
            try:
                parts.append(f"{col}={float(val):.2f}")
            except Exception:
                parts.append(f"{col}={val}")
    missing = str(row.get("missing_fields", "")).strip()
    if missing:
        parts.append(f"缺失字段：{missing}")
    return "；".join(parts) if parts else f"{label}按当前可用数据触发；缺失数据不作为风险触发。"

def _close_text(row):
    close = _f(row.get("收盘价", row.get("现价", 0)), 0)
    return f"{close:.2f}元" if close > 0 else "待更新"

def _stock_identity_html(row):
    code = str(row.get("代码","")).zfill(6)
    name = str(row.get("名称",""))
    return f'{_ths_name_link(code, name)} <span class="stock-meta">{escape(code)}｜收盘价：{escape(_close_text(row))}</span>'


DIMENSION_CLASS = {
    "产业空间": "dim-industry",
    "公司唯一性": "dim-unique",
    "业绩验证": "dim-performance",
    "筹码位置": "dim-chip",
    "可拿住程度": "dim-hold",
}


def _parse_score_breakdown(row):
    raw = row.get("score_breakdown", "")
    if isinstance(raw, dict):
        return raw
    if not raw:
        return {}
    try:
        return json.loads(str(raw))
    except Exception:
        return {}


def _score_item_group(title, items, cls):
    if not items:
        return ""
    lis = []
    for item in items:
        delta = _f(item.get("score", 0), 0)
        sign = f"{delta:+.1f}" if abs(delta) > 0.01 else "0"
        lis.append(f"<li><span>{escape(str(item.get('name','')))} {sign}</span><em>{escape(str(item.get('reason','')))}</em></li>")
    return f"<div class='score-item-group {cls}'><strong>{title}</strong><ul>{''.join(lis)}</ul></div>"


def score_breakdown_html(row):
    score = _f(row.get("final_score", row.get("综合评分", 0)), 0)
    breakdown = _parse_score_breakdown(row)
    if not breakdown:
        return f"<span class='score-inline'>综合评分：{score:.0f}</span>"
    dims = []
    for dim_name in ["产业空间", "公司唯一性", "业绩验证", "筹码位置", "可拿住程度"]:
        info = breakdown.get(dim_name, {})
        dim_score = _f(info.get("score", 0), 0)
        max_score = _f(info.get("max_score", 20), 20)
        net = _f(info.get("net_bonus", dim_score - max_score * 0.5), 0)
        status = str(info.get("status", "待确认"))
        dim_cls = DIMENSION_CLASS.get(dim_name, "")
        detail = (
            _score_item_group("加分项", info.get("bonus_items", []), "bonus")
            + _score_item_group("扣分项", info.get("penalty_items", []), "penalty")
            + _score_item_group("中性处理", info.get("neutral_items", []), "neutral")
        )
        dims.append(
            f"<details class='dimension-detail {dim_cls}'>"
            f"<summary>{escape(dim_name)}：{dim_score:.0f}/{max_score:.0f}｜{net:+.0f}｜{escape(status)}</summary>"
            f"<div class='dimension-body'>{detail}</div>"
            f"</details>"
        )
    return (
        f"<details class='score-details'>"
        f"<summary>综合评分：{score:.0f} ⓘ</summary>"
        f"<div class='score-panel'>{''.join(dims)}</div>"
        f"</details>"
    )

def _split_labels(value, sep="+"):
    if value is None:
        return []
    text = str(value).replace("；", sep).replace(";", sep).replace("|", sep)
    return [x.strip() for x in text.split(sep) if x.strip() and x.strip() not in ("无策略触发", "无明显风险")]

def risk_labels(row):
    existing = _split_labels(row.get("风险标签", ""))
    if existing:
        labels = existing
    else:
        labels = _split_labels(row.get("防坑标签",""))
    seen, out = set(), []
    for label in labels:
        if label in ("无明显风险", "无策略触发"):
            continue
        if label not in seen:
            seen.add(label)
            out.append(label)
    return out

def risk_tags_html(row):
    return "".join(_tag_button(label, "tag-chip risk-tag", context=tag_context_for_row(row, label)) for label in risk_labels(row))

def strategy_tags_html(row):
    labels = _split_labels(row.get("策略标签", row.get("策略信号","")))
    seen, out = set(), []
    for label in labels:
        if label not in seen:
            seen.add(label)
            out.append(_tag_button(label, "tag-chip strategy-badge", context=tag_context_for_row(row, label)))
    return "".join(out)

def _risk_label_text(row):
    return "+".join(risk_labels(row))

def _suggested_position_for_level(level):
    return {
        "短线趋势股": "刺客仓",
        "趋势成长股": "卫星仓",
        "核心成长股": "核心仓",
        "备选观察": "观察仓",
        "观察仓": "观察仓",
        "剔除": "风险剔除",
    }.get(level, "观察仓")

def infer_candidate_level(row):
    pos = str(row.get("仓位类型",""))
    if pos == "刺客仓": return "短线趋势股"
    if pos == "卫星仓": return "趋势成长股"
    if pos == "核心仓": return "核心成长股"
    rv, roe, kxf = _f(row.get("营收同比%",0)), _f(row.get("ROE%",0)), _f(row.get("扣非净利润增速%",0))
    ret20 = _f(row.get("近20日涨幅%",0))
    amount = _f(row.get("成交额亿",0))
    turnover = _f(row.get("换手率%",0))
    vol = _f(row.get("量比", row.get("量比_K", 1)), 1)
    if rv > 15 and roe > 12 and kxf > 15:
        return "核心成长股"
    if bool(row.get("_ma20_up", False)) and 10 <= ret20 <= 35:
        return "趋势成长股"
    if 5 <= turnover <= 20 and vol > 1.5 and amount > 2:
        return "短线趋势股"
    if _f(row.get("综合评分",0)) >= 45:
        return "备选观察"
    return "剔除"

def load_review_panel():
    fields = ["指数","涨幅","量能","较上日","绿盘家数","红盘家数","大盘股","小盘股","涨停","跌停","ETF","沪深北两融","南向指数","主流","次主流","情绪","最高板"]
    if not os.path.exists(REVIEW_PANEL_FILE):
        return {field: "" for field in fields}, "未接入复盘数据源，当前为手动录入占位"
    try:
        with open(REVIEW_PANEL_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        panel = {field: str(data.get(field, "") or "").strip() for field in fields}
        if not any(v and v != "—" for v in panel.values()):
            return panel, "未接入复盘数据源，当前为手动录入占位"
        auto_count = sum(1 for v in panel.values() if v and v != "—")
        return panel, f"复盘数据源：自动/本地字段 {auto_count} 个，待手动字段 {len(fields) - auto_count} 个；空字段统一显示 —"
    except Exception as e:
        return {field: "" for field in fields}, f"复盘数据源读取失败：{e}"


def _review_guide_html():
    market_cols = ["指数","涨幅","量能","较上日","绿盘家数","红盘家数","大盘股","小盘股","涨停","跌停","ETF","沪深北两融","南向指数"]
    theme_cols = ["主流","次主流","情绪","最高板"]
    panel, note = load_review_panel()
    market_head = "".join(f"<th>{c}</th>" for c in market_cols)
    market_body = "".join(f"<td>{escape(panel.get(c) or '—')}</td>" for c in market_cols)
    theme_head = "".join(f"<th>{c}</th>" for c in theme_cols)
    theme_body = "".join(f"<td>{escape(panel.get(c) or '—')}</td>" for c in theme_cols)
    return f"""
  <div class="review-guide">
    <h2>A股复盘指南</h2>
    {f'<p class="source-note">{escape(note)}</p>' if note else ''}
    <table class="review-table wide-review">
      <tr>{market_head}</tr>
      <tr>{market_body}</tr>
    </table>
    <table class="review-table theme-review">
      <tr>{theme_head}</tr>
      <tr>{theme_body}</tr>
    </table>
  </div>"""


def _system_header_html(stats, mkt, candidate_total):
    stats = stats or {}
    source_bits = [
        "行情:腾讯/tdxpy",
        "Tushare:8000积分实测可用" if (stats.get("tushare_status") or {}).get("token_configured") else "Tushare:待配置/待注入环境变量",
        "财务:东财" if stats.get("financial_coverage", 0) else "财务:待确认",
        "行业:原始字段/映射/akshare",
        "复盘:本地JSON" if os.path.exists(REVIEW_PANEL_FILE) else "复盘:未接入",
    ]
    return f"""
  <div class="header">
    <h1>A股选股系统</h1>
    <div class="header-grid">
      <div><span>今日日期</span><strong>{TODAY}</strong></div>
      <div><span>数据更新时间</span><strong>{escape(str(stats.get('updated_at', datetime.now().strftime('%Y-%m-%d %H:%M:%S'))))}</strong></div>
      <div><span>候选股总数</span><strong>{int(candidate_total or 0)}</strong></div>
      <div><span>核心仓/卫星仓/刺客仓</span><strong>{int(stats.get('core_candidates', 0))}/{int(stats.get('satellite_candidates', 0))}/{int(stats.get('assassin_candidates', 0))}</strong></div>
      <div><span>当前数据源状态</span><strong>{escape('；'.join(source_bits))}</strong></div>
      <div><span>市场状态</span><strong>{'多头' if mkt.get('above_ma60', True) else '空头'}｜上证 {mkt.get('price', 0):.0f}</strong></div>
    </div>
  </div>"""


def _candidate_detail_table_html(df):
    if df is None or df.empty:
        return '<div class="watch-section"><h3>股票明细 / 观察仓</h3><p>今日无观察仓股票</p></div>'
    df = df[df.get("position_type", "") == "观察仓"].copy() if "position_type" in df.columns else df.copy()
    if df.empty:
        return '<div class="watch-section"><h3>股票明细 / 观察仓</h3><p>今日无观察仓股票</p></div>'
    df["_risk_count"] = df.apply(lambda r: _risk_label_count(r.get("风险标签", "")), axis=1)
    df = df.sort_values(["final_score", "data_confidence", "成交额亿", "_risk_count"], ascending=[False, False, False, True]).head(10)
    headers = ["股票", "行业", "建议仓位", "候选层级", "综合评分", "数据可信度", "策略标签", "风险标签", "低分原因"]
    rows = []
    for _, r in df.iterrows():
        strategy = strategy_tags_html(r)
        risk = risk_tags_html(r)
        rows.append(
            "<tr>"
            f"<td>{_stock_identity_html(r)}</td>"
            f"<td>{escape(str(_sector_text(r)))}</td>"
            f"<td>{escape(str(r.get('position_type', r.get('建议仓位类型',''))))}</td>"
            f"<td>{escape(str(r.get('candidate_level', r.get('候选层级',''))))}</td>"
            f"<td data-sort-value='{_f(r.get('final_score', r.get('综合评分',0))):.2f}'>{score_breakdown_html(r)}</td>"
            f"<td data-sort-value='{_f(r.get('data_confidence', r.get('data_completeness',0))):.2f}'>{_f(r.get('data_confidence', r.get('data_completeness',0))):.1f}%</td>"
            f"<td>{strategy}</td>"
            f"<td>{risk}</td>"
            f"<td>{escape(str(r.get('low_score_reason','')))}</td>"
            "</tr>"
        )
    head = "".join(f"<th>{h}</th>" for h in headers)
    return f"""
  <div class="watch-section">
    <h3>股票明细 / 观察仓</h3>
    <p class="source-note">观察仓：排除核心仓、卫星仓、刺客仓后，按综合评分、数据可信度、成交额和风险标签数量排序的最多10只备选观察标的。</p>
    <table class="sortable-table">
      <thead><tr>{head}</tr></thead>
      <tbody>{''.join(rows)}</tbody>
    </table>
  </div>"""


def _stats_html(stats):
    stats = stats or {}
    return f"""
  <div class="stats-panel">
    <div class="stats-title">候选池分层统计区</div>
    <div class="stats-grid">
      <div class="stat-card"><span>股票总数</span><strong>{int(stats.get('total_count', 0))}</strong></div>
      <div class="stat-card"><span>核心仓</span><strong>{int(stats.get('core_candidates', 0))}</strong></div>
      <div class="stat-card"><span>卫星仓</span><strong>{int(stats.get('satellite_candidates', 0))}</strong></div>
      <div class="stat-card"><span>刺客仓</span><strong>{int(stats.get('assassin_candidates', 0))}</strong></div>
      <div class="stat-card observe"><span>观察仓</span><strong>{int(stats.get('observation_count', 0))}</strong></div>
      <div class="stat-card risk"><span>风险剔除</span><strong>{int(stats.get('risk_removed', 0))}</strong></div>
    </div>
  </div>"""

# ======================== HTML报告生成 ========================
def generate_html_report(assassin, satellite, core, candidate_pool, mkt, zt_perf, zha_ban,
                          stats=None,
                          tema_map=None, dtb_map=None, holder_map=None, lockup_map=None,
                          all_selected=None):
    # 体温计计算
    temp = max(0, min(100, (zt_perf+2)*15 + (100-zha_ban)*0.2 + mkt.get("above_ma60",True)*10))
    temp_color = "#3498db" if temp<40 else ("#f39c12" if temp<70 else "#e74c3c")

    # 雷达图数据准备
    dimensions = ["短线势能","量能健康","基本面","趋势强度","筹码结构"]
    avg_assassin = [np.mean([r.get("短线综合评分",50) for _,r in assassin.iterrows()]) if not assassin.empty else 50,
                    np.mean([r.get("量能评分",50) for _,r in assassin.iterrows()]) if not assassin.empty else 50,
                    np.mean([r.get("综合评分",50) for _,r in assassin.iterrows()]) if not assassin.empty else 50,
                    np.mean([r.get("趋势强度得分",50) for _,r in assassin.iterrows()]) if not assassin.empty else 50,
                    np.mean([r.get("筹码位置得分",50) for _,r in assassin.iterrows()]) if not assassin.empty else 50]
    avg_sat = [np.mean([r.get("趋势强度得分",50) for _,r in satellite.iterrows()]) if not satellite.empty else 50,
               np.mean([r.get("量能评分",50) for _,r in satellite.iterrows()]) if not satellite.empty else 50,
               np.mean([r.get("综合评分",50) for _,r in satellite.iterrows()]) if not satellite.empty else 50,
               np.mean([r.get("趋势强度得分",50) for _,r in satellite.iterrows()]) if not satellite.empty else 50,
               np.mean([r.get("筹码位置得分",50) for _,r in satellite.iterrows()]) if not satellite.empty else 50]
    avg_core = [np.mean([r.get("综合评分",50) for _,r in core.iterrows()]) if not core.empty else 50,
                np.mean([r.get("筹码位置得分",50) for _,r in core.iterrows()]) if not core.empty else 50,
                np.mean([r.get("综合评分",50) for _,r in core.iterrows()]) if not core.empty else 50,
                np.mean([r.get("趋势强度得分",50) for _,r in core.iterrows()]) if not core.empty else 50,
                np.mean([r.get("筹码位置得分",50) for _,r in core.iterrows()]) if not core.empty else 50]

    tema_map   = tema_map   or {}
    dtb_map    = dtb_map    or {}
    holder_map = holder_map or {}
    lockup_map = lockup_map or {}
    tag_explanations_json = json.dumps(TAG_EXPLANATIONS, ensure_ascii=False)
    detail_df = candidate_pool
    header_html = _system_header_html(stats, mkt, len(all_selected) if all_selected is not None else len(candidate_pool))
    review_html = _review_guide_html()
    stats_html = _stats_html(stats)
    detail_table_html = _candidate_detail_table_html(detail_df)

    def card(row, color):
        name  = row.get("名称","")
        code  = row.get("代码","")
        pos   = row.get("position_type", row.get("仓位类型",""))
        score = _f(row.get("综合评分",0))
        roe   = row.get("ROE%",0) or 0
        rv    = row.get("营收同比%",0) or 0
        phase = row.get("量能阶段","")
        sector= _sector_text(row)
        level = str(row.get("候选层级","")).strip() or infer_candidate_level(row)
        suggested = str(row.get("建议仓位类型","")).strip() or pos
        confidence = _f(row.get("data_confidence", row.get("data_completeness", 0)), 0)

        # 基本面/技术评级
        fund_score = min(100, roe/25*50 + rv/30*50)
        fund_label, fund_color = rating_color(fund_score, [80,60,40,20], ["优秀","良好","一般","警惕","危险"])
        tech_score = 70 if "突破" in str(phase) or "转一致" in str(phase) else (60 if "缩量" in str(phase) else 50)
        tech_label, tech_color = rating_color(tech_score, [80,60,40,20], ["优秀","良好","一般","警惕","危险"])

        # 🔥 龙虎榜图标
        dtb = dtb_map.get(code,{})
        dtb_icon = " 🔥" if dtb.get("count_30d",0)>0 else ""
        dtb_tip = f"近30日上榜{dtb['count_30d']}次" if dtb.get("count_30d",0)>0 else ""

        # 题材标签（刺客仓显示）
        tema = tema_map.get(code,"")
        tema_html = ""
        if tema and pos=="刺客仓":
            tags = [t.strip() for t in tema.replace("；",";").replace("，",";").split(";") if t.strip()][:3]
            tema_html = "".join(_tag_button(t, "tag-chip tema-badge", context="同花顺热点题材归因，需人工核实新闻和公告。") for t in tags)

        # 股东户数箭头（核心仓显示）
        holder = holder_map.get(code,{})
        holder_html = ""
        if pos in ("核心仓","卫星仓") and holder:
            ratio = holder.get("change_ratio",0)
            arrow = "↓股东户数下降" if holder.get("declining_2") else ("↑股东户数上升" if ratio>0 else "→股东户数平稳")
            hcolor = "#16A34A" if holder.get("declining_2") else ("#DC2626" if ratio>0 else "#64748B")
            holder_html = f'<span style="color:{hcolor};font-size:0.8em;"> {arrow}{abs(ratio):.1f}%</span>'

        # 解禁预警橙色边框
        lockup = lockup_map.get(code,0)
        border_style = f"border-left: 4px solid {color};"
        if lockup>10:
            border_style = f"border: 2px solid #e67e22; border-left: 4px solid {color};"

        comment = ai_comment(row)
        return f"""
        <div class="stock-card {POSITION_CLASS.get(str(suggested), 'position-watch')}" style="{border_style}">
            <div class="stock-header">
                <span class="stock-name">{_stock_identity_html(row)}{dtb_icon}</span>
                {f'<span class="dtb-tip">{dtb_tip}</span>' if dtb_tip else ''}
                <span class="stock-score" style="color:{color};">{score:.0f}</span>
            </div>
            <div class="stock-mainline">行业：{escape(str(sector))}｜建议仓位：{escape(str(suggested))}｜候选层级：{escape(str(level))}｜数据可信度：{confidence:.0f}%{holder_html}{f'｜解禁{lockup:.0f}%' if lockup>10 else ''}</div>
            <div class="score-slot">{score_breakdown_html(row)}</div>
            <div class="ratings"><span class="tag-label">策略标签</span>
                {tema_html}
                {strategy_tags_html(row)}
            </div>
            <div class="ratings risk-row"><span class="tag-label">风险标签</span>
                {risk_tags_html(row)}
            </div>
        </div>"""

    assassin_cards = "\n".join(card(row, "#EA580C") for _, row in assassin.head(TOP_PER_SECTION).iterrows())
    satellite_cards = "\n".join(card(row, "#4F46E5") for _, row in satellite.head(TOP_PER_SECTION).iterrows())
    core_cards = "\n".join(card(row, "#BE123C") for _, row in core.head(TOP_PER_SECTION).iterrows())
    def _avg_col(frame, col):
        if frame.empty or col not in frame.columns:
            return 0.0
        return float(pd.to_numeric(frame[col], errors="coerce").fillna(0).head(TOP_PER_SECTION).mean())
    candidate_rows = ""
    if not candidate_pool.empty:
        candidate_rows = "<table><tr><th>股票</th><th>候选层级</th><th>建议仓位类型</th><th>综合评分</th><th>行业</th><th>触发策略</th><th>风险标签</th><th>AI点评</th></tr>"
        for _, r in candidate_pool.iterrows():
            level = str(r.get("候选层级","")).strip() or infer_candidate_level(r)
            suggested = str(r.get("建议仓位类型","")).strip() or _suggested_position_for_level(level)
            candidate_rows += (
                f"<tr><td>{_stock_identity_html(r)}</td>"
                f"<td>{_tag_button(level, 'tag-chip level-tag')}</td>"
                f"<td>{_tag_button(suggested, 'tag-chip position-tag')}</td>"
                f"<td>{_f(r.get('综合评分',0)):.1f}</td>"
                f"<td>{escape(str(_sector_text(r)))}</td>"
                f"<td>{strategy_tags_html(r)}</td>"
                f"<td>{risk_tags_html(r)}</td>"
                f"<td>{escape(str(ai_comment(r)))}</td></tr>"
            )
        candidate_rows += "</table>"

    html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<title>选股报告 {TODAY}</title>
<style>
body {{ font-family: 'Segoe UI', Roboto, sans-serif; background: #f5f7fa; margin: 0; padding: 20px; color: #2c3e50; }}
.container {{ max-width: 1400px; margin: 0 auto; }}
.header {{ padding: 20px; background: white; border-radius: 12px; margin-bottom: 16px; box-shadow: 0 2px 8px rgba(0,0,0,0.05); }}
.header h1 {{ margin: 0; font-size: 1.8em; }}
.header-grid {{ display: grid; grid-template-columns: repeat(3, minmax(180px, 1fr)); gap: 10px; margin-top: 14px; }}
.header-grid div {{ border: 1px solid #e8edf1; border-radius: 8px; padding: 10px; background: #fbfcfd; }}
.header-grid span {{ display: block; color: #6b7b88; font-size: 0.82em; margin-bottom: 4px; }}
.header-grid strong {{ font-size: 0.96em; color: #2c3e50; }}
.mkt-temp {{ display: flex; align-items: center; justify-content: center; margin-top: 10px; }}
.temp-bar {{ width: 300px; height: 20px; background: #ecf0f1; border-radius: 10px; overflow: hidden; margin: 0 10px; }}
.temp-fill {{ height: 100%; width: {temp}%; background: {temp_color}; transition: width 0.5s; }}
.review-guide, .stats-panel {{ background: white; padding: 16px; border-radius: 8px; margin-bottom: 16px; box-shadow: 0 2px 8px rgba(0,0,0,0.05); }}
.review-guide h2, .stats-title {{ margin: 0 0 10px; font-size: 1.15em; font-weight: 700; }}
.review-table {{ width: 100%; border-collapse: collapse; table-layout: fixed; margin-top: 8px; }}
.review-table th, .review-table td {{ border: 1px solid #dfe6e9; padding: 7px 6px; text-align: center; font-size: 0.82em; min-height: 28px; }}
.review-table th {{ background: #f3f6f8; font-weight: 700; color: #2c3e50; }}
.review-table td {{ color: #7f8c8d; background: #fff; }}
.source-note, .muted {{ color: #7f8c8d; font-size: 0.82em; }}
.wide-review {{ min-width: 1100px; }}
.review-guide {{ overflow-x: auto; }}
.stats-grid {{ display: grid; grid-template-columns: repeat(7, minmax(110px, 1fr)); gap: 10px; }}
.stat-card {{ border: 1px solid #e8edf1; border-radius: 8px; padding: 10px; background: #fbfcfd; }}
.stat-card span {{ display: block; color: #6b7b88; font-size: 0.82em; }}
.stat-card strong {{ display: block; color: #2c3e50; font-size: 1.6em; margin-top: 4px; }}
.stat-card.risk strong {{ color: #c0392b; }}
.stats-detail {{ display: grid; grid-template-columns: 1fr 1fr; gap: 16px; margin-top: 12px; }}
.stats-detail h4 {{ margin: 0 0 8px; font-size: 0.95em; }}
.top-score-list {{ margin: 0; padding-left: 18px; }}
.top-score-list li {{ margin-bottom: 4px; }}
.top-score-list span {{ float: right; font-weight: 700; max-width: 52%; text-align: right; }}
.risk-list span {{ color: #c0392b; }}
.audit-summary {{ grid-column: 1 / -1; }}
.audit-row {{ display: flex; flex-wrap: wrap; gap: 6px; }}
.audit-pill {{ background: #eef3f7; color: #34495e; border-radius: 4px; padding: 4px 7px; font-size: 0.82em; }}
.sections {{ display: flex; gap: 20px; margin-bottom: 20px; flex-wrap: wrap; }}
.section {{ flex: 1; min-width: 350px; background: white; border-radius: 8px; padding: 18px; box-shadow: 0 2px 8px rgba(0,0,0,0.05); }}
.section-title {{ font-size: 1.25em; font-weight: bold; margin-bottom: 15px; display: flex; align-items: center; }}
.avg-score {{ margin-left: 10px; font-size: 0.8em; color: #7f8c8d; }}
.stock-card {{ background: #f8f9fa; border-radius: 8px; padding: 12px; margin-bottom: 10px; }}
.stock-header {{ display: flex; align-items: baseline; gap: 10px; margin-bottom: 5px; }}
.stock-code {{ font-family: monospace; font-size: 1.1em; color: #34495e; }}
.stock-name {{ font-weight: bold; }}
.stock-meta {{ font-weight: 500; color: #60707c; margin-left: 4px; }}
.stock-name a, .watch-section a {{ color: inherit; text-decoration: none; }}
.stock-name a:hover, .watch-section a:hover {{ color: #2980b9; text-decoration: underline; }}
.stock-score {{ margin-left: auto; font-size: 1.3em; font-weight: bold; }}
.stock-sector {{ font-size: 0.85em; color: #7f8c8d; }}
.stock-mainline {{ font-size: 0.85em; color: #34495e; margin-top: 5px; }}
.ratings {{ margin: 8px 0; display: flex; gap: 6px; flex-wrap: wrap; }}
.tag-chip {{ border: 1px solid transparent; cursor: pointer; color: #334155; padding: 3px 8px; border-radius: 4px; font-size: 0.78em; line-height: 1.45; font-family: inherit; background: #eef2f7; }}
.tag-chip:hover {{ filter: brightness(0.95); transform: translateY(-1px); }}
.rating-badge {{ background: #7f8c8d; }}
.phase-tag {{ background: #6c7a89; }}
.tema-badge {{ background: #8e44ad; }}
.strategy-badge {{ background: #16a085; }}
.position-tag {{ background: #34495e; }}
.level-tag {{ background: #2d7d9a; }}
.risk-tag {{ background: #c0392b; }}
.neutral-tag {{ background: #95a5a6; }}
.dtb-tip {{ font-size: 0.75em; color: #e67e22; }}
.ai-comment {{ font-size: 0.85em; color: #2c3e50; margin-top: 5px; }}
.watch-section {{ background: white; border-radius: 8px; padding: 20px; box-shadow: 0 2px 8px rgba(0,0,0,0.05); margin-bottom: 20px; overflow-x: auto; }}
.watch-section table {{ width: 100%; border-collapse: collapse; }}
.watch-section th, .watch-section td {{ border: 1px solid #ecf0f1; padding: 8px; text-align: left; vertical-align: top; }}
.sortable-table th {{ cursor: pointer; user-select: none; background: #f3f6f8; }}
.sortable-table th::after {{ content: ' ↕'; color: #95a5a6; font-size: 0.75em; }}
.risk-brief {{ background: white; border-radius: 8px; padding: 20px; box-shadow: 0 2px 8px rgba(0,0,0,0.05); line-height: 1.8; }}
.tag-modal {{ position: fixed; inset: 0; display: none; align-items: center; justify-content: center; background: rgba(44,62,80,0.35); z-index: 50; padding: 20px; }}
.tag-modal.open {{ display: flex; }}
.tag-modal-card {{ background: white; border-radius: 8px; max-width: 560px; width: 100%; padding: 20px; box-shadow: 0 10px 30px rgba(0,0,0,0.18); }}
.tag-modal-card h3 {{ margin: 0 0 12px; }}
.tag-modal-card dl {{ margin: 0; display: grid; grid-template-columns: 110px 1fr; gap: 8px 12px; }}
.tag-modal-card dt {{ color: #60707c; font-weight: 700; }}
.tag-modal-card dd {{ margin: 0; }}
.tag-modal-close {{ float: right; border: 0; background: #ecf0f1; border-radius: 4px; padding: 5px 10px; cursor: pointer; }}
body {{ background: #F8FAFC; color: #172033; }}
.header, .review-guide, .stats-panel, .section, .watch-section, .risk-brief {{ background: #FFFFFF; border: 1px solid #E5E7EB; border-radius: 8px; box-shadow: 0 6px 18px rgba(15,23,42,0.05); }}
.header-grid div, .stat-card {{ border-radius: 8px; border: 1px solid #E5E7EB; background: #F9FAFB; }}
.stats-grid {{ grid-template-columns: repeat(6, minmax(110px, 1fr)); }}
.stat-card:nth-child(2), .position-core {{ background: #FFF1F2; color: #BE123C; border-color: #FDA4AF; }}
.stat-card:nth-child(3), .position-satellite {{ background: #EEF2FF; color: #4F46E5; border-color: #A5B4FC; }}
.stat-card:nth-child(4), .position-assassin {{ background: #FFF7ED; color: #EA580C; border-color: #FDBA74; }}
.stat-card.observe, .position-watch {{ background: #F0FDFA; color: #0F766E; border-color: #5EEAD4; }}
.stat-card.risk, .position-risk {{ background: #F3F4F6; color: #6B7280; border-color: #D1D5DB; }}
.stat-card strong {{ color: currentColor; }}
.sections {{ display: grid; grid-template-columns: repeat(3, minmax(280px, 1fr)); gap: 16px; }}
.section {{ min-width: 0; }}
.section-title {{ color: #111827; justify-content: space-between; gap: 8px; }}
.stock-card {{ border: 1px solid #E5E7EB; border-radius: 8px; padding: 12px; margin-bottom: 12px; box-shadow: 0 4px 12px rgba(15,23,42,0.04); }}
.stock-header {{ align-items: center; }}
.stock-mainline {{ color: #334155; line-height: 1.65; margin-top: 6px; }}
.stock-score {{ font-size: 1.4em; }}
.ratings {{ align-items: center; margin: 8px 0 0; }}
.tag-label {{ font-size: 0.76em; color: #64748B; margin-right: 2px; min-width: 52px; }}
.tag-chip {{ border-radius: 6px; padding: 3px 8px; background: #F8FAFC; border: 1px solid #CBD5E1; color: #64748B; }}
.risk-row:empty {{ display: none; }}
.score-slot {{ margin-top: 8px; }}
.score-details {{ display: inline-block; width: 100%; }}
.score-details > summary {{ cursor: pointer; list-style: none; display: inline-flex; align-items: center; gap: 4px; padding: 5px 9px; border-radius: 6px; background: #F8FAFC; border: 1px solid #CBD5E1; color: #334155; font-weight: 700; }}
.score-details > summary::-webkit-details-marker, .dimension-detail > summary::-webkit-details-marker {{ display: none; }}
.score-panel {{ margin-top: 8px; display: grid; gap: 7px; }}
.dimension-detail {{ border-radius: 8px; border: 1px solid #E5E7EB; overflow: hidden; background: #FFFFFF; }}
.dimension-detail > summary {{ cursor: pointer; list-style: none; padding: 8px 10px; font-size: 0.86em; font-weight: 700; }}
.dim-industry > summary {{ background: #FFF7ED; color: #EA580C; }}
.dim-unique > summary {{ background: #F3E8FF; color: #7C3AED; }}
.dim-performance > summary {{ background: #EAFBF1; color: #16A34A; }}
.dim-chip > summary {{ background: #FFE4E6; color: #BE123C; }}
.dim-hold > summary {{ background: #E8F3FF; color: #2563EB; }}
.dimension-body {{ padding: 8px; display: grid; gap: 6px; background: #FFFFFF; }}
.score-item-group {{ border-radius: 8px; padding: 7px 8px; }}
.score-item-group strong {{ display: block; margin-bottom: 4px; font-size: 0.82em; }}
.score-item-group ul {{ margin: 0; padding-left: 16px; }}
.score-item-group li {{ margin: 2px 0; }}
.score-item-group span {{ font-weight: 700; }}
.score-item-group em {{ display: block; font-style: normal; color: inherit; opacity: 0.82; }}
.score-item-group.bonus {{ background: #EAFBF1; color: #16A34A; }}
.score-item-group.penalty {{ background: #FFECEC; color: #DC2626; }}
.score-item-group.neutral {{ background: #F8FAFC; color: #64748B; }}
.watch-section td .score-details {{ min-width: 210px; }}
.risk-excluded {{ background: #FFFFFF; border: 1px solid #D1D5DB; border-radius: 8px; padding: 14px 16px; margin-bottom: 20px; color: #6B7280; }}
.risk-excluded summary {{ cursor: pointer; font-weight: 700; }}
@media (max-width: 900px) {{
  .header-grid {{ grid-template-columns: 1fr; }}
  .stats-grid {{ grid-template-columns: repeat(2, 1fr); }}
  .stats-detail {{ grid-template-columns: 1fr; }}
  .sections {{ grid-template-columns: 1fr; }}
  .watch-section table {{ min-width: 960px; }}
}}
</style>
</head>
<body>
<div class="container">
  {header_html}
  {review_html}
  {stats_html}
  <div class="sections">
    <div class="section position-core" style="border-top: 3px solid #FDA4AF;">
      <div class="section-title">核心仓<span class="avg-score">均分 {_avg_col(core, '综合评分'):.1f}</span></div>
      {core_cards if not core.empty else '<p>今日无符合核心仓标的</p>'}
    </div>
    <div class="section position-satellite" style="border-top: 3px solid #A5B4FC;">
      <div class="section-title">卫星仓<span class="avg-score">均分 {_avg_col(satellite, '趋势强度得分'):.1f}</span></div>
      {satellite_cards if not satellite.empty else '<p>今日无符合卫星仓标的</p>'}
    </div>
    <div class="section position-assassin" style="border-top: 3px solid #FDBA74;">
      <div class="section-title">刺客仓<span class="avg-score">均分 {_avg_col(assassin, '短线综合评分'):.1f}</span></div>
      {assassin_cards if not assassin.empty else '<p>今日无符合刺客仓标的</p>'}
    </div>
  </div>
  {detail_table_html}
  <details class="risk-excluded">
    <summary>风险剔除（默认折叠）｜{int((stats or {}).get('risk_removed', 0))} 只</summary>
    <p>第0层排雷、解禁预警等规则剔除的标的只统计数量；缺数据不会触发风险剔除。</p>
  </details>
  <div class="risk-brief">
    <h3>风控简报</h3>
    <p>市场环境：{'多头' if mkt.get('above_ma60',True) else '空头'}，昨日涨停表现 {zt_perf:+.1f}%，炸板率 {zha_ban:.0f}%</p>
    <p>建议总仓位 ≤ 70%，三仓各保留 5 只候选，按信号强弱分批执行。</p>
    <p>单笔止损不超过 -2%，连续亏损两笔请减半仓位，三笔暂停刺客仓操作。</p>
  </div>
</div>
<div class="tag-modal" id="tagModal" role="dialog" aria-modal="true" aria-labelledby="tagModalTitle">
  <div class="tag-modal-card">
    <button type="button" class="tag-modal-close" id="tagModalClose">关闭</button>
    <h3 id="tagModalTitle">标签解释</h3>
    <dl>
      <dt>为什么触发</dt><dd id="tagWhy"></dd>
      <dt>触发条件</dt><dd id="tagConditions"></dd>
      <dt>使用指标</dt><dd id="tagLogic"></dd>
      <dt>仓位影响</dt><dd id="tagPosition"></dd>
      <dt>标签类型</dt><dd id="tagEffect"></dd>
      <dt>本股上下文</dt><dd id="tagContext"></dd>
    </dl>
  </div>
</div>
<script>
const TAG_EXPLANATIONS = {tag_explanations_json};
const modal = document.getElementById('tagModal');
const fields = {{
  title: document.getElementById('tagModalTitle'),
  why: document.getElementById('tagWhy'),
  conditions: document.getElementById('tagConditions'),
  logic: document.getElementById('tagLogic'),
  position: document.getElementById('tagPosition'),
  effect: document.getElementById('tagEffect'),
  context: document.getElementById('tagContext')
}};
function fallbackExplanation(tag) {{
  return {{
    explanation: '该标签来自题材、风险或系统辅助分类，需要结合当日数据复核。',
    trigger_condition: '系统未配置专属阈值说明，按标签来源字段展示。',
    data_required: [],
    position_impact: '不直接改变仓位，需结合综合评分和风险标签。',
    missing_data_policy: '缺失数据不直接判定为风险。',
    effect: '辅助提示'
  }};
}}
document.querySelectorAll('[data-tag]').forEach((el) => {{
  el.addEventListener('click', () => {{
    const tag = el.dataset.tag || '标签';
    const info = TAG_EXPLANATIONS[tag] || fallbackExplanation(tag);
    fields.title.textContent = tag;
    fields.why.textContent = info.explanation || info.why || '';
    fields.conditions.textContent = info.trigger_condition || info.trigger || info.conditions || '';
    fields.logic.textContent = Array.isArray(info.data_required) ? info.data_required.join('、') : (info.fields || info.logic || '');
    fields.position.textContent = info.position_impact || info.position || '';
    fields.effect.textContent = (info.type ? info.type + ' / ' : '') + (info.effect || '');
    fields.context.textContent = (el.dataset.context || '本标签按当前行数据触发。') + (info.missing_data_policy ? '；' + info.missing_data_policy : (info.missing_policy ? '；' + info.missing_policy : ''));
    modal.classList.add('open');
  }});
}});
document.querySelectorAll('.sortable-table').forEach((table) => {{
  table.querySelectorAll('th').forEach((th, index) => {{
    th.addEventListener('click', () => {{
      const tbody = table.tBodies[0];
      const rows = Array.from(tbody.rows);
      const asc = th.dataset.sortAsc !== 'true';
      table.querySelectorAll('th').forEach((h) => delete h.dataset.sortAsc);
      th.dataset.sortAsc = asc ? 'true' : 'false';
      rows.sort((a, b) => {{
        const av = a.cells[index]?.dataset.sortValue || a.cells[index]?.innerText || '';
        const bv = b.cells[index]?.dataset.sortValue || b.cells[index]?.innerText || '';
        const an = Number(av), bn = Number(bv);
        const cmp = Number.isFinite(an) && Number.isFinite(bn) ? an - bn : av.localeCompare(bv, 'zh-Hans-CN');
        return asc ? cmp : -cmp;
      }});
      rows.forEach((row) => tbody.appendChild(row));
    }});
  }});
}});
document.getElementById('tagModalClose').addEventListener('click', () => modal.classList.remove('open'));
modal.addEventListener('click', (e) => {{ if (e.target === modal) modal.classList.remove('open'); }});
document.addEventListener('keydown', (e) => {{ if (e.key === 'Escape') modal.classList.remove('open'); }});
</script>
</body>
</html>"""
    return html

# ======================== 短线得分预计算 ========================
def _precompute_short(df, main_sectors, zt_pool, zha_ban):
    def _row(row):
        sp = compute_short_power(row, main_sectors, zt_pool, zha_ban)
        vp, va = classify_volume_phase(row)
        vs = score_volume(row, vp, va)
        return pd.Series({
            "短线势能评分": sp, "量能阶段": vp,
            "量能评分": vs, "短线综合评分": round(sp*0.5 + vs*0.3 + 50*0.2, 1)
        })
    ss = df.apply(_row, axis=1)
    return pd.concat([df.reset_index(drop=True), ss.reset_index(drop=True)], axis=1)

def _num_series(df, col, default=0):
    if col in df.columns:
        return pd.to_numeric(df[col], errors="coerce").fillna(default)
    return pd.Series(default, index=df.index)

def _ths_name_link(code, name):
    code = str(code).zfill(6)
    return (f'<a href="https://stockpage.10jqka.com.cn/{escape(code)}/" '
            f'target="_blank" rel="noopener noreferrer">{escape(str(name))}</a>')

def _sector_text(row):
    for col in ("industry", "行业"):
        sector = str(row.get(col, "")).strip()
        if _valid_industry(sector, row.get("名称", "")):
            return sector
    return "行业待补充"

def _take_exclusive(pool, selected_codes, count):
    if pool.empty:
        return pool.head(0).copy()
    picked = pool[~pool["代码"].isin(selected_codes)].head(count).copy()
    selected_codes.update(picked["代码"].astype(str).tolist())
    return picked

def _fill_from_observation(current, source, selected_codes, count, sort_col):
    need = count - len(current)
    if need <= 0:
        return current
    extra = (source[~source["代码"].isin(selected_codes)]
             .sort_values(sort_col, ascending=False)
             .head(need)
             .copy())
    selected_codes.update(extra["代码"].astype(str).tolist())
    return pd.concat([current, extra], ignore_index=True).drop_duplicates("代码")

def select_exclusive_positions(df):
    """三仓独立筛选后互斥；不足时从观察池按对应排序字段补位。"""
    if df.empty:
        empty = df.copy()
        return empty, empty, empty, empty

    d = df.copy()
    d["代码"] = d["代码"].astype(str).str.zfill(6)
    d["仓位类型"] = "观察仓"

    turnover = _num_series(d, "换手率%")
    amount = _num_series(d, "成交额亿")
    spot_vol_ratio = _num_series(d, "量比")
    k_vol_ratio = _num_series(d, "量比_K", 1)
    vol_ratio = spot_vol_ratio.where(spot_vol_ratio > 0, k_vol_ratio)
    ret20 = _num_series(d, "近20日涨幅%")
    revenue = _num_series(d, "营收同比%")
    roe = _num_series(d, "ROE%")
    kxf = _num_series(d, "扣非净利润增速%")
    dtb_veto = d["_dtb_assassin_veto"].fillna(False).astype(bool) if "_dtb_assassin_veto" in d.columns else pd.Series(False, index=d.index)
    ma20_up = d["_ma20_up"].fillna(False).astype(bool) if "_ma20_up" in d.columns else pd.Series(False, index=d.index)

    assassin_pool = d[
        (turnover >= 5) & (turnover <= 20) &
        (vol_ratio > 1.5) &
        (amount > 2) &
        (~dtb_veto)
    ].sort_values("短线综合评分", ascending=False)

    satellite_pool = d[
        ma20_up &
        (ret20 >= 10) & (ret20 <= 35)
    ].sort_values("趋势强度得分", ascending=False)

    core_pool = d[
        (revenue > 15) &
        (roe > 12) &
        (kxf > 15)
    ].sort_values("综合评分", ascending=False)

    selected_codes = set()
    core = _take_exclusive(core_pool, selected_codes, TOP_PER_SECTION)
    satellite = _take_exclusive(satellite_pool, selected_codes, TOP_PER_SECTION)
    assassin = _take_exclusive(assassin_pool, selected_codes, TOP_PER_SECTION)

    observation = d[(d["综合评分"] >= 45)].copy()
    core = _fill_from_observation(core, observation, selected_codes, TOP_PER_SECTION, "综合评分")
    satellite = _fill_from_observation(satellite, observation, selected_codes, TOP_PER_SECTION, "趋势强度得分")
    assassin = _fill_from_observation(assassin, observation, selected_codes, TOP_PER_SECTION, "短线综合评分")

    core["仓位类型"] = "核心仓"
    satellite["仓位类型"] = "卫星仓"
    assassin["仓位类型"] = "刺客仓"
    core["候选层级"] = "核心成长股"
    satellite["候选层级"] = "趋势成长股"
    assassin["候选层级"] = "短线趋势股"
    core["建议仓位类型"] = "核心仓"
    satellite["建议仓位类型"] = "卫星仓"
    assassin["建议仓位类型"] = "刺客仓"

    selected_codes = set(pd.concat([core, satellite, assassin], ignore_index=True)["代码"].astype(str))
    candidate_pool = (d[(d["综合评分"] >= 45) & ~d["代码"].isin(selected_codes)]
                      .sort_values("综合评分", ascending=False)
                      .head(80)
                      .copy())
    candidate_pool["仓位类型"] = "观察仓"
    candidate_pool["候选层级"] = "备选观察"
    candidate_pool["建议仓位类型"] = "观察仓"
    return assassin, satellite, core, candidate_pool


POSITION_SORT_ORDER = {"核心仓": 0, "卫星仓": 1, "刺客仓": 2, "观察仓": 3, "风险剔除": 4, "剔除": 4}
POSITION_CLASS = {
    "核心仓": "position-core",
    "卫星仓": "position-satellite",
    "刺客仓": "position-assassin",
    "观察仓": "position-watch",
    "风险剔除": "position-risk",
}


def normalize_position_type(value, level=""):
    text = str(value or "").strip()
    if text == "观察":
        return "观察仓"
    if text == "额外候选池":
        return "观察仓"
    if text in ("核心仓", "卫星仓", "刺客仓", "观察仓", "风险剔除"):
        return text
    if text == "剔除":
        return "风险剔除"
    return _suggested_position_for_level(level or "备选观察")


def _final_score_value(row):
    val = row.get("综合评分", row.get("final_score", None))
    if _is_missing_value(val):
        val = row.get("my_score", None)
    return round(_f(val, 0), 1)


def _field_missing_names(row):
    return [spec["name"] for spec in DATA_AUDIT_FIELDS if not _has_any_value(row, spec["cols"])]


def _data_completeness_from_missing(missing):
    total = len(DATA_AUDIT_FIELDS)
    return round((total - len(missing)) / total * 100, 1) if total else 100.0


def _dimension_completeness(row):
    present = {spec["name"]: _has_any_value(row, spec["cols"]) for spec in DATA_AUDIT_FIELDS}
    out = {}
    for dim, names in SCORING_DIMENSIONS.items():
        if not names:
            out[dim] = 100.0
        else:
            out[dim] = round(sum(1 for name in names if present.get(name, False)) / len(names) * 100, 1)
    return out


def _score_reason(row):
    reasons = []
    if _f(row.get("final_score", row.get("综合评分", 0))) >= 80:
        reasons.append("综合评分靠前")
    if _f(row.get("营收同比%"), -999) >= 20:
        reasons.append("营收增长较快")
    if _f(row.get("扣非净利润增速%"), -999) >= 20:
        reasons.append("扣非利润增长较快")
    if _f(row.get("ROE%"), -999) >= 15:
        reasons.append("ROE较好")
    if "RPS强势" in str(row.get("策略标签", "")):
        reasons.append("相对强度靠前")
    if "海龟突破" in str(row.get("策略标签", "")):
        reasons.append("突破前高")
    if "均线多头" in str(row.get("策略标签", "")):
        reasons.append("均线结构较好")
    return _safe_join(reasons) or "暂未形成明确高分因子"


def _low_score_reason(row):
    reasons = []
    missing = _split_labels(row.get("missing_fields", ""), sep="；")
    if missing:
        reasons.append(f"缺少{_safe_join(missing[:6], '、')}等字段，相关维度按保守中性分处理")
    if _f(row.get("ROE%"), 999) < 5:
        reasons.append("ROE偏低")
    if _f(row.get("营收同比%"), 999) < 0:
        reasons.append("营收同比为负")
    if _f(row.get("扣非净利润增速%"), 999) < 0:
        reasons.append("扣非利润增速为负")
    if _f(row.get("趋势强度得分"), 100) < 40:
        reasons.append("趋势强度不足")
    risks = _split_labels(row.get("风险标签", ""))
    if risks:
        reasons.append(f"触发风险信号：{_safe_join(risks[:4], '、')}")
    if _f(row.get("final_score", row.get("综合评分", 0))) < 60 and not reasons:
        reasons.append("分数低于60，需等待更多确认")
    return _safe_join(reasons) or "无明显低分项"


def _tag_explanation_text(tags):
    parts = []
    for tag in tags:
        info = TAG_EXPLANATIONS.get(tag, {})
        if info:
            parts.append(f"{tag}: {info.get('effect','')}；{info.get('explanation','')}")
    return " | ".join(parts)


def _risk_label_count(value):
    return len(_split_labels(value))


SEVERE_RISK_TAGS = {"杀猪盘嫌疑", "庄股嫌疑", "高位筹码松动", "获利盘压力", "流动性陷阱", "报表疑点", "减持风险", "商誉风险", "质押风险", "估值透支"}


def _has_severe_risk(row):
    risks = set(_split_labels(row.get("风险标签", "")))
    return bool(risks & SEVERE_RISK_TAGS)


def enrich_factor_tag_fields(df):
    out = df.copy()
    if out.empty:
        return out
    strategy_values, risk_values, source_values, unknown_values = [], [], [], []
    for _, row in out.iterrows():
        generated = generate_factor_tags(row)
        strategy_tags = generated.get("strategy_tags", [])
        risk_tags = generated.get("risk_tags", [])
        strategy_values.append("+".join(strategy_tags))
        risk_values.append("+".join(risk_tags))
        source_values.append(json.dumps(generated.get("source", {}), ensure_ascii=False))
        unknown_values.append("+".join(generated.get("unknown_tags", [])))
    out["策略标签"] = strategy_values
    out["风险标签"] = risk_values
    out["tag_sources"] = source_values
    out["unknown_tag"] = unknown_values
    return out


def finalize_candidate_output(df):
    out = df.copy()
    if out.empty:
        return out
    out["代码"] = out["代码"].astype(str).str.zfill(6)
    if "候选层级" not in out.columns:
        out["候选层级"] = out.apply(infer_candidate_level, axis=1)
    out["candidate_level"] = out["候选层级"].replace({"": "备选观察", "观察": "备选观察", "普通观察": "备选观察"}).fillna("备选观察")
    if "建议仓位类型" not in out.columns:
        out["建议仓位类型"] = out["candidate_level"].map(_suggested_position_for_level)
    out["position_type"] = out.apply(lambda r: normalize_position_type(r.get("建议仓位类型", r.get("仓位类型", "")), r.get("candidate_level", "")), axis=1)
    out["建议仓位类型"] = out["position_type"]
    out["final_score"] = out.apply(_final_score_value, axis=1)
    out["综合评分"] = out["final_score"]
    out["成交额亿"] = pd.to_numeric(out.get("成交额亿", 0), errors="coerce").fillna(0)
    rank_order = out["position_type"].map(lambda x: POSITION_SORT_ORDER.get(x, 9))
    out = out.assign(_rank_order=rank_order).sort_values(["final_score", "_rank_order", "成交额亿"], ascending=[False, True, False]).reset_index(drop=True)
    out["score_rank"] = np.arange(1, len(out) + 1)

    missing_values, completeness_values, confidence_values, dimension_values = [], [], [], []
    auto_values, manual_values = [], []
    for _, row in out.iterrows():
        missing = _field_missing_names(row)
        completeness = _data_completeness_from_missing(missing)
        dimension = _dimension_completeness(row)
        dim_avg = float(np.mean(list(dimension.values()))) if dimension else completeness
        confidence = round(_clamp(completeness * 0.7 + dim_avg * 0.3, 0, 100), 1)
        present_auto = [spec["name"] for spec in DATA_AUDIT_FIELDS if spec["name"] in AUTO_SCORE_FIELD_NAMES and spec["name"] not in missing]
        manual_needed = [spec["name"] for spec in DATA_AUDIT_FIELDS if spec["name"] in missing and spec.get("external")]
        missing_values.append(_safe_join(missing))
        completeness_values.append(completeness)
        confidence_values.append(confidence)
        dimension_values.append(json.dumps(dimension, ensure_ascii=False))
        auto_values.append(_safe_join(present_auto))
        manual_values.append(_safe_join(manual_needed))
    out["missing_fields"] = missing_values
    out["data_completeness"] = completeness_values
    out["data_confidence"] = confidence_values
    out["dimension_completeness"] = dimension_values
    out["auto_score_fields"] = auto_values
    out["manual_score_fields"] = manual_values
    out["score_reason"] = out.apply(_score_reason, axis=1)
    out["low_score_reason"] = out.apply(_low_score_reason, axis=1)
    out["tag_explanations"] = out.apply(lambda r: _tag_explanation_text(_split_labels(r.get("策略标签", "")) + _split_labels(r.get("风险标签", ""))), axis=1)
    out["_position_order"] = out["position_type"].map(lambda x: POSITION_SORT_ORDER.get(x, 9))
    out = out.sort_values(["_position_order", "final_score", "成交额亿"], ascending=[True, False, False]).reset_index(drop=True)
    return out.drop(columns=["_position_order", "_rank_order"], errors="ignore")


def apply_extra_candidate_pool_rules(df):
    out = df.copy()
    if out.empty:
        return out
    core_positions = {"核心仓", "卫星仓", "刺客仓"}
    base_mask = ~out["position_type"].isin(core_positions)
    out.loc[base_mask, "position_type"] = "观察仓"
    out.loc[base_mask, "candidate_level"] = "备选观察"
    out.loc[base_mask, "候选层级"] = "备选观察"
    out.loc[base_mask, "建议仓位类型"] = "观察仓"

    risk_counts = out.apply(lambda r: _risk_label_count(r.get("风险标签", "")), axis=1)
    eligible = (
        base_mask
        & (pd.to_numeric(out["final_score"], errors="coerce").fillna(0) >= 45)
        & ~out.apply(_has_severe_risk, axis=1)
    )
    observation_codes = (
        out[eligible].assign(_risk_count=risk_counts[eligible])
        .sort_values(["final_score", "data_confidence", "成交额亿", "_risk_count"], ascending=[False, False, False, True])
        .head(10)["代码"]
        .astype(str)
        .tolist()
    )
    observation_mask = out["代码"].astype(str).isin(observation_codes)
    keep_mask = out["position_type"].isin(core_positions) | observation_mask
    out = out[keep_mask].copy()
    out.loc[observation_mask.loc[out.index], "position_type"] = "观察仓"
    out.loc[observation_mask.loc[out.index], "candidate_level"] = "备选观察"
    out.loc[observation_mask.loc[out.index], "候选层级"] = "备选观察"
    out.loc[observation_mask.loc[out.index], "建议仓位类型"] = "观察仓"
    out["_position_order"] = out["position_type"].map(lambda x: POSITION_SORT_ORDER.get(x, 9))
    out = out.sort_values(["_position_order", "final_score", "data_confidence", "成交额亿"], ascending=[True, False, False, False]).reset_index(drop=True)
    return out.drop(columns=["_position_order"], errors="ignore")


def build_candidate_stats(df, risk_removed=0):
    if df.empty:
        return {"risk_removed": risk_removed}
    d = df.copy()
    if "收盘价" not in d.columns:
        d["收盘价"] = d["现价"] if "现价" in d.columns else 0
    turnover = _num_series(d, "换手率%")
    amount = _num_series(d, "成交额亿")
    spot_vol_ratio = _num_series(d, "量比")
    k_vol_ratio = _num_series(d, "量比_K", 1)
    vol_ratio = spot_vol_ratio.where(spot_vol_ratio > 0, k_vol_ratio)
    ret20 = _num_series(d, "近20日涨幅%")
    revenue = _num_series(d, "营收同比%")
    roe = _num_series(d, "ROE%")
    kxf = _num_series(d, "扣非净利润增速%")
    ma20_up = d["_ma20_up"].fillna(False).astype(bool) if "_ma20_up" in d.columns else pd.Series(False, index=d.index)
    dtb_veto = d["_dtb_assassin_veto"].fillna(False).astype(bool) if "_dtb_assassin_veto" in d.columns else pd.Series(False, index=d.index)

    assassin_mask = (turnover >= 5) & (turnover <= 20) & (vol_ratio > 1.5) & (amount > 2) & (~dtb_veto)
    satellite_mask = ma20_up & (ret20 >= 10) & (ret20 <= 35)
    core_mask = (revenue > 15) & (roe > 12) & (kxf > 15)
    observation_mask = (_num_series(d, "综合评分") >= 45) & ~(assassin_mask | satellite_mask | core_mask)

    tag_counter = defaultdict(int)
    tag_source = "策略标签" if "策略标签" in d.columns else "策略信号"
    for text in d.get(tag_source, pd.Series([], dtype=str)).fillna("").astype(str):
        for tag in _split_labels(text):
            tag_counter[tag] += 1
    top_tags = sorted(tag_counter.items(), key=lambda x: (-x[1], x[0]))[:10]

    high_risk_count = 0
    risk_rows = []
    for _, row in d.iterrows():
        labels = risk_labels(row)
        if labels:
            high_risk_count += 1
            risk_rows.append({
                "代码": row.get("代码"),
                "名称": row.get("名称"),
                "final_score": _f(row.get("final_score", row.get("综合评分", 0))),
                "风险标签": "+".join(labels),
                "风险分": excel_risk_score(row),
            })

    score_col = "final_score" if "final_score" in d.columns else "综合评分"
    top_score = (d.sort_values(score_col, ascending=False)
                 .head(10)[["代码","名称",score_col,"收盘价"]]
                 .rename(columns={score_col: "综合评分"})
                 .to_dict("records"))
    completeness = pd.to_numeric(d.get("data_completeness", pd.Series(dtype=float)), errors="coerce")
    data_missing_top = (d.assign(_miss_count=d.get("missing_fields", "").astype(str).map(lambda x: len(_split_labels(x, sep="；")) if x else 0))
                        .sort_values(["_miss_count", score_col], ascending=[False, False])
                        .head(10)[["代码", "名称", "missing_fields", "data_completeness"]]
                        .to_dict("records")) if "missing_fields" in d.columns else []
    avg_completeness = round(float(completeness.mean()), 1) if len(completeness.dropna()) else 0.0
    dimension_summary = {}
    for item in d.get("dimension_completeness", pd.Series([], dtype=str)).dropna().astype(str):
        try:
            parsed = json.loads(item)
            for k, v in parsed.items():
                dimension_summary.setdefault(k, []).append(float(v))
        except Exception:
            pass
    dimension_summary = {k: round(float(np.mean(v)), 1) for k, v in dimension_summary.items() if v}
    position_series = d.get("position_type", d.get("建议仓位类型", pd.Series("", index=d.index)))
    return {
        "total_count": int(len(d)),
        "assassin_candidates": int((position_series == "刺客仓").sum()) if "position_type" in d.columns else int(assassin_mask.sum()),
        "satellite_candidates": int((position_series == "卫星仓").sum()) if "position_type" in d.columns else int(satellite_mask.sum()),
        "core_candidates": int((position_series == "核心仓").sum()) if "position_type" in d.columns else int(core_mask.sum()),
        "extra_candidates": 0,
        "observation_count": int((position_series == "观察仓").sum()) if "position_type" in d.columns else int(observation_mask.sum()),
        "risk_removed": int(risk_removed),
        "top_strategy_tags": top_tags,
        "high_risk_count": int(high_risk_count),
        "high_risk_stocks": sorted(risk_rows, key=lambda x: -x.get("风险分", 0))[:10],
        "top_score_stocks": top_score,
        "data_missing_top": data_missing_top,
        "avg_data_completeness": avg_completeness,
        "dimension_completeness": dimension_summary,
    }

def attach_display_fields(df, industry_map):
    out = df.copy()
    if out.empty:
        return out
    out["代码"] = out["代码"].astype(str).str.zfill(6)
    def _industry(c):
        info = industry_map.get(str(c).zfill(6), {})
        if isinstance(info, dict):
            return info.get("industry") or "行业待补充"
        return info or "行业待补充"
    def _sector(c):
        info = industry_map.get(str(c).zfill(6), {})
        if isinstance(info, dict):
            return info.get("sector") or ""
        return ""
    def _industry_source(c):
        info = industry_map.get(str(c).zfill(6), {})
        if isinstance(info, dict):
            return info.get("source") or "missing"
        return "legacy_map" if info else "missing"
    out["industry"] = out["代码"].map(_industry).fillna("行业待补充")
    out["行业"] = out["industry"]
    out["sector"] = out["代码"].map(_sector).fillna("")
    out["industry_source"] = out["代码"].map(_industry_source).fillna("missing")
    out["收盘价"] = pd.to_numeric(out.get("收盘价", out.get("现价", 0)), errors="coerce").fillna(0)
    if "现价" in out.columns:
        out["收盘价"] = out["收盘价"].where(out["收盘价"] > 0, pd.to_numeric(out["现价"], errors="coerce").fillna(0))
    if "候选层级" not in out.columns:
        out["候选层级"] = out.apply(infer_candidate_level, axis=1)
    if "建议仓位类型" not in out.columns:
        out["建议仓位类型"] = out["候选层级"].map(_suggested_position_for_level)
    return out

def infer_buy_point(row):
    strategy = str(row.get("策略信号", ""))
    phase = str(row.get("量能阶段", ""))
    ma20_pct = _f(row.get("距MA20%", 0))
    if "海龟突破" in strategy:
        return "突破前20日高点"
    if "金叉放量" in strategy:
        return "MA5上穿MA20放量"
    if "RPS强势" in strategy:
        return "强势回踩或突破确认"
    if "错杀低吸" in strategy:
        return "趋势错杀低吸"
    if phase in ("平台突破量", "主升加速量"):
        return "放量突破"
    if phase == "缩量回踩" or -5 <= ma20_pct <= 3:
        return "回踩MA20确认"
    return "等待买点"

def infer_stop_loss(row):
    close = _f(row.get("收盘价", row.get("现价", 0)))
    ma20 = _f(row.get("ma20", 0))
    ma60 = _f(row.get("ma60", 0))
    pos = str(row.get("建议仓位类型", row.get("仓位类型", "")))
    base = ma60 if pos == "核心仓" and ma60 > 0 else ma20
    if base <= 0 and close > 0:
        base = close * 0.92
    if base <= 0:
        return ""
    return round(base * 0.97, 2)

def infer_action_advice(row):
    score = _f(row.get("综合评分", 0))
    pos = str(row.get("建议仓位类型", row.get("仓位类型", "")))
    risks = risk_labels(row)
    has_risk = any(label != "无明显风险" for label in risks)
    if score < 60:
        return "剔除或仅跟踪"
    if has_risk:
        return "先风控复核"
    if pos == "核心仓":
        return "核心仓分批配置" if score >= 85 else "小仓跟踪核心逻辑"
    if pos == "卫星仓":
        return "趋势仓分批介入"
    if pos == "刺客仓":
        return "短线轻仓试错"
    return "观察等待"

def excel_risk_score(row):
    score = 0.0
    labels = risk_labels(row)
    if any(label != "无明显风险" for label in labels):
        score += 50
    score += max(0, 60 - _f(row.get("综合评分", 0)))
    score += max(0, 50 - _f(row.get("筹码位置得分", 50))) * 0.8
    score += _f(row.get("未来30日解禁%", 0)) * 1.5
    if str(row.get("防坑标签", "")).strip():
        score += 20
    return round(score, 1)

def _excel_detail_df(all_selected):
    df = all_selected.copy()
    if df.empty:
        return df
    if "final_score" in df.columns:
        df = df.sort_values(["final_score", "score_rank"], ascending=[False, True])
    df["买点类型"] = df.apply(infer_buy_point, axis=1)
    df["止损位"] = df.apply(infer_stop_loss, axis=1)
    df["操作建议"] = df.apply(infer_action_advice, axis=1)
    df["标签"] = df.get("策略标签", "").fillna("").astype(str)
    df["风险提示"] = df["风险标签"] if "风险标签" in df.columns else df.apply(_risk_label_text, axis=1)
    df["风险分"] = df.apply(excel_risk_score, axis=1)
    return df

def _export_excel_dashboard_legacy(all_selected, stats):
    from openpyxl import Workbook
    from openpyxl.chart import BarChart, PieChart, Reference
    from openpyxl.formatting.rule import CellIsRule, DataBarRule, FormulaRule
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.table import Table, TableStyleInfo

    df = _excel_detail_df(all_selected)
    wb = Workbook()
    ws_overview = wb.active
    ws_overview.title = "选股总览"
    ws_detail = wb.create_sheet("候选池明细")
    ws_desc = wb.create_sheet("字段说明")

    palette = {
        "navy": "1F4E78",
        "blue": "D9EAF7",
        "green": "E2F0D9",
        "orange": "FCE4D6",
        "red": "F4CCCC",
        "gray": "E7E6E6",
        "yellow": "FFF2CC",
        "white": "FFFFFF",
        "border": "D9E2F3",
    }
    fills = {
        "header": PatternFill("solid", fgColor=palette["navy"]),
        "blue": PatternFill("solid", fgColor=palette["blue"]),
        "green": PatternFill("solid", fgColor=palette["green"]),
        "orange": PatternFill("solid", fgColor=palette["orange"]),
        "yellow": PatternFill("solid", fgColor=palette["yellow"]),
        "core": PatternFill("solid", fgColor=palette["green"]),
        "sat": PatternFill("solid", fgColor=palette["blue"]),
        "assassin": PatternFill("solid", fgColor=palette["orange"]),
        "risk": PatternFill("solid", fgColor=palette["red"]),
        "gray": PatternFill("solid", fgColor=palette["gray"]),
        "high": PatternFill("solid", fgColor=palette["yellow"]),
        "white": PatternFill("solid", fgColor=palette["white"]),
    }
    thin = Side(style="thin", color=palette["border"])
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def style_title(ws, rng, title):
        ws.merge_cells(rng)
        cell = ws[rng.split(":")[0]]
        cell.value = title
        cell.fill = fills["header"]
        cell.font = Font(color="FFFFFF", bold=True, size=15)
        cell.alignment = Alignment(horizontal="center", vertical="center")

    def style_range(ws, cell_range):
        for row in ws[cell_range]:
            for cell in row:
                cell.border = border
                cell.alignment = Alignment(vertical="center", wrap_text=True)

    def set_widths(ws, min_width=10, max_width=28):
        for col in range(1, ws.max_column + 1):
            letter = get_column_letter(col)
            max_len = 0
            for cell in ws[letter]:
                val = "" if cell.value is None else str(cell.value)
                max_len = max(max_len, min(len(val), max_width))
            ws.column_dimensions[letter].width = max(min_width, min(max_len + 2, max_width))

    # 选股总览
    ws_overview.sheet_view.showGridLines = False
    style_title(ws_overview, "A1:H1", f"A股选股总览 {TODAY}")
    kpis = [
        ("今日候选股总数", len(df)),
        ("刺客仓数量", int((df["仓位类型"] == "刺客仓").sum()) if not df.empty else 0),
        ("卫星仓数量", int((df["仓位类型"] == "卫星仓").sum()) if not df.empty else 0),
        ("核心仓数量", int((df["仓位类型"] == "核心仓").sum()) if not df.empty else 0),
        ("观察池数量", int(stats.get("observation_count", int((df.get("候选层级", "") == "观察").sum()) if not df.empty else 0))),
        ("风险剔除数量", int(stats.get("risk_removed", 0))),
    ]
    ws_overview.append([])
    for idx, (label, value) in enumerate(kpis):
        r = 3 + idx // 3 * 2
        c = 1 + idx % 3 * 3
        ws_overview.cell(r, c, label)
        ws_overview.cell(r, c + 1, value)
        ws_overview.cell(r, c).font = Font(bold=True, color="44546A")
        ws_overview.cell(r, c + 1).font = Font(bold=True, size=16, color="1F4E78")
        ws_overview.cell(r, c).fill = fills["blue"]
        ws_overview.cell(r, c + 1).fill = fills["white"]
        ws_overview.cell(r, c).border = border
        ws_overview.cell(r, c + 1).border = border

    ws_overview["A8"] = "综合评分前10"
    ws_overview["E8"] = "风险最高前10"
    ws_overview["A8"].font = ws_overview["E8"].font = Font(bold=True, color="1F4E78", size=12)
    top_score = df.sort_values("综合评分", ascending=False).head(10) if not df.empty else pd.DataFrame()
    top_risk = df.sort_values("风险分", ascending=False).head(10) if not df.empty else pd.DataFrame()
    score_headers = ["代码", "名称", "综合评分", "建议仓位"]
    risk_headers = ["代码", "名称", "风险分", "风险提示"]
    for col, header in enumerate(score_headers, 1):
        ws_overview.cell(9, col, header)
    for col, header in enumerate(risk_headers, 5):
        ws_overview.cell(9, col, header)
    for i, (_, row) in enumerate(top_score.iterrows(), 10):
        ws_overview.cell(i, 1, row.get("代码"))
        ws_overview.cell(i, 2, row.get("名称"))
        ws_overview.cell(i, 3, _f(row.get("综合评分")))
        ws_overview.cell(i, 4, row.get("建议仓位类型"))
    for i, (_, row) in enumerate(top_risk.iterrows(), 10):
        ws_overview.cell(i, 5, row.get("代码"))
        ws_overview.cell(i, 6, row.get("名称"))
        ws_overview.cell(i, 7, _f(row.get("风险分")))
        ws_overview.cell(i, 8, row.get("风险提示"))

    ws_overview["A22"] = "今日触发最多的策略标签"
    ws_overview["E22"] = "今日主线板块分布"
    ws_overview["A22"].font = ws_overview["E22"].font = Font(bold=True, color="1F4E78", size=12)
    top_tags = stats.get("top_strategy_tags") or []
    for i, (tag, count) in enumerate(top_tags[:10], 23):
        ws_overview.cell(i, 1, tag)
        ws_overview.cell(i, 2, count)
    sector_counts = df["行业"].fillna("待补充行业").value_counts().head(10) if not df.empty and "行业" in df.columns else pd.Series(dtype=int)
    for i, (sector, count) in enumerate(sector_counts.items(), 23):
        ws_overview.cell(i, 5, sector)
        ws_overview.cell(i, 6, int(count))

    for rng in ("A9:D19", "E9:H19", "A23:B32", "E23:F32"):
        style_range(ws_overview, rng)
    for header_row in (9, 23):
        for cell in ws_overview[header_row]:
            if cell.value:
                cell.fill = fills["header"]
                cell.font = Font(bold=True, color="FFFFFF")
    for row in ws_overview["G10:G19"]:
        for cell in row:
            cell.fill = fills["risk"]
            cell.font = Font(bold=True, color="9C0006")

    if len(kpis) >= 3:
        chart_data_row = 35
        ws_overview.cell(chart_data_row, 1, "仓位")
        ws_overview.cell(chart_data_row, 2, "数量")
        for i, (label, value) in enumerate(kpis[1:4], chart_data_row + 1):
            ws_overview.cell(i, 1, label.replace("数量", ""))
            ws_overview.cell(i, 2, value)
        chart = BarChart()
        chart.title = "三仓数量分布"
        chart.y_axis.title = "数量"
        chart.add_data(Reference(ws_overview, min_col=2, min_row=chart_data_row, max_row=chart_data_row + 3), titles_from_data=True)
        chart.set_categories(Reference(ws_overview, min_col=1, min_row=chart_data_row + 1, max_row=chart_data_row + 3))
        chart.height = 7
        chart.width = 11
        ws_overview.add_chart(chart, "I3")
    if len(sector_counts) > 0:
        pie = PieChart()
        pie.title = "主线板块占比"
        pie.add_data(Reference(ws_overview, min_col=6, min_row=23, max_row=22 + len(sector_counts)), titles_from_data=False)
        pie.set_categories(Reference(ws_overview, min_col=5, min_row=23, max_row=22 + len(sector_counts)))
        pie.height = 7
        pie.width = 11
        ws_overview.add_chart(pie, "I18")
    ws_overview.freeze_panes = "A9"
    set_widths(ws_overview, 10, 24)

    # 候选池明细
    detail_cols = [
        "股票代码", "股票名称", "行业", "收盘价", "候选层级", "建议仓位", "综合评分",
        "产业空间评分", "公司唯一性评分", "业绩验证评分", "筹码位置评分", "可拿住程度评分",
        "触发策略", "标签", "风险提示", "买点类型", "止损位", "操作建议",
    ]
    source_map = {
        "股票代码": "代码", "股票名称": "名称", "建议仓位": "建议仓位类型",
        "产业空间评分": "产业空间得分", "公司唯一性评分": "公司唯一性得分",
        "业绩验证评分": "业绩验证得分", "筹码位置评分": "筹码位置得分",
        "可拿住程度评分": "可拿住程度得分", "触发策略": "策略信号",
    }
    ws_detail.append(detail_cols)
    for _, row in df.iterrows():
        ws_detail.append([row.get(source_map.get(col, col), "") for col in detail_cols])
    ws_detail.freeze_panes = "A2"
    ws_detail.auto_filter.ref = f"A1:{get_column_letter(len(detail_cols))}{max(ws_detail.max_row, 1)}"
    table = Table(displayName="CandidateDetailTable", ref=ws_detail.auto_filter.ref)
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showFirstColumn=False, showLastColumn=False, showRowStripes=True, showColumnStripes=False)
    ws_detail.add_table(table)
    for cell in ws_detail[1]:
        cell.fill = fills["header"]
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    key_cols = {"股票代码", "股票名称", "候选层级", "建议仓位", "综合评分", "风险提示", "操作建议"}
    col_index = {cell.value: cell.column for cell in ws_detail[1]}
    score_col = col_index["综合评分"]
    pos_col = col_index["建议仓位"]
    risk_col = col_index["风险提示"]
    for row_idx in range(2, ws_detail.max_row + 1):
        pos = str(ws_detail.cell(row_idx, pos_col).value or "")
        score = _f(ws_detail.cell(row_idx, score_col).value)
        risk = str(ws_detail.cell(row_idx, risk_col).value or "")
        row_fill = fills["white"]
        if pos == "核心仓":
            row_fill = fills["core"]
        elif pos == "卫星仓":
            row_fill = fills["sat"]
        elif pos == "刺客仓":
            row_fill = fills["assassin"]
        if score < 60:
            row_fill = fills["gray"]
        for col_idx in range(1, len(detail_cols) + 1):
            cell = ws_detail.cell(row_idx, col_idx)
            cell.fill = row_fill
            cell.border = border
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if ws_detail.cell(1, col_idx).value in key_cols:
                cell.font = Font(bold=True)
        if risk and risk != "无明显风险":
            c = ws_detail.cell(row_idx, risk_col)
            c.fill = fills["risk"]
            c.font = Font(bold=True, color="9C0006")
        if score >= 85:
            c = ws_detail.cell(row_idx, score_col)
            c.fill = fills["high"]
            c.font = Font(bold=True, color="9C6500")

    score_letter = get_column_letter(score_col)
    detail_last = max(ws_detail.max_row, 2)
    ws_detail.conditional_formatting.add(
        f"{score_letter}2:{score_letter}{detail_last}",
        DataBarRule(start_type="num", start_value=0, end_type="num", end_value=100, color="63C384", showValue=True),
    )
    ws_detail.conditional_formatting.add(
        f"{score_letter}2:{score_letter}{detail_last}",
        CellIsRule(operator="greaterThanOrEqual", formula=["85"], fill=fills["high"], font=Font(bold=True, color="9C6500")),
    )
    ws_detail.conditional_formatting.add(
        f"A2:R{detail_last}",
        FormulaRule(formula=[f"${score_letter}2<60"], fill=fills["gray"], font=Font(color="666666")),
    )
    risk_letter = get_column_letter(risk_col)
    ws_detail.conditional_formatting.add(
        f"{risk_letter}2:{risk_letter}{detail_last}",
        FormulaRule(formula=[f'AND(${risk_letter}2<>"",${risk_letter}2<>"无明显风险")'], fill=fills["risk"], font=Font(bold=True, color="9C0006")),
    )
    for col_idx in [4, 7, 8, 9, 10, 11, 12, 17]:
        for row_idx in range(2, ws_detail.max_row + 1):
            ws_detail.cell(row_idx, col_idx).number_format = "0.00"
    set_widths(ws_detail, 10, 30)

    # 字段说明
    desc_rows = [
        ["字段", "股票代码", "A股6位证券代码。", "自动生成", "来自行情数据"],
        ["字段", "股票名称", "证券简称。", "自动生成", "来自行情数据"],
        ["字段", "行业", "真实行业名称；自动获取失败时显示待补充行业。", "可维护", "优先读取industry_map.json"],
        ["字段", "收盘价", "最新收盘价或当日现价。", "自动生成", "来自腾讯行情字段"],
        ["字段", "候选层级", "短线趋势股、趋势成长股、核心成长股、观察、剔除。", "自动生成", "由筛选条件推断"],
        ["字段", "建议仓位", "刺客仓、卫星仓、核心仓、观察或剔除。", "自动生成", "由候选层级映射"],
        ["字段", "综合评分", "五维评分+策略信号得分，上限100。", "自动生成", "产业、唯一性、业绩、筹码、可拿住+策略加分"],
        ["字段", "产业空间评分", "行业/营收/市值空间评分。", "自动生成", "满分20"],
        ["字段", "公司唯一性评分", "ROE等质量指标评分。", "自动生成", "满分20"],
        ["字段", "业绩验证评分", "营收和扣非增长评分。", "自动生成", "满分20"],
        ["字段", "筹码位置评分", "主力资金与均线位置评分。", "自动生成", "满分20"],
        ["字段", "可拿住程度评分", "RSI、均线结构等持有稳定性评分。", "自动生成", "满分20"],
        ["字段", "触发策略", "命中的策略信号。", "自动生成", "多个用+连接"],
        ["字段", "标签", "仓位、层级、量能、策略等组合标签。", "自动生成", "辅助阅读"],
        ["字段", "风险提示", "防坑、筹码、解禁等风险提示。", "自动生成", "醒目颜色显示"],
        ["字段", "买点类型", "按策略和量能推断的参考买点。", "自动生成", "不构成交易建议"],
        ["字段", "止损位", "核心仓参考MA60，其余参考MA20，缺失时按收盘价兜底。", "自动生成", "需人工复核"],
        ["字段", "操作建议", "按评分、风险和建议仓位生成。", "自动生成", "需结合盘面执行"],
        ["仓位", "刺客仓", "3-7日短线趋势股，重视换手、量比、成交额。", "自动生成", "小仓快进快出"],
        ["仓位", "卫星仓", "1-3个月趋势成长股，重视MA20和趋势强度。", "自动生成", "趋势跟踪分批"],
        ["仓位", "核心仓", "3-12个月核心成长股，重视营收、ROE、扣非。", "自动生成", "长期核心配置"],
        ["评分", "综合评分算法", "五维评分之和加策略信号得分，最高100分。", "自动生成", "策略信号最多加20分"],
        ["维护", "industry_map.json", "股票代码到行业名称的手工映射表。", "人工维护", "自动接口失败时补充"],
    ]
    for tag, info in TAG_EXPLANATIONS.items():
        desc_rows.append(["标签", tag, info.get("why", ""), info.get("effect", ""), f"{info.get('conditions','')}；{info.get('position','')}"])
    ws_desc.append(["类型", "字段/标签", "含义", "生成方式/标签类型", "触发条件/维护方式"])
    for row in desc_rows:
        ws_desc.append(row)
    ws_desc.freeze_panes = "A2"
    ws_desc.auto_filter.ref = f"A1:E{ws_desc.max_row}"
    desc_table = Table(displayName="FieldDescriptionTable", ref=ws_desc.auto_filter.ref)
    desc_table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium4", showFirstColumn=False, showLastColumn=False, showRowStripes=True, showColumnStripes=False)
    ws_desc.add_table(desc_table)
    for cell in ws_desc[1]:
        cell.fill = fills["header"]
        cell.font = Font(color="FFFFFF", bold=True)
        cell.border = border
    for row in ws_desc.iter_rows(min_row=2):
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=True)
        if row[0].value == "标签":
            row[0].fill = fills["yellow"]
    set_widths(ws_desc, 12, 42)

    wb.save(OUTPUT_XLSX)
    return OUTPUT_XLSX


def export_excel_dashboard(all_selected, stats):
    from openpyxl import Workbook
    from openpyxl.formatting.rule import CellIsRule, DataBarRule, FormulaRule
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.table import Table, TableStyleInfo

    df = _excel_detail_df(all_selected)
    if not df.empty:
        df = df.sort_values(["final_score", "score_rank"], ascending=[False, True]).reset_index(drop=True)

    wb = Workbook()
    ws_overview = wb.active
    ws_overview.title = "选股总览"
    ws_detail = wb.create_sheet("候选池明细")
    ws_tags = wb.create_sheet("标签解释")
    ws_audit = wb.create_sheet("数据源审计")

    palette = {
        "navy": "1F4E78", "blue": "D9EAF7", "green": "E2F0D9", "orange": "FCE4D6",
        "red": "F4CCCC", "gray": "E7E6E6", "yellow": "FFF2CC", "white": "FFFFFF",
        "border": "D9E2F3", "purple": "EADCF8",
    }
    fills = {k: PatternFill("solid", fgColor=v) for k, v in palette.items() if k != "border"}
    fills["header"] = PatternFill("solid", fgColor=palette["navy"])
    thin = Side(style="thin", color=palette["border"])
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def style_header(ws):
        for cell in ws[1]:
            cell.fill = fills["header"]
            cell.font = Font(color="FFFFFF", bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border

    def style_cells(ws):
        for row in ws.iter_rows():
            for cell in row:
                cell.border = border
                cell.alignment = Alignment(vertical="center", wrap_text=True)

    def set_widths(ws, min_width=10, max_width=34):
        for col in range(1, ws.max_column + 1):
            letter = get_column_letter(col)
            max_len = 0
            for cell in ws[letter]:
                val = "" if cell.value is None else str(cell.value)
                max_len = max(max_len, min(len(val), max_width))
            ws.column_dimensions[letter].width = max(min_width, min(max_len + 2, max_width))

    def add_table(ws, name):
        if ws.max_row < 1 or ws.max_column < 1:
            return
        ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
        ws.auto_filter.ref = ref
        table = Table(displayName=name, ref=ref)
        table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showFirstColumn=False, showLastColumn=False, showRowStripes=True, showColumnStripes=False)
        ws.add_table(table)

    # Sheet1: 选股总览
    overview_rows = [
        ["指标", "数值", "说明"],
        ["今日候选总数", len(df), ""],
        ["刺客仓数量", int((df.get("position_type", "") == "刺客仓").sum()) if not df.empty else 0, ""],
        ["卫星仓数量", int((df.get("position_type", "") == "卫星仓").sum()) if not df.empty else 0, ""],
        ["核心仓数量", int((df.get("position_type", "") == "核心仓").sum()) if not df.empty else 0, ""],
        ["观察池数量", int((df.get("position_type", "") == "观察").sum()) if not df.empty else 0, ""],
        ["风险剔除数量", int(stats.get("risk_removed", 0)), ""],
        ["平均数据完整率", _f(stats.get("avg_data_completeness", 0)), "%"],
    ]
    for row in overview_rows:
        ws_overview.append(row)
    section_row = ws_overview.max_row + 2
    ws_overview.cell(section_row, 1, "综合评分前10")
    ws_overview.cell(section_row, 5, "数据缺失最多前10")
    ws_overview.cell(section_row, 9, "高风险前10")
    for cell in (ws_overview.cell(section_row, 1), ws_overview.cell(section_row, 5), ws_overview.cell(section_row, 9)):
        cell.font = Font(bold=True, color=palette["navy"])
    headers = ["代码", "名称", "综合评分", "建议仓位"]
    for i, h in enumerate(headers, 1):
        ws_overview.cell(section_row + 1, i, h)
    for i, h in enumerate(["代码", "名称", "完整率", "缺失字段"], 5):
        ws_overview.cell(section_row + 1, i, h)
    for i, h in enumerate(["代码", "名称", "风险分", "风险标签"], 9):
        ws_overview.cell(section_row + 1, i, h)

    top_score = df.head(10) if not df.empty else pd.DataFrame()
    top_missing = df.assign(_miss=df.get("missing_fields", "").astype(str).map(lambda x: len(_split_labels(x, sep="；")) if x else 0)).sort_values(["_miss", "final_score"], ascending=[False, False]).head(10) if not df.empty else pd.DataFrame()
    top_risk = df.sort_values("风险分", ascending=False).head(10) if not df.empty and "风险分" in df.columns else pd.DataFrame()
    for offset, (_, row) in enumerate(top_score.iterrows(), section_row + 2):
        ws_overview.cell(offset, 1, row.get("代码"))
        ws_overview.cell(offset, 2, row.get("名称"))
        ws_overview.cell(offset, 3, _f(row.get("final_score", row.get("综合评分"))))
        ws_overview.cell(offset, 4, row.get("position_type"))
    for offset, (_, row) in enumerate(top_missing.iterrows(), section_row + 2):
        ws_overview.cell(offset, 5, row.get("代码"))
        ws_overview.cell(offset, 6, row.get("名称"))
        ws_overview.cell(offset, 7, _f(row.get("data_completeness")))
        ws_overview.cell(offset, 8, row.get("missing_fields"))
    for offset, (_, row) in enumerate(top_risk.iterrows(), section_row + 2):
        ws_overview.cell(offset, 9, row.get("代码"))
        ws_overview.cell(offset, 10, row.get("名称"))
        ws_overview.cell(offset, 11, _f(row.get("风险分")))
        ws_overview.cell(offset, 12, row.get("风险提示", row.get("风险标签", "")))

    dist_row = section_row + 14
    ws_overview.cell(dist_row, 1, "行业分布")
    ws_overview.cell(dist_row, 5, "策略标签分布")
    ws_overview.cell(dist_row, 1).font = ws_overview.cell(dist_row, 5).font = Font(bold=True, color=palette["navy"])
    sector_counts = df["行业"].fillna("行业待补充").value_counts().head(20) if not df.empty and "行业" in df.columns else pd.Series(dtype=int)
    tag_counter = defaultdict(int)
    if not df.empty and "策略标签" in df.columns:
        for text in df["策略标签"].fillna("").astype(str):
            for tag in _split_labels(text):
                tag_counter[tag] += 1
    for idx, (sector, count) in enumerate(sector_counts.items(), dist_row + 1):
        ws_overview.cell(idx, 1, sector)
        ws_overview.cell(idx, 2, int(count))
    for idx, (tag, count) in enumerate(sorted(tag_counter.items(), key=lambda x: (-x[1], x[0]))[:20], dist_row + 1):
        ws_overview.cell(idx, 5, tag)
        ws_overview.cell(idx, 6, int(count))
    style_cells(ws_overview)
    for row_idx in (1, section_row + 1):
        for cell in ws_overview[row_idx]:
            if cell.value:
                cell.fill = fills["header"]
                cell.font = Font(color="FFFFFF", bold=True)
    ws_overview.freeze_panes = "A2"
    set_widths(ws_overview, 10, 28)

    # Sheet2: 候选池明细
    detail_cols = [
        "股票代码", "股票名称", "行业", "收盘价", "候选层级", "建议仓位", "综合评分", "排名",
        "触发策略", "策略标签", "风险标签", "低分原因", "缺失字段", "数据完整率", "操作建议",
    ]
    source_map = {
        "股票代码": "代码", "股票名称": "名称", "候选层级": "candidate_level",
        "建议仓位": "position_type", "综合评分": "final_score", "排名": "score_rank",
        "触发策略": "策略信号", "风险标签": "风险提示", "低分原因": "low_score_reason",
        "缺失字段": "missing_fields", "数据完整率": "data_completeness",
    }
    ws_detail.append(detail_cols)
    for _, row in df.iterrows():
        ws_detail.append([row.get(source_map.get(col, col), "") for col in detail_cols])
    style_header(ws_detail)
    style_cells(ws_detail)
    ws_detail.freeze_panes = "A2"
    add_table(ws_detail, "CandidateDetailTable")
    detail_col_index = {cell.value: cell.column for cell in ws_detail[1]}
    score_col = detail_col_index.get("综合评分")
    pos_col = detail_col_index.get("建议仓位")
    risk_col = detail_col_index.get("风险标签")
    missing_col = detail_col_index.get("缺失字段")
    if score_col:
        score_letter = get_column_letter(score_col)
        last = max(ws_detail.max_row, 2)
        ws_detail.conditional_formatting.add(f"{score_letter}2:{score_letter}{last}", DataBarRule(start_type="num", start_value=0, end_type="num", end_value=100, color="63C384", showValue=True))
        ws_detail.conditional_formatting.add(f"{score_letter}2:{score_letter}{last}", CellIsRule(operator="greaterThanOrEqual", formula=["85"], fill=fills["yellow"], font=Font(bold=True, color="9C6500")))
        ws_detail.conditional_formatting.add(f"A2:O{last}", FormulaRule(formula=[f"${score_letter}2<60"], fill=fills["gray"], font=Font(color="666666")))
    for row_idx in range(2, ws_detail.max_row + 1):
        pos = str(ws_detail.cell(row_idx, pos_col).value or "") if pos_col else ""
        fill = fills["white"]
        if pos == "核心仓":
            fill = fills["green"]
        elif pos == "卫星仓":
            fill = fills["blue"]
        elif pos == "刺客仓":
            fill = fills["orange"]
        for col_idx in range(1, ws_detail.max_column + 1):
            ws_detail.cell(row_idx, col_idx).fill = fill
        if risk_col and str(ws_detail.cell(row_idx, risk_col).value or "").strip():
            ws_detail.cell(row_idx, risk_col).fill = fills["red"]
            ws_detail.cell(row_idx, risk_col).font = Font(bold=True, color="9C0006")
        if missing_col and str(ws_detail.cell(row_idx, missing_col).value or "").strip():
            ws_detail.cell(row_idx, missing_col).fill = fills["yellow"]
    set_widths(ws_detail, 10, 36)

    # Sheet3: 标签解释
    ws_tags.append(["标签", "分类", "触发逻辑", "用到数据字段", "加减分/风险", "仓位影响", "数据缺失处理"])
    for tag, info in TAG_EXPLANATIONS.items():
        ws_tags.append([
            tag,
            info.get("type", ""),
            info.get("trigger", info.get("explanation", "")),
            "、".join(info.get("fields", [])) if isinstance(info.get("fields"), list) else str(info.get("fields", "")),
            info.get("effect", ""),
            info.get("position_impact", ""),
            info.get("missing_policy", ""),
        ])
    style_header(ws_tags)
    style_cells(ws_tags)
    ws_tags.freeze_panes = "A2"
    add_table(ws_tags, "TagDefinitionTable")
    set_widths(ws_tags, 12, 44)

    # Sheet4: 数据源审计
    ws_audit.append(["字段", "覆盖率", "状态", "当前来源", "推荐外接数据源", "所属评分维度"])
    for spec in DATA_AUDIT_FIELDS:
        if df.empty:
            coverage = 0.0
        else:
            coverage = round(sum(1 for _, row in df.iterrows() if _has_any_value(row, spec["cols"])) / len(df) * 100, 1)
        status = "已有" if coverage >= 90 else ("部分缺失" if coverage > 0 else "缺失/需外接")
        ws_audit.append([spec["name"], coverage, status, spec.get("source", ""), spec.get("external", ""), spec.get("dimension", "")])
    ws_audit.append([])
    ws_audit.append(["评分维度", "平均完整率", "自动计算字段", "保守中性/待确认字段", "说明", ""])
    dimension_summary = stats.get("dimension_completeness") or {}
    for dim, names in SCORING_DIMENSIONS.items():
        auto = [name for name in names if name in AUTO_SCORE_FIELD_NAMES]
        manual = [name for name in names if name not in AUTO_SCORE_FIELD_NAMES]
        ws_audit.append([dim, dimension_summary.get(dim, 0), _safe_join(auto, "、"), _safe_join(manual, "、"), "缺数据不直接给0分，采用保守中性分并进入缺失字段审计。", ""])
    ws_audit.append([])
    ws_audit.append(["股票代码", "股票名称", "缺失字段", "数据完整率", "低分原因", "需要人工/外接字段"])
    for _, row in df.iterrows():
        ws_audit.append([row.get("代码"), row.get("名称"), row.get("missing_fields"), row.get("data_completeness"), row.get("low_score_reason"), row.get("manual_score_fields")])
    style_cells(ws_audit)
    for cell in ws_audit[1]:
        cell.fill = fills["header"]
        cell.font = Font(color="FFFFFF", bold=True)
    ws_audit.freeze_panes = "A2"
    ws_audit.auto_filter.ref = f"A1:F{ws_audit.max_row}"
    for row in ws_audit.iter_rows(min_row=2):
        if row[2].value == "缺失/需外接":
            for cell in row[:6]:
                cell.fill = fills["yellow"]
        elif row[2].value == "部分缺失":
            for cell in row[:6]:
                cell.fill = fills["orange"]
    set_widths(ws_audit, 12, 46)

    wb.save(OUTPUT_XLSX)
    return OUTPUT_XLSX

# ======================== 主流程 ========================
def main():
    t0 = time.time()
    print(f"\n{'='*70}\n  A股三层分级选股系统 v3.1  {TODAY}\n  数据源: tdxpy + 腾讯财经 + 东财datacenter\n{'='*70}")

    # 1. 行情与基础过滤
    print("[NET] 获取全市场A股代码（tdxpy TCP）...")
    codes_markets = fetch_stock_codes()
    print(f"  A股代码 {len(codes_markets)} 个")
    df = build_base_df(codes_markets)
    if df.empty: raise RuntimeError("无有效股票")

    # 2. 财务数据
    print("[NET] 东财 datacenter 拉财务数据...")
    fin_map = fetch_financial_data()
    for col in ["营收同比%","净利润同比%","扣非净利润增速%","ROE%","每股收益"]:
        df[col] = df["代码"].map(lambda c: fin_map.get(c,{}).get(col, np.nan))
    df["经营现金流健康"] = df["代码"].map(lambda c: fin_map.get(c,{}).get("经营现金流健康","无数据"))
    df["_cf_danger"] = df["代码"].map(lambda c: fin_map.get(c,{}).get("_cf_danger",False))
    df["_declining"] = df["代码"].map(lambda c: fin_map.get(c,{}).get("_declining",False))

    # 3. 质押
    print("[NET] 拉取大股东质押数据...")
    pledge_map = fetch_pledge_data()
    df["大股东质押率%"] = df["代码"].map(lambda c: pledge_map.get(c, np.nan))
    print(f"  质押数据 {len(pledge_map)} 只")

    # 4. 市场环境
    print("[NET] 获取市场环境（上证指数 MA60）...")
    mkt = fetch_market_env()
    above_ma60 = mkt.get("above_ma60", True)
    mkt_str = "多头市场(三层全开)" if above_ma60 else "空头市场(刺客仓关闭)"
    print(f"  上证 {mkt.get('price',0):.0f} / MA60 {mkt.get('ma60',0):.0f} → {mkt_str}")

    # 5. 涨停板与炸板率
    print("[NET] 获取昨日涨停表现...")
    zt_pool = fetch_zt_pool()
    if zt_pool:
        total_zt = len(zt_pool)
        zha_cnt = sum(1 for z in zt_pool if z.get("炸板次数",0)>0)
        zha_ban = round(zha_cnt/total_zt*100, 1)
        avg_lb = np.mean([z.get("连板数",1) for z in zt_pool])
        zt_perf = round((avg_lb-1)*2, 1)  # 连板>1近似续板盈利
    else:
        zha_ban, zt_perf = 0.0, 0.0
    print(f"  涨停今日均涨跌: {zt_perf:+.2f}%  炸板率: {zha_ban:.1f}%")
    print(f"  今日涨停池: {len(zt_pool)} 只")
    zt_sector_counts = defaultdict(int)
    for z in zt_pool:
        if z.get("板块"):
            zt_sector_counts[str(z.get("板块"))[:2]] += 1
    try:
        from review_data_provider import build_review_panel
        _, review_status = build_review_panel(base_df=df, market_env=mkt, zt_pool=zt_pool, write=True)
        print(f"  [REVIEW] 复盘字段自动抓取 {len(review_status.get('auto_fields', []))} 个，仍需手动 {len(review_status.get('manual_fields', []))} 个")
    except Exception as e:
        print(f"  [WARN] 复盘数据生成失败，继续使用现有review_panel.json: {e}")

    # 6. 初步成长性得分（全量进入趋势计算）
    print("[CALC] 计算初步成长性得分...")
    df["成长性得分"] = df.apply(growth_score_prelim, axis=1)
    avg_g = df["成长性得分"].mean()
    print(f"  均分 {avg_g:.1f} / 100")
    df_pre = df.nlargest(PRE_N, "成长性得分").copy()
    print(f"  全量 {len(df_pre)} 只进入趋势计算")

    # 7. K线趋势
    print(f"[TREND] 计算趋势强度（{len(df_pre)} 只，{MAX_WORKERS} 线程）...")
    trend_map = batch_trend(list(zip(df_pre["代码"], df_pre["market"])))
    for col in ["趋势强度得分","ma20","ma60","MA20状态","MACD状态","距MA20%",
                "近5日涨幅%","近20日涨幅%","RSI14","量比_K",
                "_above_ma20","_ma20_up","_ma_all_bull","_macd_golden","_vol_ratio","_rsi14","_trend_valid","_bars"]:
        df_pre[col] = df_pre["代码"].map(lambda c: trend_map.get(c,{}).get(col))
    df_pre["趋势强度得分"] = pd.to_numeric(df_pre["趋势强度得分"], errors="coerce").fillna(0)
    for col in ["_above_ma20","_ma20_up","_ma_all_bull","_macd_golden"]:
        df_pre[col] = df_pre[col].fillna(False).astype(bool)
    df_pre["_rsi14"] = pd.to_numeric(df_pre["_rsi14"], errors="coerce").fillna(50)
    df_pre["_vol_ratio"] = pd.to_numeric(df_pre["_vol_ratio"], errors="coerce").fillna(1.0)
    rps_map, rps_high_map = compute_rps_maps(df_pre)
    df_pre["_rps_pct"] = df_pre["代码"].map(lambda c: rps_map.get(c, 0)).fillna(0)
    df_pre["_rps_high"] = df_pre["代码"].map(lambda c: rps_high_map.get(c, 0)).fillna(0)

    # 8. 筹码（Top CHIP_N进入）
    df_pre["_mid"] = df_pre["成长性得分"]*0.5 + df_pre["趋势强度得分"]*0.5
    chip_input = df_pre.nlargest(CHIP_N, "_mid").copy()
    print(f"[CHIP] 计算筹码位置（{len(chip_input)} 只，{MAX_WORKERS} 线程）...")
    chip_map = batch_chip(list(zip(chip_input["代码"], chip_input["流通市值亿"])))
    for col in ["筹码位置得分","20日主力净流入万","5日主力净流入万","_net20","_net5","_ratio","valid"]:
        chip_input[col] = chip_input["代码"].map(lambda c: chip_map.get(c,{}).get(col))
    chip_input["_chip_valid"] = chip_input["valid"].fillna(False).astype(bool)
    chip_input = chip_input.drop(columns=["valid"], errors="ignore")
    chip_input["筹码位置得分"] = pd.to_numeric(chip_input["筹码位置得分"], errors="coerce").fillna(50)
    df_chip = chip_input.copy()

    # 9. 硬排雷
    before_filter = len(df_chip)
    df_chip = apply_hard_filters(df_chip, pledge_map)
    hard_removed = before_filter - len(df_chip)
    print(f"[FILTER] 硬过滤: {before_filter} → {len(df_chip)} 只（剔除 {hard_removed} 只）")

    # 10. 主线板块（涨停板集中度）
    main_sectors = []
    if zt_pool:
        sector_counts = zt_sector_counts
        top_secs = sorted(sector_counts, key=sector_counts.get, reverse=True)[:3]
        main_sectors = [{"板块名": s, "平均涨幅": 0} for s in top_secs]

    # 11. 预计算短线得分
    df_chip = _precompute_short(df_chip, main_sectors, zt_pool, zha_ban)

    # 12. 五维评分
    print("[SCORE] 计算五维评分...")
    scores = df_chip.apply(score_five_dim, axis=1)
    for col in scores.columns: df_chip[col] = scores[col]
    df_chip["五维评分"] = df_chip["综合评分"]

    print("[SCORE] 计算策略信号加分...")
    private_codes = fetch_private_placement_codes_cached()
    signals = df_chip.apply(lambda r: compute_strategy_signals(r, private_codes), axis=1)
    for col in signals.columns: df_chip[col] = signals[col]
    df_chip["策略加分"] = pd.to_numeric(df_chip["策略加分"], errors="coerce").fillna(0).clip(0, 20)
    df_chip["综合评分"] = (df_chip["五维评分"] + df_chip["策略加分"]).clip(upper=100).round(1)

    # 13. 生成较宽候选宇宙，后续再按三仓独立条件互斥选出 5+5+5
    df_chip["初始仓位类型"] = df_chip.apply(lambda r: classify_position(r, above_ma60), axis=1)
    df_chip["仓位类型"] = df_chip["初始仓位类型"]
    candidate_frames = [
        df_chip[df_chip["综合评分"] >= 45].nlargest(180, "综合评分"),
        df_chip.nlargest(80, "短线综合评分"),
        df_chip.nlargest(80, "趋势强度得分"),
    ]
    df_final = (pd.concat(candidate_frames, ignore_index=True)
                .drop_duplicates("代码")
                .reset_index(drop=True))
    print(f"  评分完成，候选宇宙 {len(df_final)} 只（含综合评分45+、短线/趋势补充池）")

    # 13b. Tushare 8000积分能力补齐最终候选宇宙，再重算五维评分。
    print(f"[TUSHARE] 使用Tushare 8000积分接口补齐候选宇宙（{len(df_final)} 只）...")
    df_final, tushare_status = enrich_with_tushare(df_final, include_slow=False)
    df_final = attach_manual_alpha_tags(df_final)
    scores = df_final.apply(score_five_dim, axis=1)
    for col in scores.columns:
        df_final[col] = scores[col]
    df_final["五维评分"] = df_final["综合评分"]
    df_final["策略加分"] = pd.to_numeric(df_final.get("策略加分", 0), errors="coerce").fillna(0).clip(0, 20)
    df_final["综合评分"] = (df_final["五维评分"] + df_final["策略加分"]).clip(upper=100).round(1)

    # 14. 富集信息（仅对最终候选股）
    final_codes = df_final["代码"].tolist()
    print(f"[ENRICH] 获取富集数据（{len(final_codes)} 只）...")

    print("  [ENRICH] 同花顺热点题材...")
    tema_map = fetch_ths_hot_tags()

    print("  [ENRICH] 龙虎榜近30日...")
    dtb_map = fetch_dragon_tiger_30d(final_codes, TODAY)
    print(f"    上榜: {len(dtb_map)} 只")

    print("  [ENRICH] 股东户数变化...")
    holder_map = fetch_holder_change(final_codes)
    print(f"    覆盖: {len(holder_map)} 只")

    print("  [ENRICH] 解禁预警30日...")
    lockup_map = fetch_lockup_30d(final_codes, TODAY)
    lockup_warn = sum(1 for v in lockup_map.values() if v>10)
    print(f"    预警（>10%）: {lockup_warn} 只")

    # 附加富集字段到DataFrame
    df_final["题材标签"] = df_final["代码"].map(lambda c: tema_map.get(c,""))
    df_final["近30日上榜次数"] = df_final["代码"].map(lambda c: dtb_map.get(c,{}).get("count_30d",0))
    df_final["近5日机构净买入万"] = df_final["代码"].map(lambda c: dtb_map.get(c,{}).get("net_5d_wan",0))
    df_final["股东户数环比%"] = df_final["代码"].map(lambda c: holder_map.get(c,{}).get("change_ratio",None))
    df_final["未来30日解禁%"] = df_final["代码"].map(lambda c: lockup_map.get(c,0))
    df_final["_dtb_assassin_veto"] = df_final["近5日机构净买入万"] < -1000

    # 解禁>20% 硬排雷
    before_lockup_filter = len(df_final)
    df_final = df_final[df_final["未来30日解禁%"] <= 20].copy()
    lockup_removed = before_lockup_filter - len(df_final)

    # 15. 分仓提取
    assassin, satellite, core, candidate_pool = select_exclusive_positions(df_final)
    raw_selected = pd.concat([assassin, satellite, core, candidate_pool], ignore_index=True).drop_duplicates(subset="代码")
    selected_codes = raw_selected["代码"].astype(str).str.zfill(6).drop_duplicates().tolist()
    print(f"  [ENRICH] 行业字段补齐（{len(selected_codes)} 只）...")
    industry_map = fetch_industry_map(selected_codes, raw_selected)
    assassin = attach_display_fields(assassin, industry_map)
    satellite = attach_display_fields(satellite, industry_map)
    core = attach_display_fields(core, industry_map)
    candidate_pool = attach_display_fields(candidate_pool, industry_map)
    all_selected = pd.concat([assassin, satellite, core, candidate_pool], ignore_index=True).drop_duplicates(subset="代码")
    all_selected, tushare_status_slow = enrich_with_tushare(all_selected, include_slow=True)
    all_selected = attach_manual_alpha_tags(all_selected)
    scores = all_selected.apply(score_five_dim, axis=1)
    for col in scores.columns:
        all_selected[col] = scores[col]
    all_selected["五维评分"] = all_selected["综合评分"]
    all_selected["策略加分"] = pd.to_numeric(all_selected.get("策略加分", 0), errors="coerce").fillna(0).clip(0, 20)
    all_selected["综合评分"] = (all_selected["五维评分"] + all_selected["策略加分"]).clip(upper=100).round(1)
    all_selected = enrich_factor_tag_fields(all_selected)
    scores = all_selected.apply(score_five_dim, axis=1)
    for col in scores.columns:
        all_selected[col] = scores[col]
    all_selected["五维评分"] = all_selected["综合评分"]
    all_selected["策略加分"] = pd.to_numeric(all_selected.get("策略加分", 0), errors="coerce").fillna(0).clip(0, 20)
    all_selected["综合评分"] = (all_selected["五维评分"] + all_selected["策略加分"]).clip(upper=100).round(1)
    all_selected = finalize_candidate_output(all_selected)
    all_selected = apply_extra_candidate_pool_rules(all_selected)
    all_selected["操作建议"] = all_selected.apply(infer_action_advice, axis=1)
    stats = build_candidate_stats(all_selected, risk_removed=hard_removed + lockup_removed)
    stats["updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    stats["financial_coverage"] = len(fin_map)
    merged_tushare_status = dict(tushare_status or {})
    merged_tushare_status["selected_enrich"] = tushare_status_slow
    merged_tushare_status["fields_from_tushare"] = sorted(set((tushare_status or {}).get("fields_from_tushare", []) + (tushare_status_slow or {}).get("fields_from_tushare", [])))
    stats["tushare_status"] = merged_tushare_status
    assassin = all_selected[all_selected["position_type"] == "刺客仓"].copy()
    satellite = all_selected[all_selected["position_type"] == "卫星仓"].copy()
    core = all_selected[all_selected["position_type"] == "核心仓"].copy()
    candidate_pool = all_selected[all_selected["position_type"] == "观察仓"].copy()

    # 16. 保存CSV
    save_cols = ["代码","名称","收盘价","industry","行业","sector","现价","涨跌幅%","市盈率","市净率","总市值亿","流通市值亿",
                 "成交额亿","换手率%","营收同比%","扣非净利润增速%","ROE%","每股收益",
                 "五维评分","综合评分","final_score","score_rank","策略信号","策略标签","策略加分","趋势强度得分","筹码位置得分","MA20状态","MACD状态",
                 "RSI14","量比_K","ma20","ma60","_rps_pct","近20日涨幅%","20日主力净流入万","5日主力净流入万",
                 "题材标签","近30日上榜次数","近5日机构净买入万","股东户数环比%","未来30日解禁%",
                 "短线综合评分","量能阶段","candidate_level","position_type","候选层级","建议仓位类型","仓位类型","风险标签","防坑标签",
                 "score_reason","low_score_reason","missing_fields","data_completeness","auto_score_fields","manual_score_fields",
                 "industry_source","tag_explanations","data_confidence","score_breakdown","bonus_reasons","penalty_reasons","neutral_score_reasons",
                 "dimension_scores","dimension_score_explanation","tushare_fields","ts_code","list_date","market_name","exchange",
                 "毛利率%","毛利率变化%","净利率%","净利率变化%","经营现金流/净利润","资产负债率%","total_assets","total_liab",
                 "accounts_receiv","inventories","goodwill","n_cashflow_act","free_cashflow","chip_concentration","chip_pressure",
                 "profit_pressure","moneyflow_signal","margin_change","institution_buy_sell","pledge_ratio",
                 "产业空间标签","唯一性标签","卖水人标签","铲子股标签","关键材料标签","关键设备标签","资源矿权标签",
                 "核心工艺标签","客户认证壁垒","订单验证","产能释放","核心客户","人工备注"]
    existing_cols = [c for c in save_cols if c in all_selected.columns]
    all_selected[existing_cols].to_csv(OUTPUT_CSV, index=False, encoding="utf-8-sig")
    print(f"\n[CSV] 结果保存至 {OUTPUT_CSV}  ({len(all_selected)} 只)")

    # 16b. 本次总包升级按用户要求不修改Excel。
    print("[XLSX] 本次按要求跳过Excel写入")

    # 17. 生成HTML
    html = generate_html_report(assassin, satellite, core, candidate_pool, mkt, zt_perf, zha_ban,
                                 stats=stats,
                                 tema_map=tema_map, dtb_map=dtb_map,
                                 holder_map=holder_map, lockup_map=lockup_map,
                                 all_selected=all_selected)
    with open(HTML_REPORT, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"[HTML] 报告保存至 {HTML_REPORT}")

    # 18. 仓位汇总
    elapsed = time.time() - t0
    print(f"\n{'='*50}")
    print(f"  仓位汇总  [{'多头' if above_ma60 else '空头'}市场]")
    print(f"{'='*50}")
    print(f"  刺客仓  {len(assassin):3d} 只")
    print(f"  卫星仓  {len(satellite):3d} 只")
    print(f"  核心仓  {len(core):3d} 只")
    print(f"  观察仓  {len(candidate_pool):3d} 只")
    print(f"\n[TIME] 总耗时 {elapsed:.0f} 秒")

if __name__ == "__main__":
    main()
