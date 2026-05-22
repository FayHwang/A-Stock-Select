"""Safe Tushare Pro adapter with local cache and no token persistence."""

from __future__ import annotations

import hashlib
import json
import os
import socket
import time
from datetime import date, timedelta
from pathlib import Path
from typing import Any

import pandas as pd


ROOT = Path(__file__).resolve().parents[1]
CACHE_DIR = ROOT / "data" / "cache" / "tushare"


def _today() -> str:
    return date.today().strftime("%Y%m%d")


def _date_window(days: int = 45) -> tuple[str, str]:
    end = date.today()
    start = end - timedelta(days=days)
    return start.strftime("%Y%m%d"), end.strftime("%Y%m%d")


def _status_from_error(exc: Exception) -> str:
    text = str(exc).lower()
    if isinstance(exc, (socket.timeout, TimeoutError, ConnectionError)):
        return "网络异常"
    if any(k in text for k in ("permission", "权限", "积分", "not allowed", "forbidden", "没有访问")):
        return "权限不足"
    if any(k in text for k in ("parameter", "param", "参数", "invalid", "不能为空")):
        return "参数异常"
    if any(k in text for k in ("network", "timeout", "timed out", "connection", "ssl", "dns", "http")):
        return "网络异常"
    if any(k in text for k in ("has no attribute", "not found", "不存在", "no api")):
        return "接口不存在或SDK版本不支持"
    return "参数异常"


def ts_code(symbol: str) -> str:
    code = str(symbol).split(".")[0].zfill(6)
    if code.startswith(("60", "68", "90", "50", "51", "52", "56", "58", "10", "11")):
        return f"{code}.SH"
    if code.startswith(("83", "87", "88", "92")):
        return f"{code}.BJ"
    return f"{code}.SZ"


def symbol6(value: str) -> str:
    return str(value).split(".")[0].zfill(6)


class TushareProvider:
    """Thin safe wrapper around ``tushare.pro_api``.

    The token is read only from ``TUSHARE_TOKEN`` in the process environment.
    Cache keys are derived from API names and parameters; token values are never
    included in cache files.
    """

    def __init__(self, cache_dir: Path | None = None, ttl_seconds: int = 12 * 3600) -> None:
        self.cache_dir = cache_dir or CACHE_DIR
        self.ttl_seconds = ttl_seconds
        self.cache_dir.mkdir(parents=True, exist_ok=True)
        self.token_present = bool(os.getenv("TUSHARE_TOKEN", "").strip())
        self.status: dict[str, Any] = {
            "token_configured": self.token_present,
            "calls": {},
            "fields_from_tushare": [],
            "errors": {},
        }
        self.ts = None
        self.pro = None
        if not self.token_present:
            return
        try:
            import tushare as ts  # type: ignore

            token = os.getenv("TUSHARE_TOKEN", "").strip()
            ts.set_token(token)
            self.ts = ts
            self.pro = ts.pro_api()
        except Exception as exc:
            self.status["init_error"] = _status_from_error(exc)
            self.status["errors"]["init"] = str(exc)[:300]

    def _cache_path(self, api_name: str, params: dict[str, Any]) -> Path:
        safe = {k: v for k, v in params.items() if "token" not in k.lower()}
        raw = json.dumps({"api": api_name, "params": safe}, ensure_ascii=False, sort_keys=True, default=str)
        digest = hashlib.sha1(raw.encode("utf-8")).hexdigest()[:20]
        return self.cache_dir / f"{api_name}_{digest}.json"

    def _read_cache(self, path: Path) -> pd.DataFrame | None:
        if not path.exists():
            return None
        if self.ttl_seconds > 0 and time.time() - path.stat().st_mtime > self.ttl_seconds:
            return None
        try:
            payload = json.loads(path.read_text(encoding="utf-8"))
            return pd.DataFrame(payload.get("records") or [])
        except Exception:
            return None

    def _write_cache(self, path: Path, df: pd.DataFrame) -> None:
        try:
            payload = {
                "cached_at": time.strftime("%Y-%m-%d %H:%M:%S"),
                "columns": [str(c) for c in df.columns],
                "records": df.to_dict("records"),
            }
            path.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
        except Exception:
            pass

    def call(self, api_name: str, **params: Any) -> tuple[pd.DataFrame, str]:
        if not self.token_present:
            return pd.DataFrame(), "未配置token"
        if self.pro is None and api_name != "pro_bar":
            return pd.DataFrame(), str(self.status.get("init_error") or "接口不存在或SDK版本不支持")
        path = self._cache_path(api_name, params)
        cached = self._read_cache(path)
        if cached is not None:
            self.status["calls"][api_name] = {"status": "可用", "rows": int(len(cached)), "source": "cache"}
            return cached, "可用"
        try:
            if api_name == "pro_bar":
                if self.ts is None:
                    raise AttributeError("tushare SDK not initialized")
                data = self.ts.pro_bar(**params)
            else:
                fn = getattr(self.pro, api_name)
                data = fn(**params)
            df = data if isinstance(data, pd.DataFrame) else pd.DataFrame(data or [])
            self._write_cache(path, df)
            self.status["calls"][api_name] = {"status": "可用", "rows": int(len(df)), "source": "network"}
            return df, "可用"
        except AttributeError as exc:
            status = "接口不存在或SDK版本不支持"
            self.status["calls"][api_name] = {"status": status, "rows": 0}
            self.status["errors"][api_name] = str(exc)[:300]
            return pd.DataFrame(), status
        except Exception as exc:
            status = _status_from_error(exc)
            self.status["calls"][api_name] = {"status": status, "rows": 0}
            self.status["errors"][api_name] = str(exc)[:300]
            return pd.DataFrame(), status

    def latest_trade_date(self) -> str:
        start, end = _date_window(20)
        cal, status = self.call("trade_cal", exchange="", start_date=start, end_date=end, is_open="1")
        if status == "可用" and not cal.empty and "cal_date" in cal.columns:
            try:
                return str(cal["cal_date"].astype(str).max())
            except Exception:
                pass
        return _today()

    def stock_basic_map(self) -> dict[str, dict[str, Any]]:
        fields = "ts_code,symbol,name,area,industry,market,exchange,list_date"
        df, _ = self.call("stock_basic", exchange="", list_status="L", fields=fields)
        out: dict[str, dict[str, Any]] = {}
        if df.empty:
            return out
        for _, row in df.iterrows():
            code = symbol6(row.get("symbol") or row.get("ts_code") or "")
            if code:
                out[code] = row.to_dict()
        return out

    def latest_daily_map(self, trade_date: str) -> dict[str, dict[str, Any]]:
        df, _ = self.call("daily", trade_date=trade_date)
        out: dict[str, dict[str, Any]] = {}
        if df.empty:
            return out
        for _, row in df.iterrows():
            code = symbol6(row.get("ts_code", ""))
            if code:
                out[code] = row.to_dict()
        return out

    def latest_daily_basic_map(self, trade_date: str) -> dict[str, dict[str, Any]]:
        fields = "ts_code,trade_date,turnover_rate,volume_ratio,pe,pb,ps,total_mv,circ_mv"
        df, _ = self.call("daily_basic", trade_date=trade_date, fields=fields)
        out: dict[str, dict[str, Any]] = {}
        if df.empty:
            return out
        for _, row in df.iterrows():
            code = symbol6(row.get("ts_code", ""))
            if code:
                out[code] = row.to_dict()
        return out

    def _latest_by_code_from_periods(self, api_names: list[str], codes: set[str], fields: str, periods: list[str]) -> tuple[dict[str, dict[str, Any]], dict[str, str]]:
        out: dict[str, dict[str, Any]] = {}
        source: dict[str, str] = {}
        for api_name in api_names:
            for period in periods:
                df, status = self.call(api_name, period=period, fields=fields)
                if status != "可用" or df.empty:
                    continue
                if "ts_code" not in df.columns:
                    continue
                df = df.copy()
                df["_symbol6"] = df["ts_code"].astype(str).map(symbol6)
                df = df[df["_symbol6"].isin(codes)]
                for _, row in df.iterrows():
                    code = str(row.get("_symbol6"))
                    if code and code not in out:
                        rec = row.drop(labels=["_symbol6"], errors="ignore").to_dict()
                        out[code] = rec
                        source[code] = api_name
                if len(out) >= len(codes):
                    return out, source
        return out, source

    def latest_financial_maps(self, codes: list[str]) -> dict[str, dict[str, Any]]:
        code_set = {str(c).zfill(6) for c in codes}
        current_year = date.today().year
        periods = []
        for year in range(current_year, current_year - 3, -1):
            for suffix in ("0331", "1231", "0930", "0630"):
                periods.append(f"{year}{suffix}")
        fina_fields = (
            "ts_code,ann_date,end_date,or_yoy,dt_netprofit_yoy,roe,"
            "grossprofit_margin,netprofit_margin,ocf_to_profit,debt_to_assets"
        )
        balance_fields = "ts_code,ann_date,end_date,total_assets,total_liab,accounts_receiv,inventories,goodwill"
        cash_fields = "ts_code,ann_date,end_date,n_cashflow_act,free_cashflow"
        fina, fina_src = self._latest_by_code_from_periods(["fina_indicator_vip", "fina_indicator"], code_set, fina_fields, periods)
        balance, balance_src = self._latest_by_code_from_periods(["balancesheet_vip", "balancesheet"], code_set, balance_fields, periods)
        cash, cash_src = self._latest_by_code_from_periods(["cashflow_vip", "cashflow"], code_set, cash_fields, periods)
        out: dict[str, dict[str, Any]] = {c: {} for c in code_set}
        for code, rec in fina.items():
            out[code].update({"_fina_source": fina_src.get(code, "tushare"), **rec})
        for code, rec in balance.items():
            out[code].update({"_balance_source": balance_src.get(code, "tushare"), **rec})
        for code, rec in cash.items():
            out[code].update({"_cashflow_source": cash_src.get(code, "tushare"), **rec})
        return out

    def latest_moneyflow_map(self, codes: list[str], trade_date: str) -> dict[str, dict[str, Any]]:
        df, _ = self.call("moneyflow", trade_date=trade_date)
        out: dict[str, dict[str, Any]] = {}
        if df.empty:
            return out
        code_set = {str(c).zfill(6) for c in codes}
        for _, row in df.iterrows():
            code = symbol6(row.get("ts_code", ""))
            if code in code_set:
                out[code] = row.to_dict()
        return out

    def latest_top_list_map(self, codes: list[str], trade_date: str) -> dict[str, dict[str, Any]]:
        df, _ = self.call("top_list", trade_date=trade_date)
        out: dict[str, dict[str, Any]] = {}
        if df.empty:
            return out
        code_set = {str(c).zfill(6) for c in codes}
        for _, row in df.iterrows():
            code = symbol6(row.get("ts_code", ""))
            if code in code_set:
                out[code] = row.to_dict()
        return out

    def latest_margin_detail_map(self, codes: list[str], trade_date: str) -> dict[str, dict[str, Any]]:
        df, _ = self.call("margin_detail", trade_date=trade_date)
        out: dict[str, dict[str, Any]] = {}
        if df.empty:
            return out
        code_set = {str(c).zfill(6) for c in codes}
        for _, row in df.iterrows():
            code = symbol6(row.get("ts_code", ""))
            if code in code_set:
                out[code] = row.to_dict()
        return out

    def holder_map(self, codes: list[str]) -> dict[str, dict[str, Any]]:
        out: dict[str, dict[str, Any]] = {}
        for code in codes:
            df, status = self.call("stk_holdernumber", ts_code=ts_code(code), limit=4)
            if status != "可用" or df.empty:
                continue
            try:
                df = df.sort_values("end_date", ascending=False)
                latest = df.iloc[0].to_dict()
                prev = df.iloc[1].to_dict() if len(df) > 1 else {}
                latest_num = float(latest.get("holder_num") or 0)
                prev_num = float(prev.get("holder_num") or 0)
                change = ((latest_num / prev_num - 1) * 100) if prev_num > 0 else None
                out[str(code).zfill(6)] = {**latest, "shareholder_count_change": change}
            except Exception:
                continue
        return out

    def pledge_map(self, codes: list[str]) -> dict[str, dict[str, Any]]:
        out: dict[str, dict[str, Any]] = {}
        for code in codes:
            df, status = self.call("pledge_stat", ts_code=ts_code(code))
            if status == "可用" and not df.empty:
                out[str(code).zfill(6)] = df.iloc[0].to_dict()
        return out

    def cyq_map(self, codes: list[str], start_date: str, end_date: str) -> dict[str, dict[str, Any]]:
        out: dict[str, dict[str, Any]] = {}
        for code in codes:
            df, status = self.call("cyq_chips", ts_code=ts_code(code), start_date=start_date, end_date=end_date, limit=80)
            if status != "可用" or df.empty:
                continue
            try:
                profit_ratio = pd.to_numeric(df.get("winner_rate", df.get("profit_ratio", pd.Series(dtype=float))), errors="coerce").dropna()
                out[str(code).zfill(6)] = {
                    "chip_concentration": float(pd.to_numeric(df.get("cost_15pct", pd.Series(dtype=float)), errors="coerce").dropna().tail(1).mean()) if "cost_15pct" in df.columns else None,
                    "profit_pressure": float(profit_ratio.tail(1).mean()) if not profit_ratio.empty else None,
                    "chip_pressure": float(pd.to_numeric(df.get("cost_85pct", pd.Series(dtype=float)), errors="coerce").dropna().tail(1).mean()) if "cost_85pct" in df.columns else None,
                }
            except Exception:
                continue
        return out

    def enrich_frame(self, df: pd.DataFrame, include_slow: bool = True) -> tuple[pd.DataFrame, dict[str, Any]]:
        out = df.copy()
        if out.empty or "代码" not in out.columns:
            return out, self.status
        out["代码"] = out["代码"].astype(str).str.zfill(6)
        codes = out["代码"].drop_duplicates().tolist()
        trade_date = self.latest_trade_date()
        start_date, end_date = _date_window(45)

        basic = self.stock_basic_map()
        daily = self.latest_daily_map(trade_date)
        daily_basic = self.latest_daily_basic_map(trade_date)
        financial = self.latest_financial_maps(codes)
        moneyflow = self.latest_moneyflow_map(codes, trade_date)
        top_list = self.latest_top_list_map(codes, trade_date)
        margin = self.latest_margin_detail_map(codes, trade_date)
        holders = self.holder_map(codes) if include_slow else {}
        pledge = self.pledge_map(codes) if include_slow else {}
        cyq = self.cyq_map(codes, start_date, end_date) if include_slow else {}

        fields_from_tushare: set[str] = set()

        def fill_if_missing(col: str, values: dict[str, Any]) -> None:
            nonlocal out
            if col not in out.columns:
                out[col] = pd.NA
            series = out["代码"].map(lambda c: values.get(c))
            mask = out[col].isna() | out[col].astype(str).str.strip().isin(["", "-", "nan", "None", "无数据", "待补充", "行业待补充"])
            out.loc[mask & series.notna(), col] = series[mask & series.notna()]
            if series.notna().any():
                fields_from_tushare.add(col)

        fill_if_missing("ts_code", {c: basic.get(c, {}).get("ts_code") for c in codes})
        fill_if_missing("名称", {c: basic.get(c, {}).get("name") for c in codes})
        fill_if_missing("industry", {c: basic.get(c, {}).get("industry") for c in codes})
        fill_if_missing("行业", {c: basic.get(c, {}).get("industry") for c in codes})
        fill_if_missing("sector", {c: basic.get(c, {}).get("market") for c in codes})
        fill_if_missing("list_date", {c: basic.get(c, {}).get("list_date") for c in codes})
        fill_if_missing("market_name", {c: basic.get(c, {}).get("market") for c in codes})
        fill_if_missing("exchange", {c: basic.get(c, {}).get("exchange") for c in codes})
        fill_if_missing("trade_date", {c: daily.get(c, {}).get("trade_date") for c in codes})
        fill_if_missing("开盘", {c: daily.get(c, {}).get("open") for c in codes})
        fill_if_missing("最高", {c: daily.get(c, {}).get("high") for c in codes})
        fill_if_missing("最低", {c: daily.get(c, {}).get("low") for c in codes})
        fill_if_missing("收盘价", {c: daily.get(c, {}).get("close") for c in codes})
        fill_if_missing("volume", {c: daily.get(c, {}).get("vol") for c in codes})
        fill_if_missing("amount", {c: daily.get(c, {}).get("amount") for c in codes})
        fill_if_missing("成交额亿", {c: (daily.get(c, {}).get("amount") or 0) / 100000 for c in codes if daily.get(c)})
        fill_if_missing("涨跌幅%", {c: daily.get(c, {}).get("pct_chg") for c in codes})
        fill_if_missing("换手率%", {c: daily_basic.get(c, {}).get("turnover_rate") for c in codes})
        fill_if_missing("量比", {c: daily_basic.get(c, {}).get("volume_ratio") for c in codes})
        fill_if_missing("市盈率", {c: daily_basic.get(c, {}).get("pe") for c in codes})
        fill_if_missing("市净率", {c: daily_basic.get(c, {}).get("pb") for c in codes})
        fill_if_missing("市销率", {c: daily_basic.get(c, {}).get("ps") for c in codes})
        fill_if_missing("总市值亿", {c: (daily_basic.get(c, {}).get("total_mv") or 0) / 10000 for c in codes if daily_basic.get(c)})
        fill_if_missing("流通市值亿", {c: (daily_basic.get(c, {}).get("circ_mv") or 0) / 10000 for c in codes if daily_basic.get(c)})

        fill_if_missing("营收同比%", {c: financial.get(c, {}).get("or_yoy") for c in codes})
        fill_if_missing("扣非净利润增速%", {c: financial.get(c, {}).get("dt_netprofit_yoy") for c in codes})
        fill_if_missing("ROE%", {c: financial.get(c, {}).get("roe") for c in codes})
        fill_if_missing("毛利率%", {c: financial.get(c, {}).get("grossprofit_margin") for c in codes})
        fill_if_missing("净利率%", {c: financial.get(c, {}).get("netprofit_margin") for c in codes})
        fill_if_missing("经营现金流/净利润", {c: financial.get(c, {}).get("ocf_to_profit") for c in codes})
        fill_if_missing("资产负债率%", {c: financial.get(c, {}).get("debt_to_assets") for c in codes})
        fill_if_missing("total_assets", {c: financial.get(c, {}).get("total_assets") for c in codes})
        fill_if_missing("total_liab", {c: financial.get(c, {}).get("total_liab") for c in codes})
        fill_if_missing("accounts_receiv", {c: financial.get(c, {}).get("accounts_receiv") for c in codes})
        fill_if_missing("inventories", {c: financial.get(c, {}).get("inventories") for c in codes})
        fill_if_missing("goodwill", {c: financial.get(c, {}).get("goodwill") for c in codes})
        fill_if_missing("n_cashflow_act", {c: financial.get(c, {}).get("n_cashflow_act") for c in codes})
        fill_if_missing("free_cashflow", {c: financial.get(c, {}).get("free_cashflow") for c in codes})
        fill_if_missing("shareholder_count_change", {c: holders.get(c, {}).get("shareholder_count_change") for c in codes})
        fill_if_missing("股东户数环比%", {c: holders.get(c, {}).get("shareholder_count_change") for c in codes})
        fill_if_missing("大股东质押率%", {c: pledge.get(c, {}).get("pledge_ratio") for c in codes})
        fill_if_missing("pledge_ratio", {c: pledge.get(c, {}).get("pledge_ratio") for c in codes})
        fill_if_missing("chip_concentration", {c: cyq.get(c, {}).get("chip_concentration") for c in codes})
        fill_if_missing("chip_pressure", {c: cyq.get(c, {}).get("chip_pressure") for c in codes})
        fill_if_missing("profit_pressure", {c: cyq.get(c, {}).get("profit_pressure") for c in codes})
        fill_if_missing("moneyflow_signal", {c: moneyflow.get(c, {}).get("net_mf_amount") for c in codes})
        fill_if_missing("institution_buy_sell", {c: top_list.get(c, {}).get("net_amount") for c in codes})
        fill_if_missing("margin_change", {c: margin.get(c, {}).get("rzmre") for c in codes})

        if "毛利率变化%" not in out.columns and "毛利率%" in out.columns:
            out["毛利率变化%"] = pd.NA
        if "净利率变化%" not in out.columns and "净利率%" in out.columns:
            out["净利率变化%"] = pd.NA
        if "经营现金流健康" in out.columns:
            cf = pd.to_numeric(out.get("经营现金流/净利润"), errors="coerce")
            out["经营现金流健康"] = out["经营现金流健康"].where(
                out["经营现金流健康"].astype(str).str.strip().ne("无数据"),
                cf.map(lambda x: "健康" if pd.notna(x) and x >= 0.8 else ("背离" if pd.notna(x) and x < 0.3 else "无数据")),
            )
        else:
            cf = pd.to_numeric(out.get("经营现金流/净利润"), errors="coerce")
            out["经营现金流健康"] = cf.map(lambda x: "健康" if pd.notna(x) and x >= 0.8 else ("背离" if pd.notna(x) and x < 0.3 else "无数据"))

        out["tushare_fields"] = "、".join(sorted(fields_from_tushare))
        self.status["fields_from_tushare"] = sorted(fields_from_tushare)
        self.status["trade_date"] = trade_date
        return out, self.status
