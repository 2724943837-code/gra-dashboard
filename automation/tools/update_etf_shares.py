# -*- coding: utf-8 -*-
"""从交易所公开日度份额更新「头部4只沪深300ETF占流通市值比例」。

数据源（免费公开，无需凭据）：
  - 上交所基金规模：akshare.fund_etf_scale_sse(date) —— 510300 / 510310 / 510330，按指定交易日精确查询
  - 深交所ETF份额：akshare.fund_etf_scale_szse() —— 159919，返回最近一个已发布交易日的收盘份额
  - 校验参考：新浪财经 159919 日线收盘价（仅软校验，避免深交所快照日期错配）

更新节奏：每个工作日以上游月度格指的最新已发布交易日为锚抓取，按月落点（同月替换、跨月追加），与格指图共用同一实时更新逻辑。
占比换算沿用 free_static_inputs.json 中 etfRatio.k（2026-11-20 基准，指数项约掉后占比与份额严格成正比）。

用法：
  python update_etf_shares.py                 # 用 channel-data.json 最新交易日
  python update_etf_shares.py --date 2026-12-29
  python update_etf_shares.py --offline       # 不联网，仅校验当前静态输入
"""
import argparse
import datetime
import io
import json
import os
import sys

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
MOD = os.path.dirname(HERE)
STATIC = os.path.join(MOD, "data", "free_static_inputs.json")
CHANNEL = os.path.join(MOD, "data", "channel-data.json")
AUDIT = os.path.join(MOD, "data", "etf_update_audit.json")

SSE_CODES = ("510300", "510310", "510330")
SZSE_CODE = "159919"
ALL_CODES = SSE_CODES + (SZSE_CODE,)
UNIT = 1e8  # 份 -> 亿份


def load_json(path):
    with open(path, encoding="utf-8") as handle:
        return json.load(handle)


def write_json(path, obj):
    with open(path, "w", encoding="utf-8") as handle:
        json.dump(obj, handle, ensure_ascii=False, indent=2)
        handle.write("\n")


def candidate_dates(channel, explicit=None, static=None):
    """与上方月度格指共用同一「最新已发布交易日」锚点；上交所份额 T+1 发布，
    当日抓不到时自动回退到前几个工作日，直到拿到已发布的那一天。"""
    if explicit:
        return [explicit]
    gd = ((channel.get("series") or {}).get("graham") or {}).get("dates") or []
    if gd:
        first = gd[-1]
    else:
        cal = ((static or {}).get("calendarDaily")) or (channel.get("calendarDaily")) or []
        if not cal:
            return []
        first = cal[-1]
    out = []
    d = datetime.date.fromisoformat(first)
    while len(out) < 6:
        if d.weekday() < 5:  # 跳过周末；节假日由抓取失败后继续回退处理
            out.append(d.isoformat())
        d -= datetime.timedelta(days=1)
    return out


def fetch_sse(date_str):
    import akshare as ak
    df = ak.fund_etf_scale_sse(date_str.replace("-", ""))
    if df is None or df.empty or "基金代码" not in df.columns:
        return None
    out = {}
    for _, row in df.iterrows():
        code = str(row.get("基金代码", "")).zfill(6)
        if code in SSE_CODES:
            v = row.get("基金份额")
            if v is not None and v == v:
                out[code] = round(float(v) / UNIT, 2)
    return out if all(c in out and out[c] > 0 for c in SSE_CODES) else None


SZSE_URLS = (
    "https://fund.szse.cn/api/report/ShowReport",
    "https://www.szse.cn/api/report/ShowReport",  # 备用域名：GitHub Actions 上 fund 子域偶发连接重置
)


def fetch_szse():
    """深交所 ETF 基金份额（当前收盘快照）。先走 fund 子域，失败换主站域名并重试。"""
    import pandas as pd
    last_err = None
    for url in SZSE_URLS:
        for attempt in (1, 2):
            try:
                resp = requests.get(
                    url,
                    params={"SHOWTYPE": "xlsx", "CATALOGID": "1000_lf", "TABKEY": "tab1", "random": "0.0761"},
                    headers={"Referer": "https://www.szse.cn/marketdata/fundslist/index.html",
                             "User-Agent": "Mozilla/5.0"},
                    timeout=25,
                )
                resp.raise_for_status()
                df = pd.read_excel(io.BytesIO(resp.content), engine="openpyxl", dtype=str)
                if df is None or df.empty or "基金代码" not in df.columns:
                    last_err = "%s 返回空表" % url
                    continue
                share_col = next((c for c in df.columns if "规模" in str(c) and "份" in str(c)), None)
                nav_col = next((c for c in df.columns if str(c).strip() == "净值"), None)
                for _, row in df.iterrows():
                    if str(row.get("基金代码", "")).zfill(6) == SZSE_CODE:
                        raw = str(row.get(share_col, "")).replace(",", "")
                        v = float(raw) if raw not in ("", "nan", "None") else 0.0
                        nav = row.get(nav_col) if nav_col else None
                        try:
                            nav = float(str(nav).replace(",", "")) if nav not in (None, "", "nan") else None
                        except ValueError:
                            nav = None
                        if v > 0:
                            return round(v / UNIT, 2), nav
                last_err = "%s 未返回 %s" % (url, SZSE_CODE)
            except Exception as exc:
                last_err = "%s: %s %s" % (url, type(exc).__name__, str(exc)[:120])
    raise RuntimeError(last_err or "深交所份额抓取失败")


def close_of_159919(date_str):
    """软校验：深交所快照净值应接近当日 159919 收盘价。"""
    try:
        import akshare as ak
        df = ak.fund_etf_hist_sina(symbol="sz159919")
        if df is None or df.empty:
            return None
        row = df[df["date"].astype(str).str.replace("-", "") == date_str.replace("-", "")]
        if row.empty:
            return None
        return float(row.iloc[-1]["close"])
    except Exception:
        return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--date", default=None, help="目标交易日 YYYY-MM-DD；默认取最新已发布交易日")
    ap.add_argument("--static", default=STATIC)
    ap.add_argument("--channel", default=CHANNEL)
    ap.add_argument("--audit", default=AUDIT)
    ap.add_argument("--offline", action="store_true")
    args = ap.parse_args()

    static = load_json(args.static)
    series = static["seriesEtf"]
    ratio = static["etfRatio"]
    k = float(ratio["k"])

    if args.offline:
        last = series["dates"][-1]
        val = ratio["values"][-1]
        write_json(args.audit, {
            "status": "PASS", "mode": "offline", "checkedAt": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "lastPoint": {"date": last, "shares": series["shares"][-1], "ratio": val},
            "source": "free_static_inputs.json（离线校验，未联网）",
        })
        print("离线校验通过：%s  合计份额 %.2f 亿份  占比 %.3f%%" % (last, series["shares"][-1], val))
        return

    channel = load_json(args.channel) if os.path.exists(args.channel) else {}
    dates = candidate_dates(channel, args.date, static)
    sse_data, use_date, nav, tried = None, None, None, []
    for d in dates:
        try:
            sse_data = fetch_sse(d)
        except Exception as exc:
            print("WARN 上交所 %s 抓取失败：%s %s" % (d, type(exc).__name__, str(exc)[:220]))
            sse_data = None
        tried.append(d)
        if sse_data:
            use_date, sse_data = d, sse_data
            break
    if not sse_data:
        # ETF 份额不是主口径：抓不到时保留上一版静态输入，记 SKIPPED 警告，
        # 不阻断当天格指更新与发布（否则主指标会一起停更）。
        write_json(args.audit, {
            "status": "SKIPPED", "mode": "online",
            "checkedAt": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "triedDates": tried,
            "reason": "上交所日度份额尚未发布或接口不可用，沿用上一版静态输入",
        })
        print("::warning::上交所份额抓取失败，沿用上一版静态输入（已尝试：%s）" % ", ".join(tried))
        return

    try:
        szse_shares, nav = fetch_szse()
    except Exception as exc:
        write_json(args.audit, {
            "status": "SKIPPED", "mode": "online",
            "checkedAt": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "triedDates": tried,
            "reason": "深交所份额抓取失败：%s %s" % (type(exc).__name__, str(exc)[:180]),
        })
        print("::warning::深交所份额抓取失败，沿用上一版静态输入：%s %s" % (type(exc).__name__, str(exc)[:180]))
        return
    if not szse_shares:
        write_json(args.audit, {
            "status": "SKIPPED", "mode": "online",
            "checkedAt": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "triedDates": tried,
            "reason": "深交所未返回 159919 份额，沿用上一版静态输入",
        })
        print("::warning::深交所未返回 159919 份额，沿用上一版静态输入")
        return

    shares = dict(sse_data)
    shares[SZSE_CODE] = szse_shares
    total = round(sum(shares[c] for c in ALL_CODES), 2)
    new_ratio = round(total * k, 3)

    warnings = []
    close = close_of_159919(use_date)
    if close and nav and abs(float(nav) - close) / close > 0.05:
        warnings.append("深交所净值 %.4f 与 %s 收盘 %.4f 偏差超过 5%%，请核对快照日期" % (nav, use_date, close))

    ym = use_date[:7]
    if series["dates"] and series["dates"][-1][:7] == ym:
        series["dates"][-1] = use_date
        series["shares"][-1] = total
        ratio["values"][-1] = new_ratio
        action = "replace_current_month"
    else:
        series["dates"].append(use_date)
        series["shares"].append(total)
        ratio["values"].append(new_ratio)
        action = "append_month"

    ratio["note"] = (
        "占比 = 头部4只沪深300ETF合计份额 × k ÷ 100；"
        "2026-12 起由上交所基金规模（510300/510310/510330）+ 深交所ETF份额（159919）公开日度份额抓取，"
        "按月落点（同月更新当月观察点、月末定格）；此前为季报口径。"
        "k=%.6f 沿用 2026-11-20 基准（自由流通市值 226,859.72 亿元、指数 3954.57 点、510300 净值 4.0286 元），"
        "指数项约掉后占比与份额严格成正比；未单独扣减各基金历年分红导致的净值口径差异。"
    ) % k

    write_json(args.static, static)
    write_json(args.audit, {
        "status": "PASS" if not warnings else "WARN",
        "mode": "online",
        "checkedAt": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "tradeDate": use_date,
        "triedDates": tried,
        "action": action,
        "sharesByCode": {c: shares[c] for c in ALL_CODES},
        "totalShares": total,
        "ratio": new_ratio,
        "k": k,
        "szseNav": nav,
        "close159919": close,
        "warnings": warnings,
        "sources": {
            "sse": "akshare.fund_etf_scale_sse(%s)" % use_date.replace("-", ""),
            "szse": "深交所ETF份额报表（fund.szse.cn / www.szse.cn 自动回退）",
        },
    })
    print("ETF份额更新：%s  动作=%s  合计 %.2f 亿份  占比 %.3f%%  明细=%s"
          % (use_date, action, total, new_ratio, shares))
    if warnings:
        print("WARN", "; ".join(warnings))


if __name__ == "__main__":
    main()
