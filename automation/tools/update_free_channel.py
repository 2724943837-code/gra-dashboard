# -*- coding: utf-8 -*-
"""Eastmoney All-A + ChinaBond free data pipeline for the valuation channel.

Network mode refreshes the persisted snapshot. Offline mode rebuilds from the
last good snapshot. No Excel, WorkBuddy connector, or private credential is used.
A point is emitted only when PE, ChinaBond 10Y and index close share the date.
"""
import argparse
import copy
import datetime as dt
import json
import os
import statistics
import sys

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
MODULE_DIR = os.path.dirname(HERE)
sys.path.insert(0, HERE)
import extract_channel_data as base

SEED = os.path.join(MODULE_DIR, "data", "free_pe_seed.json")
STATIC = os.path.join(MODULE_DIR, "data", "free_static_inputs.json")
SNAPSHOT = os.path.join(MODULE_DIR, "data", "free_market_data.json")
OUT = os.path.join(MODULE_DIR, "data", "channel-data.json")
AUDIT = os.path.join(MODULE_DIR, "data", "free_update_audit.json")
EASTMONEY_URL = "https://datacenter.eastmoney.com/securities/api/data/get"


def load_json(path):
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def dump_json(path, data):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, separators=(",", ":"))


def fetch_eastmoney_trend():
    params = {
        "type": "RPT_REVALUE_TREND",
        "sty": "TRADE_DATE,INDICATOR_TYPE,AVG_VALUE,PERCENTILE,PERCENTILE_30,PERCENTILE_50,PERCENTILE_70",
        "p": 1, "ps": 500, "filter": '(INDICATOR_TYPE="1")',
    }
    response = requests.get(EASTMONEY_URL, params=params, timeout=35,
                            headers={"User-Agent": "Mozilla/5.0", "Referer": "https://emdata.eastmoney.com/gzfx/index.html"})
    response.raise_for_status()
    payload = response.json()
    rows = (payload.get("result") or {}).get("data") or []
    if not payload.get("success") or not rows:
        raise RuntimeError("东财估值趋势接口无有效数据: %s" % payload.get("message"))
    out = {}
    for row in rows:
        d = row["TRADE_DATE"][:10]
        pe = float(row["AVG_VALUE"])
        if pe > 0:
            out[d] = pe
    if len(out) < 200:
        raise RuntimeError("东财周频历史异常缩短: %d" % len(out))
    return dict(sorted(out.items()))


def fetch_bond_map(start_year, end_year, existing=None):
    import akshare as ak
    import pandas as pd
    bond = dict(existing or {})
    for year in range(start_year, end_year + 1):
        frame = ak.bond_china_yield(start_date="%d0101" % year, end_date="%d1231" % year)
        if frame is None or frame.empty:
            print("WARN 中债 %d 年无返回" % year)
            continue
        frame = frame[frame["曲线名称"] == "中债国债收益率曲线"]
        for _, row in frame.iterrows():
            value = pd.to_numeric(row["10年"], errors="coerce")
            if pd.isna(value):
                continue
            d = pd.to_datetime(row["日期"]).strftime("%Y-%m-%d")
            bond[d] = round(float(value), 4)
        print("中债 %d: 累计 %d 点" % (year, len(bond)))
    if not bond:
        raise RuntimeError("中债国债收益率无有效数据")
    return dict(sorted(bond.items()))


def fetch_price_map(symbol):
    import akshare as ak
    import pandas as pd
    frame = ak.index_zh_daily_sina(symbol=symbol)
    if frame is None or frame.empty:
        raise RuntimeError("新浪指数日线为空: " + symbol)
    out = {}
    for _, row in frame.iterrows():
        value = pd.to_numeric(row["close"], errors="coerce")
        if pd.isna(value):
            continue
        out[pd.to_datetime(row["date"]).strftime("%Y-%m-%d")] = round(float(value), 3)
    return dict(sorted(out.items()))


def aligned_rows(dates, pe_map, bond_map, sh_map, hs_map=None):
    rows, dropped = [], {"bond": [], "sh": [], "hs300": []}
    for d in sorted(set(dates)):
        pe = pe_map.get(d)
        bond = bond_map.get(d)
        sh = sh_map.get(d)
        hs = hs_map.get(d) if hs_map is not None else None
        if pe is None or pe <= 0:
            continue
        if bond is None or bond <= 0:
            dropped["bond"].append(d); continue
        if sh is None:
            dropped["sh"].append(d); continue
        if hs_map is not None and hs is None:
            dropped["hs300"].append(d); continue
        row = {"date": d, "pe": round(float(pe), 4), "bond": round(float(bond), 4),
               "close": round(float(sh), 3), "g": round(100.0 / float(pe) / float(bond), 4)}
        if hs_map is not None:
            row["hs300"] = round(float(hs), 3)
        rows.append(row)
    return rows, dropped


def iso_week(d):
    y, w, _ = dt.date.fromisoformat(d).isocalendar()
    return "%04d-W%02d" % (y, w)


def inclusive_stats(rows):
    import numpy as np
    g = np.array([r["g"] for r in rows], dtype=float)
    n = len(g)
    mid = np.full(n, np.nan); sd = np.full(n, np.nan)
    return g, mid, sd


def inclusive_payload(rows, window, label):
    import numpy as np
    if not rows:
        return None
    g, mid, sd = inclusive_stats(rows)
    for i in range(window - 1, len(g)):
        values = g[i - window + 1:i + 1]
        mid[i] = values.mean(); sd[i] = values.std()
    up = mid + base.BOLL_K * sd
    low = mid - base.BOLL_K * sd
    sell = mid + base.SELL_RATIO * (up - mid)
    def clean(values, digits=4):
        return [None if np.isnan(v) else round(float(v), digits) for v in values]
    ordered = sorted(g)
    return {
        "n": window, "k": base.BOLL_K, "label": label,
        "dates": [r["date"] for r in rows],
        "wk": [iso_week(r["date"]) for r in rows],
        "g": clean(g), "pe": [r["pe"] for r in rows], "bond": [r["bond"] for r in rows],
        "close": [r["close"] for r in rows],
        "hs300": [r.get("hs300") for r in rows],
        "mid": clean(mid), "up": clean(up), "low": clean(low), "sell": clean(sell),
        "z": [None if np.isnan(sd[i]) or sd[i] == 0 else round(float((g[i] - mid[i]) / sd[i]), 3) for i in range(len(g))],
        "pos": [None if np.isnan(low[i]) or up[i] == low[i] else round(float((g[i] - low[i]) / (up[i] - low[i]) * 100), 1) for i in range(len(g))],
        "pct": [round(100.0 * sum(1 for x in ordered if x <= g[i]) / len(ordered), 1) for i in range(len(g))],
    }


def refresh_snapshot(seed_path, snapshot_path, offline=False):
    seed = load_json(seed_path)
    old = load_json(snapshot_path) if os.path.exists(snapshot_path) else {}
    if offline:
        if not old:
            raise RuntimeError("离线构建缺少已有快照: " + snapshot_path)
        return old
    weekly_pe = fetch_eastmoney_trend()
    latest_date = max(weekly_pe)
    latest_pe = weekly_pe[latest_date]
    old_bond = ((old.get("raw") or {}).get("bond")) or {}
    if old_bond:
        start_year = max(2005, int(max(old_bond)[:4]) - 1)
    else:
        start_year = 2005
    bond = fetch_bond_map(start_year, int(latest_date[:4]), old_bond)
    sh = fetch_price_map("sh000001")
    hs = fetch_price_map("sh000300")
    monthly_pe = dict(seed["monthly"])
    monthly_pe.update((old.get("raw") or {}).get("monthlyPE") or {})
    daily_pe = dict(seed["daily"])
    daily_pe.update((old.get("raw") or {}).get("dailyPE") or {})
    daily_pe[latest_date] = latest_pe
    # The current month follows the latest published day; prior months stay fixed.
    current_month = latest_date[:7]
    monthly_pe = {d: v for d, v in monthly_pe.items() if d[:7] != current_month}
    monthly_pe[latest_date] = latest_pe
    monthly, drop_m = aligned_rows(monthly_pe, monthly_pe, bond, sh, hs)
    daily, drop_d = aligned_rows(daily_pe, daily_pe, bond, sh, hs)
    weekly, drop_w = aligned_rows(weekly_pe, weekly_pe, bond, sh, hs)
    if len(monthly) < 250 or len(daily) < 250 or len(weekly) < 200:
        raise RuntimeError("对齐后覆盖不足: 月%d 日%d 周%d" % (len(monthly), len(daily), len(weekly)))
    snapshot = {
        "meta": {
            "schemaVersion": "1.0.0",
            "generatedAt": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "peSource": "东方财富全A 800000.EI PE_TTM；历史种子来自东方财富妙想，增量来自 RPT_REVALUE_TREND",
            "bondSource": "中债国债收益率曲线·10年（AKShare bond_china_yield）",
            "priceSource": "新浪财经指数日线：上证指数 sh000001 / 沪深300 sh000300",
            "latestPE": {"date": latest_date, "value": latest_pe},
            "rule": "PE、国债和指数收盘必须同日有值；周末/节假日不造点；失败不覆盖上一版快照。",
        },
        "raw": {"monthlyPE": dict(sorted(monthly_pe.items())), "dailyPE": dict(sorted(daily_pe.items())),
                "weeklyPE": weekly_pe, "bond": bond},
        "monthly": monthly, "daily": daily, "weekly": weekly,
        "dropped": {"monthly": drop_m, "daily": drop_d, "weekly": drop_w},
    }
    # No new published point means no new release: preserve the last successful
    # timestamp so the scheduled workflow does not create empty daily commits.
    if old:
        old_comparable = copy.deepcopy(old)
        new_comparable = copy.deepcopy(snapshot)
        (old_comparable.get("meta") or {}).pop("generatedAt", None)
        (new_comparable.get("meta") or {}).pop("generatedAt", None)
        if old_comparable == new_comparable:
            snapshot["meta"]["generatedAt"] = (old.get("meta") or {}).get("generatedAt", snapshot["meta"]["generatedAt"])
    dump_json(snapshot_path, snapshot)
    return snapshot


def build_channel(snapshot, static):
    monthly = snapshot["monthly"]
    GD = [r["date"] for r in monthly]
    G = [r["g"] for r in monthly]
    C = [r["close"] for r in monthly]
    Y = [r["bond"] for r in monthly]
    PE = [r["pe"] for r in monthly]
    n = len(G)
    boll = base.build_boll(GD, G)
    end_series = {"dates": GD, "g": G, "close": C, "bond": Y, "pe": PE,
                  "hs300": [r["hs300"] for r in monthly]}
    daily = inclusive_payload(snapshot["daily"], base.DAILY_N, "250 日（≈1 年）")
    weekly = inclusive_payload(snapshot["weekly"], base.WEEKLY_N, "130 周（≈2.5 年）")
    gcur = G[-1]
    pct = sum(1 for x in G if x <= gcur) / n * 100
    pos = (gcur - boll["low"][-1]) / (boll["up"][-1] - boll["low"][-1]) * 100
    hist = []
    for i in range(max(0, n - 8), n):
        prev = G[i - 1] if i else None
        hist.append({"date": GD[i], "g": G[i], "chg": round(G[i] - prev, 3) if prev is not None else None,
                     "sh": C[i], "pe": PE[i], "bond": Y[i],
                     "pct": round(sum(1 for x in G if x <= G[i]) / n * 100, 1), "z": boll["z"][i]})
    etf = static["etfRatio"]
    etf_series = static["seriesEtf"]
    data = {
        "channelMeta": {
            "module": "估值通道", "schemaVersion": "2.0.0", "dataThrough": GD[-1],
            "source": "东财全A 800000.EI PE_TTM + 中债国债10年",
            "generatedAt": snapshot["meta"]["generatedAt"],
            "monthCoverage": {"from": GD[0], "to": GD[-1], "months": n},
            "coverage": {
                "M": {"from": GD[0], "to": GD[-1], "count": n, "point": "月末；当月显示最新已发布日"},
                "W": {"from": weekly["dates"][0], "to": weekly["dates"][-1], "count": len(weekly["dates"]), "point": "周频发布点；本周显示最新已发布日"},
                "D": {"from": daily["dates"][0], "to": daily["dates"][-1], "count": len(daily["dates"]), "point": "真实交易日；每日累计"},
            },
            "sources": snapshot["meta"],
            "monthPointAvailability": {"end": True, "start": False, "mid": False},
            "monthPointNote": "新主口径当前仅开放月末；月初/月中历史尚未回补，不用旧源混算。",
        },
        "bollTbl": base.build_boll_tbl(G, C, n),
        "bollCmp": None, "bollCmpG": None,
        "weekly": weekly, "daily": daily, "calendarDaily": static["calendarDaily"],
        "boll": boll,
        "monthPoints": {"start": None, "mid": None, "end": end_series},
        "series": {
            "graham": {"dates": GD, "values": G, "pe": PE, "bond": Y},
            "sh": {"dates": GD, "close": C},
            "hs300": {"dates": GD, "close": end_series["hs300"]},
            "etf": etf_series,
        },
        "etfRatio": etf,
        "stats": {
            "g": gcur, "pct": round(pct, 1), "z": boll["z"][-1],
            "bandLow": boll["low"][-1], "bandMid": boll["mid"][-1], "bandUp": boll["up"][-1],
            "pos": round(pos, 1), "sh": C[-1], "pe": PE[-1], "bond": Y[-1],
            "ep": round(100 / PE[-1], 2), "gSh": None, "g300": None,
            "etfNow": etf_series["shares"][-1], "etfPrev": etf_series["shares"][-2],
            "etfMax": max(etf_series["shares"]),
            "etfMaxDate": etf_series["dates"][etf_series["shares"].index(max(etf_series["shares"]))],
            "ratioNow": etf["values"][-1], "ratioPrev": etf["values"][-2],
            "ratioMax": max(etf["values"]), "ratioMaxDate": etf_series["dates"][etf["values"].index(max(etf["values"]))],
            "ratioMin": min(etf["values"]), "ratioMinDate": etf_series["dates"][etf["values"].index(min(etf["values"]))],
            "verdict": "偏便宜" if pos >= 75 else "中等", "vcolor": "ok" if pos >= 75 else "neutral",
            "upCount": len(boll["upEvents"]), "dnCount": len(boll["dnEvents"]),
        },
        "history": hist[::-1],
    }
    # These optional comparison tables are retained only when their inputs exist.
    try:
        data["bollCmp"], data["bollCmpG"] = base.build_boll_cmp(GD, G, C, n)
    except Exception as exc:
        print("WARN BOLL对照未生成:", exc)
    return data


def audit_snapshot(snapshot, channel):
    dropped = snapshot.get("dropped") or {}
    return {
        "generatedAt": snapshot["meta"]["generatedAt"], "status": "PASS",
        "latest": snapshot["meta"]["latestPE"],
        "coverage": channel["channelMeta"]["coverage"],
        "counts": {"monthly": len(snapshot["monthly"]), "weekly": len(snapshot["weekly"]), "daily": len(snapshot["daily"])},
        "droppedCounts": {freq: {k: len(v) for k, v in fields.items()} for freq, fields in dropped.items()},
        "droppedSamples": {freq: {k: v[-8:] for k, v in fields.items()} for freq, fields in dropped.items()},
        "checks": {
            "positivePEBond": all(r["pe"] > 0 and r["bond"] > 0 for f in ("monthly", "weekly", "daily") for r in snapshot[f]),
            "uniqueSortedDates": all([r["date"] for r in snapshot[f]] == sorted(set(r["date"] for r in snapshot[f])) for f in ("monthly", "weekly", "daily")),
            "grahamFormula": all(abs(r["g"] - round(100 / r["pe"] / r["bond"], 4)) < 1e-9 for f in ("monthly", "weekly", "daily") for r in snapshot[f]),
        },
    }


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--seed", default=SEED)
    ap.add_argument("--static", default=STATIC)
    ap.add_argument("--snapshot", default=SNAPSHOT)
    ap.add_argument("--out", default=OUT)
    ap.add_argument("--audit", default=AUDIT)
    ap.add_argument("--offline", action="store_true", help="只用上次成功快照重建，不访问网络")
    args = ap.parse_args()
    snapshot = refresh_snapshot(args.seed, args.snapshot, args.offline)
    static = load_json(args.static)
    channel = build_channel(snapshot, static)
    audit = audit_snapshot(snapshot, channel)
    if not all(audit["checks"].values()):
        raise RuntimeError("数据核验失败: " + json.dumps(audit["checks"]))
    dump_json(args.out, channel)
    dump_json(args.audit, audit)
    print("PASS 月%d 周%d 日%d | 截至 %s | PE %.2f | 中债10年 %.4f | G %.4f" % (
        len(snapshot["monthly"]), len(snapshot["weekly"]), len(snapshot["daily"]), channel["channelMeta"]["dataThrough"],
        channel["stats"]["pe"], channel["stats"]["bond"], channel["stats"]["g"]))
    print("输出", args.out)


if __name__ == "__main__":
    main()
