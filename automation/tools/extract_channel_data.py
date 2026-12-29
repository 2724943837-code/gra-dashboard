# -*- coding: utf-8 -*-
"""估值通道 · 数据抽取与口径实现（唯一维护入口）

从源 Excel 与看板 work 原始数据生成 `data/channel-data.json`。
该脚本由《估值通道》模块维护；看板的 gen_data / build 只读取本模块产出的数据包，
不再重复定义估值通道的字段与口径。

用法（在本文件所在目录或任意目录均可）：
    python tools/extract_channel_data.py
    python tools/extract_channel_data.py --excel <xlsx> --work <work目录> --out <输出json>

默认路径：
    EXCEL = C:/Users/土木人力/Desktop/日常任务/2026-11-23_格雷厄姆看板/【股】格雷厄姆回测-V2.8.xlsx
    WORK  = C:/Users/土木人力/Desktop/日常任务/2026-11-23_格雷厄姆看板/看板源码/work
    OUT   = <模块目录>/data/channel-data.json

口径迁移自原 `看板源码/gen_data_v17.py`，数值与旧版逐项一致：
  · 格指 G = 100 / (PE_TTM × 10年国债收益率)，不依赖 Excel 公式缓存
  · 月频三口径取点：start=月内首交易日 / mid=idx[len//2] / end=月末最后交易日
  · 月频 BOLL：窗口为「截至 t 的前 N 期（不含 t）」，母体标准差（STDEV.P）
  · 周频 BOLL：窗口 [t-N+1, t]（含 t），母体标准差
  · 日频 BOLL：窗口 [t-N+1, t]（含 t），母体标准差
  · 减仓线 = 中轨 + 0.382 × (上轨 - 中轨)
  · 身位数 z = (G - 中轨) / 标准差；通道位置 = (G - 下轨)/(上轨 - 下轨)×100
  · 历史分位 = 全序列中 ≤ 当前值 的占比
  · ETF 占比 = 份额 × k ÷ 100（k 由 2026-11-20 基准推导，指数项约掉）
"""
import argparse
import datetime
import json
import os
import statistics
from collections import OrderedDict

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
MODULE_DIR = os.path.dirname(HERE)

DEFAULT_BOARD = r"C:\Users\土木人力\Desktop\日常任务\2026-11-23_格雷厄姆看板"
DEFAULT_EXCEL = os.path.join(DEFAULT_BOARD, "【股】格雷厄姆回测-V2.8.xlsx")
DEFAULT_WORK = os.path.join(DEFAULT_BOARD, "看板源码", "work")
DEFAULT_OUT = os.path.join(MODULE_DIR, "data", "channel-data.json")

# 通道固定参数（月频默认 42 期 / k=2.0）——若只改展示默认值请改 manifest.json；
# 这里的 N=42 是数据生成时的默认口径，需与 manifest.caliber.params.month.defaultN 一致。
BOLL_N = 42
BOLL_K = 2.0
SELL_RATIO = 0.382
WEEKLY_N = 130
DAILY_N = 250
ETF_CODES = ["510300", "510330", "159919", "510310"]
BASE_MCAP = 226859.72     # 亿元，沪深300 自由流通市值（2026-11-20）
BASE_INDEX = 3954.57      # 点
BASE_NAV = 4.0286         # 元/份，510300


def num(x):
    return x if isinstance(x, (int, float)) else None


def build_month_rows(excel_path):
    """按月收集所有有值的交易日（三口径取点的母体）。"""
    wb = openpyxl.load_workbook(excel_path, data_only=True, read_only=True)
    ws = wb["Table"]
    mon_rows = OrderedDict()
    for row in ws.iter_rows(min_row=2, max_col=33, values_only=True):
        d = row[0]
        if not d:
            continue
        _pe = num(row[8]); _bd = num(row[11])
        g = (100.0 / _pe / _bd) if (_pe and _bd and _pe > 0 and _bd > 0) else None   # 自算格指，不依赖 Excel 公式缓存
        c = num(row[4])     # 列5 收盘
        y = num(row[11])    # 列12 国债（V2.1 删中位数后）
        pe = num(row[8])    # 列9 万得全A(app)_市盈率-TTM（原版口径）
        if not (g and c and y and pe):
            continue
        _rpe = num(row[10])
        gsh = (100.0 / _rpe / _bd) if (_rpe and _bd and _rpe > 0 and _bd > 0) else None
        _qpe = num(row[9])
        g300 = (100.0 / _qpe / _bd) if (_qpe and _bd and _qpe > 0 and _bd > 0) else None
        key = d.strftime("%Y-%m")
        mon_rows.setdefault(key, []).append((d, g, c, y, pe, gsh, g300))
    wb.close()
    return mon_rows


def pick_month(rows, pos):
    out = OrderedDict()
    for k, arr in rows.items():
        arr = sorted(arr, key=lambda x: x[0])
        i = 0 if pos == 'start' else (len(arr) - 1 if pos == 'end' else len(arr) // 2)
        out[k] = arr[i]
    return out


def series_of(mp):
    kk = sorted(mp)
    return {
        "dates": [mp[k][0].strftime("%Y-%m-%d") for k in kk],
        "g": [round(mp[k][1], 4) for k in kk],
        "close": [round(mp[k][2], 2) for k in kk],
        "bond": [round(mp[k][3], 4) for k in kk],
        "pe": [round(mp[k][4], 2) for k in kk],
    }


def build_month_points(mon_rows, work_dir):
    monthPoints = {
        'start': series_of(pick_month(mon_rows, 'start')),
        'mid':   series_of(pick_month(mon_rows, 'mid')),
        'end':   series_of(pick_month(mon_rows, 'end')),
    }
    # 沪深300三口径：按同一批月内取点日期，从日线取收盘。
    # 月末口径若原序列有该日期则沿用原值（保持看板历史展示），否则用 Wind 日线。
    _hd = {}
    _hdp = os.path.join(work_dir, "hs300_daily.json")
    if os.path.exists(_hdp):
        try:
            _hd = json.load(open(_hdp, encoding="utf-8"))
        except Exception:
            _hd = {}
    _h3p = os.path.join(work_dir, "hs300.json")
    _h3 = json.load(open(_h3p, encoding="utf-8")) if os.path.exists(_h3p) else {}
    _h3map = {d: c for d, c in zip(_h3.get("dates", []), _h3.get("close", []))}
    for _p in monthPoints:
        _dates = monthPoints[_p]["dates"]
        _vals = []
        for _d in _dates:
            if _p == "end" and _d in _h3map:
                _vals.append(round(_h3map[_d], 3))   # 月末沿用原看板序列
            elif _d in _hd:
                _vals.append(round(_hd[_d], 3))      # 月初/月中用 Wind 日线
            else:
                _vals.append(None)
        monthPoints[_p]["hs300"] = _vals
    return monthPoints, _h3


def build_boll(GD, G, N=BOLL_N, k=BOLL_K):
    """月频 BOLL：窗口为截至 t 的前 N 期（不含 t），母体标准差。"""
    n = len(G)
    mid, up, lo, zs = [None] * n, [None] * n, [None] * n, [None] * n
    for i in range(N, n):
        s = G[i - N:i]
        m = statistics.mean(s); sd = statistics.pstdev(s)
        mid[i] = round(m, 4); up[i] = round(m + k * sd, 4); lo[i] = round(m - k * sd, 4)
        zs[i] = round((G[i] - m) / sd, 2) if sd else None
    ups, dns = [], []
    for i in range(1, n):
        if up[i] and up[i - 1] and G[i - 1] <= up[i - 1] and G[i] > up[i]:
            ups.append(GD[i])
        if lo[i] and lo[i - 1] and G[i - 1] >= lo[i - 1] and G[i] < lo[i]:
            dns.append(GD[i])
    sell = [None if mid[i] is None else round(mid[i] + SELL_RATIO * (up[i] - mid[i]), 4) for i in range(n)]
    return {"n": N, "k": k, "mid": mid, "up": up, "low": lo, "z": zs, "sell": sell,
            "upEvents": ups, "dnEvents": dns}


def build_etf(work_dir):
    raw = json.load(open(os.path.join(work_dir, "etf_shares.json"), encoding="utf-8"))
    codes = ETF_CODES
    dates = sorted(set().union(*[set(raw[c]) for c in codes]))
    dates = [d for d in dates if d >= "2013-04-01"]
    qt = {}
    for d in dates:
        qt.setdefault(d[:4] + "Q" + str((int(d[5:7]) - 1) // 3 + 1), d)
    qdates = sorted(qt.values())
    etf_dates, etf_vals = [], []
    last = {c: None for c in codes}
    for d in dates:
        for c in codes:
            if d in raw[c]:
                last[c] = raw[c][d]
        if d in qdates and all(last[c] is not None for c in codes):
            etf_dates.append(d)
            etf_vals.append(round(sum(last[c] for c in codes), 2))
    K_NAV = BASE_NAV / (BASE_INDEX / 1000)
    RATIO_K = K_NAV * BASE_INDEX / (1000 * BASE_MCAP) * 100
    etf_ratio = [round(v * RATIO_K, 3) for v in etf_vals]
    etfRatio = {
        "values": etf_ratio,
        "k": round(RATIO_K, 6),
        "unit": "%",
        "base": {
            "date": "2026-11-20",
            "mcap": BASE_MCAP,
            "index": BASE_INDEX,
            "nav": BASE_NAV,
            "navK": round(K_NAV, 4),
        },
        "note": ("占比 = 头部4只沪深300ETF合计规模 ÷ 沪深300指数自由流通市值。"
                 "规模按份额 × 单位净值计算，净值随指数同步变动；"
                 "因指数项约掉，占比与份额严格成正比。"
                 "基准 2026-11-20：自由流通市值 226,859.72 亿元、指数 3954.57 点、510300 净值 4.0286 元。"
                 "未单独扣减各基金历年分红导致的净值口径差异，历史值相对偏差约 ±10%。"),
    }
    return etf_dates, etf_vals, etfRatio, codes


def build_boll_tbl(G, C, n, k=BOLL_K):
    def fwd(i, h=12):
        return (C[i + h] / C[i] - 1) * 100 if i + h < n else None

    bollTbl = []
    for NN in [12, 15, 18, 20, 24, 36, 48, 60]:   # 含 15/20，与控件快捷选项对齐
        u_, m_, l_, z_ = [None] * n, [None] * n, [None] * n, [None] * n
        for i in range(NN, n):
            s2 = G[i - NN:i]; mm = statistics.mean(s2); sd = statistics.pstdev(s2)
            m_[i] = mm; u_[i] = mm + k * sd; l_[i] = mm - k * sd
            z_[i] = (G[i] - mm) / sd if sd else None
        ev = 0; frets = []
        for i in range(1, n):
            if u_[i] and u_[i - 1] and G[i - 1] <= u_[i - 1] and G[i] > u_[i]:
                ev += 1
                f = fwd(i)
                if f is not None:
                    frets.append(f)
        bollTbl.append({"n": NN, "k": k, "events": ev,
                        "avg": round(statistics.mean(frets), 1) if frets else None,
                        "win": round(100 * sum(1 for x in frets if x > 0) / len(frets)) if frets else None,
                        "z": round(z_[-1], 2) if z_[-1] else None,
                        "lo": round(l_[-1], 2) if l_[-1] else None,
                        "up": round(u_[-1], 2) if u_[-1] else None})
    return bollTbl


def _boll_on(x, NN, k=BOLL_K):
    m_ = [None] * len(x); u_ = [None] * len(x); l_ = [None] * len(x); z_ = [None] * len(x)
    for i in range(NN, len(x)):
        s2 = x[i - NN:i]; mm = statistics.mean(s2); sd = statistics.pstdev(s2)
        m_[i] = mm; u_[i] = mm + k * sd; l_[i] = mm - k * sd
        z_[i] = (x[i] - mm) / sd if sd else None
    return m_, u_, l_, z_


def _spearman(xs, ys):
    def rank(v):
        s = sorted(range(len(v)), key=lambda i: v[i])
        r = [0] * len(v)
        for pos, i in enumerate(s):
            r[i] = pos + 1
        return r
    rx, ry = rank(xs), rank(ys)
    mx, my = statistics.mean(rx), statistics.mean(ry)
    num_ = sum((a - mx) * (b - my) for a, b in zip(rx, ry))
    den = (sum((a - mx) ** 2 for a in rx) * sum((b - my) ** 2 for b in ry)) ** .5
    return num_ / den if den else None


def boll_compare(seq, start):
    """对比 BOLL(20) 与 BOLL(36)，限定共同可算区间。"""
    out = []
    for NN in (20, 36):
        m_, u_, l_, z_ = _boll_on(seq, NN)
        idx = list(range(start, len(seq)))
        inside = sum(1 for i in idx if l_[i] <= seq[i] <= u_[i])
        widths = [(u_[i] - l_[i]) / m_[i] * 100 for i in idx]
        up_ev = [i for i in idx if u_[i] and u_[i - 1] and seq[i - 1] <= u_[i - 1] and seq[i] > u_[i]]
        dn_ev = [i for i in idx if l_[i] and l_[i - 1] and seq[i - 1] >= l_[i - 1] and seq[i] < l_[i]]

        def fr(i, h=12):
            return (seq[i + h] / seq[i] - 1) * 100 if i + h < len(seq) else None
        ru = [fr(i) for i in up_ev]; rd = [fr(i) for i in dn_ev]
        ru_v = [x for x in ru if x is not None]; rd_v = [x for x in rd if x is not None]
        ok = sum(1 for x in ru_v if x < 0) + sum(1 for x in rd_v if x > 0)
        tot = len(ru_v) + len(rd_v)
        xs, ys = [], []
        for i in range(start, len(seq) - 12):
            if z_[i] is None:
                continue
            xs.append(z_[i]); ys.append((seq[i + 12] / seq[i] - 1) * 100)
        rho = _spearman(xs, ys)
        kk = len(xs)
        tval = rho * ((kk - 2) / (1 - rho * rho)) ** .5 if rho is not None and abs(rho) < 1 else None
        pos = (seq[-1] - l_[-1]) / (u_[-1] - l_[-1]) * 100
        out.append({
            "n": NN, "k": BOLL_K,
            "cover": round(100 * inside / len(idx), 1),
            "wMean": round(statistics.mean(widths), 1),
            "wStd": round(statistics.pstdev(widths), 1),
            "upEvents": len(up_ev), "dnEvents": len(dn_ev),
            "signals": tot,
            "acc": round(100 * ok / tot) if tot else None,
            "retUp": round(statistics.mean(ru_v), 1) if ru_v else None,
            "retDn": round(statistics.mean(rd_v), 1) if rd_v else None,
            "rho": round(rho, 3) if rho is not None else None,
            "t": round(tval, 2) if tval is not None else None,
            "samples": kk,
            "curZ": round(z_[-1], 2) if z_[-1] is not None else None,
            "curPos": round(pos, 0),
            "lo": round(l_[-1], 0), "mid": round(m_[-1], 0), "up": round(u_[-1], 0),
        })
    return out


def build_boll_cmp(GD, G, C, n):
    start = 36
    return (
        {"bench": "上证指数", "start": GD[start], "end": GD[-1], "months": n - start,
         "items": boll_compare(C, 42)},
        {"bench": "格雷厄姆指数", "start": GD[start], "end": GD[-1], "months": n - start,
         "items": boll_compare(G, 36)},
    )


def build_weekly(work_dir):
    import numpy as _np
    WK = json.load(open(os.path.join(work_dir, "weekly.json"), encoding="utf-8")) \
        if os.path.exists(os.path.join(work_dir, "weekly.json")) else []
    if not WK:
        return None
    _wg = _np.array([x["g"] for x in WK], dtype=float)
    _m, _n = len(_wg), WEEKLY_N
    _mid = _np.full(_m, _np.nan); _sd = _np.full(_m, _np.nan)
    for _i in range(_n - 1, _m):
        _w = _wg[_i - _n + 1:_i + 1]
        _mid[_i] = _w.mean(); _sd[_i] = _w.std()
    _up = _mid + BOLL_K * _sd
    _low = _mid - BOLL_K * _sd
    _sell = _mid + SELL_RATIO * (_up - _mid)

    def _f(v):
        return [None if (_np.isnan(x)) else round(float(x), 4) for x in v]
    _z = [(None if _np.isnan(_sd[i]) or _sd[i] == 0 else round((_wg[i] - _mid[i]) / _sd[i], 3)) for i in range(_m)]
    _pos = [(None if _np.isnan(_low[i]) or _up[i] == _low[i] else round((_wg[i] - _low[i]) / (_up[i] - _low[i]) * 100, 1)) for i in range(_m)]
    _srt = sorted([x for x in _wg if not _np.isnan(x)])
    _pct = [round(100.0 * sum(1 for y in _srt if y <= _wg[i]) / len(_srt), 1) for i in range(_m)]
    return {
        "n": WEEKLY_N, "k": BOLL_K, "label": "130 周（≈2.5 年）",
        "dates": [x["date"] for x in WK],
        "wk": [x["wk"] for x in WK],
        "g": [round(float(x), 4) for x in _wg],
        "pe": [x["pe"] for x in WK],
        "bond": [x["bond"] for x in WK],
        "close": [x["close"] for x in WK],
        "mid": _f(_mid), "up": _f(_up), "low": _f(_low), "sell": _f(_sell),
        "z": _z, "pos": _pos, "pct": _pct,
    }


def build_daily(excel_path):
    import numpy as _np
    try:
        _dr = []
        _wb = openpyxl.load_workbook(excel_path, data_only=True, read_only=True)
        _ws = _wb["Table"]
        for row in _ws.iter_rows(min_row=2, max_col=13, values_only=True):
            d = row[0]
            if not isinstance(d, datetime.datetime):
                continue
            c = num(row[4]); pe = num(row[8]); bd = num(row[11])
            if not (c and pe and bd and pe > 0 and bd > 0):
                continue
            _dr.append((d, c, pe, bd, 100.0 / pe / bd))
        _wb.close()
        if not _dr:
            return None
        _dg = _np.array([x[4] for x in _dr], dtype=float)
        _dm = len(_dg); _dn = DAILY_N
        _dmid = _np.full(_dm, _np.nan); _dsd = _np.full(_dm, _np.nan)
        for _i in range(_dn - 1, _dm):
            _w = _dg[_i - _dn + 1:_i + 1]
            _dmid[_i] = _w.mean(); _dsd[_i] = _w.std()
        _dup = _dmid + BOLL_K * _dsd
        _dlow = _dmid - BOLL_K * _dsd
        _dsell = _dmid + SELL_RATIO * (_dup - _dmid)

        def _f(v):
            return [None if (_np.isnan(x)) else round(float(x), 4) for x in v]
        _dpos = [(None if _np.isnan(_dlow[i]) or _dup[i] == _dlow[i] else round((_dg[i] - _dlow[i]) / (_dup[i] - _dlow[i]) * 100, 1)) for i in range(_dm)]
        _dsrt = sorted([x for x in _dg if not _np.isnan(x)])
        _dpct = [round(100.0 * sum(1 for y in _dsrt if y <= _dg[i]) / len(_dsrt), 1) for i in range(_dm)]
        return {
            "n": _dn, "k": BOLL_K, "label": "250 日（≈1 年）",
            "dates": [x[0].strftime("%Y-%m-%d") for x in _dr],
            "g": [round(float(x[4]), 4) for x in _dr],
            "pe": [round(x[2], 2) for x in _dr],
            "bond": [round(x[3], 2) for x in _dr],
            "close": [round(x[1], 2) for x in _dr],
            "mid": _f(_dmid), "up": _f(_dup), "low": _f(_dlow), "sell": _f(_dsell),
            "z": [(None if _np.isnan(_dsd[i]) or _dsd[i] == 0 else round((_dg[i] - _dmid[i]) / _dsd[i], 3)) for i in range(_dm)],
            "pos": _dpos, "pct": _dpct,
        }
    except Exception as e:
        print("日频生成失败:", e)
        return None


def extract(excel_path, work_dir):
    mon_rows = build_month_rows(excel_path)
    monthPoints, hs3 = build_month_points(mon_rows, work_dir)
    mon = pick_month(mon_rows, 'end')   # 默认月末：看板历史口径
    K = sorted(mon)
    GD = [mon[k][0].strftime("%Y-%m-%d") for k in K]
    G = [round(mon[k][1], 4) for k in K]
    C = [round(mon[k][2], 2) for k in K]
    Y = [round(mon[k][3], 4) for k in K]
    PE = [round(mon[k][4], 2) for k in K]
    n = len(K)
    print("月份数 %d  %s -> %s" % (n, GD[0], GD[-1]))
    for _p, _s in monthPoints.items():
        print("  月内口径 %-5s 共 %d 月  末点 %s 格指 %.4f" % (_p, len(_s['dates']), _s['dates'][-1], _s['g'][-1]))

    boll = build_boll(GD, G)
    etf_dates, etf_vals, etfRatio, codes = build_etf(work_dir)
    bollTbl = build_boll_tbl(G, C, n)
    bollCmp, bollCmpG = build_boll_cmp(GD, G, C, n)
    weekly_data = build_weekly(work_dir)
    daily_data = build_daily(excel_path)

    # ---------- 统计 ----------
    gcur = G[-1]
    srt = sorted(G)
    pct = sum(1 for x in srt if x <= gcur) / len(srt) * 100
    zcur = boll["z"][-1]
    pos = (gcur - boll["low"][-1]) / (boll["up"][-1] - boll["low"][-1]) * 100 if boll["up"][-1] else 50
    # 旧字段 verdict/vcolor（展示层已由 JS 基于历史分位重算；保留字段与旧值不变）
    if pos >= 100:
        verdict, vcolor = "偏贵？不，在通道外", "review"
    elif pos >= 75:
        verdict, vcolor = "偏便宜", "ok"
    elif pos >= 45:
        verdict, vcolor = "中等", "neutral"
    elif pos >= 20:
        verdict, vcolor = "偏贵", "warn"
    else:
        verdict, vcolor = "很贵", "danger"

    hist = []
    for i in range(max(0, n - 8), n):
        prev = G[i - 1] if i > 0 else None
        hist.append({
            "date": GD[i], "g": G[i],
            "chg": round(G[i] - prev, 3) if prev else None,
            "sh": C[i], "pe": PE[i], "bond": Y[i],
            "pct": round(sum(1 for x in srt if x <= G[i]) / len(srt) * 100, 1),
            "z": boll["z"][i],
        })
    hist = hist[::-1]

    # 沪深300 月度：月末口径覆盖 work/hs300.json（含最新点）
    if monthPoints['end'].get('hs300'):
        hs3 = dict(hs3)
        hs3["dates"] = list(monthPoints['end']['dates'])
        hs3["close"] = list(monthPoints['end']['hs300'])

    gsh_now = mon[K[-1]][5]
    g300_now = mon[K[-1]][6]

    data = {
        "channelMeta": {
            "module": "估值通道",
            "schemaVersion": "1.0.0",
            "dataThrough": GD[-1],
            "source": os.path.basename(excel_path),
            "generatedAt": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "monthCoverage": {"from": GD[0], "to": GD[-1], "months": n},
        },
        "bollTbl": bollTbl,
        "bollCmp": bollCmp,
        "bollCmpG": bollCmpG,
        "weekly": weekly_data,
        "daily": daily_data,
        "boll": boll,
        "monthPoints": monthPoints,
        "series": {
            "graham": {"dates": GD, "values": G, "pe": PE, "bond": Y},
            "sh": {"dates": GD, "close": C},
            "hs300": {"dates": hs3.get("dates", []), "close": hs3.get("close", [])},
            "etf": {"dates": etf_dates, "shares": etf_vals, "codes": codes,
                    "names": ["华泰柏瑞510300", "华夏510330", "嘉实159919", "易方达510310"]},
        },
        "etfRatio": etfRatio,
        "stats": {
            "g": gcur, "pct": round(pct, 1), "z": zcur,            "bandLow": boll["low"][-1], "bandMid": boll["mid"][-1], "bandUp": boll["up"][-1], "pos": round(pos, 1),
            "sh": C[-1], "pe": PE[-1], "bond": Y[-1],
            "ep": round(100 / PE[-1], 2),
            "gSh": round(gsh_now, 3) if gsh_now else None,
            "g300": round(g300_now, 3) if g300_now else None,
            "etfNow": etf_vals[-1], "etfPrev": etf_vals[-2] if len(etf_vals) > 1 else None,
            "etfMax": max(etf_vals), "etfMaxDate": etf_dates[etf_vals.index(max(etf_vals))],
            "ratioNow": etfRatio["values"][-1], "ratioPrev": etfRatio["values"][-2] if len(etfRatio["values"]) > 1 else None,
            "ratioMax": max(etfRatio["values"]), "ratioMaxDate": etf_dates[etfRatio["values"].index(max(etfRatio["values"]))],
            "ratioMin": min(etfRatio["values"]), "ratioMinDate": etf_dates[etfRatio["values"].index(min(etfRatio["values"]))],
            "verdict": verdict, "vcolor": vcolor,
            "upCount": len(boll["upEvents"]), "dnCount": len(boll["dnEvents"]),
        },
        "history": hist,
    }
    return data


def main():
    ap = argparse.ArgumentParser(description="生成估值通道数据包 channel-data.json")
    ap.add_argument("--excel", default=DEFAULT_EXCEL)
    ap.add_argument("--work", default=DEFAULT_WORK)
    ap.add_argument("--out", default=DEFAULT_OUT)
    args = ap.parse_args()
    if not os.path.exists(args.excel):
        raise SystemExit("找不到源 Excel: " + args.excel)
    if not os.path.isdir(args.work):
        raise SystemExit("找不到 work 目录: " + args.work)
    data = extract(args.excel, args.work)
    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    with open(args.out, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, separators=(",", ":"))
    b = data["boll"]
    print("BOLL(%s,%.1f): 下轨 %.2f 中轨 %.2f 上轨 %.2f | 当前 %.4f 位置 %.1f%% z=%s"
          % (b["n"], b["k"], b["low"][-1], b["mid"][-1], b["up"][-1],
             data["stats"]["g"], data["stats"]["pos"], b["z"][-1]))
    print("历史分位 %.1f%% | 上破 %d 次 | 下破 %d 次"
          % (data["stats"]["pct"], data["stats"]["upCount"], data["stats"]["dnCount"]))
    print("ETF 季度点 %d  %s -> %s" % (len(data["series"]["etf"]["dates"]),
          data["series"]["etf"]["dates"][0], data["series"]["etf"]["dates"][-1]))
    print("已写入 %s (%.1f KB)" % (args.out, os.path.getsize(args.out) / 1024))


if __name__ == "__main__":
    main()
