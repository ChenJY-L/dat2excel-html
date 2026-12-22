"""Adapted from doppler_interp.py 1.1.0 (moorVMS-PC parser, filter and interpolation)."""
import datetime as dt
import os
import re
import math
from types import SimpleNamespace


# 一阶低通做双向（零相位）滤波时，为保持同样的 -3 dB 截止频率需要的系数
ZERO_PHASE_SCALE = 1.0 / math.sqrt(math.sqrt(2.0) - 1.0)   # ≈ 1.5538

class ToolError(Exception):
    """工具内部可预期的错误（直接展示给用户）。"""


def _noop_log(_msg):
    pass


def _read_text(path):
    """按常见编码读取文本文件（moorVMS 导出文件多为单字节编码）。"""
    with open(path, "rb") as f:
        raw = f.read()
    for enc in ("utf-8-sig", "utf-8", "gbk", "cp1252", "latin-1"):
        try:
            return raw.decode(enc), enc
        except UnicodeDecodeError:
            continue
    return raw.decode("latin-1", "replace"), "latin-1"



def _median(xs):
    xs = sorted(xs)
    n = len(xs)
    if n == 0:
        return 0.0
    if n % 2:
        return xs[n // 2]
    return 0.5 * (xs[n // 2 - 1] + xs[n // 2])


# ---------------------------------------------------------------- 多普勒 txt 解析

_TIME_RE = re.compile(r"^(\d+):(\d{1,2}):(\d{1,2}(?:[.,]\d+)?)$")
_CLOCK_RE_EXACT = re.compile(r"^(\d{1,2}):(\d{2})(?::(\d{2}(?:[.,]\d+)?))?$")
_DATE_RE = re.compile(r"Monitoring Date:\s*(\S+)")
_CLOCK_RE = re.compile(r"Monitoring Time:\s*(\S+)")
_RATE_RE = re.compile(r"Sample Rate:\s*([\d.]+)\s*Hz", re.I)
_SCHED_RE = re.compile(r"monitoring for\s+(\d+):(\d{2}):(\d{2})", re.I)

# Trace 表第一列的名字：旧版是 Elapsed Time（相对时间），新版是 Actual Time and Date（绝对时间）
_TIME_COL_NAMES = ("elapsed time", "elapsed", "actual time and date", "actual time",
                   "absolute time", "time and date", "date and time", "时间")


class DopplerData(object):
    """多普勒 txt（Trace 表）解析结果。"""

    def __init__(self):
        self.path = ""
        self.channels = []           # ['Flux1', 'Conc', 'Speed'] 或 ['Flux', 'Conc', 'Speed']
        self.t_sec = []              # 相对记录起点的秒数
        self.values = {}             # channel -> [float or None]
        self.meta = {}               # 文件头信息
        self.encoding = ""
        self.dt_median = 1.0
        self.time_mode = "elapsed"   # elapsed=只有相对时间；absolute=Trace 表自带绝对时间
        self.t_abs = None            # absolute 模式：每个采样点的 datetime
        self.start_datetime = None   # absolute 模式：第一个采样点的绝对时间

    @property
    def duration(self):
        return self.t_sec[-1] if self.t_sec else 0.0


def _parse_elapsed(text):
    """'HH:MM:SS[.f]' -> 秒数（允许超过 24 h）"""
    m = _TIME_RE.match(text.strip())
    if not m:
        return None
    return int(m.group(1)) * 3600 + int(m.group(2)) * 60 + float(m.group(3).replace(",", "."))


def _parse_clock(text):
    """'09:43:07' / '9:43' / '09:43:07.250' -> 当天秒数；不合法返回 None"""
    m = _CLOCK_RE_EXACT.match(text.strip())
    if not m:
        return None
    h, mi = int(m.group(1)), int(m.group(2))
    sec = float(m.group(3).replace(",", ".")) if m.group(3) else 0.0
    if h > 23 or mi > 59 or sec >= 61:
        return None
    return h * 3600 + mi * 60 + sec


def _parse_date(text, month_first=False):
    """'16/10/2026'、'2026-10-16'、'16.10.26' -> datetime.date；不合法返回 None。

    month_first=True 表示按“月/日/年”（北美写法）解析，用来处理 05/10 这类歧义日期。
    """
    parts = re.split(r"[/\-.]", text.strip())
    if len(parts) != 3 or not all(p.isdigit() for p in parts):
        return None
    a, b, c = (int(p) for p in parts)
    if len(parts[0]) == 4:                      # 2026-10-16
        y, mo, d = a, b, c
    else:                                       # 16/10/2026 或 10/16/2026
        y = c + (2000 if c < 70 else 1900) if c < 100 else c
        d, mo = (b, a) if month_first else (a, b)
    try:
        return dt.date(y, mo, d)
    except ValueError:
        return None


def _parse_abs_time(text, month_first=False):
    """'09:43:07 16/10/2026' 或 '16/10/2026 09:43:07' -> datetime；失败返回 None"""
    parts = text.strip().replace(",", " ").split()
    if len(parts) < 2:
        return None
    for i in (0, 1):                            # 时间在前或在后都支持
        clk = _parse_clock(parts[i])
        day = _parse_date(parts[1 - i], month_first)
        if clk is not None and day is not None:
            return dt.datetime.combine(day, dt.time(0)) + dt.timedelta(seconds=clk)
    return None


def _is_time_header(first_field):
    """判断 Trace 表第一列是不是时间列。"""
    name = first_field.strip().lower()
    return any(name == x or name.startswith(x) for x in _TIME_COL_NAMES)


def parse_doppler_txt(path, log=_noop_log):
    """解析 moorVMS-PC 文本数据文件的 6) Trace Table。

    兼容两种导出格式：
      * 旧版：第一列 'Elapsed Time'，如 00:39:36 —— 相对时间，需要外部给出记录起点；
      * 新版：第一列 'Actual Time and Date'，如 09:43:07 16/10/2026 —— 自带绝对时间，无需再对齐。
    """
    if not os.path.isfile(path):
        raise ToolError("找不到多普勒文件：%s" % path)
    text, enc = _read_text(path)
    lines = text.splitlines()

    meta = {"encoding": enc, "title": lines[0].strip() if lines else ""}
    for ln in lines[:60]:
        m = _DATE_RE.search(ln)
        if m:
            meta["monitoring_date"] = m.group(1)
        m = _CLOCK_RE.search(ln)
        if m:
            meta["monitoring_time"] = m.group(1)
        m = _RATE_RE.search(ln)
        if m:
            meta["sample_rate"] = float(m.group(1))
        m = _SCHED_RE.search(ln)
        if m:
            meta["declared_seconds"] = int(m.group(1)) * 3600 + int(m.group(2)) * 60 + int(m.group(3))

    hdr_idx, hdr_name = None, ""
    for i, ln in enumerate(lines):
        first = ln.split("\t")[0].strip()
        if _is_time_header(first):
            hdr_idx, hdr_name = i, first        # 取最后一个（文件里粘了多张表时以最后一张为准）
    if hdr_idx is None:
        raise ToolError(
            "在 %s 中没找到时间列表头（'Elapsed Time' 或 'Actual Time and Date'），"
            "可能不是 moorVMS-PC 导出的文本数据文件。" % os.path.basename(path))
    absolute_mode = "elapsed" not in hdr_name.strip().lower()
    meta["time_mode"] = "absolute" if absolute_mode else "elapsed"

    header = [c.strip() for c in re.split(r"\t+", lines[hdr_idx].rstrip())]
    channels = [c for c in header[1:] if c]
    if not channels:
        raise ToolError("Trace 表头没有通道列：%r" % (lines[hdr_idx][:120],))

    raw_times, cols = [], [[] for _ in channels]
    started = False
    for ln in lines[hdr_idx + 1:]:
        if not ln.strip():
            continue                            # 空行跳过（表内可能夹空行）
        parts = re.split(r"\t+", ln.rstrip())
        first = parts[0].strip() if parts else ""
        ok = (_parse_abs_time(first) is not None) if absolute_mode else (_parse_elapsed(first) is not None)
        if not first or not ok:
            if started:
                break                           # 数据段结束
            continue
        started = True
        raw_times.append(first)
        for k in range(len(channels)):
            raw = parts[k + 1].strip() if k + 1 < len(parts) else ""
            if raw in ("", "-", "n/a", "N/A"):
                cols[k].append(None)
            else:
                try:
                    cols[k].append(float(raw.replace(",", ".")))
                except ValueError:
                    cols[k].append(None)

    if not raw_times:
        raise ToolError("Trace Table 里没有解析到数据行。")

    t_abs = None
    if absolute_mode:
        def _abs_list(month_first):
            out = []
            for s in raw_times:
                v = _parse_abs_time(s, month_first)
                if v is None:
                    raise ToolError("时间戳 %r 无法解析（新版格式应为 '09:43:07 16/10/2026'）。" % s)
                out.append(v)
            return out

        t_abs = _abs_list(month_first=False)
        span = (t_abs[-1] - t_abs[0]).total_seconds()
        decl = meta.get("declared_seconds")
        # 用文件头声明的总时长校验“日/月”顺序，避免把 05/10/2026 这类日期读错
        if decl and abs(span - decl) > max(5.0, 0.001 * decl):
            try:
                alt = _abs_list(month_first=True)
            except ToolError:
                alt = None
            if alt:
                alt_span = (alt[-1] - alt[0]).total_seconds()
                if abs(alt_span - decl) < abs(span - decl):
                    t_abs, span = alt, alt_span
                    log("  注意：按“月/日/年”解析更符合文件头声明的总时长，已采用该解析。")
        if decl and abs(span - decl) > max(5.0, 0.001 * decl):
            log("  ！Trace 表时间跨度 %s 与文件头声明 %s 不一致（可能丢点或跨夜），请核对。"
                % (_fmt_dur(span), _fmt_dur(decl)))
        meta["span_seconds"] = span
        t_sec = [(x - t_abs[0]).total_seconds() for x in t_abs]
    else:
        t_sec = [_parse_elapsed(s) for s in raw_times]

    # 时间必须递增；若出现重复/回退，按出现顺序去重并告警
    if any(t_sec[i + 1] <= t_sec[i] for i in range(len(t_sec) - 1)):
        keep_t, keep_cols, keep_abs = [], [[] for _ in channels], []
        last = -1.0
        for i, tv in enumerate(t_sec):
            if tv > last:
                keep_t.append(tv)
                if t_abs is not None:
                    keep_abs.append(t_abs[i])
                for k in range(len(channels)):
                    keep_cols[k].append(cols[k][i])
                last = tv
        log("  注意：检测到时间戳重复或回退，已丢弃 %d 个点。" % (len(t_sec) - len(keep_t)))
        t_sec, cols = keep_t, keep_cols
        t_abs = keep_abs if t_abs is not None else None

    d = DopplerData()
    d.path = path
    d.channels = channels
    d.t_sec = t_sec
    d.values = dict(zip(channels, cols))
    d.meta = meta
    d.encoding = enc
    d.dt_median = _median([t_sec[i + 1] - t_sec[i] for i in range(len(t_sec) - 1)]) or 1.0
    d.time_mode = meta["time_mode"]
    d.t_abs = t_abs
    d.start_datetime = t_abs[0] if t_abs else None
    return d


# ---------------------------------------------------------------- 滤波

def iir_alpha(fc, delta_t):
    """一阶 IIR（RC）低通平滑系数，与工作簿 多普勒处理&绘图 的 α 公式一致：
       α = 2π·fc·Δt / (1 + 2π·fc·Δt)
    """
    if fc <= 0 or delta_t <= 0:
        return 1.0
    w = 2.0 * math.pi * fc * delta_t
    return min(1.0, w / (1.0 + w))


def _fill_gaps(t, y, log=_noop_log, tag=""):
    """把 None 缺口按时间线性补齐（滤波需要连续序列），返回 (新序列, 缺口数)。"""
    n = len(y)
    idx = [i for i, v in enumerate(y) if v is None]
    if not idx:
        return list(y), 0
    out = list(y)
    if len(idx) == n:
        raise ToolError("通道 %s 全为空值，无法处理。" % tag)
    for i in idx:
        # 找左右最近的已知点
        l = i - 1
        while l >= 0 and out[l] is None:
            l -= 1
        r = i + 1
        while r < n and out[r] is None:
            r += 1
        if l < 0:
            out[i] = y[r]
        elif r >= n:
            out[i] = y[l]
        else:
            yl, yr = y[l], y[r]
            if t[r] == t[l]:
                out[i] = yl
            else:
                w = (t[i] - t[l]) / (t[r] - t[l])
                out[i] = yl + w * (yr - yl)
    log("  通道 %s：补齐 %d 个空值（缺失点）。" % (tag, len(idx)))
    return out, len(idx)


def _one_pass(x, t, fc, forward=True):
    """单次一阶 IIR 低通（可变步长）。forward=False 时为反向滤波。"""
    n = len(x)
    y = [0.0] * n
    if n == 0:
        return y
    if forward:
        y[0] = x[0]
        for i in range(1, n):
            a = iir_alpha(fc, t[i] - t[i - 1])
            y[i] = y[i - 1] + a * (x[i] - y[i - 1])
    else:
        y[-1] = x[-1]
        for i in range(n - 2, -1, -1):
            a = iir_alpha(fc, t[i + 1] - t[i])
            y[i] = y[i + 1] + a * (x[i] - y[i + 1])
    return y


def lowpass(t, y, fc, mode="causal", log=_noop_log, tag=""):
    """对 y(t) 做低通滤波。

    mode = 'causal'    : 单次因果一阶 IIR，与工作簿「多普勒处理&绘图」完全相同（首点=原始值）。
    mode = 'zerophase' : 前向+反向两次滤波（零相位），不会有约 RC=1/(2πfc) 秒的时间延迟，
                         并已把内部截止频率折算回同样的 -3 dB 点。
    mode = 'none'      : 不滤波。
    """
    if mode == "none" or fc is None or fc <= 0:
        return list(y)
    fc_eff = fc * ZERO_PHASE_SCALE if mode == "zerophase" else fc
    out = _one_pass(y, t, fc_eff, forward=True)
    if mode == "zerophase":
        out = _one_pass(out, t, fc_eff, forward=False)
    return out


# ---------------------------------------------------------------- 插值

def interp_onto(t_src, y_src, t_q, method="linear", edge="blank"):
    """把 (t_src, y_src) 插值到 t_q 上。

    method = 'linear' | 'nearest'
    edge   = 'blank'（范围外留空，默认） | 'nearest'（取边界值） | 'linear'（线性外推）
    返回与 t_q 等长的列表，范围外的位置为 None。
    """
    n = len(t_src)
    if n == 0:
        return [None] * len(t_q)
    out = [None] * len(t_q)
    lo, hi = t_src[0], t_src[-1]
    for j, tq in enumerate(t_q):
        if tq < lo or tq > hi:
            if edge == "nearest":
                out[j] = y_src[0] if tq < lo else y_src[-1]
            elif edge == "linear":
                if tq < lo and n >= 2 and t_src[1] > t_src[0]:
                    k = (y_src[1] - y_src[0]) / (t_src[1] - t_src[0])
                    out[j] = y_src[0] + k * (tq - lo)
                elif tq > hi and n >= 2 and t_src[-1] > t_src[-2]:
                    k = (y_src[-1] - y_src[-2]) / (t_src[-1] - t_src[-2])
                    out[j] = y_src[-1] + k * (tq - hi)
                else:
                    out[j] = y_src[0] if tq < lo else y_src[-1]
            continue
        # 二分定位
        a, b = 0, n - 1
        while b - a > 1:
            m = (a + b) // 2
            if t_src[m] <= tq:
                a = m
            else:
                b = m
        if method == "nearest":
            out[j] = y_src[a] if (tq - t_src[a]) <= (t_src[b] - tq) else y_src[b]
        else:
            span = t_src[b] - t_src[a]
            if span <= 0:
                out[j] = y_src[a]
            else:
                w = (tq - t_src[a]) / span
                out[j] = y_src[a] + w * (y_src[b] - y_src[a])
    return out

def parse_start_from_header(dop, temp_first=None, log=_noop_log):
    """用 txt 文件头里的 Monitoring Date / Monitoring Time 推断记录起点。"""
    ds, ts = dop.meta.get("monitoring_date"), dop.meta.get("monitoring_time")
    if not ds or not ts:
        return None
    dates = []
    for fmt in ("%d/%m/%Y", "%d/%m/%y", "%Y/%m/%d", "%Y-%m-%d", "%m/%d/%Y"):
        try:
            dates.append(dt.datetime.strptime(ds, fmt).date())
        except ValueError:
            pass
    clocks = []
    for fmt in ("%H:%M:%S", "%H:%M"):
        try:
            clocks.append(dt.datetime.strptime(ts, fmt).time())
        except ValueError:
            pass
    if not dates or not clocks:
        return None
    cands = [dt.datetime.combine(d, clocks[0]) for d in dates]
    if temp_first is not None:
        cands.sort(key=lambda d: abs((d - temp_first).total_seconds()))
    return cands[0]

def _fmt_dur(sec):
    sec = int(round(sec))
    return "%02d:%02d:%02d" % (sec // 3600, (sec % 3600) // 60, sec % 60)


def compute_results(cfg, a, log=_noop_log):
    """返回 (headers, rows)，rows = [(excel_row, [值, ...])]，第 1 列是时间。"""
    dop = a.dop
    t_src = dop.t_sec
    headers = ["时间"]
    chan_tag = "LPF" if cfg.filter_mode != "none" else "原始"
    for ch in dop.channels:
        headers.append("%s_%s插值" % (ch, chan_tag))
    if cfg.keep_raw:
        for ch in dop.channels:
            headers.append("%s_原始插值" % ch)

    filt_cols, raw_cols = {}, {}
    for ch in dop.channels:
        y, _n_gap = _fill_gaps(t_src, dop.values[ch], log, ch)
        fc = 0.0 if cfg.filter_mode == "none" else cfg.fc
        yf = lowpass(t_src, y, fc, cfg.filter_mode, log, ch)
        filt_cols[ch] = interp_onto(t_src, yf, a.t_rel, cfg.interp, cfg.edge)
        if cfg.keep_raw:
            raw_cols[ch] = interp_onto(t_src, y, a.t_rel, cfg.interp, cfg.edge)

    rows = []
    for i, (r, d) in enumerate(a.temp.rows):
        vals = [d]
        for ch in dop.channels:
            vals.append(filt_cols[ch][i])
        if cfg.keep_raw:
            for ch in dop.channels:
                vals.append(raw_cols[ch][i])
        rows.append((r, vals))
    return headers, rows


def attach(path, options, results):
    """Align one recording to each probe's interpolated temperature timeline."""
    dop = parse_doppler_txt(path)
    start = dop.start_datetime or parse_start_from_header(
        dop, dt.datetime.strptime(results[0]["date"], "%Y%m%d"))
    if options.get("start"):
        try:
            start = dt.datetime.strptime(options["start"].replace("T", " "), "%Y-%m-%d %H:%M:%S")
        except ValueError as exc:
            raise ToolError("多普勒起点请使用 YYYY-MM-DD HH:MM:SS 格式") from exc
    if not start:
        raise ToolError("无法确定多普勒起点，请手动填写起始日期与时间")
    start += dt.timedelta(seconds=float(options.get("offset") or 0))
    cfg = SimpleNamespace(filter_mode="causal", fc=float(options.get("fc", .005)),
                          keep_raw=options.get("raw", False), interp="linear", edge="blank")
    if not math.isfinite(cfg.fc) or cfg.fc <= 0:
        raise ToolError("低通截止频率须大于 0")
    for result in results:
        day = dt.datetime.strptime(result["date"], "%Y%m%d")
        dates = [day + dt.timedelta(seconds=s) for s in result["time_seconds"]]
        data = SimpleNamespace(dop=dop, temp=SimpleNamespace(rows=list(enumerate(dates))),
                               t_rel=[(d - start).total_seconds() for d in dates])
        headers, rows = compute_results(cfg, data)
        result["doppler"] = {name: [v[i] for _, v in rows]
                             for i, name in enumerate(headers) if i}
