"""Parse instrument DAT files and compute spectra for preview and export."""

import datetime as dt
import re
from itertools import combinations
from pathlib import Path

import numpy as np

WAVES = ("1050", "1219", "1314", "1409", "1550", "1609")
RING_FILE = re.compile(r"^(.*?)-(?:([1-5])环|Ch([1-5]))\.dat$", re.I)
EXCEL_EPOCH = dt.date(1899, 12, 30)
DEFAULT_GAP_SECONDS = 10


def _files(folder):
    groups = {}
    temperatures = []
    for path in sorted(folder.iterdir()):
        if not path.is_file() or path.suffix.lower() != ".dat":
            continue
        match = RING_FILE.fullmatch(path.name)
        if match:
            prefix, ring_zh, ring_en = match.groups()
            key = (prefix, bool(ring_zh))
            ring = int(ring_zh or ring_en)
            if ring in groups.setdefault(key, {}):
                raise ValueError(f"第 {ring} 环文件重复")
            groups[key][ring] = path
        elif "温度" in path.name or "temperature" in path.name.lower():
            temperatures.append(path)
    if not groups:
        raise ValueError("未找到光谱 DAT 文件（需 1–5 环）")
    calibrated = [key for key in groups if "校准后" in key[0] or
                  re.search(r"\bCalibrated\b", key[0], re.I)]
    chosen = calibrated or list(groups)
    if len(chosen) != 1:
        raise ValueError("同一测头组内发现多套光谱 DAT，请只上传一套")
    key = chosen[0]
    rings = groups[key]
    missing = [str(i) for i in range(1, 6) if i not in rings]
    if missing:
        detail = "，无法生成 Diff35" if {"3", "5"}.intersection(missing) else ""
        raise ValueError(f"缺少光谱 DAT：第 {'、'.join(missing)} 环{detail}")
    if len(temperatures) != 1:
        raise ValueError("每组需且仅需一个温度 DAT 文件")
    date_match = re.search(r"(?<!\d)(\d{8})(?!\d)", key[0])
    try:
        date = dt.datetime.strptime(date_match.group(1), "%Y%m%d").date()
    except (AttributeError, ValueError) as exc:
        raise ValueError("光谱 DAT 文件名未包含有效的 YYYYMMDD 实验日期") from exc
    return date, [rings[i] for i in range(1, 6)], temperatures[0]


def _hms(value):
    n = int(round(value)) % 86400
    return f"{n // 3600:02d}:{n // 60 % 60:02d}:{n % 60:02d}"


def _parse_clock(value):
    if not isinstance(value, str) or not re.fullmatch(r"\d{2}:\d{2}:\d{2}", value):
        raise ValueError("时间须采用 HH:MM:SS 格式")
    h, m, s = map(int, value.split(":"))
    if h >= 24 or m >= 60 or s >= 60:
        raise ValueError(f"无效时间：{value}")
    return 3600 * h + 60 * m + s


def _on_timeline(value, timeline):
    clock = _parse_clock(value)
    # Match time-of-day to the acquisition day, including an overnight run.
    first, last = timeline[0], timeline[-1]
    day = int(first // 86400)
    candidates = [clock + x * 86400 for x in range(day - 1, int(last // 86400) + 2)]
    return min(candidates, key=lambda x: (max(first - x, x - last, 0), abs(x - first)))


def _times(values, date):
    if not np.isfinite(values).all() or np.any(values < 0):
        raise ValueError("DAT 包含无效时间")
    if np.all(values < 1):
        # A date-free Excel fractional time resets at midnight.
        values = values + np.r_[0, np.cumsum(np.diff(values) < -0.5)]
    elif np.all(values >= 1):
        values = values - (date - EXCEL_EPOCH).days
    else:
        raise ValueError("DAT 时间格式不一致")
    result = values * 86400
    return result


def _numbers(values):
    return [float(v) if np.isfinite(v) else None for v in values]


def _temperature(path, content, date, times):
    for encoding in ("utf-8-sig", "gb18030", "utf-16"):
        try:
            lines = [line for line in content.decode(encoding).splitlines() if line.strip()]
            if lines and "\x00" not in lines[0]:
                break
        except UnicodeError:
            pass
    else:
        raise ValueError(f"温度 DAT 编码无法识别：{path.name}")
    # A trailing tab is common. Only remove columns empty across the whole
    # file: interior placeholders count towards the template's column indexes.
    header = [word.strip().strip('"').strip() for word in lines[0].split("\t")]
    records = []
    for number, line in enumerate(lines[1:], 2):
        cells = line.split("\t")
        while cells and not cells[-1].strip():
            cells.pop()
        try:
            records.append([float(c) if c.strip() else np.nan for c in cells])
        except ValueError as exc:
            raise ValueError(f"温度 DAT 第 {number} 行含非数字值：{path.name}") from exc
    if not records:
        raise ValueError("温度 DAT 缺少数据行")
    while header and not header[-1]:
        header.pop()
    width = max(len(header), max(map(len, records)))
    header.extend([""] * (width - len(header)))
    arr = np.full((len(records), width), np.nan)
    for i, row in enumerate(records):
        arr[i, :len(row)] = row
    temp_times = _times(arr[:, 0], date)
    if np.all(arr[:, 0] < 1):
        temp_times += np.round((times[0] - temp_times[0]) / 86400) * 86400
    sort = np.argsort(temp_times, kind="stable")
    temperature = {}
    tc1 = []
    used = {"时间", "周期"}
    for i, original in enumerate(header[1:], 1):
        base = original or f"未命名列{i + 1}"
        title = base
        suffix = 2
        while title in used:
            title = f"{base} ({suffix})"
            suffix += 1
        used.add(title)
        valid = sort[np.isfinite(arr[sort, i])]
        temperature[title] = (_numbers(np.interp(times, temp_times[valid], arr[valid, i]))
                              if len(valid) else [None] * len(times))
        key = re.sub(r"[\s_（）()\[\]°℃]+", "", original).lower()
        if re.fullmatch(r"tc1(?:实际温度|actualtemperature|actualtemp)?c?", key):
            tc1.append((not len(valid), key in ("tc1", "tc1c"), i, title))
    if not tc1:
        raise ValueError("温度 DAT 缺少 TC1 实际温度列")
    return temperature, temperature[min(tc1)[-1]]


def _segments(times, settings, supplied):
    n = len(times)
    if supplied:
        rows = []
        last = -1
        for row in supplied:
            if not isinstance(row, dict):
                raise ValueError("无效的基准分段")
            start, target = row.get("start"), row.get("target")
            boundary = _on_timeline(start, times)
            index = int(np.searchsorted(np.rint(times), boundary))
            if index >= n or index <= last or (not rows and index != 0):
                raise ValueError("分段边界须按时间递增，首段须覆盖首周期，且每段至少包含一个周期")
            rows.append((index, start, target))
            last = index
    else:
        try:
            cycle = int(settings.get("cycle", 1))
            gap = float(settings.get("gap", DEFAULT_GAP_SECONDS))
        except (ValueError, TypeError, OverflowError) as exc:
            raise ValueError("基准周期和分段阈值必须为有效数字") from exc
        if not 1 <= cycle <= n or not np.isfinite(gap) or gap <= 0:
            raise ValueError("基准周期超出测量范围或分段阈值不为正数")
        starts = [0]
        if settings.get("auto", True):
            starts.extend((np.flatnonzero(np.diff(times) - gap > 1e-6) + 1).tolist())
        rows = []
        for i, start in enumerate(starts):
            end = starts[i + 1] if i + 1 < len(starts) else n
            actual = min(start + 1, end - 1) if len(starts) > 1 else cycle - 1
            rows.append((start, _hms(times[start]), _hms(times[actual])))

    result, base = [], np.empty(n, dtype=int)
    for i, (start, boundary, target) in enumerate(rows):
        end = rows[i + 1][0] if i + 1 < len(rows) else n
        target_time = _on_timeline(target, times[start:end])
        # Whole-second controls round measured times for boundary resolution;
        # matching uses original instrument precision.
        index = start + int(np.argmin(np.abs(times[start:end] - target_time)))
        base[start:end] = index
        result.append({"start": boundary, "target": target,
                       "actual": _hms(times[index]), "cycle": index + 1})
    return result, base


def _reduce(samples, mask):
    count = mask.sum(axis=1)
    sums = np.where(mask, samples, 0).sum(axis=1)
    with np.errstate(invalid="ignore", divide="ignore"):
        mean = sums / count
        variation = np.where(mask, (samples - mean[:, None]) ** 2, 0).sum(axis=1)
        deviation = np.sqrt(variation / (count - 1))
    return mean, deviation, count


def spike_threshold(settings):
    value = float(settings.get("spikePercent", 30))
    if not 0 < value <= 100:
        raise ValueError("光强突变阈值须大于 0 且不超过 100%")
    return value / 100


def _despike(samples, times, base, settings):
    """Interpolate isolated ring/wavelength outliers before ratios and baselines."""
    if not settings.get("despike") or len(times) < 3:
        return []
    threshold = spike_threshold(settings)
    dt = np.diff(times)
    valid = (dt > 0) & (dt <= float(settings.get("gap", DEFAULT_GAP_SECONDS)) + 1e-6)
    valid &= base[1:] == base[:-1]
    inside = valid[:-1] & valid[1:]
    changes = []
    for ring, matrix in enumerate(samples, 1):
        cycles = matrix.reshape(len(times), len(WAVES), -1)
        means = cycles.mean(axis=2)
        left, center, right = means[:-2], means[1:-1], means[2:]
        low, high = np.minimum(left, right), np.maximum(left, right)
        similar = high <= low * (1 + threshold / 2)
        outside = (center > high * (1 + threshold)) | (center < low * (1 - threshold))
        flags = inside[:, None] & similar & outside
        # Do not smooth alternating runs or use another candidate as a reference.
        adjacent = flags[:-1] & flags[1:]
        flags[:-1] &= ~adjacent
        flags[1:] &= ~adjacent
        for index, wave in zip(*np.nonzero(flags)):
            i = int(index) + 1
            weight = dt[i-1] / (dt[i-1] + dt[i])
            cycles[i, wave] = cycles[i-1, wave]*(1-weight) + cycles[i+1, wave]*weight
            changes.append(dict(cycle=i+1, time=_hms(times[i]), ring=ring, wave=WAVES[wave],
                                before=float(means[i, wave]), after=float(cycles[i, wave].mean())))
    return changes


def compute(folder: Path, settings: dict, segments: list) -> dict:
    """Produce a JSON-compatible preview and the full workbook data."""
    try:
        date, rings, temp_path = _files(Path(folder))
        try:
            data = np.stack([np.loadtxt(path, delimiter="\t", ndmin=2) for path in rings])
        except ValueError as exc:
            raise ValueError("光谱 DAT 文件必须为相同大小的制表符分隔数字表") from exc
        temperature_bytes = temp_path.read_bytes()
    except OSError as exc:
        raise ValueError("无法读取 DAT 文件") from exc
    _, rows, cols = data.shape
    wn = len(WAVES)
    if rows < wn or rows % wn or cols < 2:
        raise ValueError("光谱 DAT 必须含完整周期（每周期六行）和末列时间")
    times = _times(data[0, :, -1], date).reshape(-1, wn).max(axis=1)
    if np.any(np.diff(times) < 0):
        raise ValueError("光谱 DAT 周期时间不可倒序")
    temperature, tc1 = _temperature(temp_path, temperature_bytes, date, times)
    selection, base = _segments(times, settings, segments)
    samples = data[:, :, :-1]
    samples[(samples < 5e-6) | ~np.isfinite(samples)] = np.nan
    spikes = _despike(samples, times, base, settings)

    raw, series, snr = {}, {"TC1": tc1}, {}
    mask = np.ones((rows, cols - 1), dtype=bool)

    def store(label, values, deviations, counts, ring=False):
        values = values.reshape(-1, wn)
        with np.errstate(invalid="ignore", divide="ignore"):
            if ring:
                corrected = np.log(values[base] / values)
                ratio = values.ravel() / deviations
            else:
                corrected = values - values[base]
                ratio = np.divide(1, deviations, out=np.zeros_like(deviations), where=deviations > 0)
        ratio[counts < 2] = 0
        ratio = ratio.reshape(-1, wn)
        for col, wave in enumerate(WAVES):
            key = f"{label} {wave}"
            raw[key] = _numbers(values[:, col])
            series[key] = _numbers(corrected[:, col])
            snr[key] = _numbers(ratio[:, col])

    for ring in range(5):
        store(f"Ring{ring + 1}", *_reduce(samples[ring], mask), ring=True)
    for i, j in combinations(range(5), 2):
        with np.errstate(invalid="ignore", divide="ignore"):
            log_ratios = np.log(samples[i] / samples[j])
        log_ratios = np.nan_to_num(log_ratios, nan=0.0, posinf=0.0, neginf=0.0)
        store(f"Diff{i + 1}{j + 1}", *_reduce(log_ratios, mask))
    for values in (series, raw):
        values["Diff35 1550-1050"] = [a - b if a is not None and b is not None else None
                                     for a, b in zip(values["Diff35 1550"], values["Diff35 1050"])]
    return {"date": date.strftime("%Y%m%d"), "times": [_hms(t) for t in times],
            "time_seconds": times.tolist(), "segments": selection, "series": series,
            "raw": raw, "snr": snr, "temperature": temperature, "spikes": spikes,
            "ogtt": bool(settings.get("ogtt", True))}
