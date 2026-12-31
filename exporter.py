"""Build Excel export jobs and write workbook content exclusively via xlwings."""
import json
import re
from functools import partial
from pathlib import Path

from chart_config import WEIGHTED_WAVES
from measurements import RECORDS
from lab_notes import split_heights


DEFAULT_TEMPLATE = Path(__file__).with_name("default_template.json")
SHEETS = ("单环", "单环吸光度", "单环信噪比", "差分", "差分吸光度",
          "差分等效信噪比", "光强和信噪比汇总", "温度数据")


def _safe(value):
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", str(value or "")).strip(" .")[:28]


def _seconds(value):
    parts = str(value).split(":")
    return sum(float(p) * 60 ** (2-i) for i, p in enumerate(parts))


def _times(result):
    if result.get("time_seconds") is not None:
        return [s / 86400 for s in result["time_seconds"]]
    return [_seconds(t) / 86400 for t in result["times"]]


def _height_steps(points, times):
    # Two samples at a change time draw a vertical step in an Excel XY chart.
    start, end = min(times), max(times)
    levels = {}
    for point in points:
        t = _seconds(point["time"]) / 86400
        if end >= 1:
            t += round((start + end) / 2 - t)
        if t in levels and levels[t] != point["value"]:
            raise ValueError(f"相对心脏高度在 {point['time']} 有不同数值，请核对记录和自由标注")
        levels[t] = point["value"]
    stamps, values = [], []
    for t, value in sorted(levels.items()):
        if t > end:
            break
        if t <= start:
            stamps, values = [start], [value]
            continue
        if values:
            stamps.append(t)
            values.append(values[-1])
        stamps.append(t)
        values.append(value)
    if stamps and stamps[-1] < end:
        stamps.append(end)
        values.append(values[-1])
    return stamps, values


def _columns(data, ring):
    return {k: v for k, v in data.items() if k.startswith("Ring" if ring else "Diff")}


def _refs(sheet, times, data):
    # Zero-based inclusive coordinates for excel_plot.
    return {key: ([sheet, 1, 0, len(times), 0], [sheet, 1, col, len(times), col])
            for col, key in enumerate(data, 1) if times}


def _sheet(book, name):
    return book.sheets.add(name, after=book.sheets[-1])


def _header(sheet, row, col, labels):
    cells = sheet.range((row, col)).resize(1, len(labels))
    cells.number_format = "@"
    cells.value = [list(labels)]
    cells.font.bold = True
    cells.color = (221, 235, 247)


def _freeze(sheet, row):
    sheet.activate()
    window = sheet.book.api.Windows(1)
    window.FreezePanes = False
    window.SplitColumn = 1
    window.SplitRow = row
    window.FreezePanes = True


def _write_columns(sheet, row, col, times, data):
    if not times:
        return
    if any(len(values) != len(times) for values in data.values()):
        raise ValueError(f"{sheet.name} 的数据长度与时间不匹配")
    minute_only = sheet.name in {"实验信息", "相对心脏高度"} and all(
        abs(t*1440 - round(t*1440)) < 1e-8 for t in times)
    sheet.range((row, col)).resize(len(times), 1).number_format = "hh:mm" if minute_only else "hh:mm:ss"
    # Transfer numeric matrices in blocks, not one COM call per cell.
    columns = [times, *data.values()]
    for i in range(0, len(times), 1000):
        block = list(zip(*(values[i:i+1000] for values in columns)))
        sheet.range((row+i, col)).resize(len(block), len(columns)).raw_value = block


def _table(sheet, times, data):
    _header(sheet, 1, 1, ["时间", *data])
    sheet.range("A1").column_width = 13
    if data:
        sheet.range("B1").resize(1, len(data)).column_width = 17
    _write_columns(sheet, 2, 1, times, data)
    _freeze(sheet, 1)


def _write_formulas(sheet, refs, formulas, series):
    for name, (a, b, c, factor) in formulas.items():
        col = refs[name][1][2] + 1
        # Only generated numeric references are ever written as formulas.
        def ref(key):
            return f"RC{refs[key][1][2]+1}"
        multiplier = "" if factor == 1 else f"({factor})*"
        formula = f"={ref(a)}-{multiplier}{ref(b)}"
        if c:
            formula += f"-3*{ref(c)}"
        values = series[name]
        if values:
            cells = sheet.range((2, col)).resize(len(values), 1)
            cells.api.FormulaR1C1 = tuple((formula if v is not None else "",) for v in values)


def _timeline(project):
    records, columns = {}, {}
    for key, (_, fields) in RECORDS.items():
        if key == "heartHeight":
            continue
        columns.update({title: [] for title in fields.values()})
        # Align repeated readings by occurrence rather than overwriting them.
        counts = {}
        for point in project.get(key, []):
            t = _seconds(point["time"]) / 86400
            n = counts.get(t, 0)
            counts[t] = n + 1
            row = records.setdefault((t, n), {})
            row.update({title: point[field] for field, title in fields.items()})
    times = []
    for (t, _), row in sorted(records.items()):
        times.append(t)
        for title, values in columns.items():
            values.append(row.get(title))
    return times, columns


def _info_rows(project, groups, results):
    rows = []
    for i, (group, result) in enumerate(zip(groups, results), 1):
        if len(groups) > 1:
            rows.append(("测头组", str(i)))
        rows.append(("实验日期", result["date"]))
        rows += [(label, group.get(key)) for label, key in (
            ("实验名称", "name"), ("测头编号", "probe"), ("测量部位", "site"),
            ("固定方式", "fix"), ("同步性图例", "legend"))]
    rows += [(label, project.get(key)) for label, key in (
        ("受试者", "subject"), ("基础 TDC", "tdc"), ("基础收缩压", "sbp"),
        ("基础舒张压", "dbp"), ("体感温度", "feltTemperature"),
        ("特殊情况", "specialNotes"), ("自由标注", "notes"))
        if key in ("subject", "notes") or project.get(key) not in (None, "")]
    return rows


def _write_info(book, timeline, rows):
    info = _sheet(book, "实验信息")
    _table(info, *timeline)
    _header(info, 1, 9, ["实验信息", "内容"])
    info.range("I1").column_width = 18
    info.range("J1").column_width = 65
    values = info.range("I2").resize(len(rows), 2)
    # Preserve leading zeros, newlines and literal strings beginning with '='.
    values.number_format = "@"
    values.wrap_text = True
    values.value = rows
    values.rows.autofit()


def _write_probe(book, tables, formulas, summary, rows, segments, timeline, spikes):
    for i, (name, (times, data)) in enumerate(tables.items()):
        sheet = book.sheets[0] if i == 0 else _sheet(book, name)
        if not i:
            sheet.name = name
        if name == SHEETS[6]:
            _header(sheet, 1, 1, ["指标", "平均光强", "平均信噪比"])
            if summary:
                sheet.range("A2").value = summary
            continue
        _table(sheet, times, data)
        if name == SHEETS[4]:
            _write_formulas(sheet, _refs(name, times, data), formulas, data)
    _write_info(book, timeline, rows)
    if spikes:
        log = _sheet(book, "光强修正记录")
        _header(log, 1, 1, ["时间", "周期", "环", "波长", "原始均值", "修正均值"])
        log.range("A1:F1").column_width = 17
        log.range("A2").resize(len(spikes), 1).number_format = "@"
        log.range("A2").value = [[s[k] for k in ("time", "cycle", "ring", "wave", "before", "after")]
                                 for s in spikes]
        _freeze(log, 1)
    seg = _sheet(book, "基准分段")
    _header(seg, 1, 1, ["分段起点", "目标基准", "匹配基准", "周期"])
    seg.range("A1:D1").column_width = 16
    if segments:
        seg.range("A2").resize(len(segments), 3).number_format = "@"
        seg.range("A2").value = [[s.get(k) for k in ("start", "target", "actual", "cycle")]
                                 for s in segments]


def _one(project, group, result, template, timeline=None):
    times = _times(result)
    series = dict(result["series"])
    raw = result.get("raw", {})
    snr = result.get("snr", {})
    temp = result.get("temperature") or {"TC1实际温度": series.get("TC1", [None]*len(times))}
    formulas = {}
    for cfg in template["charts"]:
        if cfg["source"] in WEIGHTED_WAVES:
            wave = WEIGHTED_WAVES[cfg["source"]]
            prefix = "Diff" + cfg["pair"]
            a, b = prefix + " " + wave, prefix + " 1050"
            if a not in series or b not in series:
                raise ValueError(f"{prefix} 缺少 {wave} 或 1050 数据")
            for name, k in zip(cfg["weighted_keys"], cfg["coefficients"]):
                series[name] = [x-k*y if x is not None and y is not None else None
                                for x, y in zip(series[a], series[b])]
                formulas[name] = (a, b, None, k)
            continue
        m = re.fullmatch(r"Diff(\d{4})-Diff(\d{4})(-kDiff1219)?", str(cfg.get("source", "")))
        if not m:
            continue
        for prefix in sorted({k.split(" ")[0] for k in _columns(series, False)}):
            a, b, c = (prefix + " " + wave for wave in (m[1], m[2], "1219"))
            weighted = bool(m[3])
            if a not in series or b not in series or weighted and c not in series:
                continue
            name = f"{prefix} {m[1]}-{m[2]}" + (" (-3×1219)" if weighted else "")
            series[name] = [x-y-3*z if None not in (x, y, z) else None
                            for x, y, z in zip(series[a], series[b], series[c] if weighted else [0]*len(times))]
            formulas[name] = (a, b, c if weighted else None, 1)
    tables = {}
    refs = {}
    for i, data, ring in [(0, raw, True), (1, series, True), (2, snr, True),
                          (3, raw, False), (4, series, False), (5, snr, False)]:
        columns = _columns(data, ring)
        tables[SHEETS[i]] = (times, columns)
        if i in (1, 4):
            refs.update(_refs(SHEETS[i], times, columns))
    summary = []
    for name, values in raw.items():
        vals = [v for v in values if v is not None]
        noise = [v for v in snr.get(name, []) if v is not None]
        summary.append([name, sum(vals)/len(vals) if vals else None,
                        sum(noise)/len(noise) if noise else None])
    tables[SHEETS[6]] = ([], {})
    tables[SHEETS[7]] = (times, {"周期": list(range(1, len(times)+1)), **temp})
    if result.get("unadjusted"):
        base = result["unadjusted"]
        tables["单环吸光度-原始"] = (times, _columns(base, True))
        tables["差分吸光度-原始"] = (times, _columns(base, False))
    points = project.get("heartHeight", []) + split_heights(project.get("notes") or "")[0]
    if points:
        stamps, heights = _height_steps(points, times)
        if stamps:
            label, fields = RECORDS["heartHeight"]
            tables[label] = (stamps, {fields["value"]: heights})
    if result.get("doppler"):
        doppler_times = ([_seconds(t)/86400 for t in result["doppler_times"]]
                         if "doppler_times" in result else times)
        tables["多普勒"] = (doppler_times, result["doppler"])
    rows = _info_rows(project, [group], [result])
    spikes = result.get("spikes", [])
    if project.get("settings", {}).get("despike"):
        rows.append(("光强突变修正", f"阈值 {project['settings'].get('spikePercent', 30)}% · {len(spikes)} 处"))
    if timeline is None:
        timeline = _timeline(project)
    stamps, columns = timeline
    shared = _refs("实验信息", stamps, columns)
    glucose = [(t, v) for t, v in zip(stamps, columns["血糖"]) if v is not None]
    measurements = {}
    for key in ("heartRate", "bloodPressure", "coreTemperature"):
        label, fields = RECORDS[key]
        titles = fields.values()
        actual = [t for i, t in enumerate(stamps) if any(columns[k][i] is not None for k in titles)]
        if actual:
            measurements[label] = (actual, {k: shared[k] for k in titles})
    for label in ("多普勒", "相对心脏高度"):
        if label in tables:
            stamps, values = tables[label]
            refs_by_name = _refs(label, stamps, values)
            measurements[label] = (stamps, {key: ref for key, ref in refs_by_name.items()
                                             if any(v is not None for v in values[key])})
    data = dict(refs=refs, measurements=measurements, temp_refs=_refs(SHEETS[7], *tables[SHEETS[7]]), temps=temp,
                glucose_refs={"血糖": shared["血糖"]} if glucose else {}, times=times, glucose=glucose)
    return data, partial(_write_probe, tables=tables, formulas=formulas, summary=summary,
                         rows=rows, timeline=timeline, segments=result.get("segments", []), spikes=spikes)


def _write_sync(book, blocks, timeline, rows, *, embedded=False):
    if embedded:
        sheet = _sheet(book, "同步性分析")
    else:
        sheet = book.sheets[0]
        sheet.name = "同步性分析"
    for col, legend, times, data in blocks:
        title = sheet.range((1, col)).resize(1, 4)
        title.merge()
        title.number_format = "@"
        title.font.bold = True
        title.color = (221, 235, 247)
        sheet.range((1, col)).value = legend
        _header(sheet, 2, col, ["", "Diff35 1050", "Diff35 1550-1050", "TC1实际温度"])
        sheet.range((2, col)).column_width = 13
        sheet.range((2, col+1)).resize(1, 3).column_width = 21
        _write_columns(sheet, 3, col, times, data)
    _freeze(sheet, 2)
    if not embedded:
        _write_info(book, timeline, rows)


def _sync(groups, results, timeline, rows):
    sets, all_times, blocks = [], [], []
    for i, (group, result) in enumerate(zip(groups, results)):
        legend = group.get("legend") or group.get("probe") or group.get("name") or f"测头 {i+1}"
        times, series = _times(result), result["series"]
        all_times.extend(times)
        data = {key: series.get(key, [None]*len(times))
                for key in ("Diff35 1050", "Diff35 1550-1050", "TC1")}
        blocks.append((5*i+1, legend, times, data))
        if times:
            sets.append((legend, 5*i, len(times)+1))
    return sets, all_times, partial(_write_sync, blocks=blocks, timeline=timeline, rows=rows)


def export(project, results, folder, progress=None):
    """Export already-computed results into an empty staging folder; return basenames."""
    groups = project.get("groups", [])
    if not groups or len(groups) != len(results):
        raise ValueError("测头组数与结果数不一致")
    template = project.get("template")
    if template is None:
        template = json.loads(DEFAULT_TEMPLATE.read_text(encoding="utf-8-sig"))
    if not isinstance(template, dict) or not isinstance(template.get("charts"), list):
        raise ValueError("绘图模板须包含 charts 列表")
    if len(template["charts"]) > 120:
        raise ValueError("绘图模板图表数过多")
    if any(not isinstance(chart, dict) for chart in template["charts"]):
        raise ValueError("绘图模板中存在无效的图表定义")
    folder = Path(folder)
    folder.mkdir(parents=True, exist_ok=True)
    if any(folder.iterdir()):
        raise ValueError("导出目录必须为空")
    import excel_plot
    template = excel_plot.prepare(template)
    timeline = _timeline(project)
    jobs = []
    names, used = [], {"同步性分析.xlsx".casefold()}
    for result, group in zip(results, groups):
        base = "-".join(_safe(v) for v in (
            result["date"], group.get("name"), group.get("probe"),
            group.get("site"), group.get("fix"), project.get("subject")))
        name, n = base + ".xlsx", 2
        while name.casefold() in used:
            name, n = f"{base}-{n}.xlsx", n+1
        used.add(name.casefold())
        data, writer = _one(project, group, result, template, timeline)
        jobs.append((folder / name, excel_plot.plan(template, data, project), writer))
        names.append(name)
    embedded_sync = None
    if len(groups) > 1:
        name = "同步性分析.xlsx"
        # Glucose readings are shared across probes, not sampled on probe timelines.
        glucose = data["glucose"] if project.get("settings", {}).get("ogtt", True) else []
        sets, times, writer = _sync(groups, results, timeline, _info_rows(project, groups, results))
        plan = excel_plot.sync_plan(sets, times, project.get("notes") or "", glucose,
                                    data["glucose_refs"].get("血糖"))
        jobs.append((folder / name, plan, writer))
        embedded_sync = (plan, partial(writer, embedded=True))
        names.append(name)
    excel_plot.render(jobs, progress=progress, embedded_sync=embedded_sync)
    return names
