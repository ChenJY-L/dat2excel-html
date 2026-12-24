"""Build Excel export jobs and write workbook content exclusively via xlwings."""
import json
import re
from functools import partial
from pathlib import Path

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
    minute_only = sheet.name in {label for label, _ in RECORDS.values()} and all(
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


def _write_probe(book, tables, formulas, summary, rows, segments):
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
    info = _sheet(book, "实验信息")
    info.range("A1").column_width = 18
    info.range("B1").column_width = 65
    values = info.range("A1").resize(len(rows), 2)
    # Preserve leading zeros, newlines and literal strings beginning with '='.
    values.number_format = "@"
    values.wrap_text = True
    values.value = rows
    values.rows.autofit()
    seg = _sheet(book, "基准分段")
    _header(seg, 1, 1, ["分段起点", "目标基准", "匹配基准", "周期"])
    seg.range("A1:D1").column_width = 16
    if segments:
        seg.range("A2").resize(len(segments), 3).number_format = "@"
        seg.range("A2").value = [[s.get(k) for k in ("start", "target", "actual", "cycle")]
                                 for s in segments]


def _one(project, group, result, template):
    times = _times(result)
    series = dict(result["series"])
    raw = result.get("raw", {})
    snr = result.get("snr", {})
    temp = result.get("temperature") or {"TC1实际温度": series.get("TC1", [None]*len(times))}
    formulas = {}
    for cfg in template["charts"]:
        if cfg["source"] == "WeightedDiff":
            prefix = "Diff" + cfg["pair"]
            a, b = prefix + " 1550", prefix + " 1050"
            if a not in series or b not in series:
                raise ValueError(f"{prefix} 缺少 1550 或 1050 数据")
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
    for key, (label, fields) in RECORDS.items():
        if key == "heartHeight":
            points = project.get(key, []) + split_heights(project.get("notes") or "")[0]
            if points:
                stamps, heights = _height_steps(points, times)
                if stamps:
                    tables[label] = (stamps, {fields["value"]: heights})
            continue
        points = sorted(project.get(key, []), key=lambda p: _seconds(p["time"]))
        if points or key == "glucose":
            tables[label] = ([_seconds(p["time"])/86400 for p in points],
                             {title: [p[field] for p in points] for field, title in fields.items()})
    glucose = list(zip(tables["血糖"][0], tables["血糖"][1]["血糖"]))
    if result.get("doppler"):
        doppler_times = ([_seconds(t)/86400 for t in result["doppler_times"]]
                         if "doppler_times" in result else times)
        tables["多普勒"] = (doppler_times, result["doppler"])
    rows = [("实验日期", result["date"])]
    rows += [(label, group.get(key)) for label, key in (
        ("实验名称", "name"), ("测头编号", "probe"), ("测量部位", "site"),
        ("固定方式", "fix"), ("同步性图例", "legend"))]
    rows += [(label, project.get(key)) for label, key in (
        ("受试者", "subject"), ("基础 TDC", "tdc"), ("基础收缩压", "sbp"),
        ("基础舒张压", "dbp"), ("体感温度", "feltTemperature"),
        ("特殊情况", "specialNotes"), ("自由标注", "notes"))
        if key in ("subject", "notes") or project.get(key) not in (None, "")]
    measurements = {}
    for label in ("心率", "血压", "多普勒", "腋下核心温度", "相对心脏高度"):
        if label in tables:
            stamps, values = tables[label]
            refs_by_name = _refs(label, stamps, values)
            measurements[label] = (stamps, {key: ref for key, ref in refs_by_name.items()
                                             if any(v is not None for v in values[key])})
    data = dict(refs=refs, measurements=measurements, temp_refs=_refs(SHEETS[7], *tables[SHEETS[7]]), temps=temp,
                glucose_refs=_refs("血糖", *tables["血糖"]), times=times, glucose=glucose)
    return data, partial(_write_probe, tables=tables, formulas=formulas, summary=summary,
                         rows=rows, segments=result.get("segments", []))


def _write_sync(book, blocks, glucose):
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
    if glucose:
        stamps, values = zip(*glucose)
        _table(_sheet(book, "血糖"), stamps, {"血糖": values})


def _sync(groups, results, glucose):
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
    return sets, all_times, partial(_write_sync, blocks=blocks, glucose=glucose)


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
        data, writer = _one(project, group, result, template)
        jobs.append((folder / name, excel_plot.plan(template, data, project), writer))
        names.append(name)
    if len(groups) > 1:
        name = "同步性分析.xlsx"
        # Glucose readings are shared across probes, not sampled on probe timelines.
        glucose = data["glucose"] if project.get("settings", {}).get("ogtt", True) else []
        sets, times, writer = _sync(groups, results, glucose)
        jobs.append((folder / name, excel_plot.sync_plan(sets, times, project.get("notes") or "", glucose), writer))
        names.append(name)
    excel_plot.render(jobs, progress=progress)
    return names
