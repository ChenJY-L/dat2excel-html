"""Build the desktop data2excel chart plan against the web workbook's actual columns."""
import copy
import math
import re
import threading
from contextlib import contextmanager

import chart_config as config
from exporter import SHEETS
from lab_notes import split_heights

_EXCEL_LOCK = threading.Lock()
SECONDARY_WEIGHT = 3.0
GLUCOSE_RED = "#FF0000"
DEEP_PURPLE = "#7030A0"


def prepare(template):
    template = copy.deepcopy(template)
    for i, chart in enumerate(template["charts"]):
        chart.setdefault("title", str(chart.get("source", "")))
        if chart.get("source") == "Vitals":
            # Older saved templates inherit the global 1.5 pt line weight.
            chart["style"] = {"line_weight": 3, **(chart.get("style") or {})}
        chart.setdefault("bounds", dict(left=400, top=400 + 400*i, width=700, height=400))
    config.validate_chart_config(template)
    template["charts"] = [item for item in config.build_chart_plan(template, False, True, info_default=True)
                          if item["source"] != "0"]
    if not 1 <= len(template["charts"]) <= 120:
        raise ValueError("绘图模板展开后须包含 1–120 张启用的图表")
    for chart in template["charts"]:
        # Legacy templates required both switches for visible activity text.
        chart["show_exp_labels"] = chart["info"] and chart["show_exp_labels"]
        source = chart["source"]
        if source not in config.WEIGHTED_WAVES and source not in ("Doppler", "Vitals"):
            continue
        if template.get("template_type") != "dual_probe":
            raise ValueError("特殊图表仅支持双测头模板")
        if source in config.WEIGHTED_WAVES:
            wave = config.WEIGHTED_WAVES[source]
            pair = chart.setdefault("pair", "35")
            if re.fullmatch(r"(?:D\d{2} )?(?:1550|1609) − k × 1050 vs\. 血糖", chart["title"]):
                chart["title"] = f"D{pair} {wave} − k × 1050 vs. 血糖"
            if pair not in [f"{i}{j}" for i in range(1, 5) for j in range(i+1, 6)]:
                raise ValueError("请选择有效的差分环对")
            ks = chart.setdefault("coefficients", [1, 1.5, 2])
            if (not isinstance(ks, list) or not 1 <= len(ks) <= 32
                    or any(type(k) not in (int, float) or not -1e12 <= k <= 1e12 for k in ks)
                    or len(set(ks)) != len(ks)):
                raise ValueError("k 需要 1–32 个不重复的有限数字，绝对值不超过 10¹²")
            chart["weighted_keys"] = [f"Diff{pair} {wave}-{k}×1050" for k in ks]
    return template


def _sources(source, refs):
    if re.fullmatch(r"\d{4}", source):
        return [k for k in refs if k.startswith("Ring") and k.endswith(" " + source)], refs
    if re.fullmatch(r"Diff\d{4}", source):
        return [k for k in refs if k.startswith("Diff") and k.endswith(" " + source[4:])], refs
    source = source.replace("Ring-", "Ring")
    match = re.fullmatch(r"(Diff|Ring)\d{1,2}", source)
    if match:
        return [k for k in refs if k.startswith(source + " ") and re.search(r" \d{4}$", k)], refs
    m = re.fullmatch(r"Diff(\d{4})-Diff(\d{4})(-kDiff1219)?", source)
    if m:
        tail = " (-3×1219)" if m[3] else ""
        return [k for k in refs if k.endswith(f" {m[1]}-{m[2]}{tail}")], refs
    return ([source] if source in refs else []), refs


def _keys(source, refs):
    # data2excel._create_individual_charts uses different pair orders for
    # single wavelengths and wavelength differences. Never rely on DAT order.
    if re.fullmatch(r"Diff\d{4}", source):
        keys = [f"Diff{pair} {source[4:]}" for pair in ("12", "23", "34", "45", "35")]
    elif re.fullmatch(r"\d{4}-[1-5]", source):
        keys = [f"Ring{source[-1]} {source[:4]}"]
    else:
        keys, _ = _sources(source, refs)
        if source.startswith("Diff") and "-Diff" in source:
            by_pair = {k.split()[0]: k for k in keys}
            keys = [by_pair[p] for p in ("Diff12", "Diff23", "Diff34", "Diff35", "Diff45")
                    if p in by_pair]
    return [k for k in keys if k in refs]


def _overlay(item):
    target = str(item.get("target_id", "")).strip()
    ring = re.fullmatch(r"(?:Ring-?|Ch)?([1-5])环?", target, re.I)
    prefix = "Ring" + ring[1] if ring else target.capitalize()
    return f"{prefix} {item['wavelength']}"


_CLOCK = r"(?:[01]?\d|2[0-3]):[0-5]\d(?::[0-5]\d)?"
_WHEN = rf"(?P<start>{_CLOCK})(?:\s*[-~～—–至]\s*(?P<end>{_CLOCK}))?"
_FIRST = re.compile(rf"{_WHEN}(?:\s*:\s*|\s+)(?P<activity>.+)")
_LAST = re.compile(rf"(?P<activity>.+?)(?:\s*:\s*|\s+){_WHEN}")


def _parse_notes(notes, times):
    """Split plot events from remarks; the original text stays in 实验信息."""
    def clock(value):
        h, m, *seconds = map(int, value.split(":"))
        return (3600*h + 60*m + (seconds[0] if seconds else 0)) / 86400

    events, remarks = [], []
    measurements = False
    midpoint = (times[0] + times[-1]) / 2
    _, remaining = split_heights(notes)
    for original in remaining.splitlines():
        line = original.strip().replace("：", ":")
        if not line or line.startswith("#"):
            continue
        if line.rstrip(":").strip("[] ") in ("血糖", "血糖值", "基准", "基准周期"):
            measurements = True
            continue
        if line.startswith("备注"):
            text = original.strip()[2:].lstrip("：: ")
            if text:
                remarks.append(text)
            continue
        if measurements:
            continue
        match = _FIRST.fullmatch(line) or _LAST.fullmatch(line)
        if not match:
            remarks.append(original)
            continue
        start = clock(match["start"])
        end = clock(match["end"]) if match["end"] else start
        if end < start:
            end += 1
        # Map clock times onto each probe's acquisition day, including midnight.
        day = round(midpoint - (start + end) / 2)
        events.append((start + day, end + day, match["activity"].strip()))
    return events, "\n".join(remarks)


def plan(template, data, project):
    temps = data["temps"]
    headers = ["时间", "周期", *temps]
    refs = {**data["refs"], **data["temp_refs"], **data["glucose_refs"]}
    plots = []
    for cfg in template["charts"]:
        source = cfg["source"]
        if source in ("Vitals", "Doppler"):
            primary, secondary, x = [], [], []
            labels = ("心率", "血压") if source == "Vitals" else ("多普勒",)
            for label in labels:
                times, columns = data["measurements"].get(label, ([], {}))
                for name, ref in columns.items():
                    is_conc = source == "Doppler" and re.match(r"^\s*conc\d*(?:\W|_|$)", name, re.I)
                    target = secondary if is_conc or (label == "血压" and name == "收缩压") else primary
                    target.append((name, ref, DEEP_PURPLE if is_conc else None))
                if columns:
                    x.extend(times)
            if source == "Doppler" and secondary and not primary:
                # Keep a Conc-only recording visible when no primary channel has data.
                primary, secondary = [(name, ref, None) for name, ref, _ in secondary], []
            if primary:
                title = "心率 (bpm) / 舒张压 (mmHg)" if source == "Vitals" else "多普勒"
                if source == "Vitals":
                    # Sparse manual readings must not crop the experiment timeline.
                    x.extend(data["times"])
                plots.append((cfg, primary, secondary, [], (min(x), max(x)), title))
            continue
        if source.isdigit() and 3 <= int(source) <= len(headers):
            source = headers[int(source)-1]
        keys = cfg["weighted_keys"] if source in config.WEIGHTED_WAVES else _keys(source, refs)
        if not keys:
            raise ValueError(f"绘图模板没有可用系列：{source}")
        primary = [(k, refs[k], None) for k in keys]
        secondary = []
        alt = cfg["secondary_axis"]
        value = config.resolve_secondary_axis_value(alt, headers, len(headers))
        x = data["times"]
        if alt["source"] == "heart_height" or (
                source == "Diff45" and not alt.get("enabled") and "测头相对扶手高度" in cfg["title"]):
            cfg["title"] = cfg["title"].replace("相对扶手", "相对心脏")
            _, columns = data["measurements"].get("相对心脏高度", ([], {}))
            for name, ref in columns.items():
                secondary.append((name, ref, DEEP_PURPLE))
                alt["title"] = alt.get("title") or name
        elif alt["source"] == "core_temperature":
            stamps, columns = data["measurements"].get("腋下核心温度", ([], {}))
            if columns:
                secondary.append(("腋下核心温度", columns["腋下核心温度"], DEEP_PURPLE))
                x = x + stamps
        elif isinstance(value, list):
            for target in value:
                key = re.sub(r"^(Diff\d{2}|Ring\d)[- ]?(\d{4})$", r"\1 \2", target)
                if key not in refs:
                    raise ValueError(f"无法识别光谱副轴：{target}")
                secondary.append((key, refs[key], alt.get("color")))
        elif alt["source"] == "glucose" or (alt.get("_legacy_temp") and int(value) > len(headers)):
            if data["glucose"] and project.get("settings", {}).get("ogtt", True):
                secondary.append(("血糖", refs["血糖"], GLUCOSE_RED))
                x = x + [t for t, _ in data["glucose"]]
        elif 3 <= int(value) <= len(headers):
            key = headers[int(value)-1]
            secondary.append((key, refs[key], DEEP_PURPLE))
        overlays = []
        for item in cfg.get("extra_series", []):
            if item.get("enabled", True):
                key = _overlay(item)
                if key not in refs:
                    raise ValueError(f"无法添加额外系列：{key}")
                overlays.append((key, refs[key], item.get("color")))
        difference = source.startswith("Diff") or source in config.WEIGHTED_WAVES
        title = source if source in temps else ("ΔAd" if difference else "ΔA")
        plots.append((cfg, primary, secondary, overlays, (min(x), max(x)), title))
    events, remarks = _parse_notes(project.get("notes") or "", data["times"])
    if template.get("template_type") == "dual_probe":
        lines = []
        if project.get("tdc") not in (None, ""):
            lines.append(f"基础 TDC：{project['tdc']}")
        points = sorted(project.get("tdcRecords", []), key=lambda p: p["time"])
        if points:
            lines.append("TDC：" + "；".join(f"{p['time']} {p['value']}" for p in points))
        for key, label in (("feltTemperature", "体感温度"), ("specialNotes", "特殊情况")):
            if project.get(key) not in (None, ""):
                lines.append(f"{label}：{project[key]}")
        remarks = "\n".join(filter(None, [*lines, remarks]))
    return (SHEETS[4], plots, config.get_secondary_axis_presets(template),
            config.get_annotations(template), remarks, events)


def sync_plan(sets, times, notes="", glucose=(), glucose_ref=None):
    plots = []
    for index, title in enumerate(("Diff35 1050", "Diff35 1550-1050")):
        bounds = dict(left=(len(sets)*5+1)*48, top=30+index*420, width=700, height=400)
        item = dict(title=title, source=title, bounds=bounds,
                    secondary_axis=dict(enabled=True, source="glucose" if index else "temperature",
                                        title="血糖" if index else "TC1实际温度"))
        cfg = config.build_chart_plan({"charts": [item]}, False, True)[0]
        primary, secondary = [], []
        for name, col, end in sets:
            x = ["同步性分析", 2, col, end, col]
            y = col + 1 + index
            primary.append((name, (x, ["同步性分析", 2, y, end, y]), None))
            if not index:
                secondary.append((name+" TC1", (x, ["同步性分析", 2, col+3, end, col+3]), DEEP_PURPLE))
        timeline = times
        if index and glucose:
            secondary.append(("血糖", glucose_ref, GLUCOSE_RED))
            timeline = times + [t for t, _ in glucose]
        plots.append((cfg, primary, secondary, [], (min(timeline), max(timeline)), title))
    events, _ = _parse_notes(notes, [min(times), max(times)]) if times else ([], "")
    return "同步性分析", plots, [], [], "", events


@contextmanager
def _excel():
    try:
        import xlwings as xw
    except ImportError as exc:
        raise ValueError("绘图需要 Windows 桌面 Excel 和 xlwings，请安装 requirements.txt") from exc
    # xlwings initializes COM on the calling thread. Never attach to a user's instance.
    with _EXCEL_LOCK, xw.App(visible=False, add_book=False) as app:
        app.display_alerts = False
        app.screen_updating = False
        app.api.EnableEvents = False
        app.api.AutomationSecurity = 3
        yield app


def _range(wb, reference):
    name, r1, c1, r2, c2 = reference
    return wb.sheets[name].range((r1+1, c1+1), (r2+1, c2+1)).api


def _add_series(api, wb, item, style, fmt, secondary=False):
    name, (x, y), color = item
    series = api.SeriesCollection().NewSeries()
    series.ChartType = 74  # xlXYScatterLines on both the primary and secondary axes
    series.Name = str(name).replace("!", "！").replace("=", "＝")
    series.XValues = _range(wb, x)
    series.Values = _range(wb, y)
    if secondary:
        series.AxisGroup = 2
    series.MarkerStyle = int(style["marker_style"])
    if int(style["marker_style"]) != -4142:
        series.MarkerSize = int(style["marker_size"])
    series.Format.Line.Weight = SECONDARY_WEIGHT if secondary else float(style["line_weight"])
    rgb = fmt._safe_hex_to_int(color)
    if rgb is not None:
        series.Format.Line.ForeColor.RGB = rgb
        series.MarkerBackgroundColor = rgb
        series.MarkerForegroundColor = rgb
    return series


def _draw_events(api, fmt, cfg, events, primary_count):
    """Desktop schedule convention: point = dashed line, interval = closed box."""
    style = cfg["style"]
    colors = style.get("annotation_colors") or config.DEFAULT_STYLE["annotation_colors"]
    axis = api.Axes(2, 1)
    low, high = axis.MinimumScale, axis.MaximumScale
    axis.MinimumScale, axis.MaximumScale = low, high
    for i, (start, end, text) in enumerate(events):
        ratio = 0 if re.fullmatch(r"-?\d+(\.\d+)?", text) else float(style["annotation_box_ratio"])
        pad = (high - low) * ratio
        bottom, top = low + pad, high - pad
        rounded = [math.ceil(v * 1000) / 1000 for v in (bottom, top)]
        if rounded[0] < rounded[1] <= high:
            bottom, top = rounded
        if start == end:
            x, y = [start, start], [bottom, top]
            point = 2 if i % 2 == 0 else 1
        else:
            mid = (start + end) / 2
            x = [start, start, mid, end, end, mid, start]
            y = [bottom, top, top, top, bottom, bottom, bottom]
            point = 3 if i % 2 == 0 else 6
        color = fmt.hexColor2Int(colors[i % len(colors)])
        series = api.SeriesCollection().NewSeries()
        series.ChartType = 75  # xlXYScatterLinesNoMarkers
        series.AxisGroup = 1
        series.Name = f"_ANNOTATION_BOX_{i}"
        series.XValues, series.Values = x, y
        line = series.Format.Line
        line.Weight = float(style["annotation_line_weight"])
        line.DashStyle = 4
        line.ForeColor.RGB = color
        if cfg["show_exp_labels"]:
            anchor = series.Points(point)
            anchor.ApplyDataLabels()
            label = anchor.DataLabel
            label.Text = text
            label.Font.Size = float(style["label_font_size"])
            label.Font.Bold = True
            label.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = color
            label.Position = -4108  # xlLabelPositionCenter
        if api.HasLegend:
            # Excel places added primary series before the secondary group.
            api.Legend.LegendEntries(primary_count + 1).Delete()


def _draw(wb, sheet, fmt, presets, plot, events):
    cfg, primary, secondary, overlays, (lo, hi), default_title = plot
    chart = sheet.charts.add(**cfg["bounds"])
    chart.chart_type = "xy_scatter_lines"
    obj, api = chart.api
    obj.Placement = 3  # xlFreeFloating
    while api.SeriesCollection().Count:
        api.SeriesCollection(1).Delete()
    style = cfg["style"]
    for item in primary:
        _add_series(api, wb, item, style, fmt)
    for item in secondary:
        series = _add_series(api, wb, item, style, fmt, True)
    if any(ref[0][0] == "实验信息" for _, ref, _ in primary + secondary):
        api.DisplayBlanksAs = 3  # xlInterpolated: connect measured points across empty cells.
    if secondary:
        alt = cfg["secondary_axis"]
        name = secondary[0][0] if len(secondary) == 1 else "ΔAd"
        if cfg.get("source") == "Doppler":
            name = "CONC"
        alt["title"] = alt.get("title") or name
        scale = config.resolve_axis_scale(alt.get("scale"), name, series.Values, presets)
        fmt._apply_axis_scale(api.Axes(2, 2), scale, alt.get("major_unit"), alt.get("minor_unit"),
                              alt.get("reverse"), alt.get("number_format"))
    api.HasLegend = cfg["legend"]["show"]
    if api.HasLegend:
        api.Legend.Position = config.resolve_legend_position(cfg["legend"]["position"])
    x = cfg["x_axis"]
    scale = config.resolve_axis_scale(x["scale"])
    pad = (hi-lo)*x["padding_ratio"] if hi > lo else 1/86400
    axis = api.Axes(1)
    axis.MinimumScale = lo-pad if scale["min"] is None else scale["min"]
    axis.MaximumScale = hi+pad if scale["max"] is None else scale["max"]
    fmt._configure_chart_appearance(api, cfg["title"], cfg["y_axis"]["title"] or default_title,
                                    -1 if secondary else 0, wb, SHEETS, 0,
                                    chart_cfg=cfg, default_ytitle=default_title)
    if events:
        if len(primary) + len(secondary) + len(overlays) + len(events) > 255:
            raise ValueError("实验事件过多，图表系列总数不能超过 255")
        _draw_events(api, fmt, cfg, events, len(primary))
    for ignored in cfg.get("ignore_series", []):
        api.FullSeriesCollection(int(ignored)).IsFiltered = True
    for item in overlays:
        _add_series(api, wb, item, style, fmt)


def _annotate(sheet, fmt, annotations, title, notes):
    for item in annotations:
        text = item["text"]
        if not text and item["kind"] == "title":
            text = title
        elif not text and item["kind"] == "remark" and notes:
            text = "备注:\n" + notes
        if not text:
            continue
        box = sheet.shapes.api.AddTextbox(1, *config.get_bounds(item))
        fill = fmt._safe_hex_to_int(item["fill_color"])
        if fill is not None:
            box.Fill.ForeColor.RGB = fill
        if item["kind"] == "title":
            box.TextFrame2.VerticalAnchor = 3
        # Assigning Text replaces the empty range. Reacquire it before styling.
        box.TextFrame2.TextRange.Characters.Text = text
        area = box.TextFrame2.TextRange
        area.ParagraphFormat.Alignment = config.ANNOTATION_ALIGNMENTS.get(item["alignment"], 2)
        font = area.Font
        font.Name = item["font_name"]
        font.Size = item["font_size"]
        font.Bold = -1
        box.Placement = 3


def render(jobs, progress=None, embedded_sync=None):
    report = progress or (lambda percent, label: None)
    # Each workbook has a table-writing and a saving phase, plus its actual
    # number of JSON charts. Reserve the final few percent for persistence.
    workbooks = []
    for path, plan, writer in jobs:
        # Draw the main sheet last so the workbook opens on the probe charts.
        sheets = [(plan, writer)]
        if embedded_sync and plan[0] == SHEETS[4]:
            sheets.insert(0, embedded_sync)
        workbooks.append((path, sheets))
    total = sum(6 + sum(len(plan[1]) for plan, _ in sheets) for _, sheets in workbooks)
    completed = 0
    stage = "启动桌面 Excel"
    try:
        report(18, "等待 Excel 空闲并启动")
        with _excel() as app:
            from excel_style import ExcelStyle
            fmt = ExcelStyle()
            for index, (path, sheets) in enumerate(workbooks, 1):
                target = sheets[-1][0][0]
                kind = "同步性分析" if target == "同步性分析" else f"测头 {index}"
                prefix = f"工作簿 {index}/{len(jobs)} · {kind} · "

                def update(label):
                    report(20 + 76*completed/total, prefix + label)

                stage = "新建工作簿"
                update("写入数据表和公式")
                wb = app.books.add()
                try:
                    stage = "写入数据表和公式"
                    while len(wb.sheets) > 1:
                        wb.sheets[-1].delete()
                    for _, write_tables in reversed(sheets):
                        write_tables(wb)
                    app.calculate()
                    fmt.set_office_theme_colors(wb)
                    completed += 4
                    for (target, plots, presets, annotations, notes, events), _ in sheets:
                        sheet = wb.sheets[target]
                        sheet.activate()
                        # Excel infers chart series from the active cell's current
                        # region. Start outside the table, not in its A1 header.
                        sheet.range((1, sheet.used_range.last_cell.column + 2)).select()
                        update(f"{target} 已绘制 0/{len(plots)} 张图")
                        for i, plot in enumerate(plots, 1):
                            stage = f"{target} 第 {i} 张图（{plot[0]['source']}）"
                            _draw(wb, sheet, fmt, presets, plot, events)
                            completed += 1
                            update(f"{target} 已绘制 {i}/{len(plots)} 张图")
                        stage = "写入图表标注"
                        _annotate(sheet, fmt, annotations, path.stem, notes)
                        if len(sheet.charts) != len(plots):
                            raise ValueError("Excel 生成的图表数量不符")
                        window = wb.api.Windows(1)
                        window.Zoom = 55
                        if target == SHEETS[4]:
                            bounds = [plot[0]["bounds"] for plot in plots] + [a["bounds"] for a in annotations]
                            cell = sheet.range((1 + int(min(b["top"] for b in bounds)//15),
                                                1 + int(min(b["left"] for b in bounds)//90)))
                            cell.select()
                            window.ScrollRow = cell.row
                            window.ScrollColumn = cell.column
                        else:
                            sheet.range("A1").select()
                            window.ScrollColumn = 1
                    stage = "保存工作簿"
                    update("保存工作簿")
                    wb.save(str(path.resolve()))
                    completed += 2
                    update("已保存")
                finally:
                    wb.close()
    except ValueError:
        raise
    except Exception as exc:
        raise ValueError(f"xlwings 绘图失败：{stage}。请确认本机 Excel 可正常启动。{exc}") from exc
