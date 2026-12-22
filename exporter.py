"""Create Excel workbooks without Microsoft Office."""
import json
import re
from pathlib import Path

import xlsxwriter
from xlsxwriter.utility import xl_col_to_name


DEFAULT_TEMPLATE = Path(__file__).with_name("default_template.json")
SHEETS = ("单环", "单环吸光度", "单环信噪比", "差分", "差分吸光度",
          "差分等效信噪比", "光强和信噪比汇总", "温度数据")
COLORS = ("#0072B2", "#D55E00", "#009E73", "#CC79A7", "#8B6011", "#5965A3")


def _safe(value):
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", str(value or "")).strip(" .")[:28]


def _seconds(value):
    parts = str(value).split(":")
    return sum(float(p) * 60 ** (2-i) for i, p in enumerate(parts))


def _times(result):
    if result.get("time_seconds") is not None:
        return [s / 86400 for s in result["time_seconds"]]
    return [_seconds(t) / 86400 for t in result["times"]]


def _format(book):
    return (book.add_format({"num_format": "hh:mm:ss"}),
            book.add_format({"bold": True, "bg_color": "#E7EFFA", "text_wrap": True}))


def _book(path):
    return xlsxwriter.Workbook(path, {"strings_to_formulas": False, "strings_to_urls": False, "tmpdir": str(path.parent)})


def _sheet(book, name):
    sheet = book.add_worksheet(name)
    # XlsxWriter recognizes "{=...}" even with strings_to_formulas=False.
    sheet.add_write_handler(str, lambda ws, row, col, val, cell_format=None:
                            ws.write_string(row, col, val, cell_format))
    return sheet


def _chart_text(value):
    if value is None:
        return None
    return str(value).replace("!", "！")


def _table(sheet, times, data, fmts):
    time_fmt, head_fmt = fmts
    sheet.write_row(0, 0, ["时间", *data], head_fmt)
    sheet.set_column(0, 0, 13)
    sheet.set_column(1, max(1, len(data)), 17)
    sheet.freeze_panes(1, 1)
    sheet.write_column(1, 0, times, time_fmt)
    for col, vals in enumerate(data.values(), 1):
        sheet.write_column(1, col, vals)
    return {key: ([sheet.name, 1, 0, len(times), 0],
                  [sheet.name, 1, col, len(times), col]) for col, key in enumerate(data, 1)
            if times}


def _chart(book, title, times, defaults, secondary=None, primary=None):
    chart = book.add_chart({"type": "scatter", "subtype": "straight"})
    font = {"name": defaults.get("font_name", "Calibri"),
            "size": defaults.get("axis_font_size", 11)}
    chart.set_title({"name": _chart_text(title), "name_font": {**font, "size": defaults.get("title_font_size", 18)}})
    axis = {"num_format": defaults.get("x_number_format", "hh:mm"),
            "num_font": font}
    if times:
        lo, hi = min(times), max(times)
        pad = max((hi-lo)*defaults.get("x_padding_ratio", 0.05), 1/86400)
        axis.update(min=max(0, lo-pad), max=hi+pad)
    chart.set_x_axis(axis)
    chart.set_x2_axis({**axis, "visible": False})
    chart.set_y_axis({"num_font": font, "name": primary,
                      "major_gridlines": {"visible": True, "line": {
                          "color": defaults.get("grid_color", "#D9D9D9"),
                          "width": defaults.get("grid_weight", 0.75)}}})
    chart.set_y2_axis({"name": _chart_text(secondary), "num_font": font,
                       "major_gridlines": {"visible": False}})
    legend = defaults.get("legend") or {}
    chart.set_legend({"position": legend.get("position", "bottom") if legend.get("show", True) else "none",
                      "font": {**font, "size": defaults.get("legend_font_size", 11)}})
    return chart


def _line(chart, title, ranges, i, secondary=False, points=False, defaults=None):
    defaults = defaults or {}
    color = COLORS[i % len(COLORS)]
    chart.add_series({"name": _chart_text(title), "categories": ranges[0], "values": ranges[1],
                      "y2_axis": secondary, "line": {
                          "color": color, "width": defaults.get("line_weight", 1.5),
                          "dash_type": "dash" if secondary else "solid"},
                      "marker": ({"type": "circle", "size": defaults.get("marker_size", 5),
                                  "border": {"color": color}, "fill": {"color": color}}
                                 if points else {"type": "none"})})


def _columns(data, ring):
    return {k: v for k, v in data.items() if k.startswith("Ring" if ring else "Diff")}


def _positions(cfg, i):
    bounds = cfg.get("bounds") or {}
    return {key: max(0 if key in ("left", "top") else 80, min(10000, int(bounds.get(key, value))))
            for key, value in {"left": 0, "top": 420*i, "width": 700, "height": 400}.items()}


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


def _one(path, project, group, result, template):
    times = _times(result)
    series = dict(result["series"])
    raw = result.get("raw", {})
    snr = result.get("snr", {})
    temp = result.get("temperature") or {"TC1实际温度": series.get("TC1", [None]*len(times))}
    formulas = {}
    for cfg in template["charts"]:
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
            formulas[name] = (a, b, c if weighted else None)
    glucose = sorted(((_seconds(p["time"])/86400, p["value"]) for p in project.get("glucose", [])
                      if p.get("value") not in (None, "")), key=lambda row: row[0])
    with _book(path) as book:
        fmts = _format(book)
        sheets = [_sheet(book, name) for name in SHEETS]
        refs = {}
        for i, data, ring, dest in [(0, raw, True, {}), (1, series, True, refs), (2, snr, True, {}),
                                    (3, raw, False, {}), (4, series, False, refs), (5, snr, False, {})]:
            dest.update(_table(sheets[i], times, _columns(data, ring), fmts))
        for name, (a, b, c) in formulas.items():
            if name not in refs:
                continue
            col = refs[name][1][2]
            cols = [xl_col_to_name(refs[key][1][2]) for key in (a, b, c) if key]
            for row, val in enumerate(series[name], 2):
                if val is not None:
                    formula = f"={cols[0]}{row}-{cols[1]}{row}"
                    if c:
                        formula += f"-3*{cols[2]}{row}"
                    sheets[4].write_formula(row-1, col, formula, None, val)
        sheets[6].write_row(0, 0, ["指标", "平均光强", "平均信噪比"], fmts[1])
        for row, (name, values) in enumerate(raw.items(), 1):
            vals = [v for v in values if v is not None]
            noise = [v for v in snr.get(name, []) if v is not None]
            sheets[6].write_row(row, 0, [name, sum(vals)/len(vals) if vals else None,
                                        sum(noise)/len(noise) if noise else None])
        temp_refs = _table(sheets[7], times, {"周期": list(range(1, len(times)+1)), **temp}, fmts)
        if result.get("unadjusted"):
            base = result["unadjusted"]
            _table(_sheet(book, "单环吸光度-原始"), times, _columns(base, True), fmts)
            _table(_sheet(book, "差分吸光度-原始"), times, _columns(base, False), fmts)
        glucose_refs = _table(_sheet(book, "血糖"), [t for t, _ in glucose],
                              {"血糖": [v for _, v in glucose]}, fmts)
        if result.get("doppler"):
            doppler_times = ([_seconds(t)/86400 for t in result["doppler_times"]]
                             if "doppler_times" in result else times)
            _table(_sheet(book, "多普勒"), doppler_times, result["doppler"], fmts)
        info = _sheet(book, "实验信息")
        info.set_column("A:A", 18)
        info.set_column("B:B", 65, book.add_format({"text_wrap": True, "valign": "top"}))
        rows = [("实验日期", result["date"])]
        rows += [(label, group.get(key)) for label, key in (
            ("实验名称", "name"), ("测头编号", "probe"), ("测量部位", "site"),
            ("固定方式", "fix"), ("同步性图例", "legend"))]
        rows += [(label, project.get(key)) for label, key in (
            ("受试者", "subject"), ("基础 TDC", "tdc"), ("基础收缩压", "sbp"),
            ("基础舒张压", "dbp"), ("自由标注", "notes"))]
        for row, entry in enumerate(rows):
            info.write_row(row, 0, entry)
        seg = _sheet(book, "基准分段")
        seg.write_row(0, 0, ["分段起点", "目标基准", "匹配基准", "周期"], fmts[1])
        for row, segment in enumerate(result.get("segments", []), 1):
            seg.write_row(row, 0, [segment.get(key) for key in ("start", "target", "actual", "cycle")])
        seg.set_column("A:D", 16)
        _charts(book, _sheet(book, "绘图"), template, refs, temp_refs, temp,
                glucose_refs, times, [t for t, _ in glucose], project, group, result)


def _charts(book, sheet, template, refs, temp_refs, temps,
            glucose_refs, times, glucose_times, project, group, result):
    defaults = template.get("defaults") or {}
    for i, cfg in enumerate(template["charts"]):
        source = str(cfg.get("source", ""))
        keys, source_refs = _sources(source, {**temp_refs, **refs})
        ignore = {str(key) for key in cfg.get("ignore_series", [])}
        keys = [key for key in keys if key not in ignore and key.split(" ")[0] not in ignore]
        if not keys:
            continue
        alt = cfg.get("secondary_axis") or {}
        secondary_key = None
        alt_refs = temp_refs
        if alt.get("enabled") and alt.get("source") == "glucose":
            if project.get("settings", {}).get("ogtt", True):
                secondary_key, alt_refs = "血糖", glucose_refs
        elif alt.get("enabled", bool(cfg.get("temp"))) and alt.get("source", "temperature") == "temperature":
            match = alt.get("match") or {}
            if match.get("type", "column") == "column":
                try:
                    c = int(match.get("value", cfg.get("temp", 0)))
                except (TypeError, ValueError):
                    c = 0
                secondary_key = list(temps)[c-3] if 3 <= c <= len(temps)+2 else None
            else:
                secondary_key = next((k for k in temps if str(match.get("value", "")) in k), None)
        if secondary_key not in alt_refs:
            secondary_key = None
        chart = _chart(book, str(cfg.get("title", source)),
                       times + (glucose_times if secondary_key == "血糖" else []), defaults,
                       alt.get("title") or secondary_key)
        if secondary_key in temps:
            scale = alt.get("scale") or {}
            axis = {"name": _chart_text(alt.get("title") or secondary_key), "major_gridlines": {"visible": False}}
            if scale.get("mode", "preset") == "preset":
                presets = template.get("secondary_axis_presets") or []
                preset = next((p for p in presets if p.get("match") not in (None, "", "Default")
                               and p["match"] in secondary_key), None)
                preset = preset or next((p for p in presets if p.get("match") == "Default"), {})
                axis.update({k: preset[k] for k in ("min", "max") if k in preset})
                valid = [v for v in temps[secondary_key] if v is not None]
                if valid and "max_floor" in preset:
                    axis["max"] = max(preset["max_floor"], max(valid)+preset.get("max_pad", 0))
            elif scale.get("mode") == "manual":
                axis.update({k: scale[k] for k in ("min", "max", "major_unit") if k in scale})
            chart.set_y2_axis(axis)
        for j, key in enumerate(keys):
            _line(chart, key, source_refs[key], j, defaults=defaults)
        if secondary_key:
            _line(chart, secondary_key, alt_refs[secondary_key], len(keys), True,
                  secondary_key == "血糖", defaults)
        pos = _positions(cfg, i)
        chart.set_size({key: pos[key]*4/3 for key in ("width", "height")})
        sheet.insert_chart(pos["top"]*4//60, pos["left"]*4//192, chart,
                           {"x_offset": pos["left"]*4//3 % 64, "y_offset": pos["top"]*4//3 % 20})
    title = " - ".join(str(v) for v in (result["date"], group.get("name"), group.get("probe"),
                          group.get("site"), group.get("fix"), project.get("subject")) if v)
    for i, cfg in enumerate((template.get("annotations") or {}).values()):
        if cfg.get("mode") in ("none", "off", "disabled"):
            continue
        content = cfg.get("text") or (title if cfg.get("kind") == "title" else "")
        if not content:
            continue
        pos = _positions(cfg, i)
        sheet.insert_textbox(pos["top"]*4//60, pos["left"]*4//192, str(content), {
            "width": pos["width"]*4/3, "height": pos["height"]*4/3,
            "x_offset": pos["left"]*4//3 % 64, "y_offset": pos["top"]*4//3 % 20,
            "font": {"name": cfg.get("font_name", "Calibri"), "size": cfg.get("font_size", 16)},
            "align": {"horizontal": cfg.get("alignment", "left")},
            "fill": {"color": cfg["fill_color"]} if cfg.get("fill_color") else {"none": True}})


def _sync(path, groups, results):
    with _book(path) as book:
        sheet = _sheet(book, "同步性分析")
        tfmt, hfmt = _format(book)
        sheet.freeze_panes(2, 1)
        sets, all_times = [], []
        for i, (group, result) in enumerate(zip(groups, results)):
            col = 5*i
            legend = group.get("legend") or group.get("name") or f"测头 {i+1}"
            sheet.merge_range(0, col, 0, col+3, legend, hfmt)
            sheet.write_row(1, col, ["", "Diff35 1050", "Diff35 1550-1050", "TC1实际温度"], hfmt)
            sheet.set_column(col, col, 13)
            sheet.set_column(col+1, col+3, 21)
            times, series = _times(result), result["series"]
            all_times.extend(times)
            sheet.write_column(2, col, times, tfmt)
            for j, key in enumerate(("Diff35 1050", "Diff35 1550-1050", "TC1"), 1):
                sheet.write_column(2, col+j, series.get(key, []))
            if times:
                sets.append((legend, col, len(times)+1))
        for fig, metric in enumerate(("Diff35 1050", "Diff35 1550-1050")):
            chart = _chart(book, metric, all_times, {}, "TC1实际温度", metric)
            for i, (legend, col, end) in enumerate(sets):
                xx = [sheet.name, 2, col, end, col]
                _line(chart, legend, (xx, [sheet.name, 2, col+fig+1, end, col+fig+1]), i)
                _line(chart, f"{legend} TC1", (xx, [sheet.name, 2, col+3, end, col+3]), i, True)
            if sets:
                chart.set_size({"width": 800, "height": 400})
                sheet.insert_chart(2+fig*22, len(groups)*5+1, chart)


def export(project, results, folder):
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
    names, used = [], {"同步性分析.xlsx".casefold()}
    for result, group in zip(results, groups):
        base = "-".join(_safe(v) for v in (
            result["date"], group.get("name"), group.get("probe"),
            group.get("site"), group.get("fix"), project.get("subject")))
        name, n = base + ".xlsx", 2
        while name.casefold() in used:
            name, n = f"{base}-{n}.xlsx", n+1
        used.add(name.casefold())
        _one(folder / name, project, group, result, template)
        names.append(name)
    if len(groups) > 1:
        name = "同步性分析.xlsx"
        _sync(folder / name, groups, results)
        names.append(name)
    return names






