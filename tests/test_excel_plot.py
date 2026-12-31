import json
import os
import unittest
from unittest.mock import patch

import chart_config
import exporter
import excel_plot
from test_exporter import _staging, inspect_book
from engine import WAVES


def sample():
    groups = [{"probe": "75M24"}, {"probe": "75M25"}]
    project = {"groups": groups, "notes": "测试", "glucose": [
        {"time": "10:00:02", "value": 5}, {"time": "10:00:17", "value": 6}]}
    channels = [f"Ring{i}" for i in range(1, 6)]
    channels.extend(f"Diff{i}{j}" for i in range(1, 6) for j in range(i+1, 6))
    series = {f"{c} {w}": [0, .01, -.01] for c in channels for w in WAVES}
    series.update({"TC1": [32, 33, 34], "Diff35 1550-1050": [0, .02, .01]})
    temp = {f"TC{i}实际温度": [32, 33, 34] for i in range(1, 22)}
    result = dict(date="20261001", times=["10:00:00", "10:00:10", "10:00:20"],
                  series=series, temperature=temp)
    return project, [result, result]


class NativeTests(unittest.TestCase):
    def test_embedded_sync_only_for_multiple_probes(self):
        project, results = sample()
        with _staging() as folder, patch("excel_plot.render") as render:
            exporter.export(project, results, folder)
            jobs = render.call_args.args[0]
            plan, writer = render.call_args.kwargs["embedded_sync"]
            self.assertIs(plan, jobs[-1][1])
            self.assertTrue(writer.keywords["embedded"])
            self.assertEqual(len(writer.keywords["blocks"]), 2)
            project["groups"].pop()
            exporter.export(project, results[:1], folder)
            self.assertIsNone(render.call_args.kwargs["embedded_sync"])

    def test_shared_height_steps(self):
        project, results = sample()
        project["notes"] = "13:00: 7\n14:00: 8\n14:10 开始加热"
        results = [dict(result, times=["12:50", "13:30", end])
                   for result, end in zip(results, ["15:00", "16:00"])]
        with _staging() as folder, patch("excel_plot.render") as render:
            exporter.export(project, results, folder)
            for i, (_, plan, writer) in enumerate(render.call_args.args[0][:2]):
                stamps, data = writer.keywords["tables"]["相对心脏高度"]
                self.assertEqual(stamps, [13/24, 14/24, 14/24, (15+i)/24])
                self.assertEqual(data["相对心脏高度(cm)"], [7, 7, 8, 8])
                self.assertEqual(plan[1][0][2][0][1][1], ["相对心脏高度", 1, 1, 4, 1])
                self.assertEqual([e[2] for e in plan[-1]], ["开始加热"])

    def test_power_axis_uses_excel_auto_bounds(self):
        template = json.loads(exporter.DEFAULT_TEMPLATE.read_text(encoding="utf-8"))
        for source in (template, {}):
            presets = chart_config.get_secondary_axis_presets(source)
            for name in ("设置功率", "加热功率"):
                scale = chart_config.resolve_axis_scale(
                    {"mode": "preset"}, name, [-0.1, 1.5], presets)
                self.assertEqual(scale, {"min": None, "max": None})

    def test_schedule_and_remarks(self):
        events, remarks = excel_plot._parse_notes(
            "10:00:01：开始\n加热：10:00:03-10:00:10\n10:00:12 结束\n"
            "备注：室温正常\n未计时\n血糖值:\n10:10:5.0", [10/24, 11/24])
        self.assertEqual(remarks, "室温正常\n未计时")
        self.assertEqual([e[2] for e in events], ["开始", "加热", "结束"])
        self.assertAlmostEqual(events[1][0]*86400, 36003)
        self.assertAlmostEqual(events[1][1]*86400, 36010)
        midnight, _ = excel_plot._parse_notes("23:58～00:02 加热\n00:05 结束", [.99, 1.01])
        self.assertLess(midnight[0][0], 1)
        self.assertGreater(midnight[0][1], 1)
        self.assertGreater(midnight[1][0], midnight[0][1])

    @unittest.skipUnless(os.getenv("TEST_DESKTOP_EXCEL") == "1", "requires desktop Excel")
    def test_event_shapes_and_fonts(self):
        import json
        project, results = sample()
        project["groups"] = project["groups"][:1]
        project["notes"] = "10:00:02 开始\n加热：10:00:05-10:00:15\n备注：测试备注\n第二行"
        template = json.loads(exporter.DEFAULT_TEMPLATE.read_text("utf-8-sig"))
        template["charts"] = [
            dict(source="Diff1050", info=True, secondary_axis={"source": "glucose"}),
            dict(source="Diff23", info=True),
            dict(source="Diff45", info=False),
        ]
        project["template"] = template
        with _staging() as folder:
            names = exporter.export(project, results[:1], folder)
            with inspect_book(folder / names[0]) as wb:
                sheet = wb.sheets["差分吸光度"]
                boxes = [s.api.TextFrame2.TextRange for s in sheet.shapes if s.api.Type == 17]
                self.assertEqual(sorted(b.Font.Size for b in boxes), [28, 40, 40])
                self.assertTrue(any("测试备注" in b.Text and "开始" not in b.Text for b in boxes))
                info = dict(wb.sheets["实验信息"].range("I2").expand("table").value)
                self.assertEqual(info["自由标注"], project["notes"])
                for i, count in enumerate((2, 2, 2)):
                    api = sheet.charts[i].api[1]
                    series = [api.SeriesCollection(k+1) for k in range(api.SeriesCollection().Count)]
                    events = [s for s in series if s.Name.startswith("_ANNOTATION_BOX_")]
                    self.assertEqual(len(events), count)
                    self.assertTrue(all(s.Format.Line.DashStyle == 4 for s in events))
                    self.assertEqual(api.Legend.LegendEntries().Count, len(series)-count)
                    if count:
                        self.assertEqual([len(s.XValues) for s in events], [2, 7])
                        self.assertAlmostEqual(events[1].XValues[2]*86400, 36010)
                        self.assertEqual(bool(events[0].Points(2).HasDataLabel), i == 0)
                    if i == 0:
                        self.assertEqual(events[0].Points(2).DataLabel.Text, "开始")
                        self.assertEqual(events[1].Points(6).DataLabel.Text, "加热")

    def test_event_labels_preserve_previous_visibility(self):
        project, results = sample()
        project["notes"] = "10:00:02 开始\n加热：10:00:05-10:00:15"
        with _staging() as folder, patch("excel_plot.render") as render:
            exporter.export(project, results, folder)
            jobs = render.call_args.args[0]
            for i, (_, plan, _) in enumerate(jobs):
                self.assertEqual([e[2] for e in plan[-1]], ["开始", "加热"])
                labels = [cfg["source"] for cfg, *_ in plan[1] if cfg["show_exp_labels"]]
                self.assertEqual(labels, ["Diff1050", "Diff1050", "Diff1550"] if i < 2 else [])

    def test_fourth_row(self):
        project, results = sample()
        project["heartRate"] = [{"time": "10:00:05", "value": 70}]
        project["bloodPressure"] = [
            {"time": "10:00:00", "sbp": 120, "dbp": 80},
            {"time": "10:01:00", "sbp": 125, "dbp": 82}]
        results[0]["doppler"] = {"Flux1_LPF插值": [None, 0, 4], "空": [None]*3,
                                 "Conc_LPF插值": [1, 2, 3], "Speed_LPF插值": [2, 3, 4],
                                 "Conc_原始插值": [1, 3, 2]}
        results[0]["series"]["Diff35 1050"] = [0, .02, None]
        with _staging() as folder, patch("excel_plot.render") as render:
            exporter.export(project, results, folder)
            _, plan, writer = render.call_args.args[0][0]
        new, weighted, dop, vitals = plan[1][-4:]
        self.assertEqual(vitals[0]["style"]["line_weight"], 3)
        self.assertEqual(dop[0]["style"]["line_weight"], 1.5)
        self.assertEqual([s[2] for s in dop[2]], ["#7030A0", "#7030A0"])
        self.assertEqual(weighted[2][0][2], "#FF0000")
        self.assertEqual(weighted[0]["title"], "D35 1550 − k × 1050 vs. 血糖")
        self.assertEqual([(c["source"], c["bounds"]["left"], c["bounds"]["top"])
                          for c, *_ in (new, weighted, dop, vitals)],
                         [("WeightedDiff1609", 400, 1600), ("WeightedDiff", 1100, 1600),
                          ("Doppler", 1800, 1600), ("Vitals", 2500, 1600)])
        self.assertEqual([s[0] for s in dop[1]], ["Flux1_LPF插值", "Speed_LPF插值"])
        self.assertEqual([s[0] for s in dop[2]], ["Conc_LPF插值", "Conc_原始插值"])
        self.assertEqual([s[0] for s in weighted[1]],
                         ["Diff35 1550-1×1050", "Diff35 1550-1.5×1050", "Diff35 1550-2×1050"])
        self.assertEqual([s[0] for s in new[1]], [f"Diff35 1609-{k}×1050" for k in (1, 1.5, 2)])
        self.assertEqual(new[2], weighted[2])
        self.assertEqual(writer.keywords["formulas"][new[1][1][0]], ("Diff35 1609", "Diff35 1050", None, 1.5))
        values = writer.keywords["tables"]["差分吸光度"][1][weighted[1][1][0]]
        self.assertAlmostEqual(values[1], -.02)
        self.assertIsNone(values[2])
        self.assertEqual([s[0] for s in vitals[1]], ["心率", "舒张压"])
        self.assertEqual(vitals[1][0][1][0], ["实验信息", 1, 0, 5, 0])
        self.assertEqual(vitals[2][0][:2], ("收缩压", (["实验信息", 1, 0, 5, 0], ["实验信息", 1, 3, 5, 3])))

    def test_dual_layout_and_notes(self):
        project, results = sample()
        project.update(coreTemperature=[dict(time="10:01", value=36.6), dict(time="10:00", value=36.5)],
                       tdcRecords=[dict(time="10:01", value=0)], feltTemperature="偏热", specialNotes="换姿势")
        results[0]["temperature"].update({"Default3": [30]*3, "TC1实际输出功率": [1]*3})
        with _staging() as folder, patch("excel_plot.render") as render:
            exporter.export(project, results, folder)
            for _, plan, writer in render.call_args.args[0][:2]:
                grid = {(c["bounds"]["left"], c["bounds"]["top"]): (c["source"], [s[0] for s in alt])
                        for c, _, alt, *_ in plan[1]}
                self.assertEqual(grid[400, 400], ("Diff23", ["Default3"]))
                self.assertEqual(grid[400, 800], ("Diff34", ["腋下核心温度"]))
                self.assertEqual(writer.keywords["timeline"][1]["腋下核心温度"], [36.5, None, None, 36.6])
                self.assertEqual(grid[400, 1200], ("Diff1219", ["血糖"]))
                self.assertEqual(grid[1100, 1200], ("Diff1550-Diff1050", ["TC1实际输出功率"]))
                self.assertEqual(grid[1100, 1600], ("WeightedDiff", ["血糖"]))
                self.assertNotIn((1800, 400), grid)
                self.assertEqual(grid[1800, 800], ("Diff35 1050", ["TC1实际温度"]))
                self.assertEqual(grid[1800, 1200], ("Diff35 1550-1050", ["血糖"]))
                self.assertEqual(grid[2500, 800], ("1219", ["TC1实际输出功率"]))
                box = next(item for item in plan[3] if item["kind"] == "remark")
                self.assertEqual(chart_config.get_bounds(box), (3200, 1600, 700, 400))
                self.assertEqual(plan[4], "TDC：10:01 0\n体感温度：偏热\n特殊情况：换姿势\n测试")

    def test_plan(self):
        with _staging() as folder, patch("excel_plot.render") as render:
            exporter.export(*sample(), folder)
            jobs = render.call_args.args[0]
            self.assertEqual(len(jobs), 3)
            target, plans = jobs[0][1][:2]
            self.assertEqual(target, "差分吸光度")
            self.assertEqual(len(plans), 26)
            self.assertEqual(len(plans[0][1]), 6)
            self.assertEqual(plans[0][2], [])  # 没有高度记录时不绘制副轴
            self.assertEqual(plans[1][2][0][1][1], ["温度数据", 1, 2, 3, 2])
            self.assertEqual(plans[-1][2][0][1][0], ["实验信息", 1, 0, 2, 0])
            self.assertEqual([x[0].split()[0] for x in plans[5][1]],
                             ["Diff12", "Diff23", "Diff34", "Diff45", "Diff35"])
            first, second = jobs[2][1][1]
            for cfg, *_ in (first, second):
                self.assertEqual((cfg["bounds"]["width"], cfg["bounds"]["height"]), (700, 400))
            self.assertEqual([s[0] for s in first[2]], ["75M24 TC1", "75M25 TC1"])
            self.assertEqual([s[2] for s in first[2]], ["#7030A0", "#7030A0"])
            self.assertEqual(second[2], [("血糖", (["实验信息", 1, 0, 2, 0], ["实验信息", 1, 1, 2, 1]), "#FF0000")])
            self.assertEqual(jobs[2][2].keywords["timeline"][1]["血糖"], [5, 6])

    def test_sync_without_glucose(self):
        project, results = sample()
        project["glucose"] = []
        with _staging() as folder, patch("excel_plot.render") as render:
            exporter.export(project, results, folder)
            self.assertEqual(render.call_args.args[0][-1][1][1][1][2], [])

    @unittest.skipUnless(os.getenv("TEST_DESKTOP_EXCEL") == "1", "requires desktop Excel")
    def test_desktop_special(self):
        project, results = sample()
        project["groups"] = project["groups"][:1]
        cfg = json.loads(exporter.DEFAULT_TEMPLATE.read_text("utf-8-sig"))
        cfg["charts"] = cfg["charts"][-4:]
        results[0]["series"]["Diff35 1609"] = [0, .04, -.01]
        project.update(template=cfg, heartRate=[{"time": "10:00:05", "value": 70}],
                       bloodPressure=[{"time": "10:00:00", "sbp": 120, "dbp": 80},
                                      {"time": "10:00:17", "sbp": 125, "dbp": 82}])
        results[0]["doppler"] = {"通道1": [1, 2, 3], "CONC1_LPF插值": [10, 20, 30]}
        with _staging() as folder:
            name, = exporter.export(project, results[:1], folder)
            with inspect_book(folder / name) as wb:
                self.assertNotIn("同步性分析", [s.name for s in wb.sheets])
                sheet = wb.sheets["差分吸光度"]
                self.assertEqual(len(sheet.charts), 4)
                self.assertIn("多普勒", sheet.charts[2].api[1].SeriesCollection(1).Formula)
                self.assertEqual(sheet.charts[2].api[1].SeriesCollection(2).AxisGroup, 2)
                dop = sheet.charts[2].api[1]
                self.assertAlmostEqual(dop.SeriesCollection(1).Format.Line.Weight, 1.5)
                self.assertAlmostEqual(dop.SeriesCollection(2).Format.Line.Weight, 3)
                self.assertEqual(dop.SeriesCollection(2).Format.Line.ForeColor.RGB, 0xA03070)
                self.assertEqual(sheet.charts[1].api[1].SeriesCollection().Count, 4)
                col = sheet.range("A1").expand("right").value.index("Diff35 1550-1.5×1050")+1
                self.assertTrue(sheet.range((3, col)).api.HasFormula)
                self.assertAlmostEqual(sheet.range((3, col)).value, -.005)
                col = sheet.range("A1").expand("right").value.index("Diff35 1609-1.5×1050")+1
                self.assertTrue(sheet.range((3, col)).api.HasFormula)
                self.assertAlmostEqual(sheet.range((3, col)).value, .025)
                self.assertEqual(sheet.charts[0].api[1].SeriesCollection(2).Name, "Diff35 1609-1.5×1050")
                chart = sheet.charts[3].api[1]
                for i in range(1, 4):
                    self.assertAlmostEqual(chart.SeriesCollection(i).Format.Line.Weight, 3)
                self.assertEqual({chart.SeriesCollection(i).Name: chart.SeriesCollection(i).AxisGroup
                                  for i in range(1, 4)}, {"心率": 1, "舒张压": 1, "收缩压": 2})

    @unittest.skipUnless(os.getenv("TEST_DESKTOP_EXCEL") == "1", "requires desktop Excel")
    def test_desktop(self):
        project, results = sample()
        project["notes"] = "10:00: 7"
        project["coreTemperature"] = [dict(time="10:00", value=36.5), dict(time="10:01", value=36.6)]
        with _staging() as folder:
            names = exporter.export(project, results, folder)
            for name, expected in zip(names, [26, 26, 2]):
                with inspect_book(folder / name) as wb:
                    sheet = wb.sheets.active
                    self.assertEqual(sheet.name, "差分吸光度" if expected == 26 else "同步性分析")
                    self.assertEqual(len(sheet.charts), expected)
                    sync = wb.sheets["同步性分析"]
                    self.assertEqual(len(sync.charts), 2)
                    self.assertEqual(sync.range("F1").value, "75M25")
                    for chart in sync.charts:
                        self.assertAlmostEqual(chart.width, 700, delta=1)
                        self.assertAlmostEqual(chart.height, 400, delta=1)
                        series = chart.api[1].SeriesCollection()
                        for i in range(1, series.Count + 1):
                            self.assertNotIn("[", series.Item(i).Formula)
                            if series.Item(i).AxisGroup == 2:
                                line = series.Item(i).Format.Line
                                self.assertAlmostEqual(line.Weight, 3)
                                self.assertEqual(line.ForeColor.RGB, 0x0000FF if series.Item(i).Name == "血糖" else 0xA03070)
                    self.assertIn("实验信息", sync.charts[1].api[1].SeriesCollection(3).Formula)
                    if expected == 2:
                        self.assertEqual(wb.app.selection.address, "$A$1:$D$1")  # merged group title
                        self.assertEqual(sheet.charts[0].api[1].SeriesCollection().Count, 4)
                        glucose = sheet.charts[1].api[1].SeriesCollection(3)
                        self.assertEqual(glucose.AxisGroup, 2)
                        self.assertIn("实验信息", glucose.Formula)
                    else:
                        series = sheet.charts[0].api[1].SeriesCollection()
                        self.assertEqual(series.Count, 7)
                        self.assertEqual(series.Item(7).AxisGroup, 2)
                        self.assertIn("相对心脏高度", series.Item(7).Formula)
                    refs = []
                    for chart in sheet.charts:
                        # Excel reports xlCombination for some dual-axis charts.
                        api = chart.api[1]
                        self.assertGreater(api.SeriesCollection().Count, 0)
                        for i in range(1, api.SeriesCollection().Count + 1):
                            series = api.SeriesCollection(i)
                            self.assertEqual(series.ChartType, 74)
                            if series.AxisGroup == 2:
                                self.assertAlmostEqual(series.Format.Line.Weight, 3)
                            refs.append(series.Formula)
                    if expected == 26:
                        for source in ["单环吸光度", "差分吸光度", "温度数据", "实验信息"]:
                            self.assertTrue(any(source in formula for formula in refs))
                        headers = sheet.range("A1").expand("right").value
                        col = headers.index("Diff35 1550-1050") + 1
                        self.assertTrue(sheet.range((3, col)).api.HasFormula)
                        self.assertAlmostEqual(sheet.range((3, col)).value, 0)
