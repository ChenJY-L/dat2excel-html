import os
import unittest
from unittest.mock import patch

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
                self.assertEqual(wb.sheets["实验信息"]["B11"].value, project["notes"])
                for i, count in enumerate((2, 2, 0)):
                    api = sheet.charts[i].api[1]
                    series = [api.SeriesCollection(k+1) for k in range(api.SeriesCollection().Count)]
                    events = [s for s in series if s.Name.startswith("_ANNOTATION_BOX_")]
                    self.assertEqual(len(events), count)
                    self.assertEqual(api.Legend.LegendEntries().Count, len(series)-count)
                    if count:
                        self.assertEqual([len(s.XValues) for s in events], [2, 7])
                        self.assertAlmostEqual(events[1].XValues[2]*86400, 36010)
                        self.assertEqual(bool(events[0].Points(2).HasDataLabel), i == 0)
                    if i == 0:
                        self.assertEqual(events[0].Points(2).DataLabel.Text, "开始")
                        self.assertEqual(events[1].Points(6).DataLabel.Text, "加热")

    def test_plan(self):
        with _staging() as folder, patch("excel_plot.render") as render:
            exporter.export(*sample(), folder)
            jobs = render.call_args.args[0]
            self.assertEqual(len(jobs), 3)
            target, plans = jobs[0][1][:2]
            self.assertEqual(target, "差分吸光度")
            self.assertEqual(len(plans), 24)
            self.assertEqual(len(plans[0][1]), 6)
            self.assertEqual(plans[0][2][0][1][0], ["血糖", 1, 0, 2, 0])
            self.assertEqual(plans[1][2][0][1][1], ["温度数据", 1, 11, 3, 11])
            self.assertEqual([x[0].split()[0] for x in plans[5][1]],
                             ["Diff12", "Diff23", "Diff34", "Diff45", "Diff35"])
            self.assertEqual(len(jobs[2][1][1]), 2)

    @unittest.skipUnless(os.getenv("TEST_DESKTOP_EXCEL") == "1", "requires desktop Excel")
    def test_desktop(self):
        project, results = sample()
        with _staging() as folder:
            names = exporter.export(project, results, folder)
            for name, expected in zip(names, [24, 24, 2]):
                with inspect_book(folder / name) as wb:
                    sheet = wb.sheets.active
                    self.assertEqual(sheet.name, "差分吸光度" if expected == 24 else "同步性分析")
                    self.assertEqual(len(sheet.charts), expected)
                    if expected == 2:
                        self.assertEqual(wb.app.selection.address, "$A$1:$D$1")  # merged group title
                        self.assertEqual(sheet.charts[0].api[1].SeriesCollection().Count, 4)
                    else:
                        self.assertEqual(sheet.charts[0].api[1].SeriesCollection().Count, 7)
                    refs = []
                    for chart in sheet.charts:
                        # Excel reports xlCombination for some dual-axis charts.
                        api = chart.api[1]
                        self.assertGreater(api.SeriesCollection().Count, 0)
                        for i in range(1, api.SeriesCollection().Count + 1):
                            series = api.SeriesCollection(i)
                            self.assertEqual(series.ChartType, 74)
                            refs.append(series.Formula)
                    if expected == 24:
                        for source in ["单环吸光度", "差分吸光度", "温度数据", "血糖"]:
                            self.assertTrue(any(source in formula for formula in refs))
                        headers = sheet.range("A1").expand("right").value
                        col = headers.index("Diff35 1550-1050") + 1
                        self.assertTrue(sheet.range((3, col)).api.HasFormula)
                        self.assertAlmostEqual(sheet.range((3, col)).value, 0)
