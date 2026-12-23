import os
import unittest
from unittest.mock import patch

import exporter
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
