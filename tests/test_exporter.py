from contextlib import contextmanager
from uuid import uuid4
import unittest
from pathlib import Path
import os
from unittest.mock import patch

import exporter


@contextmanager
def _staging():
    folder = Path.cwd() / (".test-export-" + uuid4().hex)
    folder.mkdir()
    try:
        yield folder
    finally:
        for file in folder.iterdir():
            file.unlink()
        folder.rmdir()


desktop = unittest.skipUnless(os.getenv("TEST_DESKTOP_EXCEL") == "1", "requires desktop Excel")


@contextmanager
def inspect_book(path):
    from excel_plot import _excel
    with _excel() as app:
        wb = app.books.open(str(path.resolve()), read_only=True, update_links=False)
        try:
            yield wb
        finally:
            wb.close()


class ExporterTests(unittest.TestCase):
    def test_shared_timeline_is_sorted_and_sparse(self):
        project = dict(glucose=[dict(time="12:01", value=5)], tdc=32,
                       tdcRecords=[dict(time="12:04", value=0)],
                       bloodPressure=[dict(time="12:03", sbp=120, dbp=80),
                                      dict(time="12:02", sbp=115, dbp=75)],
                       heartRate=[dict(time="12:05", value=68)])
        result = dict(date="20260818", times=["12:00:01"], series={})
        data, writer = exporter._one(project, {}, result, {"charts": []})
        tables = writer.keywords["tables"]
        self.assertEqual(data["glucose"], [(721/1440, 5)])
        times, columns = writer.keywords["timeline"]
        self.assertEqual(times, [i/1440 for i in range(721, 726)])
        self.assertEqual(list(columns), ["血糖", "TDC", "收缩压", "舒张压", "腋下核心温度", "心率"])
        self.assertEqual(columns["收缩压"], [None, 115, 120, None, None])
        self.assertEqual(columns["舒张压"], [None, 75, 80, None, None])
        self.assertEqual(columns["TDC"], [None, None, None, 0, None])
        self.assertEqual(columns["心率"], [None]*4 + [68])
        self.assertEqual(columns["腋下核心温度"], [None]*5)
        self.assertFalse({"血糖", "血压", "TDC", "心率", "腋下核心温度"} & tables.keys())
        self.assertIn(("基础 TDC", 32), writer.keywords["rows"])

    def test_shared_timeline_preserves_duplicate_readings_and_seconds(self):
        project = dict(glucose=[dict(time="12:00", value=5), dict(time="12:00", value=6)],
                       heartRate=[dict(time="12:00:00", value=70), dict(time="12:00:01", value=71)])
        result = dict(date="20260818", times=["12:00:01"], series={})
        _, writer = exporter._one(project, {}, result, {"charts": []})
        times, columns = writer.keywords["timeline"]
        self.assertEqual(times, [.5, .5, 43201/86400])
        self.assertEqual(columns["血糖"], [5, 6, None])
        self.assertEqual(columns["心率"], [70, None, 71])

    def test_spike_audit_is_attached_to_probe(self):
        changes = [dict(time="12:00:02", cycle=2, ring=1, wave="1050", before=300, after=100)]
        result = dict(date="20260818", times=["12:00:01", "12:00:02", "12:00:03"], series={}, spikes=changes)
        project = dict(settings=dict(despike=True, spikePercent=25))
        _, writer = exporter._one(project, {}, result, {"charts": []})
        self.assertIn(("光强突变修正", "阈值 25% · 1 处"), writer.keywords["rows"])
        self.assertEqual(writer.keywords["spikes"], changes)

    def test_invalid_json_cannot_silently_export_blank_plot(self):
        data = {"date": "20260818", "times": ["08:00:00"], "series": {"Diff35 1050": [0]}}
        for charts in ([], [{"source": "Diff35"}, {"source": "unknown"}]):
            with _staging() as folder, self.assertRaises(ValueError):
                exporter.export({"groups": [{}], "template": {"charts": charts}}, [data], folder)

    def test_no_alternate_driver_on_failure(self):
        project = {"groups": [{}], "template": {"charts": [{"source": "Diff35"}]}}
        result = {"date": "20260818", "times": ["08:00:00"], "series": {"Diff35 1050": [0]}}
        with _staging() as folder, patch("excel_plot._excel", side_effect=RuntimeError("unavailable")):
            with self.assertRaisesRegex(ValueError, "xlwings"):
                exporter.export(project, [result], folder)
            self.assertEqual(list(folder.iterdir()), [])

    @desktop
    def test_uploaded_template(self):
        project = {"groups": [{"probe": "001"}], "notes": "=1+1\n第二行",
                   "template": {"charts": [
                       {"source": "Diff35 1050", "title": "自定义图",
                        "secondary_axis": {"enabled": True, "source": "glucose"}}]},
                   "glucose": [{"time": "08:03:00", "value": 7}]}
        result = {"date": "20260818", "times": ["08:00:00"], "series": {"Diff35 1050": [0]}}
        with _staging() as folder:
            names = exporter.export(project, [result], folder)
            with inspect_book(folder / names[0]) as wb:
                chart = wb.sheets["差分吸光度"].charts[0].api[1]
                self.assertEqual(chart.ChartTitle.Text, "自定义图")
                self.assertIn("实验信息", chart.SeriesCollection(2).Formula)
                self.assertIn("差分吸光度", chart.SeriesCollection(1).Formula)
                self.assertEqual(wb.sheets["实验信息"]["J4"].value, "001")
                notes = wb.sheets["实验信息"]["J12"]
                self.assertFalse(notes.api.HasFormula)
                self.assertEqual(notes.value, project["notes"])
