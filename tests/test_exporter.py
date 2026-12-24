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
    def test_timed_measurements_are_independent_and_sorted(self):
        project = dict(glucose=[dict(time="12:01", value=5)], tdc=32,
                       tdcRecords=[dict(time="12:04", value=0)],
                       bloodPressure=[dict(time="12:03", sbp=120, dbp=80),
                                      dict(time="12:02", sbp=115, dbp=75)],
                       heartRate=[dict(time="12:05", value=68)])
        result = dict(date="20260818", times=["12:00:01"], series={})
        data, writer = exporter._one(project, {}, result, {"charts": []})
        tables = writer.keywords["tables"]
        self.assertEqual(data["glucose"], [(721/1440, 5)])
        self.assertEqual(tables["血压"], ([722/1440, 723/1440],
                                         {"收缩压": [115, 120], "舒张压": [75, 80]}))
        self.assertEqual(tables["TDC"], ([724/1440], {"TDC": [0]}))
        self.assertEqual(tables["心率"], ([725/1440], {"心率": [68]}))
        self.assertIn(("基础 TDC", 32), writer.keywords["rows"])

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
                self.assertIn("血糖", chart.SeriesCollection(2).Formula)
                self.assertIn("差分吸光度", chart.SeriesCollection(1).Formula)
                self.assertEqual(wb.sheets["实验信息"]["B3"].value, "001")
                notes = wb.sheets["实验信息"]["B11"]
                self.assertFalse(notes.api.HasFormula)
                self.assertEqual(notes.value, project["notes"])
