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
