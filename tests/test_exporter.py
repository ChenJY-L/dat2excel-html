from contextlib import contextmanager
from uuid import uuid4
import unittest
from pathlib import Path
from zipfile import ZipFile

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


class ExporterTests(unittest.TestCase):
    def test_complete_default_and_synchronization(self):
        group = {"name": "../实验", "probe": "OP1", "site": "手", "fix": "胶带",
                 "legend": "=1+1"}
        project = {"subject": "T1", "groups": [group, group],
                   "notes": "=1+1\n第二行",
                   "glucose": [{"time": "08:00:25", "value": 6}, {"time": "08:00:03", "value": 5}]}
        series = {"Ring1 1050": [0, 1, 2], "Diff35 1050": [0, 1, 2],
                  "Diff35 1550": [0, 3, 4], "Diff35 1550-1050": [0, 2, 2],
                  "Diff35 1219": [0, 0, 1], "TC1": [26, 27, 28]}
        result = {"date": "20260818", "times": ["08:00:00", "08:00:10", "08:00:20"],
                  "series": series, "raw": series, "temperature": {"TC1实际温度": series["TC1"]}}
        short = {**result, "times": result["times"][:2],
                 "series": {k: v[:2] for k, v in series.items()}}
        with _staging() as tmp:
            folder = Path(tmp)
            names = exporter.export(project, [result, short], folder)
            self.assertEqual(len(set(names)), 3)
            self.assertNotIn("/", names[0])
            self.assertEqual(names[-1], "同步性分析.xlsx")
            with ZipFile(folder/names[0]) as xlsx:
                self.assertIsNone(xlsx.testzip())
                wb = xlsx.read("xl/workbook.xml").decode()
                self.assertIn('name="实验信息"', wb)
                strings = xlsx.read("xl/sharedStrings.xml").decode().replace("\r\n", "\n")
                self.assertIn("=1+1\n第二行", strings)
                charts = [xlsx.read(name).decode() for name in xlsx.namelist()
                          if name.startswith("xl/charts/chart")]
                self.assertTrue(charts)
                self.assertTrue(any("1550-1050" in chart for chart in charts))
            with ZipFile(folder/names[-1]) as xlsx:
                xml = xlsx.read("xl/charts/chart1.xml").decode()
                self.assertIn("$A$3:$A$5", xml)
                self.assertIn("$F$3:$F$4", xml)

    def test_uploaded_template(self):
        project = {"groups": [{}], "template": {"charts": [
            {"source": "Diff35 1050", "title": "自定义图", "secondary_axis": {
                "enabled": True, "source": "glucose"}}]},
            "glucose": [{"time": "08:03:00", "value": 7}]}
        result = {"date": "20260818", "times": ["08:00:00"], "series": {"Diff35 1050": [0]}}
        with _staging() as tmp:
            names = exporter.export(project, [result], Path(tmp))
            with ZipFile(Path(tmp)/names[0]) as xlsx:
                chart = xlsx.read("xl/charts/chart1.xml").decode()
                self.assertIn("自定义图", chart)
                self.assertIn("血糖!$A$2", chart)
                self.assertIn("差分吸光度!$B$2", chart)


if __name__ == "__main__":
    unittest.main()



