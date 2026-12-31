import io
import json
import shutil
import unittest
import uuid
import zipfile
from pathlib import Path
from unittest.mock import patch

from test_exporter import desktop, inspect_book

from app import create_app

HEADERS = {"X-Data2Excel": "1"}
KEY = "a" * 32


def source(shift=0):
    files = {}
    times = [43200 + shift + x for x in (0, 10, 120, 130)]
    for ring in range(1, 6):
        rows = [f"{ring + n}\t{ring + n + 1}\t{t / 86400}" for n, t in enumerate(times) for _ in range(6)]
        files[f"20260503-OP1(校准后)-{ring}环.dat"] = "\n".join(rows).encode()
    files["温度.dat"] = "时间\tTC1实际温度\n0.5\t30\n0.51\t36\n".encode("gb18030")
    return files


def upload(files):
    return [(io.BytesIO(value), name) for name, value in files.items()]


class WebTests(unittest.TestCase):
    def test_preview_events_across_midnight(self):
        data = dict(start=86300, end=86500, notes="23:59-00:01 加热\n00:00:02 结束\n备注：室温\n00:01: 7")
        response = self.client.post("/api/preview-events", json=data, headers=HEADERS)
        self.assertEqual(response.json["events"], [[86340, 86460, "加热"], [86402, 86402, "结束"]])
        self.assertEqual(response.json["heights"], [{"time": "00:01", "value": 7}])

    def test_chart_template(self):
        url = "/api/chart-template"
        cfg = self.client.get(url).get_json()
        for source in ("WeightedDiff", "WeightedDiff1609"):
            chart = next(c for c in cfg["charts"] if c["source"] == source)
            chart.update(pair="45", coefficients=[.5, 2])
            self.assertEqual(self.client.post(url, headers=HEADERS, json=cfg).status_code, 200)
            chart["coefficients"] = [1, 1]
            self.assertEqual(self.client.post(url, headers=HEADERS, json=cfg).status_code, 400)
            chart["coefficients"] = [1]
        del cfg["template_type"]
        self.assertEqual(self.client.post(url, headers=HEADERS, json=cfg).status_code, 400)

    def setUp(self):
        self.root = Path.cwd() / "tests" / ("fixture-" + uuid.uuid4().hex)
        self.client = create_app(self.root).test_client()
        self.addCleanup(shutil.rmtree, self.root)
        self.doc = self.client.post("/api/projects", headers=HEADERS).json
        self.url = "/api/projects/" + self.doc["id"]
        self.p = self.doc["data"]
        self.p.update(subject="测试", notes="第一行\n第二行", ready=True,
                      groups=[dict(id=KEY, name="A", segments=[], legend="一")])

    def save(self, status=200, **files):
        data = dict(data=json.dumps(self.p), revision=self.doc["revision"], **files)
        r = self.client.put(self.url, data=data, headers=HEADERS)
        self.assertEqual(r.status_code, status, r.json)
        if status == 200:
            self.doc, self.p = r.json, r.json["data"]

    def process(self, action, status=200):
        r = self.client.post(self.url + "/" + action, headers=HEADERS, json={"revision": self.doc["revision"]})
        self.assertEqual(r.status_code, status, r.json)
        return r.json

    def fetch(self, key):
        r = self.client.get(self.url + "/download/" + key)
        self.assertEqual(r.status_code, 200)
        return r.data

    def test_live_progress_is_scoped_and_removed_after_failure(self):
        self.save(**{KEY: upload(source())})
        token = uuid.uuid4().hex
        endpoint = self.url + "/progress/" + token
        observer = self.client.application.test_client()

        def read_progress(url):
            # 模拟独立请求，避免嵌套调用覆盖导出请求的 g.db。
            with observer.application.app_context():
                return observer.get(url).json

        def fail(project, results, out, progress):
            progress(45, "已绘制 8/24 张图")
            self.assertEqual(read_progress(endpoint),
                             {"percent": 45, "label": "已绘制 8/24 张图"})
            self.assertIsNone(read_progress(endpoint + "0"))
            raise ValueError("导出失败")

        with patch("app.exporter.export", side_effect=fail):
            response = self.client.post(self.url + "/export", headers=HEADERS,
                                        json={"revision": self.doc["revision"], "token": token})
        self.assertEqual(response.status_code, 400)
        self.assertEqual(response.json["error"], "导出失败")
        self.assertIsNone(observer.get(endpoint).json)

    def test_measurement_drafts_and_validation(self):
        self.p.update(glucose=[dict(time="12:00", value=4.7)],
                      tdcRecords=[dict(time="12:01", value=0)],
                      bloodPressure=[dict(time="12:02", sbp=120, dbp="")],
                      coreTemperature=[dict(time="12:00", value=36.5), dict(time="12:30", value=36.7)],
                      heartRate=[dict(time="12:03", value=68)])
        self.save(**{KEY: upload(source())})
        self.assertEqual(self.client.get(self.url).json["data"]["heartRate"], self.p["heartRate"])
        self.assertEqual(self.client.get(self.url).json["data"]["coreTemperature"], self.p["coreTemperature"])
        self.assertIn("舒张压", str(self.process("export", 400)))
        self.p["bloodPressure"][0]["dbp"] = 80
        self.p["heartRate"][0]["time"] = "24:01"
        self.save(400)
        self.p["heartRate"][0]["time"] = "12:03"
        self.p["tdcRecords"][0]["value"] = "NaN"
        self.save(400)

    @desktop
    def test_snapshot_and_restart(self):
        self.p["template"] = {"charts": [{"source": "Diff35"}]}
        second = "b" * 32
        self.p["groups"].append(dict(id=second, name="B", segments=[], legend="二"))
        self.p["glucose"] = [{"time": "12:00:03", "value": 4.7}]
        self.save(**{KEY: upload(source()), second: upload(source(3))})
        preview = self.process("preview")
        for i, g in enumerate(self.p["groups"]):
            g["segments"] = preview[i]["segments"]
            g["segments"][1]["target"] = "12:02:06"
        self.save()
        edited = self.process("preview")
        self.assertEqual([r["segments"][1]["cycle"] for r in edited], [4, 3])
        self.assertEqual(edited[1]["series"][0][:2], preview[1]["series"][0][:2])
        self.assertEqual(edited[1]["series"][0][2], 0)
        resp = self.process("export")
        self.assertEqual(len(resp["files"]["results"]), 3)
        self.client = create_app(self.root).test_client()
        self.assertEqual(self.client.get(self.url).json["data"], self.p)
        raw = zipfile.ZipFile(io.BytesIO(self.fetch("raw")))
        for name, data in source().items():
            self.assertEqual(raw.read("测头1/" + name), data)
        self.p["subject"] = "修改后"
        self.save()
        self.process("export")
        data = self.fetch("results")
        zipdata = zipfile.ZipFile(io.BytesIO(data))
        self.assertEqual(len(zipdata.namelist()), 3)
        for name in zipdata.namelist():
            self.assertEqual(zipdata.read(name), self.fetch("file?name=" + name))
        path = self.root / "sync.xlsx"
        path.write_bytes(zipdata.read("同步性分析.xlsx"))
        with inspect_book(path) as wb:
            self.assertEqual(len(wb.sheets[0].charts), 2)
            self.assertAlmostEqual(wb.sheets[0]["H6"].value, edited[1]["series"][2][3])
        self.p["template"] = {"charts": "invalid"}
        self.save()
        self.process("export", 400)
        self.assertEqual(data, self.fetch("results"))

    def test_rollback_conflict_and_delete(self):
        self.save(**{KEY: upload(source())})
        bad = source()
        del bad["20260503-OP1(校准后)-5环.dat"]
        self.save(400, **{KEY: upload(bad)})
        self.process("preview")
        self.doc["revision"] -= 1
        self.save(409)
        revision = self.client.get("/api/projects").json[0]["revision"]
        for flag in (False, None, "true", 1):
            r = self.client.delete(self.url, json={"confirmed": flag, "revision": revision}, headers=HEADERS)
            self.assertEqual(r.status_code, 400)
        stale = {"confirmed": True, "revision": revision-1}
        self.assertEqual(self.client.delete(self.url, json=stale, headers=HEADERS).status_code, 409)
        self.assertEqual(self.client.get(self.url).status_code, 200)
        confirmed = {"confirmed": True, "revision": revision}
        self.assertEqual(self.client.delete(self.url, json=confirmed).status_code, 403)
        self.assertEqual(self.client.delete(self.url, json=confirmed, headers=HEADERS).status_code, 200)
        self.assertEqual(self.client.get(self.url).status_code, 404)
        self.assertEqual(self.client.get(self.url + "/download/raw").status_code, 404)

    def test_shared_probe_codes(self):
        for code in ["001", " 001 ", "OP2"]:
            response = self.client.post("/api/probes", json={"code": code}, headers=HEADERS)
            self.assertEqual(response.status_code, 200)
        self.assertEqual(self.client.post("/api/probes", json={"code": "a/b"},
                                          headers=HEADERS).status_code, 400)
        self.p["groups"][0]["probe"] = "旧测头"
        self.save()
        client = create_app(self.root).test_client()
        self.assertCountEqual(client.get("/api/probes").json,
                              ["001", "OP2", "旧测头", "75M24", "75M25", "75M34",
                               "75M22", "75M31", "75M33"])

    @desktop
    def test_doppler(self):
        self.p["template"] = {"charts": [{"source": "Diff35"}]}
        txt = b"Elapsed Time\tFlux\n00:00:00\t1\n00:00:10\t3\n00:00:20\t5\n"
        self.save(**{KEY: upload(source()), "doppler": upload({"test.txt": txt})})
        self.assertIn("起点", self.process("export", 400)["error"])
        self.p["doppler"].update(start="2026-05-03 12:00:00", raw=True)
        self.save()
        name = self.process("export")["files"]["results"][0]
        path = self.root / "doppler.xlsx"
        path.write_bytes(self.fetch("file?name=" + name))
        with inspect_book(path) as wb:
            self.assertAlmostEqual(wb.sheets["多普勒"]["C3"].value, 3)
            self.assertIsNone(wb.sheets["多普勒"]["B4"].value)
