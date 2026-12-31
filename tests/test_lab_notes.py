import io
import sys
import json
import shutil
import uuid
from pathlib import Path
import unittest
from unittest.mock import patch

import app
import lab_notes


class LabNotesTests(unittest.TestCase):
    @patch.dict("os.environ", DEEPSEEK_API_KEY="fake")
    @patch("lab_notes.urlopen")
    def test_image_draft_and_revision(self, send):
        folder = Path(__file__).parent / ('fixture-' + uuid.uuid4().hex)
        self.addCleanup(shutil.rmtree, folder)
        client = app.create_app(folder).test_client()
        image = ("data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwC"
                 "AAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=")
        def post(**body):
            return client.post("/api/lab-notes", headers={"X-Data2Excel":"1"}, json=body)
        for bad in ["https://example.org/photo", "data:image/png;base64,AAAA", image+"!"]:
            self.assertEqual(post(cloud=True, image=bad).status_code, 400)
        self.assertEqual(post(cloud=False, text="09:30 心率72", image=image).status_code, 400)
        send.assert_not_called()
        rows = [["09:30","心率","72"]]
        for extra in [{}, {"text":"记录","rows":rows,"instruction":"保留心率"}]:
            response = dict(choices=[dict(message=dict(content=json.dumps(dict(rows=rows))))])
            send.return_value = io.BytesIO(json.dumps(response).encode())
            self.assertEqual(post(cloud=True, image=image, **extra).json["rows"], rows)
            messages = json.loads(send.call_args.args[0].data)["messages"]
            self.assertEqual(messages[1]["content"][1], {"type":"image_url","image_url":{"url":image}})
            if extra:
                self.assertIn("记录", messages[1]["content"][0]["text"])
                self.assertEqual(messages[-1]["content"], extra["instruction"])

    @patch("lab_notes.urlopen")
    def test_section_log(self, send):
        source = """TDC
8:05    31.3，31.2，31.3

血压：
09:00    120，80，70
09:30（饭后30）   121，81，71
腋下温度
8:05 36.6

09:00    吃面包
血糖
09:32 6.1
10:01 6.2"""
        result = lab_notes.parse(source)
        send.assert_not_called()
        records = result["records"]
        self.assertEqual(records["tdcRecords"], [dict(time="08:05", value=31.3)])
        self.assertEqual(records["bloodPressure"][1], dict(time="09:30", sbp=121, dbp=81))
        self.assertEqual(records["heartRate"][0], dict(time="09:00", value=70))
        self.assertEqual(records["coreTemperature"], [dict(time="08:05", value=36.6)])
        self.assertEqual(len(records["glucose"]), 2)
        self.assertEqual(result["events"], ["09:00 吃面包"])
        self.assertIn("09:30 （饭后30）", result["notes"])
        self.assertIn("08:05 TDC：31.3，31.2，31.3（均值31.3）", result["notes"])

    @unittest.skipUnless(sys.platform == "win32", "Windows DPAPI")
    @patch.dict("os.environ", DEEPSEEK_API_KEY="fallback-key-123")
    @patch("lab_notes.urlopen")
    def test_shared_settings(self, send):
        folder = Path(__file__).parent / ("fixture-" + uuid.uuid4().hex)
        self.addCleanup(shutil.rmtree, folder)
        server = app.create_app(folder)
        client = server.test_client()
        path = "/api/ai-settings"
        code = server.config["AI_ADMIN_CODE"]
        headers = {"X-Data2Excel": "1"}
        remote = {"REMOTE_ADDR": "192.168.1.20"}
        key = "sk-example-not-real"
        data = dict(action="save", code=code, key=key)
        self.assertFalse(client.get(path, environ_overrides=remote).json["local"])
        self.assertEqual(client.post(path, headers=headers, json=data, environ_overrides=remote).status_code, 403)
        self.assertEqual(client.post(path, headers=headers, json=dict(data, code="wrong")).status_code, 403)
        result = client.post(path, headers=headers, json=data)
        self.assertTrue(result.json["saved"], result.json)
        self.assertNotIn(key.encode(), result.data)
        self.assertNotIn(key.encode(), (folder / "projects.sqlite3").read_bytes())
        server = app.create_app(folder)
        client = server.test_client()
        data = dict(action="test", code=server.config["AI_ADMIN_CODE"])
        send.return_value = io.BytesIO(b'{"data":[{}]}')
        self.assertEqual(client.post(path, headers=headers, json=data).status_code, 200)
        self.assertEqual(send.call_args.args[0].get_header("Authorization"), "Bearer " + key)
        send.return_value = io.BytesIO(json.dumps({"choices":[{"message":{"content":'{"rows":[["","备注","HR 72"]]}'}}]}).encode())
        result = client.post("/api/lab-notes", headers=headers, environ_overrides=remote,
                             json={"cloud": True, "text": "HR 72"})
        self.assertEqual(result.json["rows"], [["","备注","HR 72"]])
        self.assertEqual(send.call_args.args[0].get_header("Authorization"), "Bearer " + key)
        result = client.post(path, headers=headers, json=dict(data, action="delete"))
        self.assertFalse(result.json["saved"])
        self.assertTrue(result.json["environment"])

    def test_shared(self):
        result = lab_notes.parse("受试者：S01，血压：120/80，125/82，心率：72\n"
                                 "左前臂TDC：32.5，33.1，32.8\n右前臂TDC：35.2，35.6，35.1\n"
                                 "腋温：36.5\n体感：舒适\n特殊情况：出汗\n室温25℃")
        self.assertEqual(result["fields"], dict(subject="S01", feltTemperature="舒适", specialNotes="出汗"))
        self.assertEqual(result["notes"], ["室温25℃", "血压：120/80、125/82 mmHg（均值122.5/81.0）",
                                           "心率：72 bpm", "左前臂TDC：32.5、33.1、32.8（均值32.8）",
                                           "右前臂TDC：35.2、35.6、35.1（均值35.3）", "腋下核心温度：36.5 ℃"])
        self.assertFalse(any(result["records"].values()))

    def test_time(self):
        result = lab_notes.parse("9:01 BP 120 80\n09:02 HR 72\n09:03 血糖5.6\n09:04 腋温36.5\n09:05 TDC 32\n25:00 血糖5.5\n09:06: 7")
        self.assertEqual(result["records"]["heartHeight"], [dict(time="09:06", value=7)])
        self.assertEqual(result["notes"], ["25:00 血糖5.5"])
        self.assertTrue(all(result["records"].values()))
        self.assertEqual(result["records"]["bloodPressure"], [dict(time="09:01", sbp=120, dbp=80)])

    def test_height_section(self):
        points, rest = lab_notes.split_heights("血糖值：\n13:00: 5.6\n相对心脏高度：\n13:00: 7\n14:00：-8.5cm")
        self.assertEqual(rest, "血糖值：\n13:00: 5.6")
        self.assertEqual(points, [dict(time="13:00", value=7), dict(time="14:00", value=-8.5)])

    @patch.dict("os.environ", DEEPSEEK_API_KEY="fake")
    @patch("lab_notes.urlopen")
    def test_api(self, send):
        folder = Path(__file__).parent / ('fixture-' + uuid.uuid4().hex)
        self.addCleanup(shutil.rmtree, folder)
        client = app.create_app(folder).test_client()

        def post(cloud):
            return client.post("/api/lab-notes", headers={"X-Data2Excel": "1"},
                               json={"text": "脉搏72", "cloud": cloud})

        self.assertEqual(post(False).json["notes"], ["脉搏72"])
        send.assert_not_called()
        source = "血压：\n09:30 120 80 72"
        body = dict(text=source, cloud=True)
        for time, n in [("09:30",72), ("09:35",73), ("09:35",74)]:
            rows = [[time,"心率",str(n)]]
            content = json.dumps(dict(rows=rows))
            response = dict(choices=[dict(message=dict(content=content))])
            send.return_value = io.BytesIO(json.dumps(response).encode())
            result = client.post("/api/lab-notes", headers={"X-Data2Excel":"1"}, json=body)
            self.assertEqual(result.json["rows"], rows)
            messages = json.loads(send.call_args.args[0].data)["messages"]
            self.assertIn(source, messages[1]["content"])
            if "rows" in body:
                self.assertEqual(json.loads(messages[2]["content"])["rows"], body["rows"])
                self.assertEqual(messages[3]["content"], body["instruction"])
            body.update(rows=rows, instruction=f"改为09:35 心率{n+1}")
