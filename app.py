"""Data2Excel shared laboratory workspace."""
import io
import json
import os
import re
import secrets
import shutil
import sqlite3
import threading
import sys
import uuid
import zipfile
from contextlib import contextmanager
from pathlib import Path

from flask import Flask, abort, g, jsonify, request, send_file

import doppler
import engine
import lab_notes
from measurements import RECORDS, validate_records

ROOT = Path(__file__).resolve().parent
DEFAULT_PROBES = ("75M24", "75M25", "75M34", "75M22", "75M31", "75M33")
if (ROOT / ".deps").is_dir():
    sys.path.insert(0, str(ROOT / ".deps"))
import exporter


def encode(obj):
    return json.dumps(obj, ensure_ascii=False, allow_nan=False)


def check(condition, message):
    if not condition:
        raise ValueError(message)


def validate(p):
    check(isinstance(p, dict) and isinstance(p.get("groups"), list), "实验格式无效")
    check(len(p["groups"]) <= 20, "最多支持 20 个测头")
    ids = set()
    for group in p["groups"]:
        key = group["id"]
        check(re.fullmatch("[a-f0-9]{32}", key) and key not in ids, "测头标识无效")
        ids.add(key)
        for s in group["segments"]:
            engine._parse_clock(s["start"])
            engine._parse_clock(s["target"])
    validate_records(p)
    settings = p["settings"]
    if settings.get("despike"):
        engine.spike_threshold(settings)
    check(int(settings["cycle"]) >= 1 and float(settings["gap"]) > 0, "周期与分段阈值必须为正数")
    return ids


def upload_name(name, suffix):
    path = Path(name)
    check(name.lower().endswith(suffix) and len(name) <= 180
          and not re.search(r'[<>:"/\\|?*\x00-\x1f]', name)
          and not path.is_reserved() and path.name == name, "文件名称或扩展名无效")
    return name


def create_app(storage=None):
    app = Flask(__name__)
    app.config["AI_ADMIN_CODE"] = os.getenv("DATA2EXCEL_ADMIN_CODE") or secrets.token_urlsafe(12)
    app.config["MAX_CONTENT_LENGTH"] = 256 * 1024 * 1024
    root = Path(storage or os.getenv("DATA2EXCEL_HOME") or ROOT / "instance").resolve()
    root.mkdir(parents=True, exist_ok=True)
    dbfile = root / "projects.sqlite3"
    con = sqlite3.connect(dbfile)
    con.executescript("""
        CREATE TABLE IF NOT EXISTS ai_config (
          id INTEGER PRIMARY KEY CHECK(id=1), secret BLOB NOT NULL);
        CREATE TABLE IF NOT EXISTS projects (
          id TEXT PRIMARY KEY, revision INTEGER, data TEXT, exported INTEGER, stamp TEXT);
        CREATE TABLE IF NOT EXISTS probes (code TEXT PRIMARY KEY);
        CREATE TABLE IF NOT EXISTS snapshots (
          pid TEXT PRIMARY KEY REFERENCES projects(id) ON DELETE CASCADE,
          data TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS files (
          pid TEXT REFERENCES projects(id) ON DELETE CASCADE,
          kind TEXT, name TEXT, content BLOB, PRIMARY KEY(pid,kind,name));
    """)
    with con:
        con.executemany("INSERT OR IGNORE INTO probes VALUES (?)",
                        [(code,) for code in DEFAULT_PROBES])
        for (data,) in con.execute("SELECT data FROM projects"):
            for group in json.loads(data)["groups"]:
                if group.get("probe"):
                    con.execute("INSERT OR IGNORE INTO probes VALUES (?)", (group["probe"],))
    con.close()

    # Active requests only. The original POST remains authoritative for
    # success/failure; polling never reports completion before the DB commit.
    exports = {}
    export_lock = threading.Lock()

    @app.get("/api/projects/<pid>/progress/<token>")
    def progress(pid, token):
        with export_lock:
            return jsonify(exports.get((pid, token)))

    @contextmanager
    def stage():
        path = root / uuid.uuid4().hex
        path.mkdir()
        try:
            yield path
        finally:
            shutil.rmtree(path)

    @app.before_request
    def connect():
        if request.method != "GET" and request.headers.get("X-Data2Excel") != "1":
            abort(403)
        g.db = sqlite3.connect(dbfile, timeout=20)
        g.db.row_factory = sqlite3.Row
        g.db.execute("PRAGMA foreign_keys=ON")

    @app.teardown_request
    def close(_):
        if "export_key" in g:
            with export_lock:
                exports.pop(g.export_key, None)
        if "db" in g:
            g.db.close()

    @app.after_request
    def headers(response):
        response.headers["Cache-Control"] = "no-store"
        response.headers["X-Content-Type-Options"] = "nosniff"
        return response

    @app.errorhandler(Exception)
    def error(exc):
        from werkzeug.exceptions import HTTPException
        if isinstance(exc, HTTPException):
            messages = {403: "未授权操作", 404: "实验或文件不存在",
                        409: "实验已有其他修改，请复制未保存内容后刷新页面",
                        413: "上传内容超过 256 MB"}
            return jsonify(error=messages.get(exc.code, "请求无效")), exc.code
        if isinstance(exc, (ValueError, doppler.ToolError)):
            return jsonify(error=str(exc)), 400
        if isinstance(exc, (KeyError, TypeError, IndexError, AttributeError, OverflowError)):
            return jsonify(error="输入字段或模板格式不正确"), 400
        app.logger.exception("处理失败")
        return jsonify(error="处理失败，请检查服务器日志"), 500

    def read(pid, revision=None):
        row = g.db.execute("SELECT * FROM projects WHERE id=?", (pid,)).fetchone()
        if not row:
            abort(404)
        if revision is not None and row["revision"] != int(revision):
            abort(409)
        return dict(row, data=json.loads(row["data"]))

    def detail(pid):
        doc = read(pid)
        doc["files"] = {}
        for kind, name in g.db.execute("SELECT kind,name FROM files WHERE pid=? ORDER BY rowid", (pid,)):
            doc["files"].setdefault(kind, []).append(name)
        return doc

    @app.route("/api/chart-template", methods=["GET", "POST"])
    def chart_template():
        if request.method == "GET":
            return jsonify(json.loads(exporter.DEFAULT_TEMPLATE.read_text("utf-8-sig")))
        import excel_plot
        excel_plot.prepare(request.json)
        return jsonify(ok=True)

    @app.get("/")
    def index():
        return app.send_static_file("index.html")

    @app.route("/api/probes", methods=["GET", "POST"])
    def probes():
        if request.method == "POST":
            code = request.json["code"].strip()
            check(1 <= len(code) <= 28 and not re.search(r'[<>:"/\\|?*\x00-\x1f]', code)
                  and not code.endswith("."), "测头编号须为 1–28 个可用于文件名的字符")
            with g.db:
                g.db.execute("INSERT OR IGNORE INTO probes VALUES (?)", (code,))
        return jsonify([row[0] for row in g.db.execute("SELECT code FROM probes ORDER BY code")])

    def saved_secret():
        row = g.db.execute("SELECT secret FROM ai_config WHERE id=1").fetchone()
        return row[0] if row else None

    def shared_key():
        secret = saved_secret()
        if not secret:
            return os.getenv("DEEPSEEK_API_KEY", "").strip()
        try:
            import win32crypt
            return win32crypt.CryptUnprotectData(secret, None, None, None, 1)[1].decode()
        except Exception:
            raise ValueError("无法解密共享 Key，请管理员在服务器本机重新保存") from None

    def ai_status():
        local = (request.remote_addr in ("127.0.0.1", "::1") and
                 request.host.split(":")[0] in ("localhost", "127.0.0.1"))
        return dict(local=local, saved=bool(saved_secret()),
                    environment=bool(os.getenv("DEEPSEEK_API_KEY", "").strip()))

    @app.route("/api/ai-settings", methods=["GET", "POST"])
    def ai_settings():
        status = ai_status()
        if request.method == "GET":
            return jsonify(status)
        data = request.get_json()
        code = data.get("code")
        if not status["local"] or not isinstance(code, str) or not secrets.compare_digest(
                code.encode(), app.config["AI_ADMIN_CODE"].encode()):
            abort(403)
        action = data["action"]
        if action == "delete":
            with g.db:
                g.db.execute("DELETE FROM ai_config")
            return jsonify(ai_status())
        check(action in ("save", "test"), "不支持的设置操作")
        key = data.get("key", "").strip()
        if action == "test" and not key:
            key = shared_key()
        check(re.fullmatch(r"[!-~]{12,256}", key), "请填写有效的 DeepSeek API Key")
        if action == "test":
            lab_notes.test_key(key)
        else:
            try:
                import win32crypt
                secret = win32crypt.CryptProtectData(key.encode(), None, None, None, None, 1)
            except Exception:
                raise ValueError("无法加密保存，请在 Windows 安装 pywin32 或使用环境变量") from None
            with g.db:
                g.db.execute("INSERT OR REPLACE INTO ai_config VALUES (1,?)", (secret,))
        return jsonify(ai_status())

    @app.post("/api/lab-notes")
    def parse_lab_notes():
        request.max_content_length = 12 * 1024 * 1024
        data = request.json
        cloud = data.get("cloud") is True
        return jsonify(lab_notes.parse(data.get("text", ""), cloud, shared_key() if cloud else "",
                                       data.get("rows"), data.get("instruction"), data.get("image")))

    @app.get("/api/projects")
    def listing():
        docs = []
        for row in g.db.execute("SELECT * FROM projects ORDER BY rowid DESC"):
            p = json.loads(row["data"])
            docs.append(dict(id=row["id"], revision=row["revision"],
                             subject=p.get("subject"), date=p.get("date"),
                             groups=[[x.get("name"), x.get("probe")] for x in p["groups"]],
                             status="未完成" if not p.get("ready") else
                             "已导出" if row["revision"] == row["exported"] else "待导出"))
        return jsonify(docs)

    @app.post("/api/projects")
    def new():
        pid = uuid.uuid4().hex
        data = dict(subject="", groups=[], **{key: [] for key in RECORDS}, notes="", doppler={"fc": .005, "offset": 0},
                    settings=dict(auto=True, cycle=1, gap=engine.DEFAULT_GAP_SECONDS, ogtt=True))
        with g.db:
            g.db.execute("INSERT INTO projects VALUES (?,1,?,NULL,NULL)", (pid, encode(data)))
        return jsonify(detail(pid))

    @app.get("/api/projects/<pid>")
    def get(pid):
        g.db.execute("BEGIN")
        return jsonify(detail(pid))

    @app.delete("/api/projects/<pid>")
    def delete(pid):
        data = request.get_json(silent=True)
        check(isinstance(data, dict) and data.get("confirmed") is True, "请先确认删除实验")
        check(type(data.get("revision")) is int, "请刷新实验列表后重新确认删除")
        with g.db:
            g.db.execute("BEGIN IMMEDIATE")
            read(pid, data["revision"])
            g.db.execute("DELETE FROM projects WHERE id=?", (pid,))
        return jsonify(ok=True)

    @app.put("/api/projects/<pid>")
    def save(pid):
        p = json.loads(request.form["data"])
        ids = validate(p)
        with g.db:
            g.db.execute("BEGIN IMMEDIATE")
            old = read(pid, request.form["revision"])
            remove = {x["id"] for x in old["data"]["groups"]} - ids
            if request.form.get("clear") == "doppler":
                remove.add("doppler")
            for key in remove | set(request.files):
                check(key in ids | remove | {"doppler"}, "上传目标无效")
                g.db.execute("DELETE FROM files WHERE pid=? AND kind=?", (pid, key))
            for key in request.files:
                files = request.files.getlist(key)
                is_txt = key == "doppler"
                check(not is_txt or len(files) == 1, "仅支持一份多普勒 TXT")
                seen = set()
                with stage() as folder:
                    for f in files:
                        name = upload_name(f.filename, ".txt" if is_txt else ".dat")
                        check(name.casefold() not in seen, "同组文件名重复")
                        seen.add(name.casefold())
                        content = f.read()
                        (folder / name).write_bytes(content)
                        g.db.execute("INSERT INTO files VALUES (?,?,?,?)", (pid, key, name, content))
                    if is_txt:
                        doppler.parse_doppler_txt(folder / name)
                    else:
                        result = engine.compute(folder, p["settings"], [])
                        group = next(x for x in p["groups"] if x["id"] == key)
                        group.update(segments=[], date=result["date"],
                                     span=[result["times"][0], result["times"][-1]])
            dates = {x["date"] for x in p["groups"] if x.get("date")}
            check(len(dates) <= 1, "各测头实验日期不一致，请分开建实验")
            p["date"] = next(iter(dates), "")
            g.db.execute("UPDATE projects SET data=?,revision=revision+1 WHERE id=?", (encode(p), pid))
            response = detail(pid)
        return jsonify(response)

    @app.post("/api/preview-events")
    def preview_events():
        from excel_plot import _parse_notes
        notes = request.json["notes"]
        events, _ = _parse_notes(notes, [float(request.json[k])/86400 for k in ("start", "end")])
        heights, _ = lab_notes.split_heights(notes)
        return jsonify(events=[[round(a*86400), round(b*86400), text] for a, b, text in events],
                       heights=heights)

    @app.post("/api/projects/<pid>/<action>")
    def process(pid, action):
        if action not in ("preview", "export"):
            abort(404)
        rev = int(request.json["revision"])
        token = request.json.get("token") if action == "export" else None
        if token:
            check(re.fullmatch("[a-f0-9]{32}", token), "导出任务编号无效")
            with export_lock:
                if (pid, token) in exports:
                    raise ValueError("导出任务已在运行")
                g.export_key = (pid, token)
                exports[g.export_key] = dict(percent=2, label="正在读取实验文件")

        def report(percent, label):
            if token:
                with export_lock:
                    exports[g.export_key] = dict(percent=int(percent), label=label)

        with stage() as folder:
            with g.db:
                g.db.execute("BEGIN")
                p = read(pid, rev)["data"]
                check(p["groups"], "请先添加测头")
                for key, name, content in g.db.execute(
                        "SELECT kind,name,content FROM files WHERE pid=? AND kind!='results'", (pid,)):
                    (folder / key).mkdir(exist_ok=True)
                    (folder / key / name).write_bytes(content)
            results = []
            count = len(p["groups"])
            for i, group in enumerate(p["groups"]):
                report(4 + 10*i/count, f"计算测头 {i+1}/{count} 的吸光度")
                source = folder / group["id"]
                check(source.exists(), "请为每个测头上传 DAT")
                results.append(engine.compute(source, p["settings"], group["segments"]))
            check(len({x["date"] for x in results}) == 1, "实验日期不一致")
            if action == "preview":
                pair = request.json.get("pair", "35")
                check(pair in ("12", "13", "14", "15", "23", "24", "25", "34", "35", "45"), "无效环对")
                keys = [f"Diff{pair} {w}" for w in ("1050", "1550")]

                def curves(values):
                    a, b = (values[k] for k in keys)
                    return [a, b, [y-x if x is not None and y is not None else None for x, y in zip(a, b)]]

                return jsonify([dict(times=r["times"], seconds=r["time_seconds"], segments=r["segments"],
                                     pair=pair, filtered=bool(p["settings"].get("despike")), spikes=r["spikes"], tc1=r["series"]["TC1"],
                                     series=curves(r["series"]), raw=curves(r["raw"]))
                                for r in results])
            for group, result in zip(p["groups"], results):
                group["segments"] = result["segments"]
            validate_records(p, exporting=True)
            if (folder / "doppler").exists():
                report(14, "正在处理多普勒数据")
                doppler.attach(next((folder / "doppler").iterdir()), p["doppler"], results)
            out = folder / "results"
            report(16, "正在解析绘图模板")
            names = exporter.export(p, results, out, progress=report)
            report(98, "正在保存导出结果")
            with g.db:
                g.db.execute("BEGIN IMMEDIATE")
                current = read(pid)
                if (current["exported"] or 0) > rev:
                    abort(409)
                g.db.execute("DELETE FROM files WHERE pid=? AND kind='results'", (pid,))
                for name in names:
                    g.db.execute("INSERT INTO files VALUES (?,'results',?,?)", (pid, name, (out / name).read_bytes()))
                g.db.execute("INSERT OR REPLACE INTO snapshots VALUES (?,?)", (pid, encode(p)))
                g.db.execute("UPDATE projects SET exported=?,stamp=datetime('now','localtime') WHERE id=?", (rev, pid))
                response = detail(pid)
            return jsonify(response)

    @app.get("/api/projects/<pid>/download/<kind>")
    def download(pid, kind):
        g.db.execute("BEGIN")
        p = read(pid)["data"]
        if kind == "file":
            name = request.args["name"]
            item = g.db.execute("SELECT content FROM files WHERE pid=? AND kind='results' AND name=?",
                                (pid, name)).fetchone()
            if not item:
                abort(404)
            buf = io.BytesIO(item[0])
        elif kind in ("raw", "results"):
            buf = io.BytesIO()
            name = ("原始数据" if kind == "raw" else "实验结果") + ".zip"
            prefixes = {x["id"]: f"测头{i+1}/" for i, x in enumerate(p["groups"])}
            with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
                for key, filename, data in g.db.execute("SELECT kind,name,content FROM files WHERE pid=?", (pid,)):
                    if (key == "results") == (kind == "results"):
                        entry = zipfile.ZipInfo(prefixes.get(key, "") + filename)
                        z.writestr(entry, data, compress_type=zipfile.ZIP_DEFLATED)
                if not z.namelist():
                    abort(404)
            buf.seek(0)
        else:
            abort(404)
        return send_file(buf, as_attachment=True, download_name=name)

    return app


if __name__ == "__main__":
    server = create_app()
    if not os.getenv("DATA2EXCEL_ADMIN_CODE"):
        print("AI 设置管理码（仅供管理员）:", server.config["AI_ADMIN_CODE"])
    server.run(host="127.0.0.1", port=5000)
