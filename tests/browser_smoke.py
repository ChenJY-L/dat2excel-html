"""Optional: python tests/browser_smoke.py (requires Playwright Chromium)."""
import shutil
import sys
import threading
import uuid
from pathlib import Path

from playwright.sync_api import sync_playwright
from werkzeug.serving import make_server

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from test_app import source
from app import create_app


def run():
    root = Path(__file__).resolve().parent / ("fixture-" + uuid.uuid4().hex)
    server = make_server("127.0.0.1", 0, create_app(root), threaded=True)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    try:
        with sync_playwright() as pw:
            browser = pw.chromium.launch()
            page = browser.new_page()
            page.set_default_timeout(6000)
            errors = []
            page.on("pageerror", lambda exc: errors.append(str(exc)))
            page.goto(f"http://127.0.0.1:{server.server_port}")
            def click(cmd):
                page.locator(f'[data-cmd="{cmd}"]').first.click()
            click("new")
            page.locator('[data-path="subject"]').fill("测试")
            notes = "12:00:03 开始\n12:00:06-12:02:01 加热\n备注：室温稳定"
            page.locator('[data-path="notes"]').fill(notes)
            click("next")
            page.once("dialog", lambda dialog: dialog.accept("001"))
            click("probe:0")
            page.wait_for_function("document.querySelector('#probe0').value==='001'")
            assert page.locator("#probe-options option[value='75M24']").count() == 1
            page.locator("#probe0").fill("001-A")
            page.locator('[data-path="groups.0.name"]').fill("光谱")
            page.locator('[data-upload]').set_input_files([
                {"name": name, "mimeType": "application/octet-stream", "buffer": data}
                for name, data in source().items()])
            page.get_by_text("替换整组 DAT").wait_for()
            click("ready")
            page.locator("#charts svg").first.wait_for()
            assert page.locator("#charts svg").count() == 3
            handle = page.locator(".drag").nth(1)
            handle.scroll_into_view_if_needed()
            line = handle.bounding_box()
            page.mouse.move(line["x"] + 8, line["y"] + 50)
            page.mouse.down()
            page.mouse.move(line["x"] - 45, line["y"] + 50, steps=5)
            page.mouse.up()
            page.wait_for_function("document.querySelector('[data-seg=\"0:1:target\"]').value!='12:02:10'")
            page.get_by_text("已保存", exact=True).wait_for()
            click("export")
            page.locator("#exportProgress").wait_for()
            assert page.locator('[data-cmd="export"]').is_disabled()
            page.wait_for_function("document.querySelector('#exportBar').value >= 20 || !document.querySelector('#error').hidden", timeout=60000)
            assert page.locator("#error").is_hidden(), page.locator("#error").inner_text()
            assert page.locator("#exportBar").evaluate("bar=>bar.value") < 100
            page.wait_for_function("document.querySelector('#exportBar').value===100 || !document.querySelector('#error').hidden", timeout=120000)
            assert page.locator("#error").is_hidden(), page.locator("#error").inner_text()
            page.get_by_text("全部工作簿 ZIP").wait_for()
            assert page.locator("#exportPercent").inner_text() == "100%"
            assert not page.locator('[data-cmd="export"]').is_disabled()
            page.reload()
            page.locator('[data-cmd^="open:"]').first.click()
            page.locator("#charts svg").first.wait_for()
            assert page.locator('[data-path="notes"]').input_value() == notes
            assert page.locator("#probe0").input_value() == "001-A"
            assert page.locator('[data-seg="0:1:target"]').input_value() != "12:02:10"
            assert not errors, errors
            browser.close()
            print("Browser smoke test passed")
    finally:
        server.shutdown()
        server.server_close()
        shutil.rmtree(root)


if __name__ == "__main__":
    run()
