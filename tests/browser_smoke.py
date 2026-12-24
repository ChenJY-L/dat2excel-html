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
            assert page.locator("#uploadBar").evaluate("bar=>bar.value") == 100
            assert page.locator("#uploadLabel").text_content() == "DAT 已核对并保存"
            requests = []
            page.on("request", lambda req: requests.append(req.url) if req.url.endswith("/preview") else None)
            click("ready")
            page.locator("#charts svg").first.wait_for()
            assert page.locator("#charts svg").count() == 3
            boxes = page.locator("#charts .baseline-box")
            anchors = page.locator("#charts .drag")
            auto = page.locator('[data-path="settings.auto"]')
            assert auto.is_checked() and page.locator('[data-path="settings.gap"]').input_value() == "10"
            assert boxes.count() == anchors.count() == 6
            page.get_by_text("处理与模板", exact=True).click()
            auto.uncheck()
            boxes.first.wait_for(state="detached")
            assert anchors.count() == 3
            auto.check()
            boxes.nth(5).wait_for()
            def drag_left(node, offset, distance):
                node.scroll_into_view_if_needed()
                rect = node.bounding_box()
                x, y = rect["x"] + rect["width"]/2, rect["y"] + offset
                page.mouse.move(x, y)
                page.mouse.down()
                page.mouse.move(x - distance, y, steps=5)
                page.mouse.up()
            drag_left(anchors.nth(1), 50, 250)
            page.locator(".drag").filter(has_text="第 3 周期").first.wait_for()
            page.wait_for_function("document.querySelector('[data-seg=\"0:1:target\"]').value==='12:02:00'")
            assert page.locator('[data-seg="0:0:target"]').input_value() == "12:00:10"
            divider = page.locator(".boundary").first
            drag_left(divider, divider.bounding_box()["height"]-10, 90)
            page.wait_for_function("document.querySelector('.boundary title').textContent.includes('12:01:')")
            page.wait_for_function("document.querySelector('[data-seg=\"0:1:start\"]').value<'12:02:00'")
            click("cut:0:1")
            boxes.first.wait_for(state="detached")
            handle = page.locator(".drag").first
            handle.scroll_into_view_if_needed()
            assert not boxes.count()
            drag_left(handle, 50, 65)
            page.locator(".drag").filter(has_text="第 1 周期").first.wait_for()
            page.wait_for_function("document.querySelector('[data-seg=\"0:0:target\"]').value!='12:00:10'")
            page.once("dialog", lambda dialog: dialog.accept("12:02:00"))
            click("split")
            boxes.nth(5).wait_for()
            assert boxes.count() == anchors.count() == 6
            a, b = [boxes.nth(i).locator("rect").evaluate("r=>[r.getBBox().x,r.getBBox().width]") for i in range(2)]
            assert abs(a[0] + a[1] - b[0]) < 0.01
            boxes.nth(1).click()
            assert page.locator('[data-seg="0:1:target"]:focus').count() == 1
            page.get_by_text("已保存", exact=True).wait_for()
            assert len(requests) == 1, requests
            cached = page.evaluate("preview")
            with page.expect_response(lambda response: response.url.endswith("/preview")) as response:
                click("refresh")
            assert cached == response.value.json()
            print("Preview requests: 1 initial, 0 during edits; cached result matches server")
            if "--preview-only" in sys.argv:
                page.locator(".eventMark").first.wait_for()
                assert page.locator(".eventMark").count() == 6
                click("gridPaste")
                page.locator("#gridPaste").evaluate("""(el, text)=>{
                    const clipboardData=new DataTransfer();
                    clipboardData.setData("text/plain",text);
                    el.dispatchEvent(new ClipboardEvent("paste",{clipboardData,bubbles:true}));
                }""", "时间\t血糖\tTDC\t收缩压\t舒张压\t腋下核心温度\t心率\n"
                      "12:02\t6\t0\t120\t80\t36.5\t70\n12:00\t5\n12:00\t\t32")
                assert page.locator("#gridBody tr").count() == 2
                assert page.evaluate("p.tdcRecords.map(v=>v.value)") == [32, 0]
                assert page.evaluate("p.bloodPressure[0].dbp") == 80
                click("gridAdd")
                page.locator('[data-cell="2:1"]').fill("5.8")
                assert page.evaluate("p.glucose.at(-1).time") == "12:17"
                click("gridDrop:2")
                page.locator("#showAux").check()
                assert page.locator("#charts svg").count() == 4
                page.locator("#charts svg").first.hover()
                page.locator("#cursorInfo").wait_for()
                page.once("dialog", lambda dialog: dialog.accept("调整姿势"))
                page.locator("#charts svg").last.dblclick()
                page.locator(".eventList").get_by_text("调整姿势").wait_for()
                page.locator("#heightEditor summary").click()
                click("point:heartHeight")
                page.locator('[data-path="heartHeight.0.value"]').fill("7")
                page.locator('[data-path="heartHeight.0.value"]').blur()
                page.locator(".chart h3").filter(has_text="相对心脏高度").wait_for()
                click("zoomIn")
                click("zoomReset")
                page.locator("#pair").select_option("24")
                page.locator(".chart h3").filter(has_text="Diff24 1050").wait_for()
                page.locator('[data-path="settings.despike"]').check()
                page.locator(".spikeLog").wait_for()
                page.locator('[data-path="settings.despike"]').uncheck()
                page.locator(".spikeLog").wait_for(state="detached")
                page.get_by_text("已保存", exact=True).wait_for()
                page.reload()
                page.locator('[data-cmd^="open:"]').first.click()
                page.locator("#gridBody tr").first.wait_for()
                assert page.locator('[data-cell="1:6"]').input_value() == "70"
                assert not errors, errors
                browser.close()
                print("Baseline preview smoke test passed")
                return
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
