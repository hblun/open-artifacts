"""Author-only browser tests. Supply a reviewed local D3 v7 bundle (test only)."""
import argparse
import html
import json
from pathlib import Path
from playwright.sync_api import sync_playwright, expect
from export import compile_artifact
from test_export import FIXTURE, URL, binding

def test_browser(d3_path, executable):
    d3=d3_path.read_text()
    assert "version" in d3 and len(d3)>100000
    with sync_playwright() as p:
        browser=p.chromium.launch(executable_path=executable)
        page=browser.new_page()
        errors=[]; requests=[]
        page.on("pageerror",lambda e:errors.append(str(e)))
        page.on("request",lambda r:requests.append(r.url))
        def open_frame(document, data=None, managed=True):
            # Mock only the host capabilities: injected results and optionally managed D3.
            scripts=""
            if data is not None:
                scripts+="<script>window.__LD_RESULTS__="+json.dumps(data).replace("<","\\u003c")+";</script>"
            if managed:
                scripts+="<script>"+d3+"</script>"
            document=document.replace('<div id="oa-sp-status"',scripts+'<div id="oa-sp-status"',1)
            page.set_content('<script>window.messages=[];addEventListener("message",e=>messages.push(e.data));</script><iframe id="artifact" sandbox="allow-scripts" style="width:100%;height:800px" srcdoc="'+html.escape(document,quote=True)+'"></iframe>')
            return page.frame_locator("#artifact")
        document=compile_artifact(FIXTURE)
        f=open_frame(document)
        expect(f.locator('[data-draw="total"]')).to_have_text("1200")
        f.get_by_role("tab",name="Counts").click()
        expect(f.locator('[data-draw="bars"] rect')).to_have_count(4)
        expect(f.locator('[data-draw="cells"] tr')).to_have_count(4)
        assert f.locator("#breakdown").is_visible()
        assert not f.locator("#report").is_visible()
        f.get_by_role("tab",name="Report").click()
        expect(f.locator('[data-draw="total"]')).to_have_text("1200")
        print("PASS upstream dashboard: real D3, totals, tabs and table")
        f=open_frame(document,managed=False)
        expect(f.locator("#oa-sp-status")).to_contain_text("Managed D3 is unavailable")
        expect(f.locator("#oa-sp-fallback tbody tr")).to_have_count(4)
        assert not f.locator("#dash-root").is_visible()
        print("PASS offline native fallback")
        live=compile_artifact(FIXTURE,binding())
        assert "Hawthorn,260" not in live
        # Include a malicious-looking string (not executable) and quoted comma/newline.
        content='bridge,bikes\n"North, bank",42\n"<img src=x onerror=alert(1)>",18\n"South\nBank",5'
        f=open_frame(live,{URL:{"format":"csv","content":content}})
        expect(f.locator('[data-draw="total"]')).to_have_text("65")
        f.get_by_role("tab",name="Counts").click()
        expect(f.locator('[data-draw="cells"] tr')).to_have_count(3)
        expect(f.locator('[data-draw="cells"]')).to_contain_text("<img src=x onerror=alert(1)>")
        expect(f.locator('[data-draw="cells"] img')).to_have_count(0)
        f.get_by_role("button",name="Refresh saved source").click()
        page.wait_for_function("messages.some(m => m.type === 'ka-html-viewer-refresh')")
        print("PASS live CSV data, safe text, refresh message")
        # A new frame simulates the host reloading from the saved source.
        f=open_frame(live,{URL:{"format":"csv","content":"bridge,bikes\nNew,99"}})
        expect(f.locator('[data-draw="total"]')).to_have_text("99")
        print("PASS refresh changes data without editing document")
        for payload in ({}, {URL:{"errorCode":"access-denied","error":"not allowed"}}, {URL:{"format":"csv","content":"bridge,bikes\nNew,99","warning":"truncated"}}, {URL:{"format":"csv","content":"bridge,bikes\nNew,99,extra"}}):
            f=open_frame(live,payload)
            expect(f.locator("#oa-sp-status")).to_contain_text("No dashboard calculations displayed")
            assert not f.locator("#dash-root").is_visible()
            expect(f.locator("#oa-sp-fallback tbody tr")).to_have_count(0)
        print("PASS unbound, denied, truncated and malformed source fail closed")
        xlsx=compile_artifact(FIXTURE,binding("counts.xlsx",sheet="Survey"))
        f=open_frame(xlsx,{URL:{"format":"xlsx-sheets","content":'<sheet name="Other">\nbridge,bikes\nOther,200\n</sheet>\n\n<sheet name="Survey">\nbridge,bikes\nEast,21\nWest,9\n</sheet>'}})
        expect(f.locator('[data-draw="total"]')).to_have_text("30")
        print("PASS XLSX sheet selection")
        assert not errors,errors
        assert not [r for r in requests if r.startswith(("http:","https:"))],requests
        browser.close()

if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__);p.add_argument("--d3",type=Path,required=True);p.add_argument("--chromium",default=None)
    a=p.parse_args();test_browser(a.d3,a.chromium)
