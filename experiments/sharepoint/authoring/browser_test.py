"""Test real user entry points in Chromium. Does not contact SharePoint."""
import json
from html.parser import HTMLParser
from pathlib import Path
from playwright.sync_api import sync_playwright, expect
ROOT=Path(__file__).resolve().parent

class ExportReader(HTMLParser):
    """Inspect actual JSON script elements, not strings inside executable code."""
    def __init__(self, html):
        super().__init__(convert_charrefs=False)
        self.config = None
        self.manifests = []
        self.capture = None
        self.feed(html)

    def handle_starttag(self, tag, attrs):
        attrs = dict(attrs)
        if tag == "script" and attrs.get("type") == "application/json":
            if attrs.get("id") == "artefact-config":
                self.capture = "config"
            elif "ka-livedata-manifest" in attrs.get("class", "").split():
                self.capture = "manifest"

    def handle_data(self, data):
        if self.capture == "config":
            self.config = json.loads(data)
        elif self.capture == "manifest":
            self.manifests.append(json.loads(data))

    def handle_endtag(self, tag):
        if tag == "script":
            self.capture = None

with sync_playwright() as p:
    browser=p.chromium.launch(headless=True)
    page=browser.new_page(accept_downloads=True,viewport={"width":1280,"height":900})
    errors=[]
    page.on("pageerror",lambda err:errors.append(str(err)))
    page.goto((ROOT/"builder.html").as_uri())
    page.locator("#validate").click()
    preview=page.frame_locator("#preview")
    expect(preview.get_by_role("heading",name="Community garden delivery")).to_be_visible()
    expect(preview.locator(".number").nth(0)).to_have_text("4")
    expect(preview.locator(".number").nth(1)).to_have_text("1,400")
    preview.get_by_role("textbox",name="Search Task register").fill("raised")
    expect(preview.locator("tbody tr")).to_have_count(1)
    expect(page.locator("#download")).to_be_disabled()
    page.locator("#consent").check()
    with page.expect_download() as event:
        page.locator("#download").click()
    exported=Path(event.value.path()).read_text(encoding="utf-8-sig")
    parsed = ExportReader(exported)
    assert parsed.config == json.loads((ROOT/"example.snapshot.json").read_text())
    assert parsed.manifests == []
    page.locator("#target").select_option("sharepoint")
    page.locator("#validate").click()
    expect(page.locator("#notice")).to_contain_text("live bindings only")
    page.locator("#example").click()
    page.locator("#validate").click()
    expect(page.locator("#notice")).to_contain_text("placeholders")
    expect(page.locator("#download")).to_be_disabled()
    config=json.loads((ROOT/"example.sharepoint.json").read_text())
    binding=config["sources"][0]["binding"]
    binding["spItemUrl"]="https://example.sharepoint.com/_api/v2.0/drives/TEST_DRIVE/items/TEST_ITEM"
    page.locator("#configuration").fill(json.dumps(config))
    page.locator("#validate").click()
    expect(page.locator("#download")).to_be_enabled()
    expect(preview.locator(".error").first).to_contain_text("Open the exported file in SharePoint")
    with page.expect_download() as event:
        page.locator("#download").click()
    html=Path(event.value.path()).read_text(encoding="utf-8-sig")
    parsed = ExportReader(html)
    assert parsed.config == config
    assert all("rows" not in source for source in parsed.config["sources"])
    assert parsed.manifests == [[{"spItemUrl":binding["spItemUrl"],"fileName":binding["fileName"]}]]
    assert "Prepare site" not in html
    # Simulate the host's prefetch data. JSON is escaped to remain inert in the injection.
    entry={binding["spItemUrl"]:{"format":"xlsx-sheets","content":"<sheet name=\"Tasks\">\nTask,Team,Status,Start,Finish,Budget\nTest,One,Open,2027-01-04,2027-01-05,100\n</sheet>"}}
    page=browser.new_page()
    page.on("pageerror",lambda err:errors.append(str(err)))
    def simulate(entry):
        injection="<script>window.__LD_RESULTS__="+json.dumps(entry).replace("<","\\u003c")+";</script>"
        body=html.replace('<main id="artefact"></main>', '<main id="artefact"></main>'+injection,1)
        page.set_content('<iframe title="Live" sandbox="allow-scripts"></iframe>')
        page.locator("iframe").evaluate("(el, html) => el.srcdoc=html",body)
        return page.frame_locator("iframe")
    f=simulate(entry)
    expect(f.locator(".number").nth(0)).to_have_text("1")
    expect(f.locator(".number").nth(1)).to_have_text("100")
    # Permission denied and truncated content never produce KPI values.
    for problem in ({"error":"denied"},{**entry[binding["spItemUrl"]],"warning":"truncated"}):
        f=simulate({binding["spItemUrl"]:problem})
        expect(f.locator(".error").first).to_be_visible()
        expect(f.locator(".number")).to_have_count(0)
    assert not errors,errors
    browser.close()
print("Browser checks passed: import/preview, exact snapshot export, live export and denied/truncated sources")
