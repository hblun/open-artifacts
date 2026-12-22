#!/usr/bin/env python3
"""Experimental Open Artifacts Data -> SharePoint HTML profile (author-only)."""
import argparse
import html
import json
import re
from pathlib import Path
from html.parser import HTMLParser
from urllib.parse import urlsplit

MAX_BYTES = 10_000_000
ID = re.compile(r"[A-Za-z][A-Za-z0-9_-]{0,79}\Z")
FILE = re.compile(r"[A-Za-z0-9_-]+\.(?:js|css|html)\Z")
BLOB = re.compile(r"/_blob/([a-f0-9]{32,64})\Z")
DASH_API = {"data", "draw", "calc", "params", "setParams", "resetParams", "setLink", "onData", "colors"}
FORBIDDEN = re.compile(r"\b(?:fetch|XMLHttpRequest|WebSocket|EventSource|sendBeacon|localStorage|sessionStorage|indexedDB|Worker|SharedWorker|eval|Function|openartifacts|openartifact)\b|\bimport\s*\(|\b(?:innerHTML|outerHTML|insertAdjacentHTML|cookie)\b|\.html\s*\(")

def fail(message):
    raise ValueError(message)

def read_json(path):
    return json.loads(path.read_text(encoding="utf-8-sig"))

def encoded(value):
    return json.dumps(value, ensure_ascii=False, allow_nan=False, separators=(",", ":")).replace("<", "\\u003c").replace(">", "\\u003e").replace("&", "\\u0026")

def css_check(css):
    if re.search(r"@import|url\s*\(|</style|expression\s*\(", css, re.I):
        fail("Stylesheet uses an unsupported import, URL or expression.")
    return css

def js_check(js):
    if re.search(r"</script", js, re.I) or FORBIDDEN.search(js):
        fail("Script requires an unsupported API or unsafe DOM sink; adapt the author code first.")
    unsupported = set(re.findall(r"\bdash\.(\w+)", js)) - DASH_API
    if unsupported:
        fail(f"Unsupported dash APIs: {sorted(unsupported)}")
    return js

class Fragment(HTMLParser):
    """Conservative lint/inline pass for trusted author code, not a JS sandbox."""
    def __init__(self, files):
        super().__init__(convert_charrefs=False)
        self.files, self.out, self.scripts, self.styles = files, [], [], []
        self.raw = None
        self.buffer = []
        self.external = False

    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        if len(a) != len(attrs):
            fail(f"Duplicate attribute on {tag}")
        if tag == "meta" and a == {"name": "dash-one-writer"}:
            return
        if tag == "script":
            if set(a) - {"src", "type"} or a.get("type", "") not in {"", "text/javascript", "application/javascript"}:
                fail("Only classic authored scripts are supported")
            self.raw, self.buffer, self.external = "script", [], bool(a.get("src"))
            if self.external:
                name = a["src"].removeprefix("./")
                if not FILE.fullmatch(name) or not name.endswith(".js") or name not in self.files:
                    fail("Script must reference an artifact-local JS file")
                self.scripts.append(js_check(self.files[name]))
            return
        if tag == "style":
            if a:
                fail("Unsupported style attributes")
            self.raw, self.buffer, self.external = "style", [], False
            return
        if tag == "link":
            if set(a) != {"rel", "href"} or a["rel"] != "stylesheet":
                fail("Only local stylesheet links are supported")
            name = a["href"].removeprefix("./")
            if not FILE.fullmatch(name) or not name.endswith(".css") or name not in self.files:
                fail("Stylesheet must be artifact-local")
            self.styles.append(css_check(self.files[name]))
            return
        if tag in {"html","head","body","meta","base","iframe","frame","frameset","object","embed","portal","fencedframe","form","input","video","audio","img","image","foreignobject","template","svg:script"}:
            fail(f"Unsupported element: {tag}")
        for name, value in attrs:
            if name.startswith("on") or name in {"src","srcset","href","xlink:href","action","formaction","ping","poster","background","data","download"}:
                fail(f"Unsupported attribute: {name}")
            if name == "style":
                css_check(value or "")
            if name in {"fill","stroke","filter","mask","clip-path","cursor"} and value and "url(" in value.lower() and not re.fullmatch(r"url\(#[\w-]+\)", value):
                fail("External SVG reference")
        self.out.append(self.get_starttag_text())

    def handle_startendtag(self, tag, attrs):
        self.handle_starttag(tag, attrs)
        if self.raw:
            self.handle_endtag(tag)

    def handle_endtag(self, tag):
        if tag == self.raw:
            data = "".join(self.buffer)
            if self.external and data.strip():
                fail("External script tag has inline content")
            if tag == "script" and not self.external:
                self.scripts.append(js_check(data))
            elif tag == "style":
                self.styles.append(css_check(data))
            self.raw, self.buffer, self.external = None, [], False
        elif tag not in {"meta", "link"}:
            self.out.append(f"</{tag}>")

    def handle_data(self, s):
        (self.buffer if self.raw else self.out).append(s)

    def handle_entityref(self, s):
        self.handle_data(f"&{s};")

    def handle_charref(self, s):
        self.handle_data(f"&#{s};")

    def handle_decl(self, s):
        fail("Expected an Open Artifacts page fragment, not a full document")

    def handle_pi(self, s):
        fail("Unsupported processing instruction")

    def handle_comment(self, s):
        pass

def validate_binding(b):
    if not isinstance(b, dict) or set(b) - {"spItemUrl","fileName","sheet"}:
        fail("Live bindings must contain only spItemUrl, fileName, and optional sheet")
    url, name = b.get("spItemUrl", ""), b.get("fileName", "")
    if not isinstance(url, str) or not isinstance(name, str):
        fail("Binding URL and name must be strings")
    p = urlsplit(url)
    if (p.scheme != "https" or not p.hostname or p.username or p.password or p.port or p.query or p.fragment
        or not re.fullmatch(r"/(?:_api/v2\.0/|v1\.0/)drives/[^/]+/items/[^/]+", p.path)
        or not (p.hostname == "graph.microsoft.com" or p.hostname.endswith(".sharepoint.com"))):
        fail("Require resolved HTTPS driveItem URL, without share tokens or query strings")
    if "/" in name or "\\" in name or not name.lower().endswith((".csv",".xlsx")):
        fail("Use exact resolved CSV or XLSX filename")
    sheet = b.get("sheet")
    if name.lower().endswith(".xlsx") and (not isinstance(sheet,str) or not sheet.strip()):
        fail("XLSX sources require the exact sheet name")
    if name.lower().endswith(".csv") and sheet is not None:
        fail("CSV sources have no sheet")
    return {"spItemUrl":url,"fileName":name,**({"sheet":sheet} if sheet is not None else {})}

def compile_artifact(root, bindings=None):
    root = Path(root).resolve()
    files = {}
    for path in sorted((root/"db/files").glob("*.json")):
        name = path.name[:-5]
        if not FILE.fullmatch(name) or path.is_symlink():
            fail(f"Unsupported page file: {name}")
        data = read_json(path)
        if not isinstance(data.get("text"), str):
            fail("Page file must contain text")
        files[name] = data["text"]
    if "index.html" not in files:
        fail("Missing db/files/index.html.json")
    frag = Fragment(files)
    frag.feed(files["index.html"])
    frag.close()
    if frag.raw:
        fail("Unclosed script or style")
    joined = "\n".join(frag.scripts)
    uses_d3 = bool(re.search(r"\bd3\b", joined))
    meta = read_json(root/"db/dash/meta.json")
    title = str(meta.get("title","Dashboard"))[:300]
    params_path = root/"db/dash/params.json"
    params = read_json(params_path) if params_path.exists() else {}
    if not isinstance(params, dict):
        fail("Expected parameter object")
    datasets, manifest = {}, []
    for path in sorted((root/"db/datasets").glob("*.json")):
        key = path.stem
        if not ID.fullmatch(key) or path.is_symlink():
            fail(f"Unsupported dataset ID: {key}")
        d = read_json(path)
        source = d["source"]
        if source.get("kind") != "file" or source.get("format") not in {"csv","json"}:
            fail(f"{key}: only CSV/JSON file datasets are supported; connector/store sources require explicit redesign")
        entry = {"title":str(d.get("title",key))[:300], "format":source["format"]}
        if bindings is not None:
            if key not in bindings:
                fail(f"Missing explicit LiveData binding for {key}")
            b = validate_binding(bindings[key])
            entry.update({"binding": b})
            previous = next((x for x in manifest if x["spItemUrl"] == b["spItemUrl"]), None)
            if previous and previous["fileName"] != b["fileName"]:
                fail("Conflicting filenames for the same SharePoint drive item")
            if not previous:
                manifest.append({k:v for k,v in b.items() if k!="sheet"})
            if source["format"] != "csv":
                fail(f"{key}: only CSV-shaped datasets can use the CSV/XLSX live adapter")
        else:
            m = BLOB.fullmatch(source.get("url",""))
            if not m:
                fail(f"{key}: expected local content-addressed file")
            blob = root/"_blobs"/(m.group(1)+"."+source["format"])
            if blob.is_symlink() or not blob.is_file():
                fail(f"{key}: no matching regular blob")
            entry.update({"content":blob.read_text(encoding="utf-8-sig"),"updated":d.get("updated",{}).get("at")})
        datasets[key]=entry
    if not datasets or len(manifest)>32:
        fail("Require at least one dataset and at most 32 LiveData items")
    if bindings is not None and set(bindings)!=set(datasets):
        fail("Unexpected binding dataset IDs")
    config = {"version":1,"mode":"live" if bindings is not None else "snapshot","title":title,"datasets":datasets,"params":params if bindings is None else {},"usesD3":uses_d3}
    runtime = (Path(__file__).parent/"runtime.js").read_text()
    if re.search(r"</script",runtime,re.I): fail("Invalid runtime source")
    styles = "\n".join(frag.styles)
    code = "\n".join("<script>\nwindow.__oaSharePointRun(function(){\n"+s+"\n});\n</script>" for s in frag.scripts)
    # Site-owned CSP still governs the rendered file. The portable preview adds an equivalent strict subset.
    policy = "default-src 'none'; script-src 'unsafe-inline' 'unsafe-eval'; style-src 'unsafe-inline'; img-src data: blob:; font-src data:; connect-src 'none'; worker-src 'none'; object-src 'none'; base-uri 'none'; form-action 'none'"
    result = f'''\ufeff<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<meta http-equiv="Content-Security-Policy" content="{policy}">
<meta name="ms-sp-host-theme" content="live"><title>{html.escape(title)}</title>
{('<script type="application/json" class="ka-lib-manifest">["d3"]</script>') if uses_d3 else ''}
{('<script type="application/json" class="ka-livedata-manifest">'+encoded(manifest)+'</script>') if bindings is not None else ''}
<style>body{{font-family:var(--fontFamily,Segoe UI,system-ui,sans-serif);color:var(--colorNeutralForeground1,#242424);background:var(--colorNeutralBackground1,#fff);margin:0}}[hidden]{{display:none!important}}#oa-sp-status,#oa-sp-fallback{{padding:12px 24px}}#oa-sp-status:empty{{display:none}}#oa-sp-fallback table{{border-collapse:collapse;width:100%}}#oa-sp-fallback td,#oa-sp-fallback th{{padding:6px;border-bottom:1px solid #ccc;text-align:start}}#oa-sp-source{{margin:20px 24px}}#oa-sp-refresh{{margin:12px 24px}}button:focus-visible{{outline:2px solid #0078d4;outline-offset:3px}}</style>
<style>{styles}</style></head><body>
<div id="oa-sp-status" role="status" aria-live="polite"></div>
<button type="button" id="oa-sp-refresh" hidden>Refresh saved source</button>
<div id="oa-sp-fallback" hidden></div>
<div id="dash-root">{''.join(frag.out)}</div>
<details id="oa-sp-source"><summary>Sources and export details</summary><ul id="oa-sp-provenance"></ul></details>
<script type="application/json" id="oa-sp-config">{encoded(config)}</script>
<script>{runtime}</script>
{code}
<script>window.__oaSharePointStart();</script>
</body></html>'''
    if len(result.encode("utf-8"))>=MAX_BYTES:
        fail("HTML exceeds profile limit of 10,000,000 bytes")
    return result

def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument("artifact", type=Path)
    p.add_argument("--output",type=Path,required=True)
    p.add_argument("--bindings",type=Path,help="Explicit LiveData bindings JSON (local/private). Omit for snapshot.")
    p.add_argument("--trusted-author-code",action="store_true",required=True,help="Only compile reviewed, trusted artifact code")
    p.add_argument("--include-snapshot-data",action="store_true",help="Confirm all embedded source rows may be shared")
    args=p.parse_args()
    if not args.bindings and not args.include_snapshot_data:
        p.error("Snapshot includes complete source rows; pass --include-snapshot-data only when authorised.")
    if args.bindings and args.include_snapshot_data:
        p.error("Live export cannot include snapshot data.")
    try:
        result=compile_artifact(args.artifact,read_json(args.bindings) if args.bindings else None)
        with args.output.open("x",encoding="utf-8") as f: f.write(result)
    except (ValueError,OSError,KeyError,TypeError) as exc:
        p.exit(1,f"Export refused: {exc}\n")
    print(f"Exported {args.output} ({len(result.encode('utf-8')):,} bytes)")
if __name__=="__main__": main()
