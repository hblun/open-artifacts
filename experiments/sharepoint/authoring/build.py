"""Build the distributable, offline authoring HTML. Only developers run this."""
from pathlib import Path
import json
import subprocess
ROOT = Path(__file__).resolve().parent
def safe_json(value):
    return json.dumps(value, ensure_ascii=True).replace("<", "\\u003c").replace(">", "\\u003e").replace("&", "\\u0026")
def build():
    examples = {k:json.loads((ROOT/f"example.{k}.json").read_text()) for k in ("snapshot","sharepoint")}
    examples["standalone"] = examples.pop("snapshot")
    core = (ROOT/"core.cjs").read_text()
    builder = (ROOT/"builder.js").read_text()
    assert "</script" not in core.lower() and "</script" not in builder.lower()
    page = (ROOT/"builder.template.html").read_text()
    page = page.replace("/* CORE */", core).replace("/* BUILDER */", builder).replace("/* EXAMPLES */", safe_json(examples))
    (ROOT/"builder.html").write_text(page,encoding="utf-8-sig")
    # Direct authoring templates and example exports use the same actual compiler.
    js = """const fs=require('node:fs'), core=require('./core.cjs')(); for(const [mode,file] of [['standalone','snapshot'],['sharepoint','sharepoint']]) {const doc=JSON.parse(fs.readFileSync('example.'+file+'.json','utf8'));fs.writeFileSync('example.'+mode+'.html',core.exportHtml(doc,mode));}"""
    subprocess.run(["node","-e",js],cwd=ROOT,check=True)
if __name__ == "__main__": build()
