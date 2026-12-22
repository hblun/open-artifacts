import json
import os
import tempfile
import unittest
from pathlib import Path
from export import compile_artifact

ROOT=Path(__file__).resolve().parents[2]
FIXTURE=ROOT/"test-artifacts/data/crossings"
URL="https://example.sharepoint.com/_api/v2.0/drives/DRIVE/items/ITEM"
def binding(name="counts.csv", **extras):
    return {"bikes":{"spItemUrl":URL,"fileName":name,**extras}}

class ExportTest(unittest.TestCase):
    def test_actual_upstream_fixture(self):
        out=compile_artifact(FIXTURE)
        self.assertTrue(out.startswith("\ufeff<!doctype html>"))
        self.assertIn('class="ka-lib-manifest">["d3"]',out)
        self.assertIn('Bridges by bike',out)
        self.assertIn('Hawthorn,260',out)
        self.assertNotIn('src="counts.js"',out)
        self.assertNotIn('ka-livedata-manifest',out)
    def test_live_excludes_blob_bytes(self):
        out=compile_artifact(FIXTURE,binding())
        self.assertIn("ka-livedata-manifest",out)
        self.assertIn(URL,out)
        self.assertNotIn("Hawthorn,260",out)
        self.assertNotIn("/_blob/",out)
    def test_binding_tokens_and_missing_sheet_refused(self):
        for invalid in [{"bikes":{"spItemUrl":URL+"?token=foo","fileName":"counts.csv"}},binding("counts.xlsx"),{}]:
            with self.subTest(invalid=invalid):
                with self.assertRaises(ValueError):compile_artifact(FIXTURE,invalid)
    def test_store_dataset_refused(self):
        with self.assertRaises(ValueError):compile_artifact(ROOT/"test-artifacts/data/saved-rows")
    def test_live_connector_does_not_silently_snapshot(self):
        with self.assertRaises(ValueError):compile_artifact(ROOT/"test-artifacts/data/sales-and-signups",{})
    def test_snapshot_escapes_script_closer(self):
        from export import encoded
        self.assertEqual(json.loads(encoded({"x":"</script><img src=x>"})),{"x":"</script><img src=x>"})
        self.assertNotIn("</script>",encoded({"x":"</script>"}))
    def test_external_refs_and_unsafe_dom_sink(self):
        from export import Fragment,js_check
        for markup in ['<script src="https://example.com/test.js"></script>','<div onclick="x()">x</div>','<style>@import "https://x";</style>','<iframe src="x"></iframe>']:
            with self.subTest(markup=markup):
                with self.assertRaises(ValueError):
                    p=Fragment({});p.feed(markup);p.close()
        for script in ['fetch("https://example.com")','x.innerHTML = foo','dash.loader("x",{})','openartifacts.use("db")']:
            with self.subTest(script=script):
                with self.assertRaises(ValueError):js_check(script)

if __name__=="__main__":unittest.main()
