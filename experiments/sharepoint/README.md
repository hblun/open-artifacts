# Experimental SharePoint HTML runtime

This is an **opt-in compatibility spike**, not another Open Artifacts editor, a new artifact type, or a production deployment. It deliberately leaves the normal daemon, MCP tools and exports unchanged. The published file needs no Open Artifacts installation, local server, credentials, network access, npm packages or browser storage. Only the author-side command needs Python. The existing Data folder is the input; the renderer is a small compatibility profile, not a redesign of the page.

## Run the upstream synthetic fixture

From the repo root:

```sh
python3 experiments/sharepoint/export.py test-artifacts/data/crossings \
  --trusted-author-code --include-snapshot-data --output /tmp/crossings.html
```

Open the HTML in a normal browser: the source table fallback is expected when the managed D3 library is absent. Open it in a compatible SharePoint HTML viewer to get the authored chart and tabs using the viewer-supplied D3 global. The original 'Bridges by bike' synthetic dashboard totals 1,200 bicycles. No external D3 code is bundled.

### Live-data output

Create a **private local** bindings JSON file. This illustrative file uses placeholders; replace them using authenticated SharePoint/Graph metadata, never guessing IDs or reusing signed sharing URLs.

```json
{"bikes":{"spItemUrl":"https://example.sharepoint.com/_api/v2.0/drives/DRIVE_ID/items/ITEM_ID","fileName":"counts.csv"}}
```

For a workbook replace the name with the exact XLSX filename and add `"sheet":"Survey"`. Each original Data dataset needs its own explicit binding. The same workbook can supply several sheets. Live output ignores the local blob bytes entirely and does not embed filter defaults. It reads the viewer's decoded payload keyed by the manifest URL and sends the documented refresh notification only after a reader clicks Refresh.

```sh
python3 experiments/sharepoint/export.py test-artifacts/data/crossings \
  --trusted-author-code --bindings /path/to/private-bindings.json --output /tmp/crossings-live.html
```

The output contains no copied attached rows in live mode. **Review authored HTML, CSS, JS, source names and title for any sensitive literals before release.** A snapshot embeds all source rows, including rows not shown after filtering. Never use a filter as access control. Do not commit bindings or real data. No publish/upload is part of this tool.

## Runtime API inventory

| Open Artifacts capability | SharePoint profile |
| --- | --- |
| `db/files/*.json` page + local styles/scripts | Inlined in their declared order, no external URLs |
| `db/datasets/*.json` attached CSV/JSON | Snapshot with explicit copy consent; live CSV/XLSX via host injection |
| `dash.data` | Synchronous status and rows, missing/denied/malformed/truncated fails visibly |
| `dash.calc` | Named synchronous calculation, explicit inputs, cycle detection |
| `dash.draw` | Function callbacks for top-level drawing slots; update on filter, resize or visibility |
| `dash.params/setParams/resetParams`, `onData`, `colors`, `setLink` | In memory only; navigation uses hash |
| D3 | Allowlisted host library; native source-table fallback if absent |
| Live MCP calls, store, loader, custom save/download, assets, comments, drafts, permissions, identity, AI | No substitute inside published SharePoint; author locally or adapt explicitly |
| XLSX / Project XML / other file types | XLSX sheet CSV envelope only; XML and richer mapping are next steps |
| Other artifact types, arbitrary custom page capabilities, editor UI | Not supported by this spike |

The script lint is conservative and rejects common unsupported APIs/markup; **it is not a JavaScript sanitizer**. Only trusted, human-reviewed authored page code can be compiled, never arbitrary downloaded HTML. The HTML's runtime has restrictive CSP; actual SharePoint enforces its own opaque-origin sandbox and viewer credentials. No credentials, external fetches, third-party bundles or mutable data writes are required for this example. Blob upload, rich media, module scripts, forms, arbitrary remote references, and complex draw lifecycle specs are deliberately out of scope. Errors fall back to source tables, not fabricated figures. Preview displays at most 100 rows; snapshot payload still contains full included source data.

## Validation

```sh
cd experiments/sharepoint
python3 -m unittest -v test_export.py
node --test runtime.test.mjs
# Optional browser test (author/test tools only; D3 not shipped):
python3 -m pip install playwright
python3 -m playwright install chromium
python3 browser_test.py --d3 /path/to/d3-v7.9.0.min.js
```

The browser harness simulates the documented sandbox with a D3 injection and host-supplied data. It verifies interactive tabs, chart and table, CSV and workbook selection, text escaping, permission/truncation failure, and refresh after a changed source. It cannot establish actual tenant support. Before using a report operationally, test the export in a restricted SharePoint library with synthetic inputs and an ordinary reader, compare known values, verify a saved edit after refresh and verify the denied-reader state.

## Next

1. Confirm this narrow profile in a real tenant.
2. Add a SharePoint-oriented authoring template and an export option to the Data editor, after the proof.
3. Expand the compatibility profile for native table/chart widgets and explicitly mapped Project XML, then other artifact types incrementally. Keep authoring features separate from the exported viewer; do not attempt to recreate the daemon in an iframe.

Public reference: [Microsoft SharePoint HTML authoring contract](https://res.public.onecdn.static.microsoft/files/odsp-web-prod_2026-10-30.006/sharepointhtml/llms.txt). No organisation-specific files or information are included.

## Restricted-agent authoring (second path)

The [offline JSON authoring kit](authoring/README.md) now adds a no-execution workflow for Copilot: return configuration, import it into a prebuilt local HTML builder, then export standalone snapshots or a separate SharePoint LiveData file. This is a declarative subset, not arbitrary trusted-script compilation and not a replacement for the normal Open Artifacts editor.
