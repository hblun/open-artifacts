# Create an artefact without running code

**For a Copilot or other restricted assistant:** You are configuring an existing renderer, not writing a web application. Return one JSON object (or a .json file) matching the examples. Do not run npm, Python, git, a server, or browser code. Do not recreate component code, invent data, require access to the original repository, or fetch network data from a sandbox. Use only the sources the colleague provides through authorised tools.

## Choose a target

- Standalone: create a **snapshot** only when the user explicitly intends to embed source rows in a portable file. Include only the rows and columns they are authorised to distribute. All embedded data is readable, regardless of the UI's filters. Use native scalar values and ISO dates. This profile is offline; the original Open Artifacts standalone platform remains available for custom applications, richer rendering and other artifact types.
- SharePoint: create **live bindings**, with no workbook contents in JSON or HTML. Resolve the exact drive ID and item ID using the available authenticated SharePoint/Graph tools, not the Python sandbox. Read returned filename and sheet name. Use the resolved item URL `https://<tenant>.sharepoint.com/_api/v2.0/drives/<driveId>/items/<itemId>` or Graph's v1.0 equivalent. Do not use sharing URLs, tokens, guessed IDs or placeholder identifiers. If tools cannot resolve these, report the specific missing identifier and leave the configuration as a draft; do not claim it is connected. The viewer uses the reader's existing permissions. Do not grant new access.

## Configure

The contract describes the **view**, not the source schema. Use exact column headers discovered in the relevant source. Choose meaningful titles and a few components, with width 1 (half row) or 2 (full row). Supported component fields:

| type | fields | behaviour |
| --- | --- | --- |
| count | {} | count all rows |
| sum | {"value":"Amount"} | sum explicit numeric field; invalid/missing cells show an error |
| bar | {"category":"Status"} | count rows by category |
| timeline | {"label":"Task","start":"Start","end":"Finish"} | date ranges, ISO YYYY-MM-DD only |
| table | {"columns":["Task","Status"]} | sortable and searchable table |

Source format: `{"id":"tasks","title":"Task register","kind":"snapshot","rows":[{"Task":"Example","Status":"Open"}]}` OR `{"id":"tasks","title":"Task register","kind":"sharepoint","binding":{"spItemUrl":"<resolved URL>","fileName":"Tasks.xlsx","sheet":"Tasks"}}`. For CSV omit sheet. No source credentials. No extra keys or scripts. Unknown source columns are not automatically guessed. If mapping is ambiguous, flag the individual mapping and ask for clarification.

A full minimal standalone example (synthetic):
```json
{"version":1,"title":"Delivery","sources":[{"id":"tasks","title":"Tasks","kind":"snapshot","rows":[{"Task":"Example","Status":"Open"}]}],"components":[{"type":"count","title":"Total tasks","source":"tasks","fields":{}},{"type":"table","title":"Tasks","source":"tasks","width":2,"fields":{"columns":["Task","Status"]}}]}
```

## Deliver

1. Give the colleague the JSON and short notes about missing source information, not a new implementation.
2. Open **builder.html** in a regular desktop browser (local file, not the restricted SharePoint viewer). Select target, paste or import JSON, then Validate and preview. Snapshot export requires explicit acknowledgement. SharePoint preview cannot load live data out of the tenant.
3. Export. Standalone can open directly in a normal browser. SharePoint output goes into the intended document library, under existing access controls; open in the HTML viewer (usually `?web=1`). Verify source names, counts, filters and data refresh against the saved workbook with an ordinary reader before operational use.
4. If the agent can directly edit an uploaded template without running code, it can instead copy the matching example HTML and replace only the `artefact-config` JSON block; in the SharePoint file also replace the `ka-livedata-manifest` with a deduplicated array of objects containing `spItemUrl` and `fileName`, in source order. Preserve all executable code. Use proper JSON and escape literal less-than signs as Unicode escapes inside script blocks. Never publish placeholder IDs. Validate the resulting file in the actual viewer; the builder route is safer because it generates both blocks consistently.

No guarantee of a live connection is made by successful configuration validation. A missing column, invalid date, access denial or incomplete data must remain visibly unresolved.
