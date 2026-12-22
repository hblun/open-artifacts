# Offline JSON authoring kit

A complementary, declarative path for restricted agents. Unlike the trusted-script compatibility compiler one folder above, this profile never accepts executable code in the configuration. The existing Open Artifacts runtime is unchanged.

## Deliverables

- [builder.html](builder.html) is the prebuilt authoring tool. Download and open locally; no install, server, API, network or saved browser state. It is not meant to run within SharePoint.
- [AGENT-QUICKSTART.md](AGENT-QUICKSTART.md) is the complete short instruction sheet for Copilot.
- `example.snapshot.json` and `example.sharepoint.json` use the same synthetic project and exact field mappings, but distinct source modes.
- `example.standalone.html` is a working portable demo; `example.sharepoint.html` is a direct-edit template with **placeholder bindings**, not a connected report.
- `core.cjs` implements the compatibility contract, both target compilers and shared components. `builder.js` and `builder.template.html` implement the local editor.

## Profiles

| | Standalone | SharePoint |
| --- | --- | --- |
| Source | Explicit snapshot rows | Resolved CSV or XLSX LiveData bindings |
| Local preview | Real snapshot | Layout and connection placeholder |
| Runtime | Native browser, offline | Microsoft sandbox, host-injected data |
| Export | Self-contained, all snapshot rows readable | Single UTF-8 BOM file; zero embedded snapshot rows |
| Refresh | Regenerate from new snapshot | Reader-triggered host refresh |
| Security | No arbitrary config code, no network | Same, plus viewer's enforced CSP and permissions |

This is deliberately a safe subset of a general-purpose standalone Open Artifacts app, not a restriction on the normal editor or its future export formats. The authoring UI permits the local browser's file picker, clipboard/paste and file download; those are not required in the published viewer. Treat Standalone and SharePoint as distinct deployment profiles. If richer standalone-only components are added, the SharePoint compiler must reject unsupported ones rather than silently removing functionality. Native elements and design tokens are used in this initial small profile; richer React, Fluent UI and D3 components can be added separately, using the host-approved library mechanism in the SharePoint profile.

CSV, workbook sheets, five component types, explicit mappings, responsive layout, table sort/search and a timeline are supported. JSON config has a fixed structure but arbitrary source column names. There is no Project XML adapter, cross-dataset join, authenticated metadata resolver, arbitrary custom code, or export into the upstream editor yet. The builder refuses mixed snapshot/live export and warns when the live example contains placeholders. Source verification and actual permission checks are done by SharePoint; this authoring tool checks shape, not authenticity. Direct-edit templates contain static placeholders, so the author must resolve them before publication.

## Developer-only rebuild and tests

```sh
python build.py
node --test core.test.cjs
python browser_test.py  # Playwright Chromium installed by CI
```

The distributed files require neither Python nor Node. The browser test exercises validation, search, snapshot consent/download, live manifest download, simulated XLSX, denied access and incomplete data. Actual tenant acceptance is still required. [Microsoft's official HTML viewer contract](https://res.public.onecdn.static.microsoft/files/odsp-web-prod_2026-10-30.006/sharepointhtml/llms.txt).

No real datasets, tenant identifiers, work source code or credentials are shipped.
