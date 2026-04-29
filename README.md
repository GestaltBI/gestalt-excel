# gestalt-excel

Excel Office Add-in that infers a [GestaltBI](https://github.com/GestaltBI) configuration from the active worksheet and downloads it as a six-file zip — same layout consumed by [`gestaltbi-core`](https://github.com/GestaltBI/gestaltbi-core), the [Tauri config-editor](https://github.com/GestaltBI/config-editor), and the sister [Sheets add-on](https://github.com/GestaltBI/gestalt-gsheets).

```
gestaltbi-config.zip
├── structure.json   # column codes · types · geo/time tags
├── processing.json  # clear → format → globalfilter → localfilter
├── modes.json       # empty — author in config-editor
├── mapping.json     # sheet header → column code
├── it.json          # column code → human label (Title Case)
└── data.csv         # your worksheet, exported
```

The inference logic lives in a separate repo, [`@gestaltbi/infer`](https://github.com/GestaltBI/gestalt-infer), pinned here at `v0.1.0` and loaded over jsDelivr. The Sheets add-on consumes the same source. When the heuristics change, both pick up the change by bumping the pinned tag.

## Hosting model

The taskpane is **fully static** — no server, no build step. GitHub Pages serves `docs/` directly:

| File | URL |
|---|---|
| Manifest | `https://gestaltbi.github.io/gestalt-excel/manifest.xml` |
| Taskpane | `https://gestaltbi.github.io/gestalt-excel/taskpane.html` |

The taskpane HTML loads three things from CDNs at runtime:
- `office.js` from `appsforoffice.microsoft.com` (Microsoft's official CDN)
- `jszip` from jsDelivr (`@3.10.1`)
- `gestalt-infer` from jsDelivr (`@v0.1.0`, pinned to a git tag)

## Sideload (Excel desktop, Windows or Mac)

1. Open Excel with any workbook that has at least a header row + one data row.
2. **Insert → Add-ins → Get Add-ins** (or "My Add-ins" depending on locale).
3. Click **Manage My Add-ins → Upload My Add-in** (Windows) or **Shared Folder** (Mac — see Microsoft's instructions if first time).
4. Paste the manifest URL: `https://gestaltbi.github.io/gestalt-excel/manifest.xml`. Or download `docs/manifest.xml` from this repo and upload the file directly.
5. The **GestaltBI Setup** button appears on the Home ribbon. Click it to open the taskpane.

First load asks you to authorize external content (the jsDelivr CDN) — accept it.

## Sideload (Excel for the web)

1. Open the workbook in Excel for the web.
2. **Home → Add-ins → Get Add-ins → Upload My Add-in**.
3. Paste the manifest URL above (or upload the file).
4. Same ribbon button appears.

## Use

1. Make sure the worksheet you want to read is active.
2. **Home → GestaltBI Setup** opens the taskpane.
3. The preview shows every column with its inferred type (number / date / boolean / string), tags (geo / time / measure / dimension), and humanized label.
4. **Refresh** re-runs against the current sheet (e.g. after switching tabs).
5. **Download ZIP** — the bundle drops into your browser's downloads folder.

## What gets inferred

Same heuristics as the Sheets add-on, since both load the same `infer.js` from `gestalt-infer`:

- **types** — Excel cells are already typed (`Date`, number, boolean, string), and `Range.values` returns native types. String cells that *look* like ISO dates or numbers fall through to pattern matching.
- **geo / time tags** — column-name matches in IT and EN: `lat`, `lng`, `city`/`comune`/`città`, `region`/`regione`, `country`/`paese`/`nazione`, `street`/`via`/`indirizzo`, `cap`/`postcode`/`zip`, `province`/`provincia`, `data`/`date`/`timestamp`/`when`.
- **codes** — snake_case ASCII derived from the header.
- **labels** — Title Case derived from the header.

`processing.json` and `modes.json` get safe defaults — the canonical four-stage chain and an empty mode list. Heavy ops (`geocode`, `regionify`, `aggregate`, …) and analysis modes are wired up later in `config-editor`.

## Develop

The project has zero build dependencies. To iterate on the taskpane:

1. Edit files under `docs/`.
2. Push to `master` — GitHub Pages republishes within a minute.
3. **Insert → My Add-ins** in Excel, find the entry, click the ⋯ → **Reload** to pick up the new bundle. (Office aggressively caches; if reload doesn't take, Insert → Manage My Add-ins → Remove + re-upload.)

Local dev with hot-reload:
- Run `npx serve docs` (or any static server with HTTPS) and use Microsoft's `office-addin-dev-certs` to get a `localhost` cert. Microsoft's [office-addin-debugging](https://github.com/OfficeDev/Office-Addin-Scripts) tool automates this.
- Override the manifest's `SourceLocation` to your localhost URL while developing.

## Limits

- Excel for the web caps add-in execution time per Office.js call; sheets up to ~100k rows export comfortably under that. Past that, prefer exporting to CSV manually and using the Tauri editor's drop-zone.
- The download path is the browser's Downloads folder. Office.js can't reach the user's filesystem directly — the taskpane builds the zip in-memory with JSZip, then triggers a hidden `<a download>` click.

## License

MIT
