# MikroSheets

**Local-first spreadsheets and tables that runs anywhere, for people who hate Excel.**

![MikroSheets product view](./mikrosheets.png)

MikroSheets is an ultra-minimal, local-first spreadsheet editor for people who want workbook editing, structured tables, and portable data ownership without a heavy SaaS surface.

_Use MikroSheets online for free at [sheets.mikrosuite.com](https://sheets.mikrosuite.com). It runs directly in the browser over HTTPS, needs no account, and stores workbooks privately in browser storage for that site unless you export them._

## Why MikroSheets

- **Own the workbook**: files stay in browser-local storage unless you import or export them.
- **Use the modes you need**: freeform sheets and structured tables share one workbook model.
- **Stay portable**: JSON backups and CSV exchange keep data movable between installs and tools.
- **Deploy simply**: the app is static HTML, CSS, and JavaScript with no server-side account system.

## Features

- **Local-first workbook library** with IndexedDB persistence, recent workbooks, duplicate, rename, and delete
- **Multi-sheet editing** with add, rename, remove, and reorder operations
- **Freeform grids and structured tables** in the same product model
- **Spreadsheet controls** including drag selection, keyboard navigation, formula editing, copy/paste from spreadsheet tools, resize, reorder, autofill, and sort
- **Formatting tools** for bold, italic, fill color, alignment, display formats, and conditional formatting
- **Typed structured fields** including text, number, currency, percent, rating, duration, phone, checkbox, select, date, URL, email, image, link, lookup, grid cell, grid lookup, formula, timestamps, and auto-number
- **Saved views** with sorting, grouping, filters, field visibility, and field order
- **Formula engine** with math, logic, text, date/time, lookups, filtering, sorting, cross-sheet references, range references, cycle detection, and spreadsheet-style errors
- **Undo, redo, comments, revisions, print, CSV import/export, and JSON import/export**

## Quick Start

Open [sheets.mikrosuite.com](https://sheets.mikrosuite.com) to use MikroSheets immediately, securely, and without an account.

### Download the App

```bash
curl -sSL -o mikrosheets.zip https://releases.mikrosuite.com/mikrosheets_latest.zip
unzip mikrosheets.zip -d mikrosheets
```

Serve the extracted files with any static web server. For a quick local check:

```bash
cd mikrosheets/*
npx http-server . -a 127.0.0.1 -p 8000 -c-1
```

Open `http://127.0.0.1:8000`.

## Runtime Configuration

MikroSheets is local-first and does not have an auth flow. The browser app reads optional public runtime settings from `config.json`, with `mikrosheets.config.json` kept as a compatibility alias. Hosts can also set `globalThis.MIKROSHEETS_CONFIG` before the bundle loads. The current config surface is intentionally small and limited to browser storage names.

## Release Downloads

Latest release download:

- `https://releases.mikrosuite.com/mikrosheets_latest.zip`

GitHub Releases provide versioned archives for pinned deployments.

## Example Workbooks

The app includes importable examples:

- `01-quarterly-finance-planner.json` - formulas, formatting, comments, revisions, and conditional formatting
- `02-launch-tracker.json` - typed structured fields, grouping, sorting, and filters
- `03-projects-and-tasks.json` - linked tables, primary fields, and lookups

Import them in the app with `Import JSON`.

## Technology

- **Frontend**: Vanilla HTML, CSS, and TypeScript compiled with esbuild
- **Storage**: IndexedDB for local workbook persistence
- **Build**: Prebuilt static release archive

## License

MIT. See [LICENSE](./LICENSE).
