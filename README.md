# Budget Ledger

Installable, offline monthly budget app. Static files only: no build step, no server, no tracking.
Budget data stays in the browser of the device, or, if sharing is turned on, in a separate private repository chosen by the user. None of it belongs in this repository, and neither do access keys or PINs.

- Preview: `node serve.mjs`, then open http://localhost:5173
- Check a workbook against the app's totals: `node tests/reconcile.mjs "path/to/Budget.xlsx"`
- Check sharing between devices: `node tests/sync.mjs`
- Check the Excel export: `node tests/export.mjs "path/to/Budget.xlsx" out.xlsx`
- Release: bump `VERSION` in `sw.js`, then push; installed apps update themselves the next time they are opened online
