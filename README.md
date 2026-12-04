# GFH Inventory Audit

PySide6 desktop apps for the inventory **count audit** of VidaPay stores: import
the count sheet and store list, match scanned units against expected inventory,
compute variances per store/district, render a status image, and send the
report to WhatsApp groups.

## Apps

| File | Icon | Purpose |
|------|------|---------|
| `GFH_Inventory_Audit.py` | `GFH_Inventory_Audit.ico` | Inventory count audit: status image, WhatsApp summary |
| `GFH_Inventory_Audit_Timesheet.py` | `GFH_Inventory_Audit_Timesheet.ico` | Timesheet cross-check: per-store employee matching, count reminders |

Shared: `boot_splash_qt.py` (live loading bar), `header_manager_qt.py`,
`theme_manager_qt.py`, `native_titlebar_qt.py`, `assets/`, `stores.json`.

## Build

Every push to `main` builds both EXEs on GitHub Actions and publishes a
**GFH Build N** release. Locally: `pyinstaller <App>.spec`.

## Tests

`python -m pytest -q`
