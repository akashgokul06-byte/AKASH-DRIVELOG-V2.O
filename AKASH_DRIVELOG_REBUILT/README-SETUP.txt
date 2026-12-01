AKASH'S DRIVELOG — REBUILT PROJECT (V2)

This is a fresh, standalone rebuild. It does not rely on the old JSONP callback
implementation or old service-worker cache.

FILES
- Code.gs: new Apps Script backend
- index.html: new responsive web app
- service-worker.js: fresh PWA cache
- manifest.webmanifest and icons/drivelog-icon.svg

SETUP
1. Create a NEW Google Spreadsheet for this rebuilt app (recommended). Keep your
   old spreadsheet untouched as a backup.
2. In that spreadsheet, open Extensions > Apps Script.
3. Replace the editor contents with this package's Code.gs and Save.
4. Deploy > New deployment > Web app.
   Execute as: Me
   Who has access: Anyone
5. Copy the /exec URL.
6. Open index.html in this package and replace:
   PASTE_YOUR_NEW_APPS_SCRIPT_WEB_APP_URL_HERE
   with the new /exec URL. Save.
7. Upload the whole package contents to a NEW GitHub repository (or replace the
   contents of the existing repo only after backing it up). Keep file paths.
8. Enable GitHub Pages from main branch / root.
9. Open the Pages URL. Sync starts automatically.

IMPORTANT
- This is a new app and new backend. It will start with empty sheets.
- Your old spreadsheet and old app data are not deleted or modified.
- Existing journeys are not migrated automatically. Keep the old sheet as the
  source of truth until you choose to migrate it.
- This rebuild includes journey logging/history, fleet additions, fuel logs,
  maintenance logs, dashboard totals and PWA installation.
- Features from the old larger app such as document vault, reminders, route
  planner/OSRM, analytics charts and mileage calculator are not included in
  this first rebuild; they should be added only after this new sync foundation
  is verified, rather than risk bundling untested legacy code.
