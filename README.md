# Snagging app

A phone-friendly snagging app for commercial electrical projects. It runs in the browser, can be added to the home screen like a normal app, and keeps working with no signal on site.

## What it does

- **Projects**: one per site, with client, address and an optional Procore project ID.
- **Snags**: take photos with the phone camera (or pick from the gallery), then record what the snag is, level/room, trade, priority, status, who it's assigned to, due date, notes and optional GPS.
- **Statuses**: Open → In progress → Ready for inspection → Closed, with a history of each change.
- **Find things fast**: counts by status, filters by status and trade, and search across refs, rooms and text.
- **Reports**: a printable report with photos. Use Print, then Save as PDF to send to the client.
- **Spreadsheet export**: CSV that opens in Excel, with every snag and its status.
- **Import client snag lists**: open the Excel or CSV attachment from the client's email and the app picks out the columns (ref, room, description, trade, status, due date). It can import only your trade, and re-importing an updated list skips items you already have.
- **Backup / restore**: everything, photos included, in one file you can save to OneDrive.

On its own, all data is stored on the phone. With team mode switched on, people sign in with Microsoft 365 and snags and photos are shared through SharePoint (see [docs/TEAM-SETUP.md](docs/TEAM-SETUP.md)).

## Putting it on your phone

1. Open the app's web address in Safari (iPhone) or Chrome (Android).
2. iPhone: tap Share, then **Add to Home Screen**. Android: tap the ⋮ menu, then **Install app**.
3. Open it from the home screen icon. It now works offline.

## Running it locally (for developers)

No build step. Serve the folder over HTTP, for example:

```sh
python3 -m http.server 8000
```

Then open http://localhost:8000. The service worker (offline mode) only runs over HTTPS or on localhost.

## Files

- `index.html`, `css/styles.css`: the page and its look
- `js/app.js`: screens (projects, snags, report, import, settings)
- `js/db.js`: on-device storage (IndexedDB)
- `js/importer.js`: reads client snag lists from Excel/CSV
- `js/config.js`: team settings (Microsoft 365 app ID, SharePoint site)
- `js/auth.js`, `redirect.html`, `vendor/`: Microsoft 365 sign-in (MSAL 5.30.0)
- `js/sync.js`: sharing with SharePoint, offline-first
- `sw.js`, `manifest.webmanifest`: offline support and home screen install

## Integrations

See [docs/INTEGRATIONS.md](docs/INTEGRATIONS.md) for the plan for Procore and Outlook.
