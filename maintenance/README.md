# County Plastics Maintenance (installable web app)

This folder is a static site. It runs in Microsoft Edge or Google Chrome, works offline after the first visit, and can be installed to the desktop with its own icon and window. There is no installer and no unsigned program for Windows Smart App Control to block.

The records stay in this browser (IndexedDB). Use **Backup and export** to keep a JSON file, which is the same backup the desktop app writes, or an Excel workbook. The home screen and the backup screen show the version, for example Version 1.6 · 16 Dec 2026. The number lives in `js/version.js`.

**Compliance** is the legal planner for the seven forklifts and for G1 (USI 37) and G2 (Zerma 700/1000). Open a machine for its schedule, the jobs already in the book, and the printable sheet. A missing date shows as ? NO RECORD. ⛔ OUT OF SERVICE is not counted as overdue.

**Staff** lists who does the work. Done by is a drop-down. Brew room is in Buildings and site, with the containers and offices. Lists are grouped by type and sorted A to Z.

## Put it on the desktop

1. Host this folder on any static site. On GitHub Pages, the files can live at the site root or in a subfolder such as `/maintenance/`. Paths are relative, so a subfolder works.
2. Open the site in Edge or Chrome.
3. Use the browser’s install control (the install icon in the address bar, or the app menu → **Install County Plastics Maintenance** / **Apps → Install this site as an app**).
4. The app opens in its own window from the desktop or Start menu.

The first open needs a network so the files can be saved. After that it opens with no connection.

## Run the files on this PC without a host

From this folder:

```bash
python3 -m http.server 8765
```

Then open `http://127.0.0.1:8765/`. Installing from `http://127.0.0.1` is allowed. Opening `index.html` as a file will not install or work offline.
