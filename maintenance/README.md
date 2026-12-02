# County Plastics Maintenance (installable web app)

This folder is a static site. It runs in Microsoft Edge or Google Chrome, works offline after the first visit, and can be installed to the desktop with its own icon and window. There is no installer and no unsigned program for Windows Smart App Control to block.

The records stay in this browser (IndexedDB). Use **Backup and export** to keep a JSON file, which is the same backup the desktop app writes, or an Excel workbook.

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
