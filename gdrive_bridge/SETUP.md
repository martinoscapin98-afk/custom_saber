# Google Apps Script Bridge & Browser Viewer Setup for Saber Notes

Follow these steps once (~2 minutes) to connect your custom Saber app to your Google Drive and enable the OneNote-style PC browser viewer:

1. Open [script.google.com](https://script.google.com) while signed into your Google account and click **New project**.
2. Name the project `Saber Drive Bridge`.
3. Replace the contents of `Code.gs` with the full contents of [`Code.gs`](./Code.gs) from this folder.
4. Change `SECRET_TOKEN` on line 16 to a personal secret passphrase (e.g. `my-saber-tablet-2026-secret`).
5. Click **Save** (`Ctrl+S`).
6. Click **Deploy** → **New deployment**.
7. Click the gear icon next to *Select type* and choose **Web app**.
   - **Description:** `Saber Drive Bridge v2`
   - **Execute as:** `Me`
   - **Who has access:** `Anyone` *(required so Saber can POST without Google OAuth; all upload and viewer endpoints are protected by your `SECRET_TOKEN`)*
8. Click **Deploy**, then **Authorize access**, choose your Google account, click **Advanced** → **Go to Saber Drive Bridge (unsafe)** → **Allow**.
9. Copy the **Web app URL** (it ends in `/exec`).
10. Open your custom **Saber Drive** app on your TCL Tab A1 NXTPAPER → **Settings** → **Google Drive**:
    - Paste the **Web App URL**
    - Paste your **Secret Token**
    - (Optional) Change the **Root Folder** name (default: `Saber Notes`)
    - Tap **Test Connection**
    - Toggle **Auto-upload PDF on save** for automatic OneNote-like syncing!

> **Updating an existing deployment:** If you already deployed an earlier version of `Code.gs`, paste the new code, click **Save**, then go to **Deploy** → **Manage deployments** → click the pencil icon → set **Version** to **New version** → click **Deploy**. Your Web app URL stays the same!

## Viewing Your Handwritten Notes in a PC Browser

Open your **Web App URL** in any desktop browser (or tap **Open Web Viewer** in Saber Settings):

- **Sign-in screen:** If you bookmark just `<YOUR_WEB_APP_URL>` (without `?token=...`), it prompts once for your Secret Token and remembers it locally in that browser.
- **Direct link:** Opening `<YOUR_WEB_APP_URL>?token=<YOUR_SECRET_TOKEN>` jumps straight into your notebooks.
- **OneNote-style layout:**
  - **Left pane:** Notebooks & subfolder hierarchy mirrored from your `Saber Notes` Drive folder (plus **All Notes** and **Last 7 Days**).
  - **Middle pane:** Searchable, sortable notes list with timestamps and file sizes.
  - **Right pane:** Crisp continuous-scroll **PDF.js** canvas viewer with zoom (`+` / `-` / `Fit`), **Dark Paper** invert mode, **Focus mode** (`F`), direct **Download**, and a **Drive View** fallback for very large PDFs (>24 MB).
  - **Live sync:** With **Live** enabled, the viewer automatically checks Google Drive every 15 seconds and refreshes the currently open note in place (keeping your scroll position) right after your tablet saves.
- **Keyboard shortcuts:** `/` Search, `R` Refresh, `F` Toggle sidebars (Focus mode), `+` / `-` Zoom.
