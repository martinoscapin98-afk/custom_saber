# Google Apps Script Bridge Setup for Saber Notes

Follow these steps once (~2 minutes) to connect your custom Saber app to your Google Drive:

1. Open [script.google.com](https://script.google.com) while signed into your Google account and click **New project**.
2. Name the project `Saber Drive Bridge`.
3. Replace the contents of `Code.gs` with the full contents of `Code.gs` from this folder.
4. Change `SECRET_TOKEN` on line 15 to a personal secret passphrase (e.g. `my-saber-tablet-2026-secret`).
5. Click **Save** (Ctrl+S).
6. Click **Deploy** → **New deployment**.
7. Click the gear icon next to *Select type* and choose **Web app**.
   - **Description:** `Saber Drive Bridge v1`
   - **Execute as:** `Me`
   - **Who has access:** `Anyone` *(required so Saber can POST without Google OAuth; access is protected by your `SECRET_TOKEN`)*
8. Click **Deploy**, then **Authorize access**, choose your Google account, click **Advanced** → **Go to Saber Drive Bridge (unsafe)** → **Allow**.
9. Copy the **Web app URL** (it ends in `/exec`).
10. Open your custom **Saber** app on your TCL Tab A1 Plus NXTPAPER → **Settings** → **Google Drive**:
    - Paste the **Web App URL**
    - Paste your **Secret Token**
    - (Optional) Change the **Root Folder** name (default: `Saber Notes`)
    - Tap **Test Connection**
    - Toggle **Auto-upload on save** if you want OneNote-like automatic syncing!

## Viewing Your Notes in the Browser

You have two ways to visualize your uploaded notes in any browser:
1. **Google Drive directly:** Open the `Saber Notes` folder in [drive.google.com](https://drive.google.com), or tap **Open in Browser** / **Copy Drive Link** right after uploading a note in Saber.
2. **Built-in Web Gallery:** Open `<YOUR_WEB_APP_URL>?token=<YOUR_SECRET_TOKEN>` in any browser to see a clean two-pane list + live PDF preview of all your uploaded Saber notes.
