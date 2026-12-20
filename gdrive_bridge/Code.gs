/**
 * Saber Notes -> Google Drive Bridge + OneNote-Style Browser Viewer (Google Apps Script)
 *
 * Setup:
 * 1. Go to https://script.google.com -> New project
 * 2. Paste this entire file into Code.gs
 * 3. Change SECRET_TOKEN below to your own random password/passphrase
 * 4. Click Deploy -> New deployment -> Web app
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 5. Authorize Google Drive access when prompted
 * 6. Copy the Web app URL and your SECRET_TOKEN into Saber -> Settings -> Google Drive
 * 7. Open the Web app URL in any PC browser to view your handwritten notes!
 */

const SECRET_TOKEN = 'CHANGE_ME_TO_A_STRONG_SECRET_TOKEN';
const DEFAULT_ROOT_FOLDER = 'Saber Notes';
const MAX_INLINE_PDF_BYTES = 24 * 1024 * 1024; // 24 MB (~32 MB base64; larger files fall back to Drive preview)

/* ============================================================================
 * HTTP Entry Points (Android Bridge POST + Browser Viewer GET)
 * ========================================================================== */

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse({ ok: false, error: 'Empty request body' });
    }

    const payload = JSON.parse(e.postData.contents);
    if (!isValidToken(payload.token)) {
      return jsonResponse({ ok: false, error: 'Invalid secret token' });
    }

    const rootFolderName = normalizeRootFolderName(payload.rootFolder);
    const rootFolder = getOrCreateChildFolder(DriveApp.getRootFolder(), rootFolderName);
    const action = payload.action || 'upload';

    if (action === 'ping') {
      return jsonResponse({
        ok: true,
        message: 'Connected to Google Drive',
        rootFolderName: rootFolder.getName(),
        rootFolderId: rootFolder.getId(),
        rootFolderUrl: rootFolder.getUrl(),
      });
    }

    if (action === 'upload') {
      const fileName = sanitizeName(payload.fileName || 'Untitled.pdf');
      const mimeType = payload.mimeType || 'application/pdf';
      const folderPath = String(payload.folderPath || '').trim();
      const dataBase64 = payload.dataBase64;

      if (!dataBase64) {
        return jsonResponse({ ok: false, error: 'Missing dataBase64' });
      }

      const targetFolder = getOrCreateNestedFolder(rootFolder, folderPath);
      const bytes = Utilities.base64Decode(dataBase64);
      const blob = Utilities.newBlob(bytes, mimeType, fileName);

      const existing = findExistingFile(targetFolder, fileName);
      let fileId;
      let updated = false;

      if (existing) {
        fileId = existing.getId();
        const patched = updateBinaryFileInPlace(fileId, bytes, mimeType);
        if (patched) {
          updated = true;
        } else {
          // Fallback: create new file and trash the old one
          const created = targetFolder.createFile(blob);
          existing.setTrashed(true);
          fileId = created.getId();
          updated = true;
        }
      } else {
        const created = targetFolder.createFile(blob);
        fileId = created.getId();
      }

      return jsonResponse({
        ok: true,
        fileId: fileId,
        fileName: fileName,
        updated: updated,
        webViewLink: 'https://drive.google.com/file/d/' + fileId + '/view',
        folderUrl: targetFolder.getUrl(),
        rootFolderUrl: rootFolder.getUrl(),
        updatedAt: new Date().toISOString(),
      });
    }

    return jsonResponse({ ok: false, error: 'Unknown action: ' + action });
  } catch (err) {
    return jsonResponse({
      ok: false,
      error: err && err.message ? err.message : String(err),
    });
  }
}

/**
 * Browser viewer entry point:
 * - Open <WEB_APP_URL> to sign in with your Secret Token
 * - Or open <WEB_APP_URL>?token=<SECRET_TOKEN> to jump straight into your notes
 */
function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  const suppliedToken = String(params.token || '').trim();
  const rootFolderName = normalizeRootFolderName(params.rootFolder);

  const hasValidUrlToken = suppliedToken.length > 0 && isValidToken(suppliedToken);
  const urlTokenInvalid = suppliedToken.length > 0 && !hasValidUrlToken;

  const bootstrap = {
    initialToken: hasValidUrlToken ? suppliedToken : '',
    initialRootFolder: rootFolderName,
    defaultRootFolder: DEFAULT_ROOT_FOLDER,
    urlTokenInvalid: urlTokenInvalid,
  };

  return HtmlService.createHtmlOutput(buildViewerHtml(bootstrap))
    .setTitle('Saber Notes')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ============================================================================
 * Client-Callable Server APIs (via google.script.run)
 * ========================================================================== */

function apiListNotes(token, rootFolderName) {
  try {
    if (!isValidToken(token)) {
      return { ok: false, error: 'Invalid secret token.' };
    }

    const effectiveRoot = normalizeRootFolderName(rootFolderName);
    const rootFolder = getOrCreateChildFolder(DriveApp.getRootFolder(), effectiveRoot);
    const notes = [];
    const folderSet = {};

    collectDriveTree(rootFolder, '', notes, folderSet);

    notes.sort(function (a, b) {
      return b.updatedMs - a.updatedMs;
    });

    const folders = Object.keys(folderSet).sort(function (a, b) {
      return a.toLowerCase().localeCompare(b.toLowerCase());
    });

    return {
      ok: true,
      rootFolderName: rootFolder.getName(),
      rootFolderUrl: rootFolder.getUrl(),
      serverTimeMs: Date.now(),
      folders: folders,
      notes: notes,
    };
  } catch (err) {
    return {
      ok: false,
      error: err && err.message ? err.message : String(err),
    };
  }
}

function apiGetNotePdf(token, fileId, rootFolderName) {
  try {
    if (!isValidToken(token)) {
      return { ok: false, error: 'Invalid secret token.' };
    }
    const cleanId = String(fileId || '').trim();
    if (!cleanId) {
      return { ok: false, error: 'Missing fileId.' };
    }

    const effectiveRoot = normalizeRootFolderName(rootFolderName);
    const rootFolder = getOrCreateChildFolder(DriveApp.getRootFolder(), effectiveRoot);
    const file = DriveApp.getFileById(cleanId);

    if (file.isTrashed()) {
      return { ok: false, error: 'This note has been moved to Trash in Google Drive.' };
    }
    if (!isFileInsideFolder(file, rootFolder.getId())) {
      return { ok: false, error: 'Access denied: file is outside the configured Saber root folder.' };
    }

    const sizeBytes = file.getSize();
    const updatedMs = file.getLastUpdated().getTime();
    const viewUrl = 'https://drive.google.com/file/d/' + cleanId + '/view';
    const previewUrl = 'https://drive.google.com/file/d/' + cleanId + '/preview';

    if (sizeBytes > MAX_INLINE_PDF_BYTES) {
      return {
        ok: true,
        tooLarge: true,
        fileName: file.getName(),
        sizeBytes: sizeBytes,
        updatedMs: updatedMs,
        viewUrl: viewUrl,
        previewUrl: previewUrl,
      };
    }

    const bytes = file.getBlob().getBytes();
    const base64 = Utilities.base64Encode(bytes);

    return {
      ok: true,
      tooLarge: false,
      fileName: file.getName(),
      sizeBytes: bytes.length,
      updatedMs: updatedMs,
      viewUrl: viewUrl,
      previewUrl: previewUrl,
      base64: base64,
    };
  } catch (err) {
    return {
      ok: false,
      error: err && err.message ? err.message : String(err),
    };
  }
}

/* ============================================================================
 * Google Drive Helpers
 * ========================================================================== */

function isValidToken(token) {
  return typeof token === 'string' && token.trim().length > 0 && token.trim() === SECRET_TOKEN;
}

function normalizeRootFolderName(name) {
  const cleaned = String(name || '').trim();
  return cleaned || DEFAULT_ROOT_FOLDER;
}

function getOrCreateNestedFolder(rootFolder, folderPath) {
  let current = rootFolder;
  if (!folderPath) return current;
  const parts = folderPath.split('/').map(function (p) { return p.trim(); }).filter(Boolean);
  for (let i = 0; i < parts.length; i++) {
    current = getOrCreateChildFolder(current, sanitizeName(parts[i]));
  }
  return current;
}

function getOrCreateChildFolder(parent, name) {
  const iter = parent.getFoldersByName(name);
  while (iter.hasNext()) {
    const folder = iter.next();
    if (!folder.isTrashed()) return folder;
  }
  return parent.createFolder(name);
}

function findExistingFile(folder, fileName) {
  const iter = folder.getFilesByName(fileName);
  while (iter.hasNext()) {
    const file = iter.next();
    if (!file.isTrashed()) return file;
  }
  return null;
}

function updateBinaryFileInPlace(fileId, bytes, mimeType) {
  try {
    const url = 'https://www.googleapis.com/upload/drive/v3/files/' + encodeURIComponent(fileId) + '?uploadType=media';
    const resp = UrlFetchApp.fetch(url, {
      method: 'patch',
      contentType: mimeType,
      payload: bytes,
      headers: {
        Authorization: 'Bearer ' + ScriptApp.getOAuthToken(),
      },
      muteHttpExceptions: true,
    });
    const code = resp.getResponseCode();
    return code >= 200 && code < 300;
  } catch (e) {
    return false;
  }
}

function collectDriveTree(folder, prefix, outNotes, folderSet) {
  const files = folder.getFiles();
  while (files.hasNext()) {
    const f = files.next();
    if (f.isTrashed()) continue;
    const rawName = f.getName();
    if (rawName.toLowerCase().endsWith('.pdf') || f.getMimeType() === 'application/pdf') {
      const displayName = rawName.toLowerCase().endsWith('.pdf')
        ? rawName.slice(0, -4)
        : rawName;
      const id = f.getId();
      outNotes.push({
        id: id,
        name: displayName,
        fileName: rawName,
        folder: prefix,
        path: prefix ? prefix + '/' + rawName : rawName,
        sizeBytes: f.getSize(),
        updatedMs: f.getLastUpdated().getTime(),
        updatedIso: f.getLastUpdated().toISOString(),
        viewUrl: 'https://drive.google.com/file/d/' + id + '/view',
        previewUrl: 'https://drive.google.com/file/d/' + id + '/preview',
      });
    }
  }

  const subs = folder.getFolders();
  while (subs.hasNext()) {
    const sub = subs.next();
    if (sub.isTrashed()) continue;
    const subPath = prefix ? prefix + '/' + sub.getName() : sub.getName();
    folderSet[subPath] = true;
    collectDriveTree(sub, subPath, outNotes, folderSet);
  }
}

function isFileInsideFolder(file, rootFolderId) {
  const visited = {};
  const queue = [];
  const parents = file.getParents();
  while (parents.hasNext()) {
    queue.push({ folder: parents.next(), depth: 0 });
  }
  while (queue.length > 0) {
    const item = queue.shift();
    const fid = item.folder.getId();
    if (fid === rootFolderId) return true;
    if (visited[fid] || item.depth >= 20) continue;
    visited[fid] = true;
    const nextParents = item.folder.getParents();
    while (nextParents.hasNext()) {
      queue.push({ folder: nextParents.next(), depth: item.depth + 1 });
    }
  }
  return false;
}

function sanitizeName(name) {
  return String(name).replace(/[\\:*?"<>|]/g, '_').trim() || 'Untitled';
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function safeJsonForScript(obj) {
  return JSON.stringify(obj)
    .replace(/</g, '\\u003c')
    .replace(/>/g, '\\u003e')
    .replace(/&/g, '\\u0026')
    .replace(/\u2028/g, '\\u2028')
    .replace(/\u2029/g, '\\u2029');
}

/* ============================================================================
 * OneNote-Style Browser Viewer HTML/CSS/JS
 * ========================================================================== */

function buildViewerHtml(bootstrap) {
  const bootstrapJson = safeJsonForScript(bootstrap);

  return [
    '<!DOCTYPE html>',
    '<html lang="en">',
    '<head>',
    '<meta charset="utf-8">',
    '<title>Saber Notes</title>',
    '<style>',
    '  :root {',
    '    --bg: #f3f4f8;',
    '    --surface: #ffffff;',
    '    --surface-2: #f8f9fc;',
    '    --surface-hover: #eef1f8;',
    '    --border: #e2e6ef;',
    '    --text: #181c25;',
    '    --text-muted: #5d6679;',
    '    --accent: #6c3ce9;',
    '    --accent-soft: #efeaff;',
    '    --accent-text: #4c23bd;',
    '    --success: #16a34a;',
    '    --danger: #dc2626;',
    '    --canvas-bg: #e5e8f0;',
    '    --shadow: 0 2px 10px rgba(15, 23, 42, 0.08);',
    '    --page-shadow: 0 4px 20px rgba(15, 23, 42, 0.14);',
    '  }',
    '  [data-theme="dark"] {',
    '    --bg: #11131a;',
    '    --surface: #181b24;',
    '    --surface-2: #1f2330;',
    '    --surface-hover: #262b3b;',
    '    --border: #2c3244;',
    '    --text: #eef1f7;',
    '    --text-muted: #98a2b8;',
    '    --accent: #9b7bff;',
    '    --accent-soft: rgba(155, 123, 255, 0.16);',
    '    --accent-text: #d6c8ff;',
    '    --success: #4ade80;',
    '    --danger: #f87171;',
    '    --canvas-bg: #0c0e14;',
    '    --shadow: 0 2px 12px rgba(0, 0, 0, 0.35);',
    '    --page-shadow: 0 6px 24px rgba(0, 0, 0, 0.45);',
    '  }',
    '  * { box-sizing: border-box; }',
    '  html, body { margin: 0; padding: 0; height: 100%; overflow: hidden; font-family: system-ui, -apple-system, Segoe UI, Roboto, sans-serif; background: var(--bg); color: var(--text); }',
    '  button, input, select { font-family: inherit; color: inherit; }',
    '  .hidden { display: none !important; }',
    '',
    '  /* Unlock Screen */',
    '  .auth-wrap { height: 100%; display: flex; align-items: center; justify-content: center; padding: 20px; background: radial-gradient(circle at top right, var(--accent-soft), transparent 48%), var(--bg); }',
    '  .auth-card { width: 100%; max-width: 420px; background: var(--surface); border: 1px solid var(--border); border-radius: 16px; padding: 28px; box-shadow: var(--shadow); }',
    '  .auth-brand { display: flex; align-items: center; gap: 10px; margin-bottom: 8px; }',
    '  .brand-dot { width: 32px; height: 32px; border-radius: 10px; background: var(--accent); color: #fff; display: grid; place-items: center; font-weight: 800; font-size: 16px; }',
    '  .auth-card h1 { margin: 0; font-size: 20px; }',
    '  .auth-card p { margin: 6px 0 20px; font-size: 13.5px; color: var(--text-muted); line-height: 1.45; }',
    '  .field { margin-bottom: 14px; }',
    '  .field label { display: block; font-size: 12.5px; font-weight: 600; margin-bottom: 6px; color: var(--text-muted); }',
    '  .field input { width: 100%; padding: 10px 12px; border-radius: 9px; border: 1px solid var(--border); background: var(--surface-2); font-size: 14px; outline: none; }',
    '  .field input:focus { border-color: var(--accent); box-shadow: 0 0 0 3px var(--accent-soft); }',
    '  .check-row { display: flex; align-items: center; gap: 8px; font-size: 13px; color: var(--text-muted); margin-bottom: 16px; cursor: pointer; }',
    '  .btn-primary { width: 100%; padding: 11px 14px; border: none; border-radius: 10px; background: var(--accent); color: #fff; font-weight: 600; font-size: 14px; cursor: pointer; }',
    '  .btn-primary:hover { filter: brightness(1.06); }',
    '  .btn-primary:disabled { opacity: 0.6; cursor: wait; }',
    '  .auth-error { margin-top: 12px; padding: 10px 12px; border-radius: 8px; font-size: 13px; color: var(--danger); background: rgba(220, 38, 38, 0.1); border: 1px solid rgba(220, 38, 38, 0.25); }',
    '',
    '  /* App Shell */',
    '  .app { display: flex; flex-direction: column; height: 100%; }',
    '  .topbar { height: 54px; flex-shrink: 0; background: var(--surface); border-bottom: 1px solid var(--border); padding: 0 14px; display: flex; align-items: center; gap: 10px; }',
    '  .topbar-brand { display: flex; align-items: center; gap: 8px; font-weight: 700; font-size: 15px; white-space: nowrap; }',
    '  .root-chip { font-size: 11.5px; font-weight: 600; padding: 3px 8px; border-radius: 999px; background: var(--accent-soft); color: var(--accent-text); max-width: 150px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }',
    '  .search-wrap { flex: 1; max-width: 380px; margin: 0 auto; position: relative; }',
    '  .search-wrap input { width: 100%; padding: 7px 32px 7px 12px; border-radius: 9px; border: 1px solid var(--border); background: var(--surface-2); font-size: 13.5px; outline: none; }',
    '  .search-wrap input:focus { border-color: var(--accent); }',
    '  .search-clear { position: absolute; right: 6px; top: 50%; transform: translateY(-50%); border: none; background: transparent; color: var(--text-muted); cursor: pointer; font-size: 15px; padding: 2px 6px; }',
    '  .topbar-actions { display: flex; align-items: center; gap: 6px; flex-shrink: 0; }',
    '  .icon-btn { border: 1px solid var(--border); background: var(--surface-2); border-radius: 8px; padding: 6px 10px; font-size: 12.5px; font-weight: 600; cursor: pointer; display: inline-flex; align-items: center; gap: 5px; text-decoration: none; color: var(--text); white-space: nowrap; }',
    '  .icon-btn:hover { background: var(--surface-hover); }',
    '  .icon-btn.active { background: var(--accent-soft); border-color: var(--accent); color: var(--accent-text); }',
    '  .live-dot { width: 7px; height: 7px; border-radius: 50%; background: var(--text-muted); display: inline-block; }',
    '  .icon-btn.active .live-dot { background: var(--success); box-shadow: 0 0 0 3px rgba(22, 163, 74, 0.22); }',
    '',
    '  /* 3-Pane Workspace */',
    '  .workspace { flex: 1; min-height: 0; display: grid; grid-template-columns: 225px 270px 1fr; }',
    '  .workspace.focus-mode { grid-template-columns: 0px 0px 1fr; }',
    '  .workspace.focus-mode .pane-folders, .workspace.focus-mode .pane-notes { overflow: hidden; border-right: none; padding: 0; opacity: 0; pointer-events: none; }',
    '',
    '  .pane-folders { background: var(--surface-2); border-right: 1px solid var(--border); display: flex; flex-direction: column; min-height: 0; overflow-y: auto; padding: 10px 8px; }',
    '  .pane-section-label { font-size: 11px; font-weight: 700; text-transform: uppercase; letter-spacing: 0.06em; color: var(--text-muted); padding: 10px 10px 6px; }',
    '  .folder-item { display: flex; align-items: center; gap: 8px; width: 100%; border: none; background: transparent; text-align: left; padding: 8px 10px; border-radius: 8px; cursor: pointer; font-size: 13.5px; color: var(--text); position: relative; }',
    '  .folder-item:hover { background: var(--surface-hover); }',
    '  .folder-item.active { background: var(--accent-soft); color: var(--accent-text); font-weight: 600; }',
    '  .folder-swatch { width: 4px; height: 18px; border-radius: 3px; flex-shrink: 0; }',
    '  .folder-name { flex: 1; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }',
    '  .folder-count { font-size: 11.5px; color: var(--text-muted); }',
    '',
    '  .pane-notes { background: var(--surface); border-right: 1px solid var(--border); display: flex; flex-direction: column; min-height: 0; }',
    '  .notes-header { padding: 10px 12px; border-bottom: 1px solid var(--border); display: flex; align-items: center; justify-content: space-between; gap: 8px; }',
    '  .notes-header-title { font-weight: 700; font-size: 13.5px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }',
    '  .sort-select { font-size: 12px; padding: 4px 6px; border-radius: 6px; border: 1px solid var(--border); background: var(--surface-2); }',
    '  .notes-list { flex: 1; overflow-y: auto; padding: 8px; display: flex; flex-direction: column; gap: 6px; }',
    '  .note-card { width: 100%; text-align: left; border: 1px solid transparent; background: transparent; border-radius: 10px; padding: 10px 11px; cursor: pointer; display: flex; flex-direction: column; gap: 4px; }',
    '  .note-card:hover { background: var(--surface-hover); }',
    '  .note-card.active { background: var(--accent-soft); border-color: var(--accent); }',
    '  .note-title { font-weight: 600; font-size: 13.5px; line-height: 1.3; word-break: break-word; }',
    '  .note-meta { display: flex; align-items: center; gap: 6px; flex-wrap: wrap; font-size: 11.5px; color: var(--text-muted); }',
    '  .note-folder-pill { padding: 1px 6px; border-radius: 5px; background: var(--surface-2); border: 1px solid var(--border); max-width: 140px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }',
    '  .empty-state { padding: 28px 16px; text-align: center; color: var(--text-muted); font-size: 13px; line-height: 1.5; }',
    '',
    '  /* Viewer Pane */',
    '  .pane-viewer { display: flex; flex-direction: column; min-height: 0; background: var(--canvas-bg); position: relative; }',
    '  .viewer-bar { min-height: 46px; flex-shrink: 0; background: var(--surface); border-bottom: 1px solid var(--border); padding: 6px 12px; display: flex; align-items: center; justify-content: space-between; gap: 8px; flex-wrap: wrap; }',
    '  .viewer-title-group { display: flex; align-items: center; gap: 8px; min-width: 0; flex: 1; }',
    '  .viewer-title { font-weight: 700; font-size: 14px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }',
    '  .viewer-sub { font-size: 12px; color: var(--text-muted); white-space: nowrap; }',
    '  .viewer-controls { display: flex; align-items: center; gap: 5px; flex-wrap: wrap; }',
    '  .zoom-pill { font-size: 12px; font-weight: 600; min-width: 44px; text-align: center; color: var(--text-muted); }',
    '  .page-pill { font-size: 12px; font-weight: 600; padding: 4px 8px; border-radius: 6px; background: var(--surface-2); border: 1px solid var(--border); color: var(--text-muted); }',
    '',
    '  .viewer-body { flex: 1; min-height: 0; overflow: auto; position: relative; }',
    '  .pdf-pages { display: flex; flex-direction: column; align-items: center; gap: 18px; padding: 20px 16px 40px; }',
    '  .pdf-page-wrap { background: #fff; box-shadow: var(--page-shadow); border-radius: 4px; overflow: hidden; position: relative; }',
    '  .pdf-page-wrap canvas { display: block; }',
    '  .pdf-pages.invert-paper .pdf-page-wrap { filter: invert(0.92) hue-rotate(180deg); }',
    '  .drive-iframe { width: 100%; height: 100%; border: 0; display: block; background: #fff; }',
    '  .viewer-placeholder { height: 100%; display: flex; flex-direction: column; align-items: center; justify-content: center; padding: 28px; text-align: center; color: var(--text-muted); gap: 8px; }',
    '  .viewer-placeholder h2 { margin: 0; font-size: 17px; color: var(--text); }',
    '  .viewer-placeholder p { margin: 0; max-width: 380px; font-size: 13.5px; line-height: 1.5; }',
    '  .spinner { width: 28px; height: 28px; border: 3px solid var(--border); border-top-color: var(--accent); border-radius: 50%; animation: spin 0.75s linear infinite; }',
    '  @keyframes spin { to { transform: rotate(360deg); } }',
    '  .toast { position: fixed; right: 16px; bottom: 16px; background: var(--surface); color: var(--text); border: 1px solid var(--border); box-shadow: var(--shadow); padding: 9px 14px; border-radius: 10px; font-size: 13px; z-index: 40; opacity: 0; transform: translateY(8px); transition: opacity 0.2s, transform 0.2s; pointer-events: none; }',
    '  .toast.show { opacity: 1; transform: translateY(0); }',
    '',
    '  /* Responsive (Tablet / Narrow Windows) */',
    '  @media (max-width: 960px) {',
    '    .workspace { grid-template-columns: 190px 220px 1fr; }',
    '    .root-chip, .hide-sm { display: none; }',
    '  }',
    '  @media (max-width: 720px) {',
    '    .workspace { grid-template-columns: 1fr; grid-template-rows: auto auto 1fr; }',
    '    .pane-folders { max-height: 115px; border-right: none; border-bottom: 1px solid var(--border); flex-direction: row; overflow-x: auto; overflow-y: hidden; align-items: center; }',
    '    .pane-section-label { display: none; }',
    '    .folder-item { width: auto; flex-shrink: 0; }',
    '    .pane-notes { max-height: 160px; border-right: none; border-bottom: 1px solid var(--border); }',
    '  }',
    '</style>',
    '</head>',
    '<body>',
    '',
    '<!-- Unlock Screen -->',
    '<div id="authScreen" class="auth-wrap">',
    '  <form id="authForm" class="auth-card">',
    '    <div class="auth-brand">',
    '      <div class="brand-dot">S</div>',
    '      <h1>Saber Notes</h1>',
    '    </div>',
    '    <p>Enter the Secret Token from your Google Apps Script bridge to browse your handwritten notes from Google Drive.</p>',
    '    <div class="field">',
    '      <label for="tokenInput">Secret Token</label>',
    '      <input id="tokenInput" type="password" autocomplete="current-password" placeholder="Your bridge secret token" required>',
    '    </div>',
    '    <div class="field">',
    '      <label for="rootFolderInput">Google Drive Root Folder</label>',
    '      <input id="rootFolderInput" type="text" placeholder="Saber Notes">',
    '    </div>',
    '    <label class="check-row">',
    '      <input id="rememberCheck" type="checkbox" checked>',
    '      Remember on this browser',
    '    </label>',
    '    <button id="unlockBtn" class="btn-primary" type="submit">Open Notebooks</button>',
    '    <div id="authError" class="auth-error hidden"></div>',
    '  </form>',
    '</div>',
    '',
    '<!-- Main OneNote-Style App -->',
    '<div id="appShell" class="app hidden">',
    '  <header class="topbar">',
    '    <div class="topbar-brand">',
    '      <div class="brand-dot" style="width:26px;height:26px;font-size:13px;border-radius:8px;">S</div>',
    '      <span>Saber Notes</span>',
    '      <span id="rootChip" class="root-chip"></span>',
    '    </div>',
    '    <div class="search-wrap">',
    '      <input id="searchInput" type="text" placeholder="Search notes or folders... ( / )">',
    '      <button id="searchClearBtn" class="search-clear hidden" type="button" title="Clear search">&times;</button>',
    '    </div>',
    '    <div class="topbar-actions">',
    '      <button id="liveBtn" class="icon-btn active" type="button" title="Auto-check Google Drive every 15s for new tablet edits">',
    '        <span class="live-dot"></span><span class="hide-sm">Live</span>',
    '      </button>',
    '      <button id="refreshBtn" class="icon-btn" type="button" title="Refresh notes (R)">Refresh</button>',
    '      <button id="themeBtn" class="icon-btn" type="button" title="Switch light / dark UI">Theme</button>',
    '      <a id="driveFolderLink" class="icon-btn hide-sm" href="#" target="_blank" rel="noopener">Drive &#8599;</a>',
    '      <button id="lockBtn" class="icon-btn" type="button" title="Sign out / lock">Lock</button>',
    '    </div>',
    '  </header>',
    '',
    '  <div id="workspace" class="workspace">',
    '    <aside class="pane-folders" id="foldersPane"></aside>',
    '',
    '    <section class="pane-notes">',
    '      <div class="notes-header">',
    '        <span id="notesHeaderTitle" class="notes-header-title">All Notes</span>',
    '        <select id="sortSelect" class="sort-select" aria-label="Sort notes">',
    '          <option value="recent">Recent</option>',
    '          <option value="name">A &ndash; Z</option>',
    '        </select>',
    '      </div>',
    '      <div id="notesList" class="notes-list"></div>',
    '    </section>',
    '',
    '    <main class="pane-viewer">',
    '      <div class="viewer-bar">',
    '        <div class="viewer-title-group">',
    '          <button id="focusBtn" class="icon-btn" type="button" title="Toggle sidebars (F)">&#9776;</button>',
    '          <span id="viewerTitle" class="viewer-title">Select a note</span>',
    '          <span id="viewerSub" class="viewer-sub"></span>',
    '        </div>',
    '        <div id="viewerControls" class="viewer-controls hidden">',
    '          <span id="pagePill" class="page-pill">Page 1 / 1</span>',
    '          <button id="zoomOutBtn" class="icon-btn" type="button" title="Zoom out (-)">&minus;</button>',
    '          <span id="zoomLabel" class="zoom-pill">Fit</span>',
    '          <button id="zoomInBtn" class="icon-btn" type="button" title="Zoom in (+)">+</button>',
    '          <button id="zoomFitBtn" class="icon-btn" type="button" title="Fit page width">Fit</button>',
    '          <button id="invertPaperBtn" class="icon-btn" type="button" title="Dark paper mode for handwritten notes">Dark Paper</button>',
    '          <button id="modeToggleBtn" class="icon-btn" type="button" title="Switch between fast PDF.js canvas and Google Drive preview">Drive View</button>',
    '          <button id="downloadBtn" class="icon-btn" type="button" title="Download PDF">Download</button>',
    '          <a id="openDriveFileLink" class="icon-btn" href="#" target="_blank" rel="noopener">Drive &#8599;</a>',
    '        </div>',
    '      </div>',
    '      <div id="viewerBody" class="viewer-body">',
    '        <div class="viewer-placeholder">',
    '          <h2>Your Handwritten Notes</h2>',
    '          <p>Select a note from the list to view it here. Enable <strong>Live</strong> to automatically see new edits shortly after you write on your tablet.</p>',
    '        </div>',
    '      </div>',
    '    </main>',
    '  </div>',
    '</div>',
    '',
    '<div id="toast" class="toast"></div>',
    '',
    '<script src="https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js"></script>',
    '<script src="https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js"></script>',
    '<script>',
    '(function () {',
    '  const BOOTSTRAP = ' + bootstrapJson + ';',
    '  const STORAGE_KEY = "saber_drive_viewer_v1";',
    '  const NOTEBOOK_COLORS = ["#6c3ce9", "#2563eb", "#0891b2", "#059669", "#d97706", "#dc2626", "#db2777", "#7c3aed"];',
    '  const LIVE_POLL_MS = 15000;',
    '',
    '  const state = {',
    '    token: "",',
    '    rootFolder: BOOTSTRAP.initialRootFolder || BOOTSTRAP.defaultRootFolder,',
    '    rootFolderUrl: "",',
    '    folders: [],',
    '    notes: [],',
    '    selectedFolder: "__ALL__",',
    '    searchQuery: "",',
    '    sortBy: "recent",',
    '    activeNoteId: null,',
    '    activeNoteUpdatedMs: 0,',
    '    viewMode: "pdfjs", // "pdfjs" | "iframe"',
    '    zoomMode: "fit",   // "fit" | "manual"',
    '    zoomScale: 1.0,',
    '    invertPaper: false,',
    '    theme: "light",',
    '    liveEnabled: true,',
    '    focusMode: false,',
    '    pollTimer: null,',
    '    isListing: false,',
    '    renderGeneration: 0,',
    '    currentPdfDoc: null,',
    '    currentPdfBytes: null,',
    '    currentPdfName: "",',
    '  };',
    '',
    '  const els = {',
    '    authScreen: document.getElementById("authScreen"),',
    '    authForm: document.getElementById("authForm"),',
    '    tokenInput: document.getElementById("tokenInput"),',
    '    rootFolderInput: document.getElementById("rootFolderInput"),',
    '    rememberCheck: document.getElementById("rememberCheck"),',
    '    unlockBtn: document.getElementById("unlockBtn"),',
    '    authError: document.getElementById("authError"),',
    '    appShell: document.getElementById("appShell"),',
    '    rootChip: document.getElementById("rootChip"),',
    '    searchInput: document.getElementById("searchInput"),',
    '    searchClearBtn: document.getElementById("searchClearBtn"),',
    '    liveBtn: document.getElementById("liveBtn"),',
    '    refreshBtn: document.getElementById("refreshBtn"),',
    '    themeBtn: document.getElementById("themeBtn"),',
    '    driveFolderLink: document.getElementById("driveFolderLink"),',
    '    lockBtn: document.getElementById("lockBtn"),',
    '    workspace: document.getElementById("workspace"),',
    '    foldersPane: document.getElementById("foldersPane"),',
    '    notesHeaderTitle: document.getElementById("notesHeaderTitle"),',
    '    sortSelect: document.getElementById("sortSelect"),',
    '    notesList: document.getElementById("notesList"),',
    '    focusBtn: document.getElementById("focusBtn"),',
    '    viewerTitle: document.getElementById("viewerTitle"),',
    '    viewerSub: document.getElementById("viewerSub"),',
    '    viewerControls: document.getElementById("viewerControls"),',
    '    pagePill: document.getElementById("pagePill"),',
    '    zoomOutBtn: document.getElementById("zoomOutBtn"),',
    '    zoomLabel: document.getElementById("zoomLabel"),',
    '    zoomInBtn: document.getElementById("zoomInBtn"),',
    '    zoomFitBtn: document.getElementById("zoomFitBtn"),',
    '    invertPaperBtn: document.getElementById("invertPaperBtn"),',
    '    modeToggleBtn: document.getElementById("modeToggleBtn"),',
    '    downloadBtn: document.getElementById("downloadBtn"),',
    '    openDriveFileLink: document.getElementById("openDriveFileLink"),',
    '    viewerBody: document.getElementById("viewerBody"),',
    '    toast: document.getElementById("toast"),',
    '  };',
    '',
    '  function loadSavedPrefs() {',
    '    try {',
    '      const raw = localStorage.getItem(STORAGE_KEY);',
    '      return raw ? JSON.parse(raw) : {};',
    '    } catch (_) { return {}; }',
    '  }',
    '',
    '  function savePrefs(patch) {',
    '    try {',
    '      const cur = loadSavedPrefs();',
    '      localStorage.setItem(STORAGE_KEY, JSON.stringify(Object.assign(cur, patch)));',
    '    } catch (_) {}',
    '  }',
    '',
    '  let toastTimer = null;',
    '  function showToast(msg) {',
    '    els.toast.textContent = msg;',
    '    els.toast.classList.add("show");',
    '    clearTimeout(toastTimer);',
    '    toastTimer = setTimeout(function () { els.toast.classList.remove("show"); }, 2600);',
    '  }',
    '',
    '  function applyTheme(theme) {',
    '    state.theme = theme === "dark" ? "dark" : "light";',
    '    document.documentElement.setAttribute("data-theme", state.theme);',
    '    els.themeBtn.textContent = state.theme === "dark" ? "Light" : "Dark";',
    '    savePrefs({ theme: state.theme });',
    '  }',
    '',
    '  function applyPaperInvert() {',
    '    els.invertPaperBtn.classList.toggle("active", state.invertPaper);',
    '    const pagesEl = els.viewerBody.querySelector(".pdf-pages");',
    '    if (pagesEl) pagesEl.classList.toggle("invert-paper", state.invertPaper);',
    '    savePrefs({ invertPaper: state.invertPaper });',
    '  }',
    '',
    '  function showAuthError(msg) {',
    '    if (!msg) {',
    '      els.authError.classList.add("hidden");',
    '      els.authError.textContent = "";',
    '    } else {',
    '      els.authError.textContent = msg;',
    '      els.authError.classList.remove("hidden");',
    '    }',
    '  }',
    '',
    '  function showAuthScreen(errorMsg) {',
    '    stopLivePolling();',
    '    els.appShell.classList.add("hidden");',
    '    els.authScreen.classList.remove("hidden");',
    '    els.rootFolderInput.value = state.rootFolder || BOOTSTRAP.defaultRootFolder;',
    '    showAuthError(errorMsg || "");',
    '  }',
    '',
    '  function showAppShell() {',
    '    els.authScreen.classList.add("hidden");',
    '    els.appShell.classList.remove("hidden");',
    '    if (state.liveEnabled) startLivePolling();',
    '  }',
    '',
    '  function formatBytes(bytes) {',
    '    if (!bytes || bytes < 0) return "";',
    '    if (bytes < 1024) return bytes + " B";',
    '    if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(0) + " KB";',
    '    return (bytes / (1024 * 1024)).toFixed(1) + " MB";',
    '  }',
    '',
    '  function formatRelativeTime(ms) {',
    '    if (!ms) return "";',
    '    const diffSec = Math.max(0, Math.floor((Date.now() - ms) / 1000));',
    '    if (diffSec < 45) return "Just now";',
    '    if (diffSec < 3600) return Math.floor(diffSec / 60) + "m ago";',
    '    if (diffSec < 86400) return Math.floor(diffSec / 3600) + "h ago";',
    '    const d = new Date(ms);',
    '    const months = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];',
    '    return months[d.getMonth()] + " " + d.getDate() + ", " + String(d.getHours()).padStart(2, "0") + ":" + String(d.getMinutes()).padStart(2, "0");',
    '  }',
    '',
    '  function colorForNotebook(topName) {',
    '    let hash = 0;',
    '    for (let i = 0; i < topName.length; i++) hash = ((hash << 5) - hash) + topName.charCodeAt(i);',
    '    return NOTEBOOK_COLORS[Math.abs(hash) % NOTEBOOK_COLORS.length];',
    '  }',
    '',
    '  function fetchNotes(options) {',
    '    options = options || {};',
    '    if (state.isListing) return;',
    '    state.isListing = true;',
    '    if (!options.silent) {',
    '      els.refreshBtn.disabled = true;',
    '      els.refreshBtn.textContent = "Syncing...";',
    '    }',
    '',
    '    google.script.run',
    '      .withSuccessHandler(function (res) {',
    '        state.isListing = false;',
    '        els.refreshBtn.disabled = false;',
    '        els.refreshBtn.textContent = "Refresh";',
    '',
    '        if (!res || !res.ok) {',
    '          const errText = (res && res.error) ? res.error : "Could not load notes.";',
    '          if (options.fromAuth) {',
    '            els.unlockBtn.disabled = false;',
    '            els.unlockBtn.textContent = "Open Notebooks";',
    '            showAuthError(errText);',
    '          } else if (!options.silent) {',
    '            showToast("Sync error: " + errText);',
    '          }',
    '          return;',
    '        }',
    '',
    '        if (options.fromAuth) {',
    '          els.unlockBtn.disabled = false;',
    '          els.unlockBtn.textContent = "Open Notebooks";',
    '          if (els.rememberCheck.checked) {',
    '            savePrefs({ token: state.token, rootFolder: state.rootFolder });',
    '          } else {',
    '            savePrefs({ token: "", rootFolder: state.rootFolder });',
    '          }',
    '          showAppShell();',
    '        }',
    '',
    '        const prevActiveUpdated = state.activeNoteUpdatedMs;',
    '        state.rootFolder = res.rootFolderName || state.rootFolder;',
    '        state.rootFolderUrl = res.rootFolderUrl || "";',
    '        state.folders = res.folders || [];',
    '        state.notes = res.notes || [];',
    '',
    '        els.rootChip.textContent = state.rootFolder;',
    '        if (state.rootFolderUrl) els.driveFolderLink.href = state.rootFolderUrl;',
    '',
    '        renderFolders();',
    '        renderNotesList();',
    '',
    '        if (state.activeNoteId) {',
    '          const updatedNote = state.notes.find(function (n) { return n.id === state.activeNoteId; });',
    '          if (updatedNote && updatedNote.updatedMs > prevActiveUpdated) {',
    '            state.activeNoteUpdatedMs = updatedNote.updatedMs;',
    '            openNote(updatedNote, { preserveScroll: true, silentReload: true });',
    '            showToast("Updated: " + updatedNote.name);',
    '          }',
    '        } else if (options.autoSelectFirst && state.notes.length > 0) {',
    '          openNote(state.notes[0]);',
    '        }',
    '      })',
    '      .withFailureHandler(function (err) {',
    '        state.isListing = false;',
    '        els.refreshBtn.disabled = false;',
    '        els.refreshBtn.textContent = "Refresh";',
    '        const msg = err && err.message ? err.message : String(err);',
    '        if (options.fromAuth) {',
    '          els.unlockBtn.disabled = false;',
    '          els.unlockBtn.textContent = "Open Notebooks";',
    '          showAuthError(msg);',
    '        } else if (!options.silent) {',
    '          showToast("Connection failed: " + msg);',
    '        }',
    '      })',
    '      .apiListNotes(state.token, state.rootFolder);',
    '  }',
    '',
    '  function getFilteredNotes() {',
    '    const q = state.searchQuery.trim().toLowerCase();',
    '    const weekAgo = Date.now() - 7 * 86400 * 1000;',
    '    const list = state.notes.filter(function (note) {',
    '      if (q) {',
    '        return note.name.toLowerCase().indexOf(q) !== -1 || note.folder.toLowerCase().indexOf(q) !== -1;',
    '      }',
    '      if (state.selectedFolder === "__ALL__") return true;',
    '      if (state.selectedFolder === "__RECENT__") return note.updatedMs >= weekAgo;',
    '      if (state.selectedFolder === "__ROOT__") return note.folder === "";',
    '      return note.folder === state.selectedFolder || note.folder.indexOf(state.selectedFolder + "/") === 0;',
    '    });',
    '',
    '    if (state.sortBy === "name") {',
    '      list.sort(function (a, b) { return a.name.toLowerCase().localeCompare(b.name.toLowerCase()); });',
    '    } else {',
    '      list.sort(function (a, b) { return b.updatedMs - a.updatedMs; });',
    '    }',
    '    return list;',
    '  }',
    '',
    '  function renderFolders() {',
    '    const pane = els.foldersPane;',
    '    pane.innerHTML = "";',
    '',
    '    const weekAgo = Date.now() - 7 * 86400 * 1000;',
    '    const recentCount = state.notes.filter(function (n) { return n.updatedMs >= weekAgo; }).length;',
    '    const rootOnlyCount = state.notes.filter(function (n) { return n.folder === ""; }).length;',
    '',
    '    function addItem(key, label, count, swatchColor, depth) {',
    '      const btn = document.createElement("button");',
    '      btn.type = "button";',
    '      btn.className = "folder-item" + (state.selectedFolder === key && !state.searchQuery.trim() ? " active" : "");',
    '      if (depth > 0) btn.style.paddingLeft = (10 + depth * 14) + "px";',
    '',
    '      const sw = document.createElement("span");',
    '      sw.className = "folder-swatch";',
    '      sw.style.background = swatchColor || "var(--accent)";',
    '      btn.appendChild(sw);',
    '',
    '      const nameSpan = document.createElement("span");',
    '      nameSpan.className = "folder-name";',
    '      nameSpan.textContent = label;',
    '      btn.appendChild(nameSpan);',
    '',
    '      const countSpan = document.createElement("span");',
    '      countSpan.className = "folder-count";',
    '      countSpan.textContent = String(count);',
    '      btn.appendChild(countSpan);',
    '',
    '      btn.addEventListener("click", function () {',
    '        state.selectedFolder = key;',
    '        state.searchQuery = "";',
    '        els.searchInput.value = "";',
    '        els.searchClearBtn.classList.add("hidden");',
    '        renderFolders();',
    '        renderNotesList();',
    '      });',
    '      pane.appendChild(btn);',
    '    }',
    '',
    '    addItem("__ALL__", "All Notes", state.notes.length, "#6c3ce9", 0);',
    '    addItem("__RECENT__", "Last 7 Days", recentCount, "#0891b2", 0);',
    '    if (rootOnlyCount > 0 && state.folders.length > 0) {',
    '      addItem("__ROOT__", "Unfiled", rootOnlyCount, "#64748b", 0);',
    '    }',
    '',
    '    if (state.folders.length > 0) {',
    '      const lbl = document.createElement("div");',
    '      lbl.className = "pane-section-label";',
    '      lbl.textContent = "Notebooks / Folders";',
    '      pane.appendChild(lbl);',
    '',
    '      state.folders.forEach(function (folderPath) {',
    '        const parts = folderPath.split("/");',
    '        const topName = parts[0];',
    '        const leafName = parts[parts.length - 1];',
    '        const depth = parts.length - 1;',
    '        const count = state.notes.filter(function (n) {',
    '          return n.folder === folderPath || n.folder.indexOf(folderPath + "/") === 0;',
    '        }).length;',
    '        addItem(folderPath, leafName, count, colorForNotebook(topName), depth);',
    '      });',
    '    }',
    '  }',
    '',
    '  function renderNotesList() {',
    '    const list = getFilteredNotes();',
    '    const q = state.searchQuery.trim();',
    '    if (q) {',
    '      els.notesHeaderTitle.textContent = "Search (" + list.length + ")";',
    '    } else if (state.selectedFolder === "__ALL__") {',
    '      els.notesHeaderTitle.textContent = "All Notes (" + list.length + ")";',
    '    } else if (state.selectedFolder === "__RECENT__") {',
    '      els.notesHeaderTitle.textContent = "Last 7 Days (" + list.length + ")";',
    '    } else if (state.selectedFolder === "__ROOT__") {',
    '      els.notesHeaderTitle.textContent = "Unfiled (" + list.length + ")";',
    '    } else {',
    '      const parts = state.selectedFolder.split("/");',
    '      els.notesHeaderTitle.textContent = parts[parts.length - 1] + " (" + list.length + ")";',
    '    }',
    '',
    '    els.notesList.innerHTML = "";',
    '    if (list.length === 0) {',
    '      const empty = document.createElement("div");',
    '      empty.className = "empty-state";',
    '      empty.textContent = q ? "No notes match your search." : "No PDF notes in this folder yet. Save a note in Saber on your tablet to sync it here.";',
    '      els.notesList.appendChild(empty);',
    '      return;',
    '    }',
    '',
    '    list.forEach(function (note) {',
    '      const card = document.createElement("button");',
    '      card.type = "button";',
    '      card.className = "note-card" + (note.id === state.activeNoteId ? " active" : "");',
    '',
    '      const title = document.createElement("div");',
    '      title.className = "note-title";',
    '      title.textContent = note.name;',
    '      card.appendChild(title);',
    '',
    '      const meta = document.createElement("div");',
    '      meta.className = "note-meta";',
    '',
    '      if (note.folder && (state.selectedFolder === "__ALL__" || state.selectedFolder === "__RECENT__" || q)) {',
    '        const pill = document.createElement("span");',
    '        pill.className = "note-folder-pill";',
    '        pill.textContent = note.folder;',
    '        meta.appendChild(pill);',
    '      }',
    '',
    '      const timeSpan = document.createElement("span");',
    '      timeSpan.textContent = formatRelativeTime(note.updatedMs);',
    '      meta.appendChild(timeSpan);',
    '',
    '      const sizeStr = formatBytes(note.sizeBytes);',
    '      if (sizeStr) {',
    '        const sizeSpan = document.createElement("span");',
    '        sizeSpan.textContent = "\\u00b7 " + sizeStr;',
    '        meta.appendChild(sizeSpan);',
    '      }',
    '',
    '      card.appendChild(meta);',
    '      card.addEventListener("click", function () { openNote(note); });',
    '      els.notesList.appendChild(card);',
    '    });',
    '  }',
    '',
    '  function base64ToUint8Array(base64) {',
    '    const binary = atob(base64);',
    '    const len = binary.length;',
    '    const bytes = new Uint8Array(len);',
    '    for (let i = 0; i < len; i++) bytes[i] = binary.charCodeAt(i);',
    '    return bytes;',
    '  }',
    '',
    '  function updateViewerModeButtons() {',
    '    const isPdfJs = state.viewMode === "pdfjs";',
    '    els.modeToggleBtn.textContent = isPdfJs ? "Drive View" : "Fast View";',
    '    els.zoomOutBtn.classList.toggle("hidden", !isPdfJs);',
    '    els.zoomLabel.classList.toggle("hidden", !isPdfJs);',
    '    els.zoomInBtn.classList.toggle("hidden", !isPdfJs);',
    '    els.zoomFitBtn.classList.toggle("hidden", !isPdfJs);',
    '    els.invertPaperBtn.classList.toggle("hidden", !isPdfJs);',
    '    els.pagePill.classList.toggle("hidden", !isPdfJs);',
    '  }',
    '',
    '  function openNote(note, opts) {',
    '    opts = opts || {};',
    '    const prevScrollRatio = opts.preserveScroll && els.viewerBody.scrollHeight > 0',
    '      ? els.viewerBody.scrollTop / els.viewerBody.scrollHeight',
    '      : 0;',
    '',
    '    state.activeNoteId = note.id;',
    '    state.activeNoteUpdatedMs = note.updatedMs;',
    '    state.currentPdfName = note.fileName || (note.name + ".pdf");',
    '    state.renderGeneration++;',
    '    const gen = state.renderGeneration;',
    '',
    '    els.viewerTitle.textContent = note.name;',
    '    els.viewerSub.textContent = (note.folder ? note.folder + " \\u00b7 " : "") + "Updated " + formatRelativeTime(note.updatedMs);',
    '    els.openDriveFileLink.href = note.viewUrl;',
    '    els.viewerControls.classList.remove("hidden");',
    '    renderNotesList();',
    '',
    '    const canUsePdfJs = typeof window.pdfjsLib !== "undefined" && state.viewMode === "pdfjs";',
    '    if (!canUsePdfJs) {',
    '      state.viewMode = "iframe";',
    '      updateViewerModeButtons();',
    '      renderDriveIframe(note.previewUrl);',
    '      return;',
    '    }',
    '',
    '    updateViewerModeButtons();',
    '    if (!opts.silentReload) {',
    '      els.viewerBody.innerHTML = "<div class=\\"viewer-placeholder\\"><div class=\\"spinner\\"></div><p>Loading handwritten pages...</p></div>";',
    '    }',
    '',
    '    google.script.run',
    '      .withSuccessHandler(function (res) {',
    '        if (gen !== state.renderGeneration) return;',
    '        if (!res || !res.ok) {',
    '          const errMsg = (res && res.error) ? res.error : "Failed to load PDF.";',
    '          els.viewerBody.innerHTML = "<div class=\\"viewer-placeholder\\"><h2>Could not load note</h2><p></p></div>";',
    '          els.viewerBody.querySelector("p").textContent = errMsg;',
    '          return;',
    '        }',
    '        if (res.tooLarge) {',
    '          showToast("Large PDF (>24 MB): using Google Drive preview");',
    '          state.viewMode = "iframe";',
    '          updateViewerModeButtons();',
    '          renderDriveIframe(res.previewUrl);',
    '          return;',
    '        }',
    '',
    '        const bytes = base64ToUint8Array(res.base64);',
    '        state.currentPdfBytes = bytes;',
    '        renderPdfBytes(bytes, gen, prevScrollRatio, Boolean(opts.silentReload));',
    '      })',
    '      .withFailureHandler(function (err) {',
    '        if (gen !== state.renderGeneration) return;',
    '        showToast("Falling back to Drive preview");',
    '        state.viewMode = "iframe";',
    '        updateViewerModeButtons();',
    '        renderDriveIframe(note.previewUrl);',
    '      })',
    '      .apiGetNotePdf(state.token, note.id, state.rootFolder);',
    '  }',
    '',
    '  function renderDriveIframe(previewUrl) {',
    '    els.viewerBody.innerHTML = "";',
    '    const frame = document.createElement("iframe");',
    '    frame.className = "drive-iframe";',
    '    frame.src = previewUrl;',
    '    els.viewerBody.appendChild(frame);',
    '  }',
    '',
    '  function renderPdfBytes(bytes, gen, restoreScrollRatio, swapWhenReady) {',
    '    // Pass a copy because PDF.js may transfer the underlying ArrayBuffer',
    '    const task = window.pdfjsLib.getDocument({ data: bytes.slice(0) });',
    '    task.promise.then(function (pdfDoc) {',
    '      if (gen !== state.renderGeneration) return;',
    '      state.currentPdfDoc = pdfDoc;',
    '      return renderCurrentPdfPages(gen, restoreScrollRatio, swapWhenReady);',
    '    }).catch(function () {',
    '      if (gen !== state.renderGeneration) return;',
    '      const activeNote = state.notes.find(function (n) { return n.id === state.activeNoteId; });',
    '      if (activeNote) {',
    '        state.viewMode = "iframe";',
    '        updateViewerModeButtons();',
    '        renderDriveIframe(activeNote.previewUrl);',
    '      }',
    '    });',
    '  }',
    '',
    '  function renderCurrentPdfPages(gen, restoreScrollRatio, swapWhenReady) {',
    '    const pdfDoc = state.currentPdfDoc;',
    '    if (!pdfDoc) return;',
    '    const numPages = pdfDoc.numPages;',
    '    els.pagePill.textContent = "Page 1 / " + numPages;',
    '',
    '    const container = document.createElement("div");',
    '    container.className = "pdf-pages" + (state.invertPaper ? " invert-paper" : "");',
    '    if (!swapWhenReady) {',
    '      els.viewerBody.innerHTML = "";',
    '      els.viewerBody.appendChild(container);',
    '    }',
    '',
    '    const availableWidth = Math.max(300, els.viewerBody.clientWidth - 40);',
    '    const dpr = Math.min(window.devicePixelRatio || 1, 2.5);',
    '',
    '    let chain = Promise.resolve();',
    '    for (let pageNum = 1; pageNum <= numPages; pageNum++) {',
    '      (function (pNum) {',
    '        chain = chain.then(function () {',
    '          if (gen !== state.renderGeneration) return;',
    '          return pdfDoc.getPage(pNum).then(function (page) {',
    '            if (gen !== state.renderGeneration) return;',
    '            const baseViewport = page.getViewport({ scale: 1 });',
    '            let scale;',
    '            if (state.zoomMode === "fit") {',
    '              scale = Math.min(2.2, availableWidth / baseViewport.width);',
    '              state.zoomScale = scale;',
    '              els.zoomLabel.textContent = "Fit";',
    '            } else {',
    '              scale = state.zoomScale;',
    '              els.zoomLabel.textContent = Math.round(scale * 100) + "%";',
    '            }',
    '',
    '            const cssViewport = page.getViewport({ scale: scale });',
    '            const renderViewport = page.getViewport({ scale: scale * dpr });',
    '',
    '            const wrap = document.createElement("div");',
    '            wrap.className = "pdf-page-wrap";',
    '            wrap.dataset.page = String(pNum);',
    '            wrap.style.width = Math.round(cssViewport.width) + "px";',
    '            wrap.style.height = Math.round(cssViewport.height) + "px";',
    '',
    '            const canvas = document.createElement("canvas");',
    '            canvas.width = Math.round(renderViewport.width);',
    '            canvas.height = Math.round(renderViewport.height);',
    '            canvas.style.width = Math.round(cssViewport.width) + "px";',
    '            canvas.style.height = Math.round(cssViewport.height) + "px";',
    '            wrap.appendChild(canvas);',
    '            container.appendChild(wrap);',
    '',
    '            const ctx = canvas.getContext("2d");',
    '            return page.render({ canvasContext: ctx, viewport: renderViewport }).promise;',
    '          });',
    '        });',
    '      })(pageNum);',
    '    }',
    '',
    '    return chain.then(function () {',
    '      if (gen !== state.renderGeneration) return;',
    '      if (swapWhenReady) {',
    '        els.viewerBody.innerHTML = "";',
    '        els.viewerBody.appendChild(container);',
    '      }',
    '      if (restoreScrollRatio && els.viewerBody.scrollHeight > 0) {',
    '        els.viewerBody.scrollTop = Math.round(restoreScrollRatio * els.viewerBody.scrollHeight);',
    '      }',
    '      updateCurrentPageIndicator();',
    '    });',
    '  }',
    '',
    '  function updateCurrentPageIndicator() {',
    '    if (state.viewMode !== "pdfjs" || !state.currentPdfDoc) return;',
    '    const wraps = els.viewerBody.querySelectorAll(".pdf-page-wrap");',
    '    if (!wraps.length) return;',
    '    const midY = els.viewerBody.scrollTop + els.viewerBody.clientHeight * 0.35;',
    '    let current = 1;',
    '    for (let i = 0; i < wraps.length; i++) {',
    '      if (wraps[i].offsetTop <= midY) current = i + 1;',
    '    }',
    '    els.pagePill.textContent = "Page " + current + " / " + wraps.length;',
    '  }',
    '',
    '  function rerenderZoom() {',
    '    if (!state.currentPdfDoc || state.viewMode !== "pdfjs") return;',
    '    const ratio = els.viewerBody.scrollHeight > 0 ? els.viewerBody.scrollTop / els.viewerBody.scrollHeight : 0;',
    '    state.renderGeneration++;',
    '    renderCurrentPdfPages(state.renderGeneration, ratio, true);',
    '  }',
    '',
    '  function startLivePolling() {',
    '    stopLivePolling();',
    '    state.pollTimer = setInterval(function () {',
    '      if (document.visibilityState === "visible" && state.token) {',
    '        fetchNotes({ silent: true });',
    '      }',
    '    }, LIVE_POLL_MS);',
    '  }',
    '',
    '  function stopLivePolling() {',
    '    if (state.pollTimer) {',
    '      clearInterval(state.pollTimer);',
    '      state.pollTimer = null;',
    '    }',
    '  }',
    '',
    '  /* Event Listeners */',
    '  els.authForm.addEventListener("submit", function (ev) {',
    '    ev.preventDefault();',
    '    const tok = els.tokenInput.value.trim();',
    '    if (!tok) return;',
    '    state.token = tok;',
    '    state.rootFolder = els.rootFolderInput.value.trim() || BOOTSTRAP.defaultRootFolder;',
    '    showAuthError("");',
    '    els.unlockBtn.disabled = true;',
    '    els.unlockBtn.textContent = "Connecting...";',
    '    fetchNotes({ fromAuth: true, autoSelectFirst: true });',
    '  });',
    '',
    '  els.searchInput.addEventListener("input", function () {',
    '    state.searchQuery = els.searchInput.value;',
    '    els.searchClearBtn.classList.toggle("hidden", !state.searchQuery);',
    '    renderFolders();',
    '    renderNotesList();',
    '  });',
    '',
    '  els.searchClearBtn.addEventListener("click", function () {',
    '    state.searchQuery = "";',
    '    els.searchInput.value = "";',
    '    els.searchClearBtn.classList.add("hidden");',
    '    renderFolders();',
    '    renderNotesList();',
    '  });',
    '',
    '  els.sortSelect.addEventListener("change", function () {',
    '    state.sortBy = els.sortSelect.value;',
    '    renderNotesList();',
    '  });',
    '',
    '  els.liveBtn.addEventListener("click", function () {',
    '    state.liveEnabled = !state.liveEnabled;',
    '    els.liveBtn.classList.toggle("active", state.liveEnabled);',
    '    savePrefs({ liveEnabled: state.liveEnabled });',
    '    if (state.liveEnabled) {',
    '      startLivePolling();',
    '      showToast("Live auto-refresh enabled (every 15s)");',
    '    } else {',
    '      stopLivePolling();',
    '      showToast("Live auto-refresh paused");',
    '    }',
    '  });',
    '',
    '  els.refreshBtn.addEventListener("click", function () { fetchNotes(); });',
    '  els.themeBtn.addEventListener("click", function () { applyTheme(state.theme === "dark" ? "light" : "dark"); });',
    '',
    '  els.lockBtn.addEventListener("click", function () {',
    '    state.token = "";',
    '    state.activeNoteId = null;',
    '    state.currentPdfDoc = null;',
    '    state.currentPdfBytes = null;',
    '    savePrefs({ token: "" });',
    '    els.tokenInput.value = "";',
    '    showAuthScreen();',
    '  });',
    '',
    '  els.focusBtn.addEventListener("click", function () {',
    '    state.focusMode = !state.focusMode;',
    '    els.workspace.classList.toggle("focus-mode", state.focusMode);',
    '    if (state.zoomMode === "fit") setTimeout(rerenderZoom, 60);',
    '  });',
    '',
    '  els.zoomInBtn.addEventListener("click", function () {',
    '    state.zoomMode = "manual";',
    '    state.zoomScale = Math.min(3.0, Math.round((state.zoomScale + 0.2) * 100) / 100);',
    '    rerenderZoom();',
    '  });',
    '',
    '  els.zoomOutBtn.addEventListener("click", function () {',
    '    state.zoomMode = "manual";',
    '    state.zoomScale = Math.max(0.4, Math.round((state.zoomScale - 0.2) * 100) / 100);',
    '    rerenderZoom();',
    '  });',
    '',
    '  els.zoomFitBtn.addEventListener("click", function () {',
    '    state.zoomMode = "fit";',
    '    rerenderZoom();',
    '  });',
    '',
    '  els.invertPaperBtn.addEventListener("click", function () {',
    '    state.invertPaper = !state.invertPaper;',
    '    applyPaperInvert();',
    '  });',
    '',
    '  els.modeToggleBtn.addEventListener("click", function () {',
    '    const activeNote = state.notes.find(function (n) { return n.id === state.activeNoteId; });',
    '    if (!activeNote) return;',
    '    state.viewMode = state.viewMode === "pdfjs" ? "iframe" : "pdfjs";',
    '    openNote(activeNote);',
    '  });',
    '',
    '  els.downloadBtn.addEventListener("click", function () {',
    '    if (state.currentPdfBytes) {',
    '      const blob = new Blob([state.currentPdfBytes], { type: "application/pdf" });',
    '      const url = URL.createObjectURL(blob);',
    '      const a = document.createElement("a");',
    '      a.href = url;',
    '      a.download = state.currentPdfName || "note.pdf";',
    '      document.body.appendChild(a);',
    '      a.click();',
    '      a.remove();',
    '      setTimeout(function () { URL.revokeObjectURL(url); }, 2000);',
    '    } else if (els.openDriveFileLink.href && els.openDriveFileLink.href !== "#") {',
    '      window.open(els.openDriveFileLink.href, "_blank", "noopener");',
    '    }',
    '  });',
    '',
    '  els.viewerBody.addEventListener("scroll", updateCurrentPageIndicator);',
    '',
    '  let resizeTimer = null;',
    '  window.addEventListener("resize", function () {',
    '    if (state.zoomMode === "fit" && state.currentPdfDoc && state.viewMode === "pdfjs") {',
    '      clearTimeout(resizeTimer);',
    '      resizeTimer = setTimeout(rerenderZoom, 180);',
    '    }',
    '  });',
    '',
    '  document.addEventListener("keydown", function (ev) {',
    '    if (els.appShell.classList.contains("hidden")) return;',
    '    const tag = (ev.target && ev.target.tagName) ? ev.target.tagName.toLowerCase() : "";',
    '    if (tag === "input" || tag === "textarea" || tag === "select") {',
    '      if (ev.key === "Escape") ev.target.blur();',
    '      return;',
    '    }',
    '    if (ev.key === "/") { ev.preventDefault(); els.searchInput.focus(); }',
    '    else if (ev.key === "r" || ev.key === "R") { fetchNotes(); }',
    '    else if (ev.key === "f" || ev.key === "F") { els.focusBtn.click(); }',
    '    else if (ev.key === "+" || ev.key === "=") { els.zoomInBtn.click(); }',
    '    else if (ev.key === "-") { els.zoomOutBtn.click(); }',
    '  });',
    '',
    '  /* Boot */',
    '  const saved = loadSavedPrefs();',
    '  applyTheme(saved.theme || (window.matchMedia && window.matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light"));',
    '  state.invertPaper = Boolean(saved.invertPaper);',
    '  els.invertPaperBtn.classList.toggle("active", state.invertPaper);',
    '  if (typeof saved.liveEnabled === "boolean") {',
    '    state.liveEnabled = saved.liveEnabled;',
    '    els.liveBtn.classList.toggle("active", state.liveEnabled);',
    '  }',
    '',
    '  if (BOOTSTRAP.initialToken) {',
    '    state.token = BOOTSTRAP.initialToken;',
    '    state.rootFolder = BOOTSTRAP.initialRootFolder || saved.rootFolder || BOOTSTRAP.defaultRootFolder;',
    '    showAppShell();',
    '    fetchNotes({ autoSelectFirst: true });',
    '  } else if (saved.token && !BOOTSTRAP.urlTokenInvalid) {',
    '    state.token = saved.token;',
    '    state.rootFolder = saved.rootFolder || BOOTSTRAP.initialRootFolder || BOOTSTRAP.defaultRootFolder;',
    '    showAppShell();',
    '    fetchNotes({ autoSelectFirst: true });',
    '  } else {',
    '    showAuthScreen(BOOTSTRAP.urlTokenInvalid ? "The token in the URL is invalid. Please enter your secret token below." : "");',
    '  }',
    '})();',
    '</script>',
    '</body>',
    '</html>',
  ].join('\n');
}
