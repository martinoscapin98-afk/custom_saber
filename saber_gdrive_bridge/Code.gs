/**
 * Saber Notes -> Google Drive Bridge (Google Apps Script)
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
 */

const SECRET_TOKEN = 'CHANGE_ME_TO_A_STRONG_SECRET_TOKEN';
const DEFAULT_ROOT_FOLDER = 'Saber Notes';

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse({ ok: false, error: 'Empty request body' });
    }

    const payload = JSON.parse(e.postData.contents);
    if (!payload.token || payload.token !== SECRET_TOKEN) {
      return jsonResponse({ ok: false, error: 'Invalid secret token' });
    }

    const rootFolderName = (payload.rootFolder || DEFAULT_ROOT_FOLDER).trim() || DEFAULT_ROOT_FOLDER;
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
 * Optional browser gallery: open <WEB_APP_URL>?token=<SECRET_TOKEN>
 * to browse and preview your uploaded Saber PDFs directly in any browser.
 */
function doGet(e) {
  const token = e && e.parameter ? e.parameter.token : '';
  if (!token || token !== SECRET_TOKEN) {
    return HtmlService.createHtmlOutput(
      '<html><body style="font-family:sans-serif;padding:24px;">' +
      '<h2>Saber Google Drive Bridge</h2>' +
      '<p>Bridge is active. Open with <code>?token=YOUR_TOKEN</code> to view your notes index.</p>' +
      '</body></html>'
    ).setTitle('Saber Drive Bridge');
  }

  const rootFolderName = (e.parameter.rootFolder || DEFAULT_ROOT_FOLDER).trim() || DEFAULT_ROOT_FOLDER;
  const rootFolder = getOrCreateChildFolder(DriveApp.getRootFolder(), rootFolderName);
  const items = [];
  collectPdfs(rootFolder, '', items);
  items.sort(function (a, b) {
    return b.updatedMs - a.updatedMs;
  });

  const rowsHtml = items.length === 0
    ? '<p style="color:#666;">No notes uploaded yet.</p>'
    : items.map(function (item) {
        const safePath = escapeHtml(item.path);
        const safeDate = escapeHtml(item.updatedIso.replace('T', ' ').slice(0, 16));
        const viewUrl = 'https://drive.google.com/file/d/' + item.id + '/view';
        const previewUrl = 'https://drive.google.com/file/d/' + item.id + '/preview';
        return (
          '<div class="card">' +
            '<div class="meta">' +
              '<div class="title">' + safePath + '</div>' +
              '<div class="date">Updated ' + safeDate + ' UTC</div>' +
            '</div>' +
            '<div class="actions">' +
              '<button onclick="openPreview(\'' + previewUrl + '\', \'' + safePath.replace(/'/g, "\\'") + '\')">Preview</button>' +
              '<a href="' + viewUrl + '" target="_blank" rel="noopener">Open in Drive</a>' +
            '</div>' +
          '</div>'
        );
      }).join('');

  const html =
    '<!DOCTYPE html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">' +
    '<title>Saber Notes</title>' +
    '<style>' +
      'body{font-family:system-ui,-apple-system,sans-serif;margin:0;background:#f6f7f9;color:#1a1a1a;}' +
      'header{background:#111827;color:#fff;padding:16px 24px;display:flex;justify-content:space-between;align-items:center;}' +
      'header a{color:#93c5fd;text-decoration:none;font-size:14px;}' +
      'main{max-width:1100px;margin:20px auto;padding:0 16px;display:grid;grid-template-columns:360px 1fr;gap:16px;}' +
      '@media(max-width:850px){main{grid-template-columns:1fr;}}' +
      '.list{display:flex;flex-direction:column;gap:10px;}' +
      '.card{background:#fff;border-radius:10px;padding:12px 14px;box-shadow:0 1px 3px rgba(0,0,0,.08);display:flex;flex-direction:column;gap:8px;}' +
      '.title{font-weight:600;word-break:break-word;}' +
      '.date{font-size:12px;color:#6b7280;}' +
      '.actions{display:flex;gap:8px;align-items:center;}' +
      'button{background:#2563eb;color:#fff;border:none;border-radius:6px;padding:6px 12px;cursor:pointer;font-size:13px;}' +
      '.actions a{font-size:13px;color:#2563eb;text-decoration:none;}' +
      '.viewer{background:#fff;border-radius:10px;box-shadow:0 1px 3px rgba(0,0,0,.08);min-height:75vh;display:flex;flex-direction:column;overflow:hidden;}' +
      '.viewer-bar{padding:10px 14px;border-bottom:1px solid #e5e7eb;font-weight:600;font-size:14px;color:#374151;}' +
      'iframe{flex:1;width:100%;border:0;min-height:70vh;}' +
    '</style></head><body>' +
    '<header><strong>Saber Notes (' + items.length + ')</strong><a href="' + rootFolder.getUrl() + '" target="_blank" rel="noopener">Open Google Drive Folder &rarr;</a></header>' +
    '<main>' +
      '<div class="list">' + rowsHtml + '</div>' +
      '<div class="viewer">' +
        '<div class="viewer-bar" id="viewerTitle">Select a note to preview</div>' +
        '<iframe id="previewFrame" src="about:blank"></iframe>' +
      '</div>' +
    '</main>' +
    '<script>' +
      'function openPreview(url, title){' +
        'document.getElementById("viewerTitle").textContent = title;' +
        'document.getElementById("previewFrame").src = url;' +
      '}' +
    '</script></body></html>';

  return HtmlService.createHtmlOutput(html)
    .setTitle('Saber Notes')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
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

function collectPdfs(folder, prefix, out) {
  const files = folder.getFiles();
  while (files.hasNext()) {
    const f = files.next();
    if (f.isTrashed()) continue;
    const name = f.getName();
    if (name.toLowerCase().endsWith('.pdf') || f.getMimeType() === 'application/pdf') {
      out.push({
        id: f.getId(),
        path: prefix ? prefix + '/' + name : name,
        updatedMs: f.getLastUpdated().getTime(),
        updatedIso: f.getLastUpdated().toISOString(),
      });
    }
  }
  const subs = folder.getFolders();
  while (subs.hasNext()) {
    const sub = subs.next();
    if (sub.isTrashed()) continue;
    collectPdfs(sub, prefix ? prefix + '/' + sub.getName() : sub.getName(), out);
  }
}

function sanitizeName(name) {
  return String(name).replace(/[\\:*?"<>|]/g, '_').trim() || 'Untitled';
}

function escapeHtml(str) {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
