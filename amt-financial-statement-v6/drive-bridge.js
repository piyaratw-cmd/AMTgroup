/* Drive helpers for the AMT financial-statement test copy.
   Talks only to Google APIs. No analytics and no other servers.
   Loaded as a classic script in the browser and as a CommonJS module in tests. */
(function (root, factory) {
  var api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  if (root) root.AMTDrive = api;
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  var XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  var XLS_MIME = 'application/vnd.ms-excel';
  var PDF_MIME = 'application/pdf';
  var SHEET_MIME = 'application/vnd.google-apps.spreadsheet';
  var FOLDER_MIME = 'application/vnd.google-apps.folder';
  var SHORTCUT_MIME = 'application/vnd.google-apps.shortcut';

  var MESSAGES = {
    notConfigured: 'ยังไม่ได้ตั้งค่า Google Drive — เปิดไฟล์ SETUP.md แล้วใส่ Client ID, API key และเลขโปรเจกต์ในบล็อก GOOGLE DRIVE CONFIG ท้ายไฟล์ index.html การอัปโหลดจากเครื่องยังใช้ได้ตามเดิม',
    notSignedIn: 'ยังไม่ได้เข้าสู่ระบบ Google — กดปุ่มอีกครั้ง แล้วอนุญาตด้วยบัญชี @amtaudit.com',
    noPermission: 'ไม่มีสิทธิ์เปิดไฟล์นี้ ตรวจว่าบัญชีนี้ถูกแชร์ไฟล์ไว้ หรือใช้ปุ่ม “เลือกจาก Google Drive”',
    folder: 'ลิงก์นี้เป็นโฟลเดอร์ ไม่ใช่ไฟล์ — วางลิงก์ของไฟล์ Excel, Google Sheets หรือ PDF',
    unsupported: 'รองรับเฉพาะไฟล์ Excel (.xlsx, .xls), PDF และ Google Sheets',
    garbage: 'ลิงก์นี้ไม่ใช่ลิงก์ Google Drive หรือ Google Sheets',
    empty: 'ยังไม่ได้วางลิงก์',
    saveNoFile: 'ยังไม่มีไฟล์ให้บันทึก — สร้างงบให้เสร็จก่อน แล้วค่อยบันทึกลง Google Drive',
    saveDenied: 'บันทึกเข้าโฟลเดอร์เริ่มต้นไม่ได้ เพราะแอปยังไม่ได้รับสิทธิ์โฟลเดอร์นี้ กำลังเปิดหน้าต่างให้เลือกโฟลเดอร์ (เปิดที่โฟลเดอร์เดิมไว้ให้ กดเลือกหนึ่งครั้ง)',
    uploadFailed: 'บันทึกลง Google Drive ไม่สำเร็จ'
  };

  function fail(code) {
    var err = new Error(MESSAGES[code] || MESSAGES.uploadFailed);
    err.code = code;
    return err;
  }

  function isDriveConfigured(config) {
    if (!config) return false;
    var id = String(config.CLIENT_ID || '').trim();
    var key = String(config.API_KEY || '').trim();
    var app = String(config.APP_ID || '').trim();
    if (!id || !key || !app) return false;
    var blob = id + '\n' + key + '\n' + app;
    if (/YOUR_|PLACEHOLDER|XXXX/i.test(blob)) return false;
    if (id.indexOf('.apps.googleusercontent.com') < 0) return false;
    if (!/^\d{6,}$/.test(app)) return false;
    return true;
  }

  function parseDriveLink(input) {
    var raw = String(input == null ? '' : input).trim();
    if (!raw) return { ok: false, reason: 'empty' };
    var url;
    try { url = new URL(raw); } catch (e) { return { ok: false, reason: 'garbage' }; }
    if (url.protocol !== 'https:' && url.protocol !== 'http:') return { ok: false, reason: 'garbage' };
    var host = url.hostname.replace(/^www\./, '').toLowerCase();
    if (host !== 'drive.google.com' && host !== 'docs.google.com') return { ok: false, reason: 'garbage' };
    var path = url.pathname || '';
    var id = '';
    var kind = 'file';
    var m = path.match(/\/file\/d\/([A-Za-z0-9_-]+)/);
    if (m) id = m[1];
    if (!id) {
      m = path.match(/\/spreadsheets\/d\/([A-Za-z0-9_-]+)/);
      if (m) id = m[1];
    }
    if (!id) {
      m = path.match(/\/folders\/([A-Za-z0-9_-]+)/);
      if (m) { id = m[1]; kind = 'folder'; }
    }
    if (!id && /\/folderview\/?$/.test(path) && url.searchParams.get('id')) {
      id = url.searchParams.get('id');
      kind = 'folder';
    }
    if (!id && url.searchParams.get('id') && (path === '/open' || path === '/uc' || /\/uc$/.test(path))) {
      id = url.searchParams.get('id');
      kind = 'file';
    }
    if (!id || !/^[A-Za-z0-9_-]{10,}$/.test(id)) return { ok: false, reason: 'garbage' };
    if (/\/folders\//.test(path) || /\/folderview\/?$/.test(path)) kind = 'folder';
    return { ok: true, kind: kind, id: id };
  }

  function splitName(name) {
    var value = String(name || 'Draft_T2.xlsx');
    var slash = Math.max(value.lastIndexOf('/'), value.lastIndexOf('\\'));
    if (slash >= 0) value = value.slice(slash + 1);
    var dot = value.lastIndexOf('.');
    if (dot <= 0) return { base: value, ext: '' };
    return { base: value.slice(0, dot), ext: value.slice(dot) };
  }

  function chooseUniqueName(desiredName, existingNames) {
    var existing = Object.create(null);
    (existingNames || []).forEach(function (name) {
      if (name) existing[String(name)] = true;
    });
    var desired = String(desiredName || 'Draft_T2.xlsx');
    if (!existing[desired]) return desired;
    var parts = splitName(desired);
    var base = parts.base.replace(/ v\d+$/, '');
    var n = 2;
    var candidate = base + ' v' + n + parts.ext;
    while (existing[candidate]) {
      n += 1;
      candidate = base + ' v' + n + parts.ext;
    }
    return candidate;
  }

  function toUint8(bytes) {
    if (bytes instanceof Uint8Array) return bytes;
    if (bytes instanceof ArrayBuffer) return new Uint8Array(bytes);
    if (typeof Buffer !== 'undefined' && Buffer.isBuffer && Buffer.isBuffer(bytes)) {
      return new Uint8Array(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    }
    return new Uint8Array(bytes || []);
  }

  function fileFromDriveBytes(spec) {
    var u8 = toUint8(spec.bytes);
    var copy = new Uint8Array(u8.byteLength);
    copy.set(u8);
    return new File([copy], spec.name, { type: spec.mimeType || 'application/octet-stream' });
  }

  function ensureExt(name, ext) {
    var value = String(name || 'ไฟล์จาก Drive');
    if (value.toLowerCase().slice(-ext.length) === ext.toLowerCase()) return value;
    return value + ext;
  }

  function downloadPlan(meta) {
    var mime = meta && meta.mimeType;
    if (mime === FOLDER_MIME) return { error: 'folder' };
    if (mime === SHEET_MIME) {
      return {
        exportFile: true,
        mimeType: XLSX_MIME,
        filename: ensureExt(meta.name || 'GoogleSheet', '.xlsx')
      };
    }
    if (mime === XLSX_MIME) return { exportFile: false, mimeType: mime, filename: meta.name || 'workbook.xlsx' };
    if (mime === XLS_MIME) return { exportFile: false, mimeType: mime, filename: meta.name || 'workbook.xls' };
    if (mime === PDF_MIME) return { exportFile: false, mimeType: mime, filename: meta.name || 'trial-balance.pdf' };
    return { error: 'unsupported' };
  }

  function driveParams(extra) {
    var params = { supportsAllDrives: 'true' };
    Object.keys(extra || {}).forEach(function (key) { params[key] = extra[key]; });
    return params;
  }

  function driveUrl(path, params) {
    var url = new URL('https://www.googleapis.com' + path);
    var all = driveParams(params);
    Object.keys(all).forEach(function (key) {
      if (all[key] != null && all[key] !== '') url.searchParams.set(key, all[key]);
    });
    return url.toString();
  }

  async function readJson(res) {
    if (typeof res.json === 'function') return res.json();
    var text = typeof res.text === 'function' ? await res.text() : '';
    return text ? JSON.parse(text) : {};
  }

  async function fetchDriveFile(options, depth) {
    var fetchImpl = options.fetchImpl || fetch;
    var token = options.accessToken;
    var fileId = options.fileId;
    if (!token) throw fail('notSignedIn');
    var metaUrl = driveUrl('/drive/v3/files/' + encodeURIComponent(fileId), {
      fields: 'id,name,mimeType,shortcutDetails'
    });
    var metaRes = await fetchImpl(metaUrl, { headers: { Authorization: 'Bearer ' + token } });
    if (metaRes.status === 401) throw fail('notSignedIn');
    if (metaRes.status === 403 || metaRes.status === 404) throw fail('noPermission');
    if (!metaRes.ok) throw fail('noPermission');
    var meta = await readJson(metaRes);
    if (meta.mimeType === SHORTCUT_MIME && meta.shortcutDetails && meta.shortcutDetails.targetId && (depth || 0) < 2) {
      return fetchDriveFile({
        fileId: meta.shortcutDetails.targetId,
        accessToken: token,
        fetchImpl: fetchImpl
      }, (depth || 0) + 1);
    }
    var plan = downloadPlan(meta);
    if (plan.error) throw fail(plan.error);
    var binUrl = plan.exportFile
      ? driveUrl('/drive/v3/files/' + encodeURIComponent(meta.id || fileId) + '/export', { mimeType: plan.mimeType })
      : driveUrl('/drive/v3/files/' + encodeURIComponent(meta.id || fileId), { alt: 'media' });
    var binRes = await fetchImpl(binUrl, { headers: { Authorization: 'Bearer ' + token } });
    if (binRes.status === 401) throw fail('notSignedIn');
    if (binRes.status === 403 || binRes.status === 404) throw fail('noPermission');
    if (!binRes.ok) throw fail(plan.exportFile ? 'unsupported' : 'noPermission');
    var buffer = await binRes.arrayBuffer();
    var file = fileFromDriveBytes({ bytes: buffer, name: plan.filename, mimeType: plan.mimeType });
    return { file: file, meta: meta };
  }

  function isPdfFile(file) {
    return /\.pdf$/i.test(file && file.name || '') || (file && file.type === PDF_MIME);
  }

  function handoffPickedFile(file, target, handlers) {
    handlers = handlers || {};
    if (target === 'prior' && isPdfFile(file)) {
      if (typeof handlers.showError === 'function') {
        handlers.showError('PDF ใช้ได้เฉพาะงบทดลอง ส่วนไฟล์งบปีก่อน (T2) ต้องเป็น Excel');
      }
      return { called: 'showError', target: target, file: file };
    }
    if (target === 'tb' && isPdfFile(file)) {
      handlers.receiveFile(file);
      return { called: 'receiveFile', target: target, file: file };
    }
    if ((target === 'tb' || target === 'prior') && typeof handlers.assignFile === 'function') {
      handlers.assignFile(file, target);
      return { called: 'assignFile', target: target, file: file };
    }
    handlers.receiveFile(file);
    return { called: 'receiveFile', target: target, file: file };
  }

  async function listFileNames(options) {
    var fetchImpl = options.fetchImpl || fetch;
    var names = [];
    var pageToken = '';
    do {
      var url = driveUrl('/drive/v3/files', {
        q: "'" + String(options.folderId).replace(/'/g, "\\'") + "' in parents and trashed = false",
        fields: 'nextPageToken,files(id,name)',
        pageSize: '1000',
        includeItemsFromAllDrives: 'true',
        pageToken: pageToken
      });
      var res = await fetchImpl(url, { headers: { Authorization: 'Bearer ' + options.accessToken } });
      if (res.status === 401) throw fail('notSignedIn');
      if (res.status === 403 || res.status === 404) throw fail('saveDenied');
      if (!res.ok) throw fail('saveDenied');
      var data = await readJson(res);
      (data.files || []).forEach(function (file) { if (file && file.name) names.push(file.name); });
      pageToken = data.nextPageToken || '';
    } while (pageToken);
    return names;
  }

  async function searchFolder(options) {
    const {folderId, accessToken, fetchImpl = fetch} = options;
    if (!accessToken) throw fail('notSignedIn');
    if (!/^[A-Za-z0-9_-]+$/.test(folderId || '')) throw fail('garbage');
    const headers = { Authorization: 'Bearer ' + accessToken };
    async function request(path, params) {
      const response = await fetchImpl(driveUrl(path, params), { headers });
      if (response.status === 401) throw fail('notSignedIn');
      if (!response.ok) throw fail('noPermission');
      return readJson(response);
    }
    const root = await request('/drive/v3/files/' + folderId, {fields:'id,name,mimeType,driveId'});
    if (root.mimeType !== FOLDER_MIME) throw fail('folder');
    const queue = [{id:folderId, path:root.name, depth:0}], visited = new Set([folderId]);
    const files = [];
    let partial = false;
    for (let i = 0; i < queue.length; i++) {
      const folder = queue[i];
      let pageToken;
      do {
        let data;
        try {
          data = await request('/drive/v3/files', {
            q: "'" + folder.id + "' in parents and trashed = false",
            fields:'nextPageToken,incompleteSearch,files(id,name,mimeType,shortcutDetails)',
            pageSize:100, pageToken, includeItemsFromAllDrives:true,
            corpora:root.driveId ? 'drive' : 'user', driveId:root.driveId
          });
        } catch (error) {
          if (i === 0 || error.code !== 'noPermission') throw error;
          partial = true;
          break;
        }
        partial ||= Boolean(data.incompleteSearch);
        for (const file of data.files || []) {
          if (!/^[A-Za-z0-9_-]+$/.test(file.id || '')) continue;
          if (file.mimeType === FOLDER_MIME && !visited.has(file.id)) {
            if (queue.length >= 100 || folder.depth >= 10) { partial = true; continue; }
            visited.add(file.id);
            queue.push({id:file.id, path:folder.path + ' / ' + file.name, depth:folder.depth + 1});
          }
          const type = file.mimeType === SHORTCUT_MIME ? file.shortcutDetails?.targetMimeType : file.mimeType;
          if ([XLSX_MIME, XLS_MIME, SHEET_MIME, PDF_MIME].includes(type)) {
            files.push({id:file.id, name:file.name, mimeType:type, path:folder.path, depth:folder.depth});
            if (files.length >= 500) return {name:root.name, files, partial:true};
          }
        }
        pageToken = data.nextPageToken;
      } while (pageToken);
    }
    return {name:root.name, files, partial};
  }

  function folderCandidates(files, slot) {
    return files.filter(file => slot === 'tb' || file.mimeType !== PDF_MIME).map(file => {
      const priorName = /เลื่อนแท่ง|ปีก่อน|prior\s*year|(?:^|[^a-z0-9])t2(?:[\s,._-]*3)?(?:[^a-z0-9]|$)/i.test(file.name);
      const tbName = /งบทดลอง|trial[\s_.-]*balance|(?:^|[^a-z0-9])tb(?:[^a-z]|$)/i.test(file.name);
      const suggested = slot === 'tb' ? tbName && !priorName : priorName && !tbName;
      const inInformation = /(?:^|\/)\s*information(?:\s*\d+)?\s*(?:\/|$)/i.test(file.path);
      const score = suggested ? 10 + (slot === 'tb' ? Number(inInformation) : Number(file.depth === 0)) : 0;
      return {...file, suggested, score};
    }).sort((a, b) => b.score - a.score || a.name.localeCompare(b.name));
  }

  function buildMultipart(spec) {
    var boundary = 'amt_' + Math.random().toString(16).slice(2) + Date.now().toString(16);
    var meta = JSON.stringify({
      name: spec.name,
      parents: [spec.folderId],
      mimeType: spec.mimeType || XLSX_MIME
    });
    var encoder = new TextEncoder();
    var bytes = toUint8(spec.bytes);
    var head = encoder.encode(
      '--' + boundary + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' + meta + '\r\n' +
      '--' + boundary + '\r\nContent-Type: ' + (spec.mimeType || XLSX_MIME) + '\r\n\r\n'
    );
    var tail = encoder.encode('\r\n--' + boundary + '--');
    var body = new Uint8Array(head.length + bytes.length + tail.length);
    body.set(head, 0);
    body.set(bytes, head.length);
    body.set(tail, head.length + bytes.length);
    return {
      body: body,
      contentType: 'multipart/related; boundary=' + boundary,
      metadata: JSON.parse(meta)
    };
  }

  async function uploadXlsx(options) {
    var fetchImpl = options.fetchImpl || fetch;
    if (!options.accessToken) throw fail('notSignedIn');
    if (!options.folderId) throw fail('saveDenied');
    var names = options.existingNames;
    if (!names) {
      names = await listFileNames({
        folderId: options.folderId,
        accessToken: options.accessToken,
        fetchImpl: fetchImpl
      });
    }
    var finalName = chooseUniqueName(options.filename || 'Draft_T2.xlsx', names);
    var packed = buildMultipart({
      name: finalName,
      folderId: options.folderId,
      bytes: options.bytes || new Uint8Array(),
      mimeType: XLSX_MIME
    });
    var url = driveUrl('/upload/drive/v3/files', {
      uploadType: 'multipart',
      fields: 'id,name,webViewLink'
    });
    var res = await fetchImpl(url, {
      method: 'POST',
      headers: {
        Authorization: 'Bearer ' + options.accessToken,
        'Content-Type': packed.contentType
      },
      body: packed.body
    });
    if (res.status === 401) throw fail('notSignedIn');
    if (res.status === 403 || res.status === 404) throw fail('saveDenied');
    if (!res.ok) throw fail('uploadFailed');
    var data = await readJson(res);
    var link = data.webViewLink || ('https://drive.google.com/file/d/' + data.id + '/view');
    return { id: data.id, name: data.name || finalName, webViewLink: link, createdName: finalName };
  }

  function safeDriveHref(url) {
    try {
      var parsed = new URL(url);
      if (parsed.protocol !== 'https:') return '';
      if (parsed.hostname !== 'drive.google.com' && parsed.hostname !== 'docs.google.com') return '';
      return parsed.toString();
    } catch (e) {
      return '';
    }
  }

  return {
    XLSX_MIME: XLSX_MIME,
    XLS_MIME: XLS_MIME,
    PDF_MIME: PDF_MIME,
    SHEET_MIME: SHEET_MIME,
    FOLDER_MIME: FOLDER_MIME,
    MESSAGES: MESSAGES,
    isDriveConfigured: isDriveConfigured,
    parseDriveLink: parseDriveLink,
    chooseUniqueName: chooseUniqueName,
    fileFromDriveBytes: fileFromDriveBytes,
    downloadPlan: downloadPlan,
    fetchDriveFile: fetchDriveFile,
    handoffPickedFile: handoffPickedFile,
    listFileNames: listFileNames,
    searchFolder: searchFolder,
    folderCandidates: folderCandidates,
    buildMultipart: buildMultipart,
    uploadXlsx: uploadXlsx,
    driveUrl: driveUrl,
    safeDriveHref: safeDriveHref
  };
});
