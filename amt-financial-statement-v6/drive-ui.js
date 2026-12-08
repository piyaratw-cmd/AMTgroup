/* Wires Google sign-in, Picker, and Drive upload onto the existing page.
   The drop zone and local file input stay as the original page built them. */
(function () {
  var D = window.AMTDrive;
  var cfg = window.AMT_GDRIVE_CONFIG || {};
  var accessToken = '';
  let tokenRequest = null;
  let tokenExpires = 0;
  var slotMsg = { tb: null, prior: null };
  var saveMsg = null;
  var SCOPES = cfg.SCOPES || 'https://www.googleapis.com/auth/drive.readonly https://www.googleapis.com/auth/drive.file';

  function driveOriginError() {
    const {protocol, hostname} = window.location;
    if (protocol === 'https:' || (protocol === 'http:' && ['localhost', '127.0.0.1', '[::1]'].includes(hostname))) return '';
    return 'Google Drive ต้องเปิด AMT ผ่าน start-test.bat หรือเว็บ HTTPS ที่ลงทะเบียนไว้';
  }

  function configured() { return D && D.isDriveConfigured(cfg); }

  function setStatus(el, text, kind) {
    if (!el) return;
    el.className = 'gd-status' + (kind ? ' ' + kind : '');
    el.textContent = '';
    if (text && text.href) {
      el.appendChild(document.createTextNode(text.text + ' '));
      var a = document.createElement('a');
      a.href = text.href;
      a.target = '_blank';
      a.rel = 'noopener noreferrer';
      a.textContent = 'เปิดไฟล์ใน Drive';
      el.appendChild(a);
      return;
    }
    el.textContent = text || '';
  }

  function setSlot(slot, text, kind) {
    slotMsg[slot] = { text: text, kind: kind || '' };
    setStatus(document.querySelector('.gd-status[data-gd-slot="' + slot + '"]'), text, kind);
  }

  function setSave(text, kind, slot) {
    if (slot === 'notes') { setStatus(document.getElementById('gd-notes-save-status'), text, kind); return; }
    saveMsg = { text: text, kind: kind || '' };
    setStatus(document.getElementById('gd-save-status'), text, kind);
  }

  function btn(label, action, slot) {
    var b = document.createElement('button');
    b.type = 'button';
    b.className = 'gd-btn' + (action === 'pick' ? ' block' : '');
    b.textContent = label;
    b.setAttribute('data-gd-action', action);
    if (slot) b.setAttribute('data-gd-slot', slot);
    return b;
  }

  function buildSlot(slot, title) {
    var box = document.createElement('div');
    box.className = 'gd-slot';
    box.setAttribute('data-gd-slot', slot);
    var label = document.createElement('div');
    label.className = 'gd-label';
    label.textContent = title;
    var pickRow = document.createElement('div');
    pickRow.className = 'gd-row';
    pickRow.appendChild(btn('เลือกจาก Google Drive', 'pick', slot));
    var linkRow = document.createElement('div');
    linkRow.className = 'gd-row';
    var input = document.createElement('input');
    input.type = 'text';
    input.className = 'gd-link';
    input.placeholder = 'วางลิงก์ไฟล์จาก Google Drive';
    input.setAttribute('aria-label', 'วางลิงก์ไฟล์จาก Google Drive');
    input.setAttribute('data-gd-slot', slot);
    input.autocomplete = 'off';
    input.spellcheck = false;
    linkRow.appendChild(input);
    linkRow.appendChild(btn('เปิดไฟล์', 'open-link', slot));
    var status = document.createElement('div');
    status.className = 'gd-status';
    status.setAttribute('data-gd-slot', slot);
    box.appendChild(label);
    box.appendChild(pickRow);
    box.appendChild(linkRow);
    box.appendChild(status);
    if (slotMsg[slot]) setStatus(status, slotMsg[slot].text, slotMsg[slot].kind);
    return box;
  }

  async function handoff(file, slot) {
    if (slot === 'notes') {
      if (!/\.xlsx$/i.test(file.name)) throw new Error('ไฟล์ T2 ต้องเป็น Excel .xlsx');
      await window.AFNotes.load(file);
      if (document.getElementById('fmeta')?.textContent === 'อ่านไฟล์ไม่สำเร็จ') {
        throw new Error('อ่านไฟล์ T2 ไม่สำเร็จ กรุณาดูรายละเอียดในหน้าหมายเหตุ');
      }
      return;
    }
    D.handoffPickedFile(file, slot, handlers());
  }

  function handlers() {
    return {
      assignFile: window.assignFile,
      receiveFile: window.receiveFile,
      showError: window.showError
    };
  }

  function requireSetup(slot) {
    var message = driveOriginError() || (configured() ? '' : D.MESSAGES.notConfigured);
    if (!message) return false;
    if (slot) setSlot(slot, message, 'bad');
    else setSave(message, 'bad');
    var banner = document.querySelector('.gd-banner');
    if (banner) banner.scrollIntoView({ block: 'nearest' });
    return true;
  }

  function loadScript(src) {
    return new Promise(function (resolve, reject) {
      var found = document.querySelector('script[src="' + src + '"]');
      if (found && found.getAttribute('data-gd-loaded') === '1') { resolve(); return; }
      if (found) {
        found.addEventListener('load', function () { resolve(); }, { once: true });
        found.addEventListener('error', function () { reject(new Error('โหลดสคริปต์ Google ไม่สำเร็จ')); }, { once: true });
        return;
      }
      var s = document.createElement('script');
      s.src = src;
      s.async = true;
      s.onload = function () { s.setAttribute('data-gd-loaded', '1'); resolve(); };
      s.onerror = function () { s.remove(); reject(new Error('โหลดสคริปต์ Google ไม่สำเร็จ')); };
      document.head.appendChild(s);
    });
  }

  function ensureToken() {
    const originError = driveOriginError();
    if (originError) return Promise.reject(new Error(originError));
    if (accessToken && Date.now() < tokenExpires) return Promise.resolve(accessToken);
    if (tokenRequest) return tokenRequest;
    const started = loadScript('https://accounts.google.com/gsi/client').then(() => new Promise((resolve, reject) => {
      const client = google.accounts.oauth2.initTokenClient({
        client_id: cfg.CLIENT_ID,
        scope: SCOPES,
        callback: response => {
          if (!response?.access_token) {
            reject(new Error(response?.error_description || response?.error || D.MESSAGES.notSignedIn));
            return;
          }
          accessToken = response.access_token;
          const seconds = Number(response.expires_in) || 3600;
          tokenExpires = Date.now() + Math.max(1, seconds - 30) * 1000;
          const sign = document.querySelector('.gd-signin');
          if (sign) sign.textContent = 'เข้าสู่ระบบ Google แล้ว';
          resolve(accessToken);
        },
        error_callback: error => {
          const kind = error?.type;
          reject(new Error(kind === 'popup_closed' ? 'ปิดหน้าลงชื่อเข้าใช้ Google แล้ว ลองเชื่อมต่ออีกครั้ง' :
            kind === 'popup_failed_to_open' ? 'เบราว์เซอร์เปิดหน้าลงชื่อเข้าใช้ Google ไม่ได้' :
            error?.message || D.MESSAGES.notSignedIn));
        }
      });
      client.requestAccessToken({prompt:''});
    }));
    tokenRequest = started.finally(() => { tokenRequest = null; });
    return tokenRequest;
  }

  function loadPicker() {
    return loadScript('https://apis.google.com/js/api.js').then(function () {
      return new Promise(function (resolve, reject) {
        if (!window.gapi) { reject(new Error('โหลด Google Picker ไม่สำเร็จ')); return; }
        gapi.load('picker', { callback: resolve, onerror: reject });
      });
    });
  }

  function pickerBuilder(token) {
    return new google.picker.PickerBuilder()
      .setAppId(String(cfg.APP_ID))
      .setOAuthToken(token)
      .setDeveloperKey(cfg.API_KEY)
      .setOrigin(window.location.origin)
      .enableFeature(google.picker.Feature.SUPPORT_DRIVES);
  }

  function driveViews(foldersOnly, parentId) {
    const picker = google.picker;
    const viewId = foldersOnly ? picker.ViewId.FOLDERS : picker.ViewId.DOCS;
    const mimes = [D.SHEET_MIME, D.XLSX_MIME, D.XLS_MIME, D.PDF_MIME].join(',');
    function makeView(label) {
      const view = new picker.DocsView(viewId)
        .setIncludeFolders(true)
        .setSelectFolderEnabled(foldersOnly)
        .setMode(picker.DocsViewMode.LIST);
      if (!foldersOnly) view.setMimeTypes(mimes);
      if (typeof view.setLabel === 'function') view.setLabel(label);
      return view;
    }
    const personal = makeView('ไดรฟ์ของฉัน');
    if (parentId) personal.setParent(parentId);
    else personal.setOwnedByMe(true);
    const sharedWithMe = makeView('แชร์กับฉัน').setOwnedByMe(false);
    const sharedDrives = makeView('Shared drives').setEnableDrives(true);
    return [personal, sharedWithMe, sharedDrives];
  }

  function pickDocument(builder) {
    return new Promise((resolve, reject) => {
      const picker = google.picker;
      builder.setCallback(data => {
        const action = data?.[picker.Response?.ACTION || 'action'];
        if (action === picker.Action.CANCEL) {
          resolve(null);
        } else if (action === picker.Action.PICKED) {
          const doc = data[picker.Response?.DOCUMENTS || 'docs']?.[0];
          const id = doc?.[picker.Document?.ID || 'id'];
          if (id) resolve({id});
          else reject(new Error('Google Drive ไม่ได้ส่งรหัสรายการที่เลือกกลับมา'));
        } else if (action === 'error') {
          reject(new Error('Google Drive เปิดตัวเลือกไฟล์ไม่สำเร็จ'));
        }
      }).build().setVisible(true);
    });
  }

  function openFilePicker(slot) {
    return ensureToken().then(loadPicker).then(function () {
      const builder = pickerBuilder(accessToken).setTitle('เลือกไฟล์จาก Google Drive');
      driveViews(false).forEach(view => builder.addView(view));
      return pickDocument(builder);
    }).then(function (doc) {
      if (!doc) return;
      setSlot(slot, 'กำลังดึงไฟล์จาก Drive…', '');
      return D.fetchDriveFile({ fileId: doc.id, accessToken: accessToken }).then(async function (got) {
        await handoff(got.file, slot);
        setSlot(slot, 'โหลดแล้ว: ' + got.file.name, 'ok');
      });
    }).catch(function (err) {
      setSlot(slot, (err && err.message) || D.MESSAGES.noPermission, 'bad');
    });
  }

  function openLink(slot, raw) {
    if (requireSetup(slot)) return;
    var parsed = D.parseDriveLink(raw);
    if (!parsed.ok || parsed.kind === 'folder') {
      var code = parsed.kind === 'folder' ? 'folder' : (parsed.reason || 'garbage');
      setSlot(slot, D.MESSAGES[code] || D.MESSAGES.garbage, 'bad');
      return;
    }
    setSlot(slot, 'กำลังเปิดลิงก์…', '');
    ensureToken().then(function (token) {
      return D.fetchDriveFile({ fileId: parsed.id, accessToken: token });
    }).then(async function (got) {
      await handoff(got.file, slot);
      setSlot(slot, 'โหลดแล้ว: ' + got.file.name, 'ok');
    }).catch(function (err) {
      var code = err && err.code;
      if (code === 'noPermission') {
        setSlot(slot, D.MESSAGES.noPermission + ' กำลังเปิดหน้าต่างให้เลือกไฟล์แทน', 'bad');
        openFilePicker(slot);
        return;
      }
      setSlot(slot, (err && err.message) || D.MESSAGES.garbage, 'bad');
    });
  }

  function outputName() {
    var company = window.V2 && V2.postCheck && V2.postCheck.company;
    var year = window.V2 && V2.postCheck && V2.postCheck.year;
    if (typeof window.afFileName === 'function') return window.afFileName(company, year, 'T2');
    return 'Draft_T2.xlsx';
  }

  function outputBytes() {
    if (!window.V2 || !V2.bufT2) return null;
    return V2.bufT2 instanceof Uint8Array ? V2.bufT2 : new Uint8Array(V2.bufT2);
  }

  async function saveToFolder(folderId, fromPicker, slot) {
    if (requireSetup()) return Promise.resolve();
    var draft = slot === 'notes' && document.getElementById('gd-notes-download')?.parentNode.style.display !== 'none' ? window.amtDraft : null;
    var bytes = slot === 'notes' ? (draft && new Uint8Array(await draft.blob.arrayBuffer())) : outputBytes();
    if (!bytes) { setSave(D.MESSAGES.saveNoFile, 'bad', slot); return; }
    setSave('กำลังบันทึกลง Google Drive…', '', slot);
    return ensureToken().then(function (token) {
      return D.uploadXlsx({
        folderId: folderId,
        filename: draft ? draft.name : outputName(),
        bytes: bytes,
        accessToken: token
      });
    }).then(function (saved) {
      var href = D.safeDriveHref(saved.webViewLink);
      setSave(href ? { text: 'บันทึกแล้วชื่อ ' + saved.name, href: href } : ('บันทึกแล้วชื่อ ' + saved.name), 'ok', slot);
    }).catch(function (err) {
      if (err && err.code === 'saveDenied' && !fromPicker) {
        setSave(D.MESSAGES.saveDenied, 'bad', slot);
        return openFolderPicker(true, slot);
      }
      setSave((err && err.message) || D.MESSAGES.uploadFailed, 'bad', slot);
    });
  }

  function selectFolder(title, useDefault) {
    return ensureToken().then(loadPicker).then(function () {
      const builder = pickerBuilder(accessToken).setTitle(title);
      driveViews(true, useDefault ? cfg.DEFAULT_SAVE_FOLDER_ID : null).forEach(view => builder.addView(view));
      return pickDocument(builder).then(doc => doc?.id || null);
    });
  }

  function openFolderPicker(afterDenied, slot) {
    if (requireSetup()) return Promise.resolve();
    const title = afterDenied ? 'เลือกโฟลเดอร์งาน Grouping ลูกค้ารอย้าย' : 'เลือกโฟลเดอร์ที่จะบันทึก';
    return selectFolder(title, true).then(function (folderId) {
      if (folderId) return saveToFolder(folderId, true, slot);
    }).catch(function (err) {
      setSave((err && err.message) || D.MESSAGES.uploadFailed, 'bad', slot);
    });
  }

  let folderPanel;
  function buildFolderPanel() {
    const panel = document.createElement('div');
    panel.className = 'gd-slot';
    panel.style.marginTop = '12px';
    const label = document.createElement('strong');
    label.textContent = 'ค้นหาไฟล์จากโฟลเดอร์ลูกค้าใน Google Drive';
    const actions = document.createElement('div');
    actions.className = 'gd-row';
    const pick = btn('เลือกโฟลเดอร์จาก Google Drive', 'source-folder-pick');
    const link = document.createElement('input');
    link.type = 'url';
    link.className = 'gd-link';
    link.placeholder = 'วางลิงก์โฟลเดอร์ Google Drive';
    link.setAttribute('aria-label', link.placeholder);
    const search = btn('ค้นหาจากลิงก์', 'source-folder-link');
    actions.append(pick, link, search);
    const status = document.createElement('p');
    status.className = 'gd-status';
    status.setAttribute('role', 'status');
    const results = document.createElement('div');
    const choices = {};
    for (const [slot, title] of [['tb', 'Trial Balance (TB)'], ['prior', 'ไฟล์เลื่อนแท่ง / Prior Year T2']]) {
      const field = document.createElement('label');
      field.className = 'gd-label';
      field.textContent = title;
      const select = document.createElement('select');
      select.className = 'gd-link';
      select.style.width = '100%';
      field.appendChild(select);
      results.appendChild(field);
      choices[slot] = select;
    }
    const apply = btn('นำเข้าไฟล์ที่เลือก', 'source-folder-import');
    results.appendChild(apply);
    results.hidden = true;
    panel.append(label, actions, status, results);
    link.addEventListener('keydown', event => {
      if (event.key === 'Enter') { event.preventDefault(); search.click(); }
    });
    return {panel, link, status, results, choices, buttons:[pick, search, apply], busy:false};
  }

  function setFolderBusy(panel, busy) {
    panel.busy = busy;
    panel.buttons.forEach(button => { button.disabled = busy; });
  }

  async function findSourceFolder(fromPicker) {
    const panel = folderPanel;
    if (!panel || panel.busy) return;
    setFolderBusy(panel, true);
    try {
      const setupError = driveOriginError() || (configured() ? '' : D.MESSAGES.notConfigured);
      if (setupError) throw new Error(setupError);
      let id;
      if (fromPicker) {
        setStatus(panel.status, 'กำลังเปิดตัวเลือกโฟลเดอร์ Google Drive…', '');
        id = await selectFolder('เลือกโฟลเดอร์ลูกค้าที่จะค้นหา', false);
        if (!id) { setStatus(panel.status, 'ยกเลิกการเลือกโฟลเดอร์', ''); return; }
      } else {
        const parsed = D.parseDriveLink(panel.link.value);
        if (!parsed.ok || parsed.kind !== 'folder') throw new Error('กรุณาวางลิงก์โฟลเดอร์ Google Drive');
        id = parsed.id;
      }
      panel.results.hidden = true;
      setStatus(panel.status, 'กำลังค้นหาไฟล์ในโฟลเดอร์และโฟลเดอร์ย่อย…', '');
      const result = await D.searchFolder({folderId:id, accessToken:await ensureToken()});
      for (const slot of Object.keys(panel.choices)) {
        const candidates = D.folderCandidates(result.files, slot);
        const select = panel.choices[slot];
        select.replaceChildren(new Option('เลือกไฟล์ หรือเว้นไว้เพื่อนำเข้าแยก', ''));
        for (const file of candidates) {
          const prefix = file.suggested ? 'แนะนำ · ' : '';
          select.add(new Option(prefix + file.name + ' · ' + file.path, file.id));
        }
        const suggested = candidates.filter(file => file.suggested);
        if (!result.partial && suggested.length === 1) select.value = suggested[0].id;
      }
      panel.results.hidden = !result.files.length;
      const message = result.name + ' · พบไฟล์ที่รองรับ ' + result.files.length + ' ไฟล์' +
        (result.partial ? ' · ผลค้นหาอาจไม่ครบตามสิทธิ์หรือขนาดโฟลเดอร์' : '') +
        (result.files.length ? ' · ตรวจชื่อก่อนกดนำเข้า' : ' · เลือกไฟล์แยกได้ในขั้นนี้');
      setStatus(panel.status, message, result.partial || !result.files.length ? '' : 'ok');
    } catch (error) {
      setStatus(panel.status, error.message || D.MESSAGES.noPermission, 'bad');
    } finally {
      setFolderBusy(panel, false);
    }
  }

  async function importSourceFolderFiles() {
    const panel = folderPanel;
    if (!panel || panel.busy || panel.results.hidden) return;
    const selections = Object.entries(panel.choices).map(([slot, select]) => [slot, select.value]).filter(([, id]) => id);
    if (!selections.length) { setStatus(panel.status, 'กรุณาเลือกอย่างน้อยหนึ่งไฟล์', 'bad'); return; }
    if (selections.length === 2 && selections[0][1] === selections[1][1]) {
      setStatus(panel.status, 'กรุณาเลือก TB และไฟล์เลื่อนแท่งคนละไฟล์', 'bad');
      return;
    }
    setFolderBusy(panel, true);
    try {
      setStatus(panel.status, 'กำลังอ่านไฟล์ที่เลือก…', '');
      const token = await ensureToken();
      const imports = await Promise.all(selections.map(async ([slot, id]) => {
        const {file} = await D.fetchDriveFile({fileId:id, accessToken:token});
        if (slot === 'prior') {
          const workbook = XLSX.read(await file.arrayBuffer(), {type:'array', bookSheets:true});
          if (!workbook.SheetNames.some(name => name.trim().toUpperCase() === 'BS-PL')) {
            throw new Error('ไฟล์ ' + file.name + ' ไม่มีชีต BS-PL กรุณาเลือกไฟล์เลื่อนแท่ง');
          }
        }
        return {slot, file};
      }));
      for (const {slot, file} of imports) await handoff(file, slot);
      setStatus(panel.status, 'ส่งไฟล์ที่เลือกเข้าขั้นตรวจข้อมูลแล้ว', 'ok');
    } catch (error) {
      setStatus(panel.status, error.message || D.MESSAGES.noPermission, 'bad');
    } finally {
      setFolderBusy(panel, false);
    }
  }

  let individualDrivePanel;
  function mountDriveUpload(files) {
    folderPanel ||= buildFolderPanel();
    if (files.previousElementSibling !== folderPanel.panel) files.before(folderPanel.panel);
    if (!individualDrivePanel) {
      individualDrivePanel = document.createElement('details');
      individualDrivePanel.className = 'addrm';
      const summary = document.createElement('summary');
      summary.textContent = 'เลือกไฟล์จาก Google Drive ทีละไฟล์';
      const slots = document.createElement('div');
      slots.className = 'gd-individual-slots';
      slots.style.display = 'grid';
      slots.style.gridTemplateColumns = 'repeat(auto-fit, minmax(min(100%, 290px), 1fr))';
      slots.style.gap = '12px';
      slots.append(
        buildSlot('tb', 'Trial Balance (TB)'),
        buildSlot('prior', 'ไฟล์เลื่อนแท่ง / Prior Year T2')
      );
      individualDrivePanel.append(summary, slots);
    }
    if (files.nextElementSibling !== individualDrivePanel) files.after(individualDrivePanel);
  }

  function enhance() {
    var main = document.getElementById('main');
    if (!main || !D) return;
    var body = main.querySelector('.v2-body');
    if (body && !configured() && !body.querySelector('.gd-banner')) {
      var banner = document.createElement('div');
      banner.className = 'gd-banner';
      banner.textContent = D.MESSAGES.notConfigured;
      body.insertBefore(banner, body.firstChild);
    }
    const files = main.querySelector('.v2-files');
    if (files) mountDriveUpload(files);
    var downloads = main.querySelectorAll('button.v2-dlbtn');
    Array.prototype.forEach.call(downloads, function (button) {
      if ((button.textContent || '').trim() !== 'ดาวน์โหลด') return;
      var host = button.closest('.v2-download') || button.parentNode;
      if (!host || host.parentNode.querySelector('[data-gd-action="save-default"]')) return;
      var row = document.createElement('div');
      row.className = 'gd-save';
      row.appendChild(btn('บันทึกลง Google Drive', 'save-default'));
      row.appendChild(btn('เลือกโฟลเดอร์อื่น', 'save-pick'));
      var status = document.createElement('div');
      status.className = 'gd-status';
      status.id = 'gd-save-status';
      host.insertAdjacentElement('afterend', row);
      row.insertAdjacentElement('afterend', status);
      if (saveMsg) setStatus(status, saveMsg.text, saveMsg.kind);
    });
    var drop = document.querySelector('#t3z #drop');
    if (drop && !document.getElementById('gd-notes-import')) {
      var notesSlot = buildSlot('notes', 'ไฟล์ T2 สำหรับทำหมายเหตุ · Google Drive');
      notesSlot.id = 'gd-notes-import';
      drop.after(notesSlot);
    }
    var report = document.querySelector('#t3z #report');
    if (report && !document.getElementById('gd-notes-save-status')) {
      var row = document.createElement('div');
      row.className = 'gd-save';
      row.style.display = 'none';
      var download = btn('ดาวน์โหลด T23', 'download-notes', 'notes');
      download.id = 'gd-notes-download';
      row.append(download,
        btn('บันทึก T23 ลง Google Drive', 'save-default', 'notes'),
        btn('เลือกโฟลเดอร์อื่น', 'save-pick', 'notes'));
      var status = document.createElement('div');
      status.className = 'gd-status';
      status.id = 'gd-notes-save-status';
      report.after(row, status);
      new MutationObserver(function () {
        row.style.display = window.amtDraft && report.querySelector('ul.report') ? 'flex' : 'none';
        status.textContent = '';
      }).observe(report, {childList:true});
    }
    var bar = document.querySelector('.t2z .topbar');
    if (bar && !bar.querySelector('.gd-signin')) {
      var sign = document.createElement('button');
      sign.type = 'button';
      sign.className = 'gd-signin';
      sign.setAttribute('data-gd-action', 'signin');
      sign.textContent = accessToken ? 'เข้าสู่ระบบ Google แล้ว' : 'เข้าสู่ระบบ Google Drive';
      bar.appendChild(sign);
    }
  }

  document.addEventListener('click', function (event) {
    var el = event.target && event.target.closest ? event.target.closest('[data-gd-action]') : null;
    if (!el) return;
    event.preventDefault();
    event.stopPropagation();
    var action = el.getAttribute('data-gd-action');
    var slot = el.getAttribute('data-gd-slot');
    if (action === 'source-folder-pick' || action === 'source-folder-link') {
      findSourceFolder(action === 'source-folder-pick');
      return;
    }
    if (action === 'source-folder-import') {
      importSourceFolderFiles();
      return;
    }
    if (action === 'pick') {
      if (requireSetup(slot)) return;
      openFilePicker(slot);
      return;
    }
    if (action === 'open-link') {
      var input = document.querySelector('.gd-link[data-gd-slot="' + slot + '"]');
      openLink(slot, input ? input.value : '');
      return;
    }
    if (action === 'download-notes') {
      var draft = window.amtDraft;
      if (!draft) return;
      var a = document.createElement('a');
      a.href = URL.createObjectURL(draft.blob);
      a.download = draft.name;
      document.body.appendChild(a);
      a.click();
      setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 1500);
      return;
    }
    if (action === 'save-default') {
      saveToFolder(cfg.DEFAULT_SAVE_FOLDER_ID, false, slot);
      return;
    }
    if (action === 'save-pick') {
      openFolderPicker(false, slot);
      return;
    }
    if (action === 'signin') {
      if (requireSetup()) return;
      ensureToken().catch(function (err) { setSave((err && err.message) || D.MESSAGES.notSignedIn, 'bad'); });
    }
  });

  document.addEventListener('keydown', function (event) {
    if (event.key !== 'Enter' || !event.target || !event.target.matches || !event.target.matches('.gd-link')) return;
    event.preventDefault();
    openLink(event.target.getAttribute('data-gd-slot'), event.target.value);
  });

  document.addEventListener('paste', function (event) {
    var target = event.target;
    if (!target || !target.matches || !target.matches('.gd-link')) return;
    var slot = target.getAttribute('data-gd-slot');
    setTimeout(function () { openLink(slot, target.value); }, 0);
  });

  if (typeof window.renderV2 === 'function') {
    var previous = window.renderV2;
    window.renderV2 = function () {
      var result = previous.apply(this, arguments);
      try { enhance(); } catch (err) { console.error(err); }
      return result;
    };
  }
  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', enhance);
  } else {
    enhance();
  }
})();
