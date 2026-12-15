/*************************************************************
 * 엑셀 서식 취합 — Google Apps Script 백엔드 (Code.gs)
 *
 *  · 취합 정보는 구글 시트의 Forms / Submissions / Config 탭에,
 *    업로드한 원본 .xlsx 양식은 드라이브 폴더에 보관합니다.
 *  · 웹 앱으로 배포하면 여러 사람이 각자 휴대폰으로 응답할 수 있습니다.
 *
 *  준비 순서는 같은 폴더의 SETUP.md 를 그대로 따라 하세요.
 *************************************************************/

/* ===== 설정 ===== */
// 미리 만들어 둔 스프레드시트 ID. 비워 두면 setup() 이 '엑셀_서식_취합_DB' 를 새로 만듭니다.
var SHEET_ID = '1UhMnJRg28CoH-O3sO6wbioD9us6ijfnKOsulM_P3joo';

var DB_NAME = '엑셀_서식_취합_DB';
var FOLDER_NAME = '엑셀 서식 취합 원본';   // 원본 .xlsx 를 보관할 드라이브 폴더
var DEFAULT_PIN = '0629';
var MAX_ROWS_PER_SAVE = 100;

var T_FORMS = 'Forms';
var T_SUBS = 'Submissions';
var T_CONFIG = 'Config';

var FORM_HEAD = ['formId', 'title', 'desc', 'sheetName', 'headerRow', 'dataStartRow', 'exampleRows',
  'columns', 'startAt', 'endAt', 'startMs', 'endMs', 'clearExamples', 'tplFileId', 'tplName',
  'createdAt', 'closed'];

var SUB_HEAD = ['subId', 'formId', 'submittedAt', 'token', 'data'];

/* ===== 웹 앱 진입점 ===== */
function doGet(e) {
  var p = (e && e.parameter) || {};
  var cb = p.callback || '';
  try {
    return respond_(route_(p), cb);
  } catch (err) {
    return respond_({ __error: msg_(err) }, cb);
  }
}

function doPost(e) {
  var body = {};
  try {
    body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    body = {};
  }
  try {
    return respond_(route_(body), '');
  } catch (err) {
    return respond_({ __error: msg_(err) }, '');
  }
}

function msg_(err) {
  if (err && err.message) return String(err.message);
  return String(err || 'ERROR');
}

function respond_(data, callback) {
  var err = data && data.__error ? String(data.__error) : '';
  if (data && data.__error) delete data.__error;
  var payload = err ? { ok: false, error: err } : { ok: true, data: data || {} };
  var json = JSON.stringify(payload);
  if (callback) {
    return ContentService.createTextOutput(callback + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

/* ===== 요청 분기 ===== */
function route_(p) {
  var action = String(p.action || 'ping');
  switch (action) {
    /* 누구나 (응답자) */
    case 'ping':   return ping_();
    case 'form':   return publicForm_(p.formId);
    case 'save':   return saveRows_(p);
    case 'check':  return checkToken_(p.formId, p.token);
    case 'publicSubs': return publicSubs_(p.formId);
    case 'deleteRow':  return deleteRow_(p.formId, p.subId, p.token, p.name);

    /* 관리자 (PIN 필요) */
    case 'adminForms':
      requirePin_(p.pin);
      return { forms: adminForms_() };
    case 'adminForm':
      requirePin_(p.pin);
      return adminForm_(p.formId);
    case 'adminCreate':
      requirePin_(p.pin);
      return adminCreate_(p.form);
    case 'adminUpdate':
      requirePin_(p.pin);
      return adminUpdate_(p.formId, p.patch);
    case 'adminDeleteSub':
      requirePin_(p.pin);
      return adminDeleteSub_(p.formId, p.subId);
    case 'adminDeleteForm':
      requirePin_(p.pin);
      return adminDeleteForm_(p.formId);
    case 'template':
      requirePin_(p.pin);
      return templateData_(p.formId);
    case 'adminUploadTemplate':
      requirePin_(p.pin);
      return uploadTemplate_(p.formId, p.name, p.dataUrl);

    /* 비밀번호 변경 */
    case 'setPin':
      return setPin_(p.oldPin, p.pin);
  }
  throw new Error('알 수 없는 요청: ' + action);
}

function ping_() {
  var ss = ss_();
  var sh = formsSheet_();
  return {
    app: '엑셀 서식 취합',
    spreadsheet: ss.getName(),
    url: ss.getUrl(),
    forms: Math.max(0, sh.getLastRow() - 1),
    time: new Date().toISOString()
  };
}

/* ===== PIN ===== */
function pin_() {
  var props = PropertiesService.getScriptProperties();
  return String(props.getProperty('PIN') || DEFAULT_PIN);
}

function requirePin_(pin) {
  if (String(pin || '') !== pin_()) throw new Error('PIN_MISMATCH');
}

function setPin_(oldPin, newPin) {
  if (String(oldPin || '') !== pin_()) throw new Error('PIN_MISMATCH');
  var next = String(newPin || '');
  if (!/^\d{4,8}$/.test(next)) throw new Error('새 비밀번호는 숫자 4~8자리로 넣어 주세요.');
  PropertiesService.getScriptProperties().setProperty('PIN', next);
  return { pin: next };
}

/* ===== 응답자용 ===== */
function publicForm_(formId) {
  var form = findForm_(formId);
  if (!form) throw new Error('NO_FORM');
  return {
    id: form.id,
    title: form.title,
    desc: form.desc,
    columns: form.columns,
    startAt: form.startAt,
    endAt: form.endAt,
    startMs: form.startMs,
    endMs: form.endMs,
    closed: form.closed,
    serverNow: Date.now()
  };
}

function saveRows_(p) {
  var form = findForm_(p.formId);
  if (!form) throw new Error('NO_FORM');

  var now = Date.now();
  if (form.closed) throw new Error('CLOSED');
  if (form.startMs && now < form.startMs) throw new Error('NOT_STARTED');
  if (form.endMs && now > form.endMs) throw new Error('CLOSED');

  var rows = p.rows;
  if (!rows || !rows.length) throw new Error('보낼 내용이 없습니다.');
  if (rows.length > MAX_ROWS_PER_SAVE) throw new Error('한 번에 ' + MAX_ROWS_PER_SAVE + '행까지 보낼 수 있습니다.');

  var ncol = form.columns.length;
  var clean = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i] || [];
    var out = [];
    var any = false;
    for (var j = 0; j < ncol; j++) {
      var v = r[j] === undefined || r[j] === null ? '' : String(r[j]).trim();
      if (v.length > 500) v = v.slice(0, 500);
      if (v) any = true;
      out.push(v);
    }
    if (any) clean.push(out);
  }
  if (!clean.length) throw new Error('보낼 내용이 없습니다.');

  var token = String(p.token || '');
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var sh = subsSheet_();
    /* 같은 요청이 두 번 저장되지 않도록 토큰을 먼저 확인한다 */
    if (token && tokenRow_(sh, token) > 0) {
      return { saved: 0, duplicated: true, token: token };
    }
    var start = Math.max(2, sh.getLastRow() + 1);
    var values = [];
    var ids = [];
    for (var k = 0; k < clean.length; k++) {
      var sid = Utilities.getUuid();
      ids.push(sid);
      values.push([sid, form.id, new Date(), token, JSON.stringify(clean[k])]);
    }
    sh.getRange(start, 1, values.length, SUB_HEAD.length).setValues(values);
    /* ids 를 함께 돌려주면 응답자 화면이 '이 기기에서 올린 행'을 알아보고
       본인 확인 없이 바로 지울 수 있다. 예전 배포본처럼 ids 가 없어도
       앱은 성명 확인 방식으로 계속 동작한다. */
    return { saved: clean.length, token: token, ids: ids };
  } finally {
    lock.releaseLock();
  }
}

/* ===== 응답자: 제출 목록 · 본인 행 삭제 =====
 * 응답자 화면에 보여 줄 목록은 취합 기간 중에만, 그리고 시각·성명(또는 첫 칸 값)만 내보낸다.
 * (전화번호 같은 나머지 칸은 응답자에게 보내지 않는다) */
function publicSubs_(formId) {
  var form = findForm_(formId);
  if (!form) throw new Error('NO_FORM');
  if (form.closed) throw new Error('CLOSED');
  if (form.endMs && Date.now() > form.endMs) throw new Error('CLOSED');
  var whoIdx = nameColIndex_(form.columns);
  var out = subRows_(formId).map(function (s) {
    return {
      id: s.id,
      at: s.at,
      first: firstVal_(s.row),
      who: whoIdx >= 0 ? String((s.row || [])[whoIdx] || '').trim() : ''
    };
  });
  return { subs: out, count: out.length };
}

/* 본인이 올린 행 하나를 지운다.
   · token : 그 제출을 보낼 때 앱이 들고 있던 값 — 이 기기에서 올린 행
   · name  : 그 행의 성명(없으면 첫 칸 값)을 그대로 입력한 본인 확인 — 다른 기기에서 올린 행 */
function deleteRow_(formId, subId, token, name) {
  var form = findForm_(formId);
  if (!form) throw new Error('NO_FORM');
  if (form.closed) throw new Error('CLOSED');
  if (form.endMs && Date.now() > form.endMs) throw new Error('CLOSED');
  var id = String(subId || '');
  if (!id) throw new Error('SUB_NOT_FOUND');
  var tk = String(token || '');
  var nm = normName_(name);
  if (!tk && !nm) throw new Error('NEED_PROOF');
  var whoIdx = nameColIndex_(form.columns);

  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    var sh = subsSheet_();
    var last = sh.getLastRow();
    if (last < 2) throw new Error('SUB_NOT_FOUND');
    var vals = sh.getRange(2, 1, last - 1, SUB_HEAD.length).getValues();
    for (var i = 0; i < vals.length; i++) {
      if (String(vals[i][0]) !== id) continue;
      if (String(vals[i][1]) !== String(formId)) throw new Error('SUB_NOT_FOUND');
      var ok = false;
      if (tk) {
        ok = String(vals[i][3] || '') === tk;
      } else {
        var data = [];
        try { data = JSON.parse(String(vals[i][4] || '[]')); } catch (e) { data = []; }
        var who = whoIdx >= 0 ? String(data[whoIdx] || '') : '';
        ok = !!(nm && (normName_(who) === nm || normName_(firstVal_(data)) === nm));
      }
      /* 토큰이 틀리면 그 행이 있는지조차 알려 주지 않는다 */
      if (!ok) throw new Error(tk ? 'SUB_NOT_FOUND' : 'SELF_CHECK_FAIL');
      sh.deleteRow(i + 2);
      return { deleted: id };
    }
    throw new Error('SUB_NOT_FOUND');
  } finally {
    lock.releaseLock();
  }
}

/* 열 이름에 '성명'·'이름'이 들어간 칸을 본인 확인용으로 쓴다 */
function nameColIndex_(cols) {
  for (var i = 0; i < (cols || []).length; i++) {
    var lb = String((cols[i] || {}).label || '');
    if (lb.indexOf('성명') >= 0 || lb.indexOf('이름') >= 0 || /name/i.test(lb)) return i;
  }
  return -1;
}

function firstVal_(row) {
  var out = '';
  for (var i = 0; i < (row || []).length; i++) {
    var v = String(row[i] === null || row[i] === undefined ? '' : row[i]).trim();
    if (v) { out = v; break; }
  }
  return out.slice(0, 60);
}

function normName_(v) {
  return String(v === null || v === undefined ? '' : v).replace(/\s+/g, '').toLowerCase();
}

function checkToken_(formId, token) {
  if (!token) throw new Error('토큰이 없습니다.');
  var sh = subsSheet_();
  var row = tokenRow_(sh, String(token));
  return { saved: row > 0, row: row };
}

function tokenRow_(sh, token) {
  var last = sh.getLastRow();
  if (last < 2) return 0;
  var vals = sh.getRange(2, 4, last - 1, 1).getValues();
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][0] || '') === token) return i + 2;
  }
  return 0;
}

/* ===== 관리자 ===== */
function adminForms_() {
  var forms = readForms_();
  var counts = countByForm_();
  return forms.map(function (f) {
    var o = formOut_(f);
    o.count = counts[f.id] || 0;
    return o;
  });
}

function adminForm_(formId) {
  var form = findForm_(formId);
  if (!form) throw new Error('NO_FORM');
  var o = formOut_(form);
  o.count = subRows_(formId).length;
  return { form: o, subs: subRows_(formId) };
}

function adminCreate_(incoming) {
  if (!incoming || !incoming.id) throw new Error('취합 정보가 없습니다.');
  var form = normalizeForm_(incoming);
  if (findForm_(form.id)) throw new Error('같은 취합이 이미 있습니다.');
  var sh = formsSheet_();
  sh.appendRow(formRow_(form));
  return { form: formOut_(form) };
}

function adminUpdate_(formId, patch) {
  var sh = formsSheet_();
  var row = findFormRow_(formId);
  if (row < 1) throw new Error('NO_FORM');
  var cur = readFormAt_(sh, row);
  var p = patch || {};
  ['title', 'desc', 'startAt', 'endAt', 'sheetName', 'tplName'].forEach(function (k) {
    if (p[k] !== undefined) cur[k] = String(p[k]);
  });
  ['startMs', 'endMs', 'headerRow', 'dataStartRow', 'exampleRows', 'createdAt'].forEach(function (k) {
    if (p[k] !== undefined) cur[k] = Number(p[k]) || 0;
  });
  if (p.closed !== undefined) cur.closed = !!p.closed;
  if (p.clearExamples !== undefined) cur.clearExamples = !!p.clearExamples;
  if (p.columns !== undefined) cur.columns = normalizeColumns_(p.columns);
  sh.getRange(row, 1, 1, FORM_HEAD.length).setValues([formRow_(cur)]);
  return { form: formOut_(cur) };
}

function adminDeleteSub_(formId, subId) {
  var sh = subsSheet_();
  var last = sh.getLastRow();
  if (last < 2) throw new Error('지울 행이 없습니다.');
  var ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(subId)) {
      sh.deleteRow(i + 2);
      return { deleted: String(subId) };
    }
  }
  throw new Error('해당 행을 찾지 못했습니다.');
}

function adminDeleteForm_(formId) {
  var form = findForm_(formId);
  var forms = formsSheet_();
  var row = findFormRow_(formId);
  if (row > 1) forms.deleteRow(row);

  var subs = subsSheet_();
  var last = subs.getLastRow();
  if (last >= 2) {
    var vals = subs.getRange(2, 2, last - 1, 1).getValues();
    for (var i = vals.length - 1; i >= 0; i--) {
      if (String(vals[i][0]) === String(formId)) subs.deleteRow(i + 2);
    }
  }

  /* 원본 양식 파일도 함께 정리 */
  if (form && form.tplFileId) {
    try { DriveApp.getFileById(form.tplFileId).setTrashed(true); } catch (e) { }
  }
  return { deleted: String(formId) };
}

/* ===== 원본 양식 파일 ===== */
function uploadTemplate_(formId, name, dataUrl) {
  var row = findFormRow_(formId);
  if (row < 1) throw new Error('NO_FORM');
  var m = /^data:([^;]+);base64,(.*)$/.exec(String(dataUrl || ''));
  if (!m) throw new Error('파일 데이터가 올바르지 않습니다.');
  var mime = m[1] || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  var bytes = Utilities.base64Decode(m[2]);
  var fileName = (String(name || 'template.xlsx')).replace(/[\\\/:*?"<>|]/g, '_');
  var folder = folder_();
  var blob = Utilities.newBlob(bytes, mime, fileName);
  var file = folder.createFile(blob);
  file.setDescription('엑셀 서식 취합 원본 · ' + formId);

  var sh = formsSheet_();
  var cur = readFormAt_(sh, row);
  if (cur.tplFileId) {
    try { DriveApp.getFileById(cur.tplFileId).setTrashed(true); } catch (e) { }
  }
  cur.tplFileId = file.getId();
  cur.tplName = fileName;
  sh.getRange(row, 1, 1, FORM_HEAD.length).setValues([formRow_(cur)]);
  return { fileId: cur.tplFileId, name: cur.tplName };
}

function templateData_(formId) {
  var form = findForm_(formId);
  if (!form) throw new Error('NO_FORM');
  if (!form.tplFileId) throw new Error('원본 양식이 없습니다.');
  var file = DriveApp.getFileById(form.tplFileId);
  var blob = file.getBlob();
  return {
    name: file.getName(),
    dataUrl: 'data:' + (blob.getContentType() || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet') +
      ';base64,' + Utilities.base64Encode(blob.getBytes())
  };
}

/* ===== 시트·드라이브 ===== */
function ss_() {
  var props = PropertiesService.getScriptProperties();
  /* 스크립트 속성에 기록된 ID를 먼저 보고, 그다음 파일에 적힌 SHEET_ID를 본다.
     둘 다 열 수 없으면 새로 만들어 속성에 기록한다 (매 호출마다 새로 만들지 않도록). */
  var ids = [String(props.getProperty('SHEET_ID') || ''), String(SHEET_ID || '')];
  for (var i = 0; i < ids.length; i++) {
    if (!ids[i]) continue;
    try {
      var found = SpreadsheetApp.openById(ids[i]);
      if (props.getProperty('SHEET_ID') !== ids[i]) props.setProperty('SHEET_ID', ids[i]);
      return found;
    } catch (e) { /* 다음 후보 */ }
  }
  var ss = SpreadsheetApp.create(DB_NAME);
  props.setProperty('SHEET_ID', ss.getId());
  return ss;
}

function tab_(name, heads, widths) {
  var ss = ss_();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
  }
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, heads.length).setValues([heads]).setFontWeight('bold');
    sh.setFrozenRows(1);
    for (var i = 0; i < heads.length; i++) {
      if (widths && widths[i]) sh.setColumnWidth(i + 1, widths[i]);
    }
  }
  return sh;
}

function formsSheet_() {
  return tab_(T_FORMS, FORM_HEAD, [0, 220, 260, 110, 80, 90, 80, 320, 130, 130, 130, 130, 80, 240, 200, 120, 70]);
}

function subsSheet_() {
  return tab_(T_SUBS, SUB_HEAD, [260, 150, 140, 180, 460]);
}

function configSheet_() {
  var sh = tab_(T_CONFIG, ['key', 'value'], [160, 320]);
  return sh;
}

function folder_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('FOLDER_ID');
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (e) { /* 폴더가 없으면 다시 만든다 */ }
  }
  var it = DriveApp.getFoldersByName(FOLDER_NAME);
  var f = it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
  props.setProperty('FOLDER_ID', f.getId());
  return f;
}

/* ===== Forms 읽기/쓰기 ===== */
function readForms_() {
  var sh = formsSheet_();
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 1, last - 1, FORM_HEAD.length).getValues();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    if (!String(vals[i][0] || '').trim()) continue;
    out.push(rowToForm_(vals[i]));
  }
  return out;
}

function findFormRow_(formId) {
  var sh = formsSheet_();
  var last = sh.getLastRow();
  if (last < 2) return 0;
  var ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0] || '') === String(formId)) return i + 2;
  }
  return 0;
}

function findForm_(formId) {
  var row = findFormRow_(formId);
  if (row < 1) return null;
  return readFormAt_(formsSheet_(), row);
}

function readFormAt_(sh, row) {
  var vals = sh.getRange(row, 1, 1, FORM_HEAD.length).getValues()[0];
  return rowToForm_(vals);
}

function rowToForm_(r) {
  var cols = [];
  try { cols = JSON.parse(String(r[7] || '[]')); } catch (e) { cols = []; }
  return {
    id: String(r[0] || ''),
    title: String(r[1] || ''),
    desc: String(r[2] || ''),
    sheetName: String(r[3] || ''),
    headerRow: Number(r[4]) || 1,
    dataStartRow: Number(r[5]) || 2,
    exampleRows: Number(r[6]) || 0,
    columns: normalizeColumns_(cols),
    startAt: String(r[8] || ''),
    endAt: String(r[9] || ''),
    startMs: Number(r[10]) || 0,
    endMs: Number(r[11]) || 0,
    clearExamples: truthy_(r[12]),
    tplFileId: String(r[13] || ''),
    tplName: String(r[14] || ''),
    createdAt: Number(r[15]) || 0,
    closed: truthy_(r[16])
  };
}

function formRow_(f) {
  return [f.id, f.title, f.desc, f.sheetName, f.headerRow, f.dataStartRow, f.exampleRows,
    JSON.stringify(f.columns || []), f.startAt, f.endAt, f.startMs, f.endMs,
    f.clearExamples ? 'true' : 'false', f.tplFileId || '', f.tplName || '',
    f.createdAt || Date.now(), f.closed ? 'true' : 'false'];
}

function formOut_(f) {
  return {
    id: f.id, title: f.title, desc: f.desc, sheetName: f.sheetName,
    headerRow: f.headerRow, dataStartRow: f.dataStartRow, exampleRows: f.exampleRows,
    columns: f.columns, startAt: f.startAt, endAt: f.endAt,
    startMs: f.startMs, endMs: f.endMs, clearExamples: f.clearExamples,
    tplFileId: f.tplFileId, tplName: f.tplName, createdAt: f.createdAt, closed: f.closed
  };
}

function normalizeForm_(f) {
  return {
    id: String(f.id || Utilities.getUuid()),
    title: String(f.title || '취합'),
    desc: String(f.desc || ''),
    sheetName: String(f.sheetName || ''),
    headerRow: Number(f.headerRow) || 1,
    dataStartRow: Number(f.dataStartRow) || 2,
    exampleRows: Number(f.exampleRows) || 0,
    columns: normalizeColumns_(f.columns),
    startAt: String(f.startAt || ''),
    endAt: String(f.endAt || ''),
    startMs: Number(f.startMs) || 0,
    endMs: Number(f.endMs) || 0,
    clearExamples: f.clearExamples === false ? false : true,
    tplFileId: String(f.tplFileId || ''),
    tplName: String(f.tplName || ''),
    createdAt: Number(f.createdAt) || Date.now(),
    closed: false
  };
}

function normalizeColumns_(cols) {
  if (typeof cols === 'string') {
    try { cols = JSON.parse(cols); } catch (e) { cols = []; }
  }
  if (!cols || !cols.length) return [];
  var out = [];
  for (var i = 0; i < cols.length; i++) {
    var c = cols[i] || {};
    var col = {
      label: String(c.label || ('열' + (i + 1))),
      type: String(c.type || 'text'),
      required: !!c.required,
      defaultValue: String(c.defaultValue === undefined || c.defaultValue === null ? '' : c.defaultValue)
    };
    /* 선택 목록·예시는 앱이 type 안에 인코딩해 보내지만, 이 코드를 다시 배포하면
       아래 세 줄이 있어 더 읽기 쉬운 형태로도 보관됩니다(없어도 앱은 동작). */
    if (c.options && c.options.length) col.options = c.options;
    if (c.examples && c.examples.length) col.examples = c.examples;
    if (c.allowFree === false) col.allowFree = false;
    out.push(col);
  }
  return out;
}

function truthy_(v) {
  return v === true || String(v).toLowerCase() === 'true';
}

/* ===== Submissions 읽기 ===== */
function subRows_(formId) {
  var sh = subsSheet_();
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 1, last - 1, SUB_HEAD.length).getValues();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][1] || '') !== String(formId)) continue;
    var data = [];
    try { data = JSON.parse(String(vals[i][4] || '[]')); } catch (e) { data = []; }
    out.push({
      id: String(vals[i][0] || ''),
      formId: String(vals[i][1] || ''),
      at: timeMs_(vals[i][2]),
      row: data
    });
  }
  out.sort(function (a, b) { return a.at - b.at; });
  return out;
}

function countByForm_() {
  var sh = subsSheet_();
  var last = sh.getLastRow();
  var counts = {};
  if (last < 2) return counts;
  var vals = sh.getRange(2, 2, last - 1, 1).getValues();
  for (var i = 0; i < vals.length; i++) {
    var k = String(vals[i][0] || '');
    if (!k) continue;
    counts[k] = (counts[k] || 0) + 1;
  }
  return counts;
}

function timeMs_(v) {
  if (!v) return 0;
  if (Object.prototype.toString.call(v) === '[object Date]') return v.getTime();
  var n = Number(v);
  if (!isNaN(n) && n > 100000000000) return n;
  var t = new Date(String(v)).getTime();
  return isNaN(t) ? 0 : t;
}

/* ===== 최초 준비 (에디터에서 한 번 실행) ===== */
function setup() {
  var ss = ss_();
  /* 시트 시간대를 스크립트와 같게 맞춰 제출 시각이 한국 시간으로 보이게 한다 */
  try {
    ss.setSpreadsheetTimeZone(Session.getScriptTimeZone());
    ss.setSpreadsheetLocale('ko_KR');
  } catch (e) { }
  var forms = formsSheet_();
  var subs = subsSheet_();
  var cfg = configSheet_();
  var folder = folder_();
  var props = PropertiesService.getScriptProperties();
  if (!props.getProperty('PIN')) props.setProperty('PIN', DEFAULT_PIN);
  cfg.getRange(2, 1, 3, 2).setValues([
    ['version', '1.0'],
    ['createdAt', new Date()],
    ['folderName', folder.getName()]
  ]);
  /* 새로 만든 시트에 남아 있는 빈 기본 탭(시트1/Sheet1)은 정리한다 */
  try {
    var sheets = ss.getSheets();
    if (sheets.length > 1) {
      for (var i = 0; i < sheets.length; i++) {
        var nm = sheets[i].getName();
        if (/^(시트|Sheet)\d*$/.test(nm) && sheets[i].getLastRow() === 0) {
          ss.deleteSheet(sheets[i]);
        }
      }
    }
  } catch (e) { }
  Logger.log('시트: ' + ss.getName() + ' / ' + ss.getUrl());
  Logger.log('탭: ' + forms.getName() + ', ' + subs.getName() + ', ' + cfg.getName());
  Logger.log('원본 양식 폴더: ' + folder.getName() + ' / ' + folder.getId());
  Logger.log('이제 [배포] → [새 배포] → 웹 앱으로 배포하고 주소를 앱 설정에 넣어 주세요.');
  return {
    spreadsheetUrl: ss.getUrl(),
    folderId: folder.getId(),
    pin: DEFAULT_PIN
  };
}
