/**
 * 제출 도우미 — 구글 시트 수집기 (Apps Script)  · 만든 사람: 선빈 선생님
 *
 * 설치 방법
 *  1) 새 구글 시트를 만들고  확장 프로그램 → Apps Script 를 눌러요.
 *  2) 편집기의 코드를 모두 지우고 이 파일 내용을 붙여 넣은 뒤 저장(Ctrl+S)해요.
 *  3) 배포 → 새 배포 → 유형: 웹 앱
 *       - 다음 사용자 인증 정보로 실행: 나
 *       - 액세스 권한이 있는 사용자: 모든 사용자
 *     배포를 누르고 권한을 허용한 뒤, 나온 "웹 앱 URL"(…/exec)을 복사해요.
 *  4) 사이트의 「내 스프레드시트에 연결」에 그 주소를 붙여 넣고 [저장]을 눌러요.
 *
 * 코드를 고친 뒤에는  배포 → 배포 관리 → ✏ 수정 → 버전: 새 버전 → 배포  를 해야
 * 주소가 그대로 유지돼요. ("새 배포"를 하면 주소가 바뀌어요.)
 */

var VERSION = 4;
var BOARDS_SHEET = '반 페이지';
var MARKS_SHEET = '확인';
var SYNC_SHEET = '연동';           // 확인용 연동: 선생님 기기에서 잠가서(암호화) 올린 양식 목록
var FORMS_SHEET = '양식';
var CHUNK = 45000;          // 셀 하나에 넣을 최대 글자 수 (구글 시트 한도 50,000)
var MAX_CHUNKS = 40;
var PHOTO_COLS = 8;         // 사진 칸 하나(여러 장)를 셀 8칸에 나눠 저장해요 (최대 약 36만 글자)

/* ---------- 입구 ---------- */

function doGet(e) {
  var p = (e && e.parameter) || {};
  try {
    if (p.a === 'form') return out_(getForm_(p.id));
    if (p.a === 'board') return out_(getBoard_(p.id));
    if (p.a === 'sync') return out_(getSync_(p.id));
    return out_({ ok: true, app: 'sunbin-forms', version: VERSION });
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var res;
    switch (req.a) {
      case 'ping':     res = { ok: true, app: 'sunbin-forms', version: VERSION }; break;
      case 'putForm':  res = putForm_(req); break;
      case 'submit':   res = submit_(req); break;
      case 'list':     res = list_(req); break;
      case 'close':    res = setClosed_(req); break;
      case 'purge':    res = purge_(req); break;
      case 'putBoard': res = putBoard_(req); break;
      case 'mark':     res = mark_(req); break;
      case 'putSync':  res = putSync_(req); break;
      case 'delSync':  res = delSync_(req); break;
      default:         res = { ok: false, error: '모르는 요청이에요: ' + req.a };
    }
    return out_(res);
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ---------- 양식 보관 ---------- */

function formsSheet_() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(FORMS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(FORMS_SHEET);
    var head = ['id', '제목', '만든 때', '고친 때', 'key', '마감', '마감일', '제출 시트'];
    for (var i = 1; i <= MAX_CHUNKS; i++) head.push('json' + i);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function findFormRow_(sh, id) {
  var n = sh.getLastRow();
  if (n < 2) return -1;
  var ids = sh.getRange(2, 1, n - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}

function hash_(s) {
  var d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s), Utilities.Charset.UTF_8);
  return d.map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}

function now_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Seoul', "yyyy-MM-dd HH:mm:ss");
}

function checkKey_(row, key) {
  var sh = formsSheet_();
  var stored = sh.getRange(row, 5).getValue();
  if (!key || hash_(key) !== stored) throw new Error('관리 열쇠가 맞지 않아요. 관리 링크로 열어 주세요.');
}

function putForm_(req) {
  var f = req.form;
  if (!f || !f.id) throw new Error('양식 내용이 없어요.');
  var sh = formsSheet_();
  var row = findFormRow_(sh, f.id);
  var json = JSON.stringify(f);
  var chunks = [];
  for (var i = 0; i < json.length; i += CHUNK) chunks.push(json.slice(i, i + CHUNK));
  if (chunks.length > MAX_CHUNKS) throw new Error('양식이 너무 커요.');
  while (chunks.length < MAX_CHUNKS) chunks.push('');

  var subName;
  if (row < 0) {
    row = Math.max(sh.getLastRow() + 1, 2);
    subName = uniqueSheetName_(safeName_(f.title || '양식'));
    sh.getRange(row, 1, 1, 8).setValues([[f.id, f.title || '', now_(), now_(), hash_(req.key), '', f.due || '', subName]]);
  } else {
    checkKey_(row, req.key);
    subName = sh.getRange(row, 8).getValue();
    sh.getRange(row, 2).setValue(f.title || '');
    sh.getRange(row, 4).setValue(now_());
    sh.getRange(row, 7).setValue(f.due || '');
  }
  sh.getRange(row, 9, 1, MAX_CHUNKS).setValues([chunks]);
  ensureSubSheet_(subName, f);
  return { ok: true, id: f.id, sheet: subName, version: VERSION };
}

function getForm_(id) {
  var sh = formsSheet_();
  var row = findFormRow_(sh, id);
  if (row < 0) return { ok: false, error: '양식을 찾지 못했어요. 링크가 맞는지 확인해 주세요.' };
  var meta = sh.getRange(row, 1, 1, 8 + MAX_CHUNKS).getValues()[0];
  var json = meta.slice(8).join('');
  var f = JSON.parse(json);
  f.closed = !!meta[5];
  return { ok: true, form: f };
}

function safeName_(s) {
  return String(s).replace(/[\[\]\*\?\/\\:]/g, ' ').trim().slice(0, 80) || '양식';
}

function uniqueSheetName_(base) {
  var ss = SpreadsheetApp.getActive();
  var name = '제출 · ' + base, i = 2;
  while (ss.getSheetByName(name)) name = '제출 · ' + base + ' (' + (i++) + ')';
  return name;
}

/* ---------- 제출 시트 (사람이 읽는 표) ---------- */

function headerFor_(f) {
  var head = ['제출 번호', '이름', '처음 낸 때', '마지막 낸 때'];
  var data = [], sigs = [], photos = [];
  var list = Array.isArray(f.fields) ? f.fields
    : (f.order || Object.keys(f.fields || {})).map(function (id) { return f.fields[id]; }).filter(function (x) { return x; });
  list.forEach(function (fd) {
    if (fd.type === 'sign') sigs.push(fd); else if (fd.type === 'photo') photos.push(fd); else data.push(fd);
  });
  data.forEach(function (fd) { head.push(fd.label); });
  head.push('원본(앱용)');
  sigs.forEach(function (fd) { head.push('서명 그림: ' + fd.label); });
  photos.forEach(function (fd) { for (var c = 0; c < PHOTO_COLS; c++) head.push(photoHead_(fd, c)); });
  return { head: head, data: data, sigs: sigs, photos: photos };
}

function photoHead_(fd, c) {
  return '사진: ' + fd.label + (c ? ' (' + (c + 1) + ')' : '');
}

function buildRow_(H, sid, name, first, last, values, sig) {
  var row = [sid, name || '', first, last];
  H.data.forEach(function (fd) { row.push(fmtVal_(fd, values[fd.id])); });
  row.push(JSON.stringify(values || {}));
  H.sigs.forEach(function (fd) {
    var s = (sig || {})[fd.id] || '';
    row.push(s.length > 49000 ? '(서명 그림이 너무 커서 저장하지 못했어요)' : s);
  });
  H.photos.forEach(function (fd) {
    var s = String((sig || {})[fd.id] || '');
    if (s.length > CHUNK * PHOTO_COLS) s = '(사진이 너무 커서 저장하지 못했어요)';
    for (var c = 0; c < PHOTO_COLS; c++) row.push(s.slice(c * CHUNK, (c + 1) * CHUNK));
  });
  return row;
}

function ensureSubSheet_(name, f) {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(name);
  var H = headerFor_(f), head = H.head;
  if (!sh) { sh = ss.insertSheet(name); sh.setFrozenRows(1); }
  var oldW = sh.getLastColumn();
  var oldHead = oldW ? sh.getRange(1, 1, 1, oldW).getValues()[0] : [];
  var w = Math.max(head.length, oldW);
  var changed = oldHead.slice(0, head.length).join('\u0001') !== head.join('\u0001') || oldW > head.length;
  // 칸이 바뀌었으면 이미 모인 줄을 새 칸에 맞춰 다시 써요
  if (changed && sh.getLastRow() >= 2) {
    var jcol = oldHead.indexOf('원본(앱용)');
    var byLabel = {};
    H.sigs.forEach(function (fd) { byLabel['서명 그림: ' + fd.label] = fd.id; });
    var rows = sh.getRange(2, 1, sh.getLastRow() - 1, oldW).getValues().map(function (r) {
      var values = {}; try { values = JSON.parse(r[jcol] || '{}'); } catch (x) {}
      var sig = {};
      oldHead.forEach(function (hd, k) { if (byLabel[hd] && r[k]) sig[byLabel[hd]] = r[k]; });
      H.photos.forEach(function (fd) {
        var parts = '';
        for (var c = 0; c < PHOTO_COLS; c++) { var k = oldHead.indexOf(photoHead_(fd, c)); if (k >= 0) parts += String(r[k] || ''); }
        if (parts) sig[fd.id] = parts;
      });
      var nr = buildRow_(H, r[0], r[1], r[2], r[3], values, sig);
      while (nr.length < w) nr.push('');
      return nr;
    });
    sh.getRange(2, 1, rows.length, w).setNumberFormat('@').setValues(rows);
  }
  var hr = head.slice(); while (hr.length < w) hr.push('');
  sh.getRange(1, 1, 1, w).setValues([hr]).setFontWeight('bold').setBackground('#FBE3EB');
  return sh;
}

function subSheetOf_(id) {
  var sh = formsSheet_();
  var row = findFormRow_(sh, id);
  if (row < 0) throw new Error('양식을 찾지 못했어요.');
  var meta = sh.getRange(row, 1, 1, 8 + MAX_CHUNKS).getValues()[0];
  var f = JSON.parse(meta.slice(8).join(''));
  return { row: row, closed: !!meta[5], due: meta[6], name: meta[7], form: f };
}

function fmtVal_(fd, v) {
  if (v === undefined || v === null || v === '') return '';
  if (fd.type === 'check') return v ? '☑' : '';
  return String(v);
}

function submit_(req) {
  var info = subSheetOf_(req.form);
  if (info.closed) return { ok: false, closed: true, error: '마감된 양식이에요.' };
  var f = info.form;
  var sh = ensureSubSheet_(info.name, f);
  var H = headerFor_(f);
  var values = req.values || {}, sig = req.sig || {};

  var n = sh.getLastRow(), found = -1, first = now_();
  if (n >= 2) {
    var sids = sh.getRange(2, 1, n - 1, 1).getValues();
    for (var i = 0; i < sids.length; i++) if (String(sids[i][0]) === String(req.sid)) { found = i + 2; break; }
  }
  if (found > 0) first = sh.getRange(found, 3).getValue();

  var row = buildRow_(H, req.sid, req.name, first, now_(), values, sig);

  var target = found > 0 ? found : Math.max(sh.getLastRow() + 1, 2);
  sh.getRange(target, 1, 1, row.length).setNumberFormat('@').setValues([row]);
  return { ok: true, at: row[3], again: found > 0 };
}

function list_(req) {
  var info = subSheetOf_(req.form);
  checkKey_(info.row, req.key);
  var f = info.form;
  var sh = SpreadsheetApp.getActive().getSheetByName(info.name);
  var H = headerFor_(f);
  var items = [];
  if (sh && sh.getLastRow() >= 2) {
    var w = H.head.length;
    var data = sh.getRange(2, 1, sh.getLastRow() - 1, w).getValues();
    var vcol = 4 + H.data.length;
    data.forEach(function (r) {
      if (!r[0]) return;
      var values = {};
      try { values = JSON.parse(r[vcol] || '{}'); } catch (x) {}
      var sig = {};
      H.sigs.forEach(function (fd, k) { if (r[vcol + 1 + k]) sig[fd.id] = r[vcol + 1 + k]; });
      var pcol = vcol + 1 + H.sigs.length;
      H.photos.forEach(function (fd, k) {
        var ph = '';
        for (var c = 0; c < PHOTO_COLS; c++) ph += String(r[pcol + k * PHOTO_COLS + c] || '');
        if (ph) sig[fd.id] = ph;
      });
      items.push({ sid: r[0], name: r[1], at: String(r[2]), updated: String(r[3]), values: values, sig: sig });
    });
  }
  return { ok: true, closed: info.closed, items: items, sheet: info.name, marks: marksOf_(req.form) };
}

function setClosed_(req) {
  var info = subSheetOf_(req.form);
  checkKey_(info.row, req.key);
  formsSheet_().getRange(info.row, 6).setValue(req.closed ? now_() : '');
  return { ok: true, closed: !!req.closed };
}

function purge_(req) {
  var info = subSheetOf_(req.form);
  checkKey_(info.row, req.key);
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(info.name);
  if (sh) ss.deleteSheet(sh);
  formsSheet_().deleteRow(info.row);
  var mk = ss.getSheetByName(MARKS_SHEET);
  if (mk && mk.getLastRow() >= 2) {
    var d = mk.getRange(2, 1, mk.getLastRow() - 1, 1).getValues();
    for (var i = d.length - 1; i >= 0; i--) if (String(d[i][0]) === String(req.form)) mk.deleteRow(i + 2);
  }
  return { ok: true };
}

/* ---------- 우리반 페이지 ---------- */

function boardsSheet_() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(BOARDS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(BOARDS_SHEET);
    sh.getRange(1, 1, 1, 6).setValues([['id', '이름', '만든 때', '고친 때', 'key', 'json']]).setFontWeight('bold').setBackground('#FBE3EB');
    sh.setFrozenRows(1);
  }
  return sh;
}

function putBoard_(req) {
  var b = req.board;
  if (!b || !b.id) throw new Error('반 페이지 내용이 없어요.');
  var sh = boardsSheet_();
  var n = sh.getLastRow(), row = -1;
  if (n >= 2) {
    var ids = sh.getRange(2, 1, n - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(b.id)) { row = i + 2; break; }
  }
  var json = JSON.stringify(b);
  if (json.length > 49000) throw new Error('반 페이지에 올린 양식이 너무 많아요.');
  if (row < 0) {
    row = Math.max(sh.getLastRow() + 1, 2);
    sh.getRange(row, 1, 1, 6).setValues([[b.id, b.title || '', now_(), now_(), hash_(req.key), json]]);
  } else {
    if (!req.key || hash_(req.key) !== sh.getRange(row, 5).getValue()) throw new Error('관리 열쇠가 맞지 않아요.');
    sh.getRange(row, 2).setValue(b.title || '');
    sh.getRange(row, 4).setValue(now_());
    sh.getRange(row, 6).setValue(json);
  }
  return { ok: true, id: b.id };
}

function getBoard_(id) {
  var sh = boardsSheet_();
  var n = sh.getLastRow();
  if (n < 2) return { ok: false, error: '반 페이지를 찾지 못했어요.' };
  var data = sh.getRange(2, 1, n - 1, 6).getValues();
  var b = null;
  for (var i = 0; i < data.length; i++) if (String(data[i][0]) === String(id)) { b = JSON.parse(data[i][5] || '{}'); break; }
  if (!b) return { ok: false, error: '반 페이지를 찾지 못했어요. 링크를 확인해 주세요.' };
  // 양식마다 지금 상태(마감·마감일·제목)를 붙여 줘요. 서버에서 지운 양식은 빼요.
  var fs = formsSheet_(), fn = fs.getLastRow(), meta = {};
  if (fn >= 2) fs.getRange(2, 1, fn - 1, 7).getValues().forEach(function (r) { meta[String(r[0])] = { title: r[1], closed: !!r[5], due: r[6] ? String(r[6]) : '' }; });
  b.items = (b.items || []).filter(function (it) { return meta[it.id]; }).map(function (it) {
    var m = meta[it.id];
    return { id: it.id, title: m.title || it.title, desc: it.desc || '', due: it.due || m.due, closed: m.closed };
  });
  return { ok: true, board: b };
}

/* ---------- 취합표 확인 표시 ---------- */

function marksSheet_() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(MARKS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(MARKS_SHEET);
    sh.getRange(1, 1, 1, 4).setValues([['양식', '제출 번호', '확인', '확인한 때']]).setFontWeight('bold').setBackground('#FBE3EB');
    sh.setFrozenRows(1);
  }
  return sh;
}

function marksOf_(formId) {
  var sh = SpreadsheetApp.getActive().getSheetByName(MARKS_SHEET);
  var out = {};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().forEach(function (r) {
    if (String(r[0]) === String(formId) && r[2]) out[String(r[1])] = String(r[3]);
  });
  return out;
}

function mark_(req) {
  var info = subSheetOf_(req.form);
  checkKey_(info.row, req.key);
  var sh = marksSheet_();
  var n = sh.getLastRow(), row = -1;
  if (n >= 2) {
    var d = sh.getRange(2, 1, n - 1, 2).getValues();
    for (var i = 0; i < d.length; i++) if (String(d[i][0]) === String(req.form) && String(d[i][1]) === String(req.sid)) { row = i + 2; break; }
  }
  var at = req.on ? now_() : '';
  if (row < 0) { if (!req.on) return { ok: true }; row = Math.max(n + 1, 2); }
  sh.getRange(row, 1, 1, 4).setNumberFormat('@').setValues([[req.form, req.sid, req.on ? '✔' : '', at]]);
  return { ok: true, on: !!req.on, at: at };
}

/* ---------- 확인용 연동 ----------
 * 선생님 기기가 양식 목록과 관리 열쇠를 「연동 비밀번호」로 잠가서(암호화) 올려요.
 * 여기에는 잠긴 글자만 저장돼요. 비밀번호를 모르면 아무도 풀 수 없어요.
 * 쓰기 열쇠(wk)가 맞아야만 고치거나 지울 수 있어요. */
var SYNC_COLS = 8;

function syncSheet_() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(SYNC_SHEET);
  if (!sh) {
    sh = ss.insertSheet(SYNC_SHEET);
    var head = ['연동 번호', '쓰기 열쇠(암호화)', '고친 때'];
    for (var c = 0; c < SYNC_COLS; c++) head.push('잠긴 내용 ' + (c + 1));
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#FBE3EB');
    sh.setFrozenRows(1);
  }
  return sh;
}

function syncRow_(sh, id) {
  var n = sh.getLastRow();
  if (n < 2) return -1;
  var ids = sh.getRange(2, 1, n - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}

function putSync_(req) {
  if (!req.id || !req.wk) throw new Error('연동 정보가 없어요.');
  var data = String(req.data || '');
  if (data.length > CHUNK * SYNC_COLS) throw new Error('연동할 내용이 너무 커요.');
  var sh = syncSheet_(), row = syncRow_(sh, req.id);
  if (row < 0) row = Math.max(sh.getLastRow() + 1, 2);
  else if (hash_(req.wk) !== String(sh.getRange(row, 2).getValue())) throw new Error('연동 쓰기 열쇠가 맞지 않아요.');
  var vals = [String(req.id), hash_(req.wk), now_()];
  for (var c = 0; c < SYNC_COLS; c++) vals.push(data.slice(c * CHUNK, (c + 1) * CHUNK));
  sh.getRange(row, 1, 1, vals.length).setNumberFormat('@').setValues([vals]);
  return { ok: true, at: vals[2] };
}

function getSync_(id) {
  var sh = syncSheet_(), row = syncRow_(sh, id);
  if (row < 0) return { ok: false, error: '연동 정보를 찾지 못했어요. 학교 컴퓨터에서 연동을 다시 켜 주세요.' };
  var r = sh.getRange(row, 1, 1, 3 + SYNC_COLS).getValues()[0];
  return { ok: true, at: String(r[2]), data: r.slice(3).join('') };
}

function delSync_(req) {
  var sh = syncSheet_(), row = syncRow_(sh, req.id);
  if (row < 0) return { ok: true };
  if (!req.wk || hash_(req.wk) !== String(sh.getRange(row, 2).getValue())) throw new Error('연동 쓰기 열쇠가 맞지 않아요.');
  sh.deleteRow(row);
  return { ok: true };
}
