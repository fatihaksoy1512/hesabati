/**
 * حساباتي — مزامنة سجل البيت
 * ---------------------------------------------------------------
 * Web app contract, used by index.html (flush / pull):
 *
 *   POST  {token, action:'upsert'|'delete', id, tx, img?, mime?}
 *         -> {ok:true, link?}        link = receipt image URL
 *   GET   ?token=TOKEN
 *         -> {ok:true, rows:[tx,...]}
 *
 * Script properties (Project Settings > Script properties):
 *   TOKENS = {"<token>":{"sheet":"<spreadsheetId>","folder":"<folderId>","tab":"سجل البيت"}}
 *   LINK_SHARE = "1" to make every saved receipt image viewable by anyone with
 *                its link (needed if a phone other than the owner's must open
 *                the images). Leave unset and images stay private to the owner.
 *
 * Sheet tab columns (سجل البيت):
 *   A المعرّف | B التاريخ | C النوع | D المبلغ | E العملة | F المتجر | G الفئة
 *   H طريقة الدفع | I ملاحظات | J الإيصال | K المصدر | L البنود | M آخر تعديل
 *
 * This project is separate from the personal "حساباتي" sync script and never
 * reads or writes the personal log.
 */

var COLS = 13;
var DEFAULT_TAB = 'سجل البيت';
var HEADER = ['المعرّف', 'التاريخ', 'النوع', 'المبلغ', 'العملة', 'المتجر', 'الفئة',
  'طريقة الدفع', 'ملاحظات', 'الإيصال', 'المصدر', 'البنود', 'آخر تعديل'];

function doGet(e) {
  try {
    var cfg = cfg_(e && e.parameter ? e.parameter.token : '');
    var sh = sheet_(cfg);
    return out_({ ok: true, rows: readRows_(sh) });
  } catch (err) {
    return out_({ ok: false, error: msg_(err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var cfg = cfg_(body.token);
    var sh = sheet_(cfg);
    if (body.action === 'delete') {
      deleteRow_(sh, String(body.id || ''));
      return out_({ ok: true });
    }
    if (body.action !== 'upsert') throw new Error('unknown action');
    var link = body.img ? saveImage_(cfg, body.img, body.mime, body.id) : '';
    var saved = upsert_(sh, body.tx || {}, link);
    return out_({ ok: true, link: saved });
  } catch (err) {
    return out_({ ok: false, error: msg_(err) });
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
}

/* ---------------------------------------------------------------- helpers */

function msg_(err) {
  return String((err && err.message) || err || 'error');
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function cfg_(token) {
  var map = {};
  try { map = JSON.parse(PropertiesService.getScriptProperties().getProperty('TOKENS') || '{}'); } catch (e) {}
  var cfg = map[String(token || '')];
  if (!cfg || !cfg.sheet) throw new Error('bad token');
  return cfg;
}

function sheet_(cfg) {
  var ss = SpreadsheetApp.openById(cfg.sheet);
  var sh = ss.getSheetByName(cfg.tab || DEFAULT_TAB);
  if (!sh) throw new Error('missing tab');
  if (sh.getLastRow() === 0) sh.getRange(1, 1, 1, COLS).setValues([HEADER]);
  return sh;
}

function readRows_(sh) {
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 1, last - 1, COLS).getValues();
  var rows = [];
  for (var i = 0; i < vals.length; i++) {
    if (!vals[i][0]) continue;
    rows.push(toTx_(vals[i]));
  }
  return rows;
}

function toTx_(r) {
  var tx = {
    id: String(r[0]),
    date: dateStr_(r[1]),
    type: String(r[2]) === 'دخل' ? 'i' : 'e',
    amount: Number(r[3]) || 0,
    cur: String(r[4] || 'TRY'),
    merchant: String(r[5] || ''),
    cat: String(r[6] || 'أخرى'),
    pay: String(r[7] || ''),
    notes: String(r[8] || ''),
    link: String(r[9] || '')
  };
  if (r[11]) {
    try { tx.items = JSON.parse(String(r[11])); } catch (e) {}
  }
  if (r[12]) tx.upd = Number(r[12]) || 0;
  return tx;
}

function toRow_(tx, keepLink) {
  return [
    String(tx.id || ''),
    String(tx.date || ''),
    tx.type === 'i' ? 'دخل' : 'مصروف',
    Number(tx.amount) || 0,
    String(tx.cur || 'TRY'),
    String(tx.merchant || ''),
    String(tx.cat || 'أخرى'),
    String(tx.pay || ''),
    String(tx.notes || ''),
    String(tx.link || keepLink || ''),
    String(tx.src || 'تطبيق البيت'),
    (tx.items && tx.items.length) ? JSON.stringify(tx.items) : '',
    Number(tx.upd) || 0
  ];
}

function dateStr_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return String(v || '');
}

function findRow_(sh, id) {
  var last = sh.getLastRow();
  if (last < 2) return 0;
  var ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === id) return i + 2;
  }
  return 0;
}

function upsert_(sh, tx, link) {
  var id = String(tx.id || '');
  if (!id) throw new Error('missing id');
  var row = findRow_(sh, id);
  if (row) {
    var oldLink = String(sh.getRange(row, 10).getValue() || '');
    var vals = toRow_(tx, oldLink);
    if (link) vals[9] = link;
    sh.getRange(row, 1, 1, COLS).setValues([vals]);
    return String(vals[9] || '');
  }
  var fresh = toRow_(tx, '');
  if (link) fresh[9] = link;
  sh.appendRow(fresh);
  return String(fresh[9] || '');
}

function deleteRow_(sh, id) {
  var row = findRow_(sh, id);
  if (row) sh.deleteRow(row);
}

function saveImage_(cfg, b64, mime, id) {
  if (!cfg.folder) return '';
  var blob = Utilities.newBlob(Utilities.base64Decode(b64), mime || 'image/jpeg',
    String(id || 'receipt') + '.jpg');
  var file = DriveApp.getFolderById(cfg.folder).createFile(blob);
  if (PropertiesService.getScriptProperties().getProperty('LINK_SHARE') === '1') {
    try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  }
  return file.getUrl();
}
