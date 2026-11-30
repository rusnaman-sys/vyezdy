/**
 * Выезды — бэкенд на Google Apps Script.
 * Таблица: «Расходы - Выезды» (листы Выезды / Расходы / Переводы / Настройки).
 * Все запросы идут через GET + JSONP (?callback=...), т.к. GitHub Pages → Apps Script режется CORS.
 */

var SHEET_ID = '1Ah-f-DufpZREaQppXtNsK19aceuwO8E2CxZDQq4fTXc';
var TZ = 'Asia/Almaty';

var COLS = {
  'Выезды':   ['id', 'name', 'emoji', 'dateFrom', 'dateTo', 'place', 'members', 'status', 'createdBy', 'createdAt'],
  'Расходы':  ['id', 'tripId', 'title', 'amount', 'category', 'payer', 'splitAmong', 'date', 'addedBy', 'createdAt'],
  'Переводы': ['id', 'tripId', 'from', 'to', 'amount', 'createdAt'],
  'Друзья':   ['id', 'name', 'phone', 'addedBy', 'createdAt']
};

function doGet(e) {
  var p = (e && e.parameter) || {};
  var out;
  try {
    out = handle(p);
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  var json = JSON.stringify(out);
  if (p.callback) {
    var cb = String(p.callback).replace(/[^\w.$]/g, '');
    return ContentService.createTextOutput(cb + '(' + json + ')')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function handle(p) {
  var action = p.action || 'all';
  if (action === 'ping') return { ok: true };

  checkPin(p.pin);

  if (action === 'all') return { ok: true, data: readAll() };

  var data = p.data ? JSON.parse(p.data) : {};
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    switch (action) {
      case 'saveTrip':     upsert('Выезды', data); break;
      case 'deleteTrip':   deleteTrip(data.id); break;
      case 'saveExpense':  upsert('Расходы', data); break;
      case 'deleteExpense': deleteById('Расходы', data.id); break;
      case 'savePayment':  upsert('Переводы', data); break;
      case 'deletePayment': deleteById('Переводы', data.id); break;
      case 'saveFriend':   upsert('Друзья', data); break;
      case 'deleteFriend': deleteById('Друзья', data.id); break;
      default: throw new Error('Неизвестное действие: ' + action);
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return { ok: true, data: readAll() };
}

function checkPin(pin) {
  var sh = ss().getSheetByName('Настройки');
  if (!sh) return;
  var rows = sh.getDataRange().getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]).trim().toUpperCase() === 'PIN') {
      var need = String(rows[i][1]).trim();
      if (need && String(pin || '').trim() !== need) throw new Error('PIN');
    }
  }
}

function ss() { return SpreadsheetApp.openById(SHEET_ID); }

function sheet(name) {
  var sh = ss().getSheetByName(name);
  if (!sh) throw new Error('Нет листа ' + name);
  return sh;
}

function cellOut(v) {
  if (v instanceof Date) {
    var hasTime = v.getHours() || v.getMinutes() || v.getSeconds();
    return Utilities.formatDate(v, TZ, hasTime ? "yyyy-MM-dd'T'HH:mm:ss" : 'yyyy-MM-dd');
  }
  return v;
}

function readSheet(name) {
  var sh = sheet(name);
  var last = sh.getLastRow();
  if (last < 2) return [];
  var keys = COLS[name];
  var values = sh.getRange(2, 1, last - 1, keys.length).getValues();
  var out = [];
  values.forEach(function (r) {
    if (!r[0]) return;
    var o = {};
    keys.forEach(function (k, i) { o[k] = cellOut(r[i]); });
    out.push(o);
  });
  return out;
}

function readAll() {
  return {
    trips: readSheet('Выезды'),
    expenses: readSheet('Расходы'),
    payments: readSheet('Переводы'),
    friends: ss().getSheetByName('Друзья') ? readSheet('Друзья') : []
  };
}

function findRow(sh, id) {
  var last = sh.getLastRow();
  if (last < 2) return -1;
  var ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) return i + 2;
  }
  return -1;
}

function upsert(name, obj) {
  if (!obj || !obj.id) throw new Error('Нет id');
  var sh = sheet(name);
  var keys = COLS[name];
  var row = keys.map(function (k) {
    var v = obj[k];
    if (v === undefined || v === null) return '';
    if (Array.isArray(v)) return v.join(', ');
    return v;
  });
  var r = findRow(sh, obj.id);
  if (r === -1) r = sh.getLastRow() + 1;
  // всё храним как текст, чтобы таблица не «переделывала» id, телефоны и даты; суммы — числом
  var rng = sh.getRange(r, 1, 1, keys.length);
  rng.setNumberFormat('@');
  var ai = keys.indexOf('amount');
  if (ai >= 0) sh.getRange(r, ai + 1).setNumberFormat('#,##0');
  rng.setValues([row]);
}

function deleteById(name, id) {
  var sh = sheet(name);
  var r = findRow(sh, id);
  if (r !== -1) sh.deleteRow(r);
}

function deleteTrip(id) {
  ['Расходы', 'Переводы'].forEach(function (name) {
    var sh = sheet(name);
    var last = sh.getLastRow();
    if (last < 2) return;
    var col = sh.getRange(2, 2, last - 1, 1).getValues();
    for (var i = col.length - 1; i >= 0; i--) {
      if (String(col[i][0]) === String(id)) sh.deleteRow(i + 2);
    }
  });
  deleteById('Выезды', id);
}
