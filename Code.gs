// ===== A MODIFIER =====
const SHEET_ID = 'COLLEZ_ICI_ID_DE_LA_FEUILLE';
const SHEET_NAME = '';   // vide = premier onglet
const PIN = '';          // code secret de l'employee, au moins 6 chiffres
// ======================

const STATUS = {
  'حالة الحجز': ['جديد', 'قيد الانتظار', 'ملغى'],
  'التأكيد':    ['غير مؤكد', 'مؤكد'],
  'الدفع':      ['غير مدفوع', 'عربون', 'مدفوع'],
  'العملية':    ['لم تبدأ', 'جارية', 'منتهية'],
  'العودة':     ['—', 'تحتاج موعد متابعة', 'رجعت', 'لم ترجع']
};
const ID_COL = 'ID';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('لوحة الحجوزات')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function checkPin_(pin) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('fails') || 0);
  if (fails >= 10) throw new Error('محاولات كثيرة. انتظري 15 دقيقة.');
  if (PIN.length < 6 || String(pin) !== PIN) {
    cache.put('fails', String(fails + 1), 900);
    throw new Error('الرمز غير صحيح');
  }
}

function sheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  return SHEET_NAME ? ss.getSheetByName(SHEET_NAME) : ss.getSheets()[0];
}

// ajoute les colonnes d'etat et l'ID a droite, sans toucher aux colonnes existantes
function prepare_(sh) {
  const headers = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getDisplayValues()[0];
  Object.keys(STATUS).concat(ID_COL).forEach(function (name) {
    if (headers.indexOf(name) === -1) {
      headers.push(name);
      sh.getRange(1, headers.length).setValue(name);
    }
  });
  const last = sh.getLastRow();
  if (last > 1) {
    const range = sh.getRange(2, headers.indexOf(ID_COL) + 1, last - 1, 1);
    const ids = range.getValues();
    let changed = false;
    ids.forEach(function (r) {
      if (!r[0]) { r[0] = Utilities.getUuid(); changed = true; }
    });
    if (changed) range.setValues(ids);
  }
  return headers;
}

function getData(pin) {
  checkPin_(pin);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_();
    const headers = prepare_(sh);
    const last = sh.getLastRow();
    const values = last > 1 ? sh.getRange(2, 1, last - 1, headers.length).getDisplayValues() : [];
    const rows = values.map(function (v) {
      const row = { id: '', info: [], status: {} };
      headers.forEach(function (h, i) {
        if (h === ID_COL) row.id = v[i];
        else if (STATUS[h]) row.status[h] = v[i] || STATUS[h][0];
        else if (v[i]) row.info.push([h, v[i]]);
      });
      return row;
    }).filter(function (r) { return r.info.length; }).reverse();
    return { options: STATUS, rows: rows };
  } finally {
    lock.releaseLock();
  }
}

function setStatus(pin, id, column, value) {
  checkPin_(pin);
  if (!STATUS[column] || STATUS[column].indexOf(value) === -1) throw new Error('قيمة غير مقبولة');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_();
    const headers = prepare_(sh);
    const ids = sh.getRange(1, headers.indexOf(ID_COL) + 1, sh.getLastRow(), 1).getValues();
    for (let i = 1; i < ids.length; i++) {
      if (ids[i][0] === id) {
        sh.getRange(i + 1, headers.indexOf(column) + 1).setValue(value);
        return true;
      }
    }
    throw new Error('الحجز غير موجود. حدّثي القائمة.');
  } finally {
    lock.releaseLock();
  }
}
