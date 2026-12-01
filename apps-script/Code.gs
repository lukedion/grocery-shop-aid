// Shared-list backend. Bind to the "Grocery Shop Aid - Shared List" spreadsheet
// (Extensions > Apps Script), then Deploy > New deployment > Web app:
//   Execute as: Me   |   Who has access: Anyone
// Sheet "Stores" (auto-created): order | id | store JSON | updated  -- holds stores, aisles, colors
// Sheet "Items" columns: store | aisle | item | status ("needed"/"done"/"") | custom ("1"/"") | updated | qty | unit | detail
const SHEET = 'Items';

function sheet_() { return SpreadsheetApp.getActive().getSheetByName(SHEET); }
function storesSheet_() {
  const ss = SpreadsheetApp.getActive();
  return ss.getSheetByName('Stores') || ss.insertSheet('Stores');
}

function doGet() {
  const rows = sheet_().getDataRange().getValues().slice(1)
    .filter(r => r[0] !== '')
    .map(r => [String(r[0]), String(r[1]), String(r[2]), String(r[3]), String(r[4]), String(r[6]), String(r[7]), String(r[8])]);
  const sr = storesSheet_().getDataRange().getValues().filter(r => r[1] !== '');
  const stores = sr.length ? sr.map(r => JSON.parse(r[2])) : null;
  const storesAt = sr.length ? (sr[0][3] instanceof Date ? sr[0][3].toISOString() : String(sr[0][3])) : '';
  return json_({ rows: rows, stores: stores, storesAt: storesAt });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const m = JSON.parse(e.postData.contents);
    const sh = sheet_();
    const data = sh.getDataRange().getValues();
    const find = (store, aisle, item) => {
      for (let i = 1; i < data.length; i++)
        if (data[i][0] === store && data[i][1] === aisle && data[i][2] === item) return i + 1;
      return -1;
    };
    const now = new Date().toISOString();
    if (m.op === 'set') {            // status: needed | done | '' ; custom: true/false/undefined; qty/unit/detail optional
      const r = find(m.store, m.aisle, m.item);
      const pick = (v, old, d) => v === undefined ? (old === undefined ? d : old) : v;
      if (r < 0) {
        if (m.status || m.custom) sh.appendRow([m.store, m.aisle, m.item, m.status || '', m.custom ? '1' : '', now,
          pick(m.qty, undefined, 1), pick(m.unit, undefined, ''), pick(m.detail, undefined, '')]);
      } else {
        const old = data[r - 1];
        const custom = m.custom === undefined ? String(old[4]) : (m.custom ? '1' : '');
        if (!m.status && !custom) sh.deleteRow(r);
        else sh.getRange(r, 4, 1, 6).setValues([[m.status || '', custom, now,
          pick(m.qty, old[6], 1), pick(m.unit, old[7], ''), pick(m.detail, old[8], '')]]);
      }
    } else if (m.op === 'setStores') {   // replace all stores: m.stores (array), m.at (ISO time)
      const ss = storesSheet_();
      ss.clearContents();
      if (m.stores.length) ss.getRange(1, 1, m.stores.length, 4)
        .setValues(m.stores.map((st, i) => [i, st.id, JSON.stringify(st), m.at]));
    } else if (m.op === 'replaceAll') {  // replace every Items row: m.rows = [store, aisle, item, status, custom, qty, unit, detail]
      const now2 = new Date().toISOString();
      if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(9, sh.getLastColumn())).clearContent();
      if (m.rows.length) sh.getRange(2, 1, m.rows.length, 9)
        .setValues(m.rows.map(r => [r[0], r[1], r[2], r[3], r[4], now2, r[5], r[6], r[7]]));
    } else if (m.op === 'removeCustom') {
      const r = find(m.store, m.aisle, m.item);
      if (r > 0) sh.deleteRow(r);
    } else if (m.op === 'clear') {   // clear the list for one store, keep custom items
      for (let i = data.length - 1; i >= 1; i--) {
        if (data[i][0] !== m.store) continue;
        if (data[i][4] === '1' || data[i][4] === 1) sh.getRange(i + 1, 4).setValue('');
        else sh.deleteRow(i + 1);
      }
    }
    return json_({ ok: true });
  } finally { lock.releaseLock(); }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
