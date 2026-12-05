/**
 * Sunday's Coffee & Tea - order list backend on Google Sheets.
 *
 * Setup (once):
 * 1. Create a Google Sheet, then Extensions > Apps Script.
 * 2. Replace everything in Code.gs with this file and press Save.
 * 3. Deploy > New deployment > type "Web app".
 *    Execute as: Me. Who has access: Anyone. Then Deploy and allow access.
 * 4. Copy the Web app URL (ends with /exec) into SHEET_API_URL in index.html.
 *
 * Each order (one cup) is one row in the "Orders" tab.
 * Deleting rows in the sheet by hand also removes them from the website.
 */
const SHEET_NAME = 'Orders';
const RESET_PIN = '888'; // must match RESET_PIN in index.html
const HEADERS = ['id', 'createdAt', 'เวลา', 'ชื่อลูกค้า', 'เมนู', 'รายละเอียด', 'ราคา'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  }
  return sh;
}

function listOrders_() {
  const sh = sheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, HEADERS.length).getValues()
    .filter(r => r[0] !== '')
    .map(r => ({
      id: String(r[0]),
      createdAt: Number(r[1]) || 0,
      customerName: String(r[3]),
      menuName: String(r[4]),
      details: String(r[5]),
      price: Number(r[6]) || 0
    }));
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function clean_(v, max) {
  return String(v == null ? '' : v).replace(/[\r\n\t]+/g, ' ').trim().slice(0, max);
}

function doGet() {
  return json_({ ok: true, orders: listOrders_() });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    const sh = sheet_();

    if (body.action === 'add') {
      const records = (body.records || []).slice(0, 20);
      const tz = 'Asia/Bangkok';
      const rows = records.map(r => {
        const createdAt = Number(r.createdAt) || Date.now();
        return [
          Utilities.getUuid(),
          createdAt,
          Utilities.formatDate(new Date(createdAt), tz, 'dd/MM/yyyy HH:mm'),
          clean_(r.customerName, 60),
          clean_(r.menuName, 60),
          clean_(r.details, 120),
          Number(r.price) || 0
        ];
      });
      if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, HEADERS.length).setValues(rows);
    } else if (body.action === 'delete') {
      const ids = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues() : [];
      for (let i = ids.length - 1; i >= 0; i--) {
        if (String(ids[i][0]) === String(body.id)) sh.deleteRow(i + 2);
      }
    } else if (body.action === 'reset') {
      if (String(body.pin) !== RESET_PIN) return json_({ ok: false, error: 'wrong pin' });
      if (sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
    } else {
      return json_({ ok: false, error: 'unknown action' });
    }
    return json_({ ok: true, orders: listOrders_() });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
