/**
 * Sunday's Coffee & Tea - order list backend on Google Sheets.
 *
 * Setup (once):
 * 1. Open the Google Sheet, then Extensions > Apps Script.
 * 2. Replace everything in Code.gs with this file and press Save.
 * 3. Deploy > New deployment > type "Web app".
 *    Execute as: Me. Who has access: Anyone. Then Deploy and allow access.
 *    (Later edits: Deploy > Manage deployments > edit > Version: New version, so the URL stays the same.)
 * 4. Copy the Web app URL (ends with /exec) into SHEET_API_URL in index.html.
 *
 * "Orders" tab  = today's round (what the website shows; cleared by the reset button with the PIN).
 *                 Sweet Combo rows are a pre-order list: the reset button keeps them.
 * "บันทึกการขาย" = permanent sales log. Every cup ordered on the website is also written there
 *                 (columns A-H; price/cost/profit come from the sheet's own formulas), so the
 *                 daily summary and analysis tabs update automatically. Reset does NOT touch it.
 */
const SHEET_NAME = 'Orders';
const RESET_PIN = '888'; // must match RESET_PIN in index.html
const HEADERS = ['id', 'createdAt', 'เวลา', 'ชื่อลูกค้า', 'เมนู', 'รายละเอียด', 'ราคา', 'แถวบันทึกการขาย', 'การจ่ายเงิน'];
// column I "การจ่ายเงิน": รอโอน (saw the QR, not confirmed yet) / จ่ายแล้ว / รอขุนทอง (pays later).
// Shown only here in the Sheet (not on the website or in LINE); the shop can change it with the dropdown.
const PAY_COL = 9;
const PAY_STATUS = ['รอโอน', 'จ่ายแล้ว', 'รอขุนทอง'];
const TZ = 'Asia/Bangkok';

// ---- sales log ("บันทึกการขาย") ----
const SALES_SHEET = 'บันทึกการขาย';
const SALES_FIRST_ROW = 7;      // first data row (row 6 = headers)
const SALES_CHANNEL = 'สั่งใน LINE';
const SALES_TEMPLATE_ROW = 60;  // a row that has the formulas (I:N) and dropdowns to copy onto new rows
// website menu id -> menu name used in 'คำนวณต้นทุน'!P4:P17
const SALES_MENU = {
  americano: 'Americano', esyen: 'ES-YEN', latte: 'Latte',
  americano_orange: 'Americano ส้ม', americano_coconut: 'Americano Coconut',
  matcha: 'Matcha', matcha_latte: 'Matcha Latte', matcha_coconut: 'Matcha Coconut',
  green_tea: 'Green Tea ชาเขียว', thai_tea: 'Thai Tea ชาไทย', apple_tea: 'Apple Tea ชาแอปเปิ้ล',
  peach_tea: 'Peach Tea ชาพีช', cream_soda: 'Cream Soda', coco: 'CoCo'
};
// the sales log has no 25% option: it is logged as หวานน้อย (50%) with "หวาน 25%" noted in column C (same as before)
const SALES_SWEET = { 'หวาน 100%': 'หวานปกติ (100%)', 'หวาน 50%': 'หวานน้อย (50%)', 'หวาน 25%': 'หวานน้อย (50%)', 'หวาน 0%': 'ไม่หวาน (0%)' };

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
  }
  if (sh.getRange(1, HEADERS.length).getValue() !== HEADERS[HEADERS.length - 1]) {
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    sh.getRange(2, PAY_COL, sh.getMaxRows() - 1, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(PAY_STATUS, true).setAllowInvalid(true).build());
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
      price: Number(r[6]) || 0,
      pay: String(r[8] || '')
    }));
}

function isCombo_(menuName) {
  return /^\s*Sweet\s+Combo\b/i.test(String(menuName || ''));
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function clean_(v, max) {
  return String(v == null ? '' : v).replace(/[\r\n\t]+/g, ' ').trim().slice(0, max);
}

/** First empty row of the sales log (column D = menu), starting at SALES_FIRST_ROW. */
function salesNextRow_(sales) {
  const last = Math.max(sales.getLastRow(), SALES_FIRST_ROW);
  const menus = sales.getRange(SALES_FIRST_ROW, 4, last - SALES_FIRST_ROW + 1, 1).getValues();
  let lastFilled = SALES_FIRST_ROW - 1;
  for (let i = 0; i < menus.length; i++) if (menus[i][0] !== '') lastFilled = SALES_FIRST_ROW + i;
  return lastFilled + 1;
}

/** Writes one cup to the sales log and returns its row number (0 if the log or menu is missing). */
function addSale_(sales, rec, queueNo, dateStr) {
  const menu = SALES_MENU[rec.menuId];
  if (!sales || !menu) return 0;
  const row = salesNextRow_(sales);
  if (row > sales.getMaxRows()) sales.insertRowsAfter(sales.getMaxRows(), 50);
  // make sure the new row has the dropdowns and the price/cost/profit formulas
  if (!sales.getRange(row, 10).getFormula()) {
    const tpl = sales.getRange(SALES_TEMPLATE_ROW, 1, 1, 14);
    const dest = sales.getRange(row, 1, 1, 14);
    tpl.copyTo(dest, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    tpl.copyTo(dest, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
    sales.getRange(SALES_TEMPLATE_ROW, 9, 1, 6).copyTo(sales.getRange(row, 9, 1, 6), SpreadsheetApp.CopyPasteType.PASTE_FORMULA, false);
  }
  const name = clean_(rec.customerName, 60);
  sales.getRange(row, 1, 1, 8).setValues([[
    dateStr,
    SALES_CHANNEL,
    queueNo + '. ' + name + (rec.sweetness === 'หวาน 25%' ? ' | หวาน 25%' : ''),
    menu,
    rec.milk ? clean_(rec.milk, 20) : 'ไม่ใส่นม',
    rec.roast ? clean_(rec.roast, 20) : '-',
    SALES_SWEET[rec.sweetness] || 'หวานปกติ (100%)',
    1
  ]]);
  return row;
}

/** Clears a cup from the sales log (keeps the row and its formulas so nothing else shifts). */
function removeSale_(sales, row, customerName) {
  if (!sales || !row || row < SALES_FIRST_ROW) return;
  const c = String(sales.getRange(row, 3).getValue());
  if (c.indexOf(customerName) === -1) return; // row was edited by hand: leave it alone
  sales.getRange(row, 1, 1, 8).clearContent();
}

function doGet() {
  return json_({ ok: true, comboLimit: 10, orders: listOrders_() });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    const sh = sheet_();
    const sales = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SALES_SHEET);

    if (body.action === 'add') {
      const orders = listOrders_();
      const records = (body.records || []).filter(r => !orders.some(o =>
        o.createdAt === Number(r.createdAt) && o.customerName === clean_(r.customerName, 60)
        && isCombo_(o.menuName) === isCombo_(r.menuName)));
      const used = orders.filter(o => isCombo_(o.menuName)).length;
      const requested = records.filter(r => isCombo_(clean_(r.menuName, 60))).length;
      if (requested && Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd') > '2026-12-24')
        return json_({ok:false, error:'COMBO_CLOSED', orders});
      if (requested && used + requested > 10)
        return json_({ok:false, error:'COMBO_FULL', orders});
      let queueNo = orders.length - used;
      const rows = records.map((r, i) => {
        const createdAt = Number(r.createdAt) || Date.now();
        const salesRow = isCombo_(r.menuName) ? 0 : addSale_(sales, r, ++queueNo, Utilities.formatDate(new Date(createdAt), TZ, 'yyyy-MM-dd'));
        return [
          Utilities.getUuid(),
          createdAt,
          Utilities.formatDate(new Date(createdAt), TZ, 'dd/MM/yyyy HH:mm'),
          clean_(r.customerName, 60),
          clean_(r.menuName, 60),
          clean_(r.details, 120),
          Number(r.price) || 0,
          salesRow || '',
          PAY_STATUS.indexOf(r.pay) >= 0 ? r.pay : ''
        ];
      });
      if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, HEADERS.length).setValues(rows);
    } else if (body.action === 'delete') {
      const n = sh.getLastRow() - 1;
      const data = n > 0 ? sh.getRange(2, 1, n, HEADERS.length).getValues() : [];
      for (let i = data.length - 1; i >= 0; i--) {
        if (String(data[i][0]) === String(body.id)) {
          removeSale_(sales, Number(data[i][7]), String(data[i][3]));
          sh.deleteRow(i + 2);
        }
      }
    } else if (body.action === 'pay') {
      // set the payment status of the given cups (matched by createdAt + customer name)
      if (PAY_STATUS.indexOf(body.pay) < 0) return json_({ ok: false, error: 'bad pay status' });
      const keys = (body.keys || []);
      const n = sh.getLastRow() - 1;
      const data = n > 0 ? sh.getRange(2, 1, n, HEADERS.length).getValues() : [];
      for (let i = 0; i < data.length; i++) {
        const hit = keys.some(k => Number(k.createdAt) === Number(data[i][1]) &&
          clean_(k.customerName, 60) === String(data[i][3]).trim());
        if (hit) sh.getRange(i + 2, PAY_COL).setValue(body.pay);
      }
    } else if (body.action === 'reset') {
      if (String(body.pin) !== RESET_PIN) return json_({ ok: false, error: 'wrong pin' });
      const n = sh.getLastRow() - 1;
      const ids = Array.isArray(body.drinkIds) ? new Set(body.drinkIds) : null;
      const rows = n > 0 ? sh.getRange(2, 1, n, HEADERS.length).getValues() : [];
      for (let i = n - 1; i >= 0; i--) {
        if (!isCombo_(rows[i][4]) && (!ids || ids.has(String(rows[i][0])))) sh.deleteRow(i + 2);
      }
    } else {
      return json_({ ok: false, error: 'unknown action' });
    }
    return json_({ ok: true, orders: listOrders_() });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    try { SpreadsheetApp.flush(); } finally { lock.releaseLock(); }
  }
}
