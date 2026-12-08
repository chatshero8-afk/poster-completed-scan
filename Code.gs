const SALES_TAB = 'Sales Record';
const LOG_TAB = 'ScanLog';
const C = {
  ORDER_ID: 4, STATUS: 5, SERVED_BY: 6, SOURCE: 7, FILENAME: 8, BATCH: 9,
  CLIENT_NAME: 10, CLIENT_CONTACT: 11, FRAME: 14, SIZE: 15, BOARD: 16,
  PAY_METHOD: 17, DEPOSIT: 18, TOTAL: 22, REDO: 23
};
const SALES_COLUMN_COUNT = C.REDO + 1;

// The Sales Record spreadsheet (owner, 8 Dec 2026): the script it is attached to, or - for a stand-alone copy of this
// script (new project at script.google.com) - the one whose ID is in Project Settings -> Script Properties as SHEET_ID.
function book_() {
  const own = SpreadsheetApp.getActiveSpreadsheet();
  if (own) return own;
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('SHEET_ID is not set in Script Properties');
  return SpreadsheetApp.openById(id);
}

function doGet(e) {
  const action = e.parameter.action || '';
  let result;
  try {
    if (action === 'lookup') result = fastLookup(e.parameter.orderId);
    else if (action === 'history') result = getHistory(e.parameter.date);
    else if (action === 'ping') result = { ok: true };
    else result = { error: 'Invalid' };
  } catch (error) {
    result = { error: error.message };
  }
  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  let result;
  try {
    const body = JSON.parse(e.postData.contents);
    if (body.action === 'logScan') result = logScan(body.orders);
    else if (body.action === 'updateNotify') result = updateNotify(body.rowIndex, body.status);
    else if (body.action === 'deleteOrder') result = deleteOrder(body.rowIndex);
    else if (body.action === 'photos') result = forwardPhotos(body.orderIds, body.images, body.closeups, body.noPost);
    else result = { error: 'Invalid' };
  } catch (error) {
    result = { error: error.message };
  }
  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

function fastLookup(orderId) {
  if (!orderId) return { error: 'No orderId' };
  const id = String(orderId).trim();
  const cache = CacheService.getScriptCache();
  const cacheKey = 'order_v3_' + id; // v3: carries the posting pick
  const cached = cache.get(cacheKey);
  if (cached) return JSON.parse(cached);

  const ss = book_();
  const sheet = ss.getSheetByName(SALES_TAB);
  if (!sheet) return { found: false, orderId: id, error: 'Tab "' + SALES_TAB + '" not found' };

  const matches = sheet.getRange('E:E').createTextFinder(id).matchEntireCell(true).findAll();
  if (!matches || !matches.length) return { found: false, orderId: id };

  const rowNum = matches[matches.length - 1].getRow();
  const row = sheet.getRange(rowNum, 1, 1, SALES_COLUMN_COUNT).getValues()[0];
  const total = parseRM(row[C.TOTAL]);
  const deposit = parseRM(row[C.DEPOSIT]);
  const paymentMethod = String(row[C.PAY_METHOD] || '').trim();
  const isRedo = isRedoRow(row);

  let isPaid = /fully\s*paid/i.test(paymentMethod);
  let balance = isPaid ? 0 : total - deposit;
  let redo = {
    groupKey: '',
    orderCount: 0,
    originalTotal: 0,
    balance: balance,
    needsManualReview: false,
    reason: ''
  };

  if (isRedo) {
    redo = calculateRedoBalance(sheet, rowNum, row);
    balance = redo.balance;
    isPaid = !redo.needsManualReview && balance <= 0;
  }

  const result = {
    found: true,
    orderId: id,
    clientName: row[C.CLIENT_NAME] || '',
    clientContact: String(row[C.CLIENT_CONTACT] || ''),
    filename: row[C.FILENAME] || '',
    size: row[C.SIZE] || '',
    servedBy: row[C.SERVED_BY] || '',
    source: row[C.SOURCE] || '',
    batch: row[C.BATCH] || '',
    frame: row[C.FRAME] || '',
    board: row[C.BOARD] || '',
    status: row[C.STATUS] || '',
    paymentMethod: paymentMethod,
    deposit: deposit,
    total: total,
    balance: balance,
    isPaid: isPaid,
    isRedo: isRedo,
    redoGroupKey: redo.groupKey,
    redoOrderCount: redo.orderCount,
    redoOriginalTotal: redo.originalTotal,
    needsManualReview: redo.needsManualReview,
    redoReason: redo.reason,
    // Picked for posting by the AMS (owner, 17 Nov 2026): then 3 square close-ups are needed.
    posting: postingPick(id)
  };
  cache.put(cacheKey, JSON.stringify(result), 600);
  return result;
}

function calculateRedoBalance(sheet, redoRowNumber, redoRow) {
  const phone = normalizePhone(redoRow[C.CLIENT_CONTACT]);
  const deposit = parseRM(redoRow[C.DEPOSIT]);

  if (!phone || deposit <= 0) {
    return redoManualReview('Redo is missing a phone number or deposit amount.');
  }

  const rowCountAbove = redoRowNumber - 2;
  const rowsAbove = rowCountAbove > 0
    ? sheet.getRange(2, 1, rowCountAbove, SALES_COLUMN_COUNT).getValues()
    : [];

  const originals = rowsAbove.filter(function(candidate) {
    return !isRedoRow(candidate) &&
      parseRM(candidate[C.TOTAL]) > 0 &&
      normalizePhone(candidate[C.CLIENT_CONTACT]) === phone &&
      sameMoney(parseRM(candidate[C.DEPOSIT]), deposit);
  });

  if (!originals.length) {
    return redoManualReview('No matching original order was found above this redo.');
  }

  const originalTotal = originals.reduce(function(sum, candidate) {
    return sum + parseRM(candidate[C.TOTAL]);
  }, 0);

  return {
    groupKey: phone + '|' + deposit.toFixed(2),
    orderCount: originals.length,
    originalTotal: originalTotal,
    balance: Math.max(0, originalTotal - deposit),
    needsManualReview: false,
    reason: ''
  };
}

function redoManualReview(reason) {
  return {
    groupKey: '',
    orderCount: 0,
    originalTotal: 0,
    balance: 0,
    needsManualReview: true,
    reason: reason
  };
}

function isRedoRow(row) {
  const value = row[C.REDO];
  return value === true || String(value || '').trim().toUpperCase() === 'TRUE';
}

function normalizePhone(value) {
  return String(value || '').replace(/\D/g, '');
}

function sameMoney(a, b) {
  return Math.abs(a - b) < 0.005;
}

function parseRM(value) {
  if (value == null || value === '') return 0;
  if (typeof value === 'number') return value;
  return parseFloat(String(value).replace(/[^0-9.\-]/g, '')) || 0;
}

// Cols: A:ScanTime B:OrderID C:ClientName D:Phone E:Size F:Salesperson G:Source H:Payment I:Balance J:NotifyStatus K:NotifyTime
//       L:Status - the Sales Record Status at the scan (owner, 17 Nov 2026), shown in the AMS beside the order
const LOG_COLS = 12;
function logScan(orders) {
  if (!orders || !orders.length) return { error: 'No orders' };

  const ss = book_();
  let logSheet = ss.getSheetByName(LOG_TAB);
  if (!logSheet) {
    logSheet = ss.insertSheet(LOG_TAB);
    logSheet.appendRow(['Scan Time', 'Order ID', 'Client Name', 'Phone', 'Size', 'Salesperson', 'Source', 'Payment', 'Balance', 'Notify Status', 'Notify Time', 'Status']);
    logSheet.getRange(1, 1, 1, LOG_COLS).setFontWeight('bold').setBackground('#1D9E75').setFontColor('#fff');
    logSheet.setFrozenRows(1);
  }

  const now = new Date();
  const rows = orders.map(function(order) {
    return [
      now,
      order.orderId || '',
      order.clientName || '',
      order.clientContact || '',
      order.size || '',
      order.servedBy || '',
      order.source || '',
      order.isPaid ? 'Paid' : (order.isRedo ? 'Redo group balance' : 'Balance'),
      order.isPaid ? 0 : (order.balance || 0),
      '',
      '',
      liveStatus(order.orderId) || order.status || ''
    ];
  });
  logSheet.getRange(logSheet.getLastRow() + 1, 1, rows.length, LOG_COLS).setValues(rows);
  return { success: true, logged: rows.length };
}

// The Status in Sales Record right now (the lookup is cached for 10 minutes, so it may be older).
function liveStatus(orderId) {
  const id = String(orderId || '').trim();
  if (!id) return '';
  const sheet = book_().getSheetByName(SALES_TAB);
  if (!sheet) return '';
  const found = sheet.getRange('E:E').createTextFinder(id).matchEntireCell(true).findAll();
  if (!found || !found.length) return '';
  return String(sheet.getRange(found[found.length - 1].getRow(), C.STATUS + 1).getValue() || '').trim();
}

function updateNotify(rowIndex, status) {
  if (!rowIndex) return { error: 'No rowIndex' };
  const ss = book_();
  const logSheet = ss.getSheetByName(LOG_TAB);
  if (!logSheet) return { error: 'No ScanLog' };

  const row = parseInt(rowIndex, 10);
  if (row < 2 || row > logSheet.getLastRow()) return { error: 'Invalid row' };

  if (status === 'Notified') {
    logSheet.getRange(row, 10).setValue('Notified');
    logSheet.getRange(row, 11).setValue(new Date());
  } else {
    logSheet.getRange(row, 10).setValue('');
    logSheet.getRange(row, 11).setValue('');
  }
  return { success: true, row: row, status: status || '' };
}

function deleteOrder(rowIndex) {
  if (!rowIndex) return { error: 'No rowIndex' };
  const ss = book_();
  const logSheet = ss.getSheetByName(LOG_TAB);
  if (!logSheet) return { error: 'No ScanLog' };

  const row = parseInt(rowIndex, 10);
  if (row < 2 || row > logSheet.getLastRow()) return { error: 'Invalid row' };
  logSheet.deleteRow(row);
  return { success: true, deleted: row };
}

function getHistory(dateStr) {
  const ss = book_();
  const logSheet = ss.getSheetByName(LOG_TAB);
  if (!logSheet || logSheet.getLastRow() < 2) return { orders: [], total: 0 };

  const data = logSheet.getDataRange().getValues();
  const results = [];
  const date = dateStr ? new Date(dateStr) : new Date();
  const targetDay = Utilities.formatDate(date, 'Asia/Kuala_Lumpur', 'yyyy-MM-dd');

  for (let i = data.length - 1; i >= 1; i--) {
    const scanTime = data[i][0];
    if (scanTime instanceof Date &&
        Utilities.formatDate(scanTime, 'Asia/Kuala_Lumpur', 'yyyy-MM-dd') === targetDay) {
      results.push({
        rowIndex: i + 1,
        scanTime: Utilities.formatDate(scanTime, 'Asia/Kuala_Lumpur', 'hh:mm a'),
        orderId: data[i][1],
        clientName: data[i][2],
        phone: String(data[i][3] || ''),
        size: data[i][4] || '',
        salesperson: data[i][5] || '',
        source: data[i][6] || '',
        paymentStatus: data[i][7] || '',
        balance: data[i][8] || 0,
        notifyStatus: data[i][9] || '',
        notifyTime: data[i][10] instanceof Date
          ? Utilities.formatDate(data[i][10], 'Asia/Kuala_Lumpur', 'hh:mm a')
          : ''
      });
    }
  }
  return { orders: results, total: results.length, date: targetDay };
}

// Photos of a completed order go on to the AMS (Customer Notices tab), which
// sends one to the customer when staff press Send. The AMS key lives in
// Project Settings -> Script Properties as AMS_SCAN_KEY, never in this code.
const AMS_PHOTOS_URL = 'https://ams.6exrf1.easypanel.host/api/scan-photos';

// Whether the AMS picked this order for posting: { picked, compulsory, why }, or null if it cannot be asked.
const AMS_PICKS_URL = 'https://ams.6exrf1.easypanel.host/api/scan-photos/picks';
function postingPick(orderId) {
  const key = PropertiesService.getScriptProperties().getProperty('AMS_SCAN_KEY');
  if (!key) return null;
  try {
    const res = UrlFetchApp.fetch(AMS_PICKS_URL, {
      method: 'post',
      contentType: 'text/plain',
      payload: JSON.stringify({ key: key, orderIds: [String(orderId)] }),
      muteHttpExceptions: true
    });
    const out = JSON.parse(res.getContentText());
    return (out && out.picks && out.picks[String(orderId)]) || null;
  } catch (e) {
    return null;
  }
}

function forwardPhotos(orderIds, images, closeups, noPost) {
  const key = PropertiesService.getScriptProperties().getProperty('AMS_SCAN_KEY');
  if (!key) return { error: 'AMS_SCAN_KEY is not set in Script Properties' };
  if (!orderIds || !orderIds.length || !images || !images.length) return { error: 'No order or photo' };
  const res = UrlFetchApp.fetch(AMS_PHOTOS_URL, {
    method: 'post',
    contentType: 'text/plain',
    payload: JSON.stringify({ key: key, orderIds: orderIds.slice(0, 10), images: images.slice(0, 6), closeups: (closeups || []).slice(0, 6), noPost: noPost === true }),
    muteHttpExceptions: true
  });
  try { return JSON.parse(res.getContentText()); } catch (e) { return { error: "AMS answered " + res.getResponseCode() }; }
}
