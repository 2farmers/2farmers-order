// ===============================
// 倆口田訂購系統｜Apps Script 完整版
// 修正版：不使用 appendRow，改成找「訂單編號」最後一列後寫入
// ===============================

const SHEET_PRODUCTS = '商品主檔';
const SHEET_ORDERS = '訂單總表';
const SHEET_ARCHIVE = '已完成訂單';
const SHEET_DETAILS = '出貨明細';
const SHEET_ACCOUNTING = '記帳總表';
const SHEET_SETTINGS = '網站設定';
const DUPLICATE_MINUTES = 10;
const DEFAULT_WEBSITE_SETTINGS = {
  normalShippingFee: 65,
  normalFreeShippingThreshold: 500,
  lowTempShippingFee: 160,
  lowTempFreeShippingThreshold: 1000,
  lowTempDiscountThreshold: 1000,
  lowTempDiscountFee: 80,
  lowTempTieredFreeThreshold: 2000,
  shippingPolicyVersion: 2,
  shippingDays: '週一、週二、週三、週四',
  ctbcBankCode: '822',
  ctbcAccount: '',
  ctbcAccountName: '',
  ctbcBranch: '',
  postBankCode: '700',
  postAccount: '',
  postAccountName: '',
  postBranch: '',
  linePayInfo: '',
  calendarName: '倆口田訂單'
};

// Run once from the Apps Script editor after installing this version.
function setupOrderSystem() {
  const lock = LockService.getScriptLock();
  try {
    if (!lock.tryLock(20000)) throw new Error('系統忙碌，請稍後再試');
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const settingsSheet = getOrCreateSheet_(SHEET_SETTINGS);
    const settingRows = [
      ['設定鍵', '設定值', '說明'],
      ['normalShippingFee', DEFAULT_WEBSITE_SETTINGS.normalShippingFee, '常溫宅配運費'],
      ['normalFreeShippingThreshold', DEFAULT_WEBSITE_SETTINGS.normalFreeShippingThreshold, '常溫免運門檻'],
      ['lowTempShippingFee', DEFAULT_WEBSITE_SETTINGS.lowTempShippingFee, '低溫宅配運費'],
      ['lowTempFreeShippingThreshold', DEFAULT_WEBSITE_SETTINGS.lowTempFreeShippingThreshold, '舊版低溫免運門檻'],
      ['shippingDays', DEFAULT_WEBSITE_SETTINGS.shippingDays, '網站顯示的本週出貨日'],
      ['lowTempDiscountThreshold', DEFAULT_WEBSITE_SETTINGS.lowTempDiscountThreshold, '低溫優惠運費門檻'],
      ['lowTempDiscountFee', DEFAULT_WEBSITE_SETTINGS.lowTempDiscountFee, '低溫滿額優惠運費'],
      ['lowTempTieredFreeThreshold', DEFAULT_WEBSITE_SETTINGS.lowTempTieredFreeThreshold, '新版低溫免運門檻'],
      ['ctbcBankCode', DEFAULT_WEBSITE_SETTINGS.ctbcBankCode, '中國信託銀行代碼'],
      ['ctbcAccount', DEFAULT_WEBSITE_SETTINGS.ctbcAccount, '中國信託收款帳號'],
      ['ctbcAccountName', DEFAULT_WEBSITE_SETTINGS.ctbcAccountName, '中國信託戶名'],
      ['ctbcBranch', DEFAULT_WEBSITE_SETTINGS.ctbcBranch, '中國信託分行'],
      ['postBankCode', DEFAULT_WEBSITE_SETTINGS.postBankCode, '郵局代碼'],
      ['postAccount', DEFAULT_WEBSITE_SETTINGS.postAccount, '郵局收款帳號'],
      ['postAccountName', DEFAULT_WEBSITE_SETTINGS.postAccountName, '郵局戶名'],
      ['postBranch', DEFAULT_WEBSITE_SETTINGS.postBranch, '郵局分支局'],
      ['linePayInfo', DEFAULT_WEBSITE_SETTINGS.linePayInfo, 'LINE Pay／LINE 聯絡資訊'],
      ['calendarName', DEFAULT_WEBSITE_SETTINGS.calendarName, '自動建立訂單行程的 Google Calendar 名稱']
    ];
    if (settingsSheet.getLastRow() === 0 || settingsSheet.getRange(1, 1).getValue() === '') {
      settingsSheet.getRange(1, 1, settingRows.length, settingRows[0].length).setValues(settingRows);
      settingsSheet.setFrozenRows(1);
      settingsSheet.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#d1e6c7');
      settingsSheet.autoResizeColumns(1, 3);
    }

    const orderSheet = getOrCreateSheet_(SHEET_ORDERS);
    ensureHeaders_(orderSheet, ['付款狀態', '匯款末五碼', '確認處理', '付款方式', '收貨日模式', '希望收貨日', '預計出貨日', '行事曆事件ID']);
    configurePaymentColumns_(orderSheet);
    const archiveSheet = getOrCreateSheet_(SHEET_ARCHIVE);
    ensureHeaders_(archiveSheet, getHeaders_(orderSheet));
    configurePaymentColumns_(archiveSheet);
    archiveCompletedOrders_(orderSheet);
    SpreadsheetApp.flush();
    authorizeCalendar();
    ss.toast('訂單系統設定完成，Calendar 已授權');
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function doGet(e) {
  try {
    return jsonOutput_({
      status: 'success',
      products: getProducts_(),
      settings: getWebsiteSettings_()
    });
  } catch (err) {
    return jsonOutput_({
      status: 'error',
      message: err.message
    });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  let writeStarted = false;
  try {
    if (!lock.tryLock(20000)) throw new Error('系統忙碌，請稍後再試');
    const rawPayload = JSON.parse(e && e.postData && e.postData.contents || '{}');
    if (!Array.isArray(rawPayload.items) || !rawPayload.items.length) throw new Error('沒有訂購商品');
    const payload = applyPricingAndTotals_(rawPayload);
    if (!String(payload.receiverName).trim()) throw new Error('請填寫收件人姓名');
    if (!String(payload.receiverPhone).trim()) throw new Error('請填寫電話');
    if (payload.shippingMethod !== '面交' && !String(payload.receiverAddress).trim()) throw new Error('請填寫地址');
    if (isDuplicateOrder_(payload)) {
      return jsonOutput_({ status: 'duplicate', message: '10分鐘內已有相同訂單，請聯絡倆口田確認，勿重複送出' });
    }
    checkStock_(payload.items);
    const orderId = createOrderId_();
    const orderNow = new Date();
    if (payload.receiptDateMode !== '指定日期') {
      payload.estimatedShipDate = calculateNextShippingDate_(orderNow);
    } else {
      payload.estimatedShipDate = '';
    }
    writeStarted = true;
    writeOrder_(orderId, orderNow, payload);
    SpreadsheetApp.flush();

    let calendarStatus = 'skipped';
    let calendarMessage = '';
    try {
      const calendarResult = createCalendarEventForOrder_(orderId, payload);
      calendarStatus = calendarResult.status;
      calendarMessage = calendarResult.message || '';
    } catch (calendarErr) {
      calendarStatus = 'error';
      calendarMessage = calendarErr.message || '行事曆建立失敗';
      console.error('Calendar event error', calendarErr);
    }

    return jsonOutput_({
      status: 'success', orderId,
      calendarStatus, calendarMessage,
      priceType: payload.priceType, partnerName: payload.partnerName || '',
      partnerCode: payload.partnerCode || '', discountRate: payload.discountRate,
      subtotal: payload.subtotal, shipping: payload.shipping, total: payload.total,
      shippingMethod: payload.shippingMethod, estimatedShipDate: payload.estimatedShipDate || '',
      items: payload.items
    });
  } catch (err) {
    return jsonOutput_({
      status: writeStarted ? 'uncertain' : 'error', retrySafe: !writeStarted,
      message: writeStarted ? '訂單寫入結果待確認，請聯絡倆口田，勿重複下單' : err.message
    });
  } finally {
    if (lock.hasLock()) {
      try { SpreadsheetApp.flush(); } finally { lock.releaseLock(); }
    }
  }
}

function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  if (![SHEET_ORDERS, SHEET_ARCHIVE].includes(sheet.getName())) return;
  const headers = getHeaders_(sheet);
  const statusCol = headers.indexOf('狀態') + 1;
  if (!statusCol || e.range.getColumn() > statusCol || e.range.getColumn() + e.range.getNumColumns() <= statusCol) return;
  const lock = LockService.getScriptLock();
  const rowsToArchive = [];
  try {
    if (!lock.tryLock(10000)) throw new Error('系統忙碌，請稍後重新設定訂單狀態');
    for (let row = Math.max(2, e.range.getRow()); row < e.range.getRow() + e.range.getNumRows(); row++) {
      const cell = sheet.getRange(row, statusCol);
      const status = String(cell.getValue() || '').trim();
      if (status === '已確認') {
        try {
          confirmOrder_(sheet, row);
          cell.setNote('');
        } catch (err) {
          cell.setNote('確認未完成：' + err.message + '。排除問題後，再選一次「已確認」可接續處理。');
          cell.setValue(sheet.getName() === SHEET_ARCHIVE ? (e.oldValue || '取消') : '新訂單');
          SpreadsheetApp.getActiveSpreadsheet().toast('訂單第 ' + row + ' 列確認未完成：' + err.message);
          continue;
        }
      }
      if (status === '取消') {
        try {
          cancelOrder_(sheet, row);
          cell.setNote('');
        } catch (err) {
          cell.setNote('取消未完成：' + err.message + '。排除問題後，再選一次「取消」可接續處理。');
          cell.setValue(e.oldValue || '已確認');
          SpreadsheetApp.getActiveSpreadsheet().toast('訂單第 ' + row + ' 列取消未完成：' + err.message);
          continue;
        }
      }
      if (['已確認', '備貨中', '已出貨', '已完成', '取消'].includes(status)) syncOrderStatus_(sheet, row, status);
      if (sheet.getName() === SHEET_ORDERS && ['已完成', '取消'].includes(status)) rowsToArchive.push(row);
    }
    SpreadsheetApp.flush();
    rowsToArchive.sort((a, b) => b - a).forEach(row => archiveOrder_(sheet, row));
  } catch (err) {
    e.range.setNote('處理未完成：' + err.message + '。請重新設定狀態。');
    SpreadsheetApp.getActiveSpreadsheet().toast('狀態同步失敗：' + err.message);
  } finally {
    if (lock.hasLock()) {
      try { SpreadsheetApp.flush(); } finally { lock.releaseLock(); }
    }
  }
}

function configurePaymentColumns_(sheet) {
  ensureHeaders_(sheet, ['付款狀態', '匯款末五碼', '確認處理']);
  const headers = getHeaders_(sheet);
  const paymentCol = headers.indexOf('付款狀態') + 1;
  const bankCol = headers.indexOf('匯款末五碼') + 1;
  const rows = Math.max(1, sheet.getMaxRows() - 1);
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['未付款', '已付款', '退款'], true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, paymentCol, rows, 1).setDataValidation(rule);
  sheet.getRange(2, bankCol, rows, 1).setNumberFormat('@');
  sheet.getRange(1, paymentCol, 1, 2).setFontWeight('bold').setBackground('#d1e6c7');
}

function archiveCompletedOrders_(orderSheet) {
  if (orderSheet.getLastRow() < 2) return;
  const headers = getHeaders_(orderSheet);
  const statusCol = headers.indexOf('狀態');
  if (statusCol < 0) return;
  const rows = orderSheet.getRange(2, 1, orderSheet.getLastRow() - 1, orderSheet.getLastColumn()).getValues();
  rows.map((row, index) => ({ row: index + 2, status: String(row[statusCol] || '').trim() }))
    .filter(item => ['已完成', '取消'].includes(item.status))
    .sort((a, b) => b.row - a.row)
    .forEach(item => archiveOrder_(orderSheet, item.row));
}

function archiveOrder_(orderSheet, rowNumber) {
  const orderId = String(getOrderFromRow_(orderSheet, rowNumber).orderId || '').trim();
  if (!orderId) throw new Error('訂單缺少訂單編號，無法封存');
  const archiveSheet = getOrCreateSheet_(SHEET_ARCHIVE);
  const headers = getHeaders_(orderSheet);
  ensureHeaders_(archiveSheet, headers);
  const archiveHeaders = getHeaders_(archiveSheet);
  if (archiveHeaders.join('\u0001') !== headers.join('\u0001')) throw new Error('已完成訂單的欄位順序不一致，請先檢查');
  const idCol = headers.indexOf('訂單編號') + 1;
  const existing = archiveSheet.getLastRow() < 2 ? -1 : archiveSheet.getRange(2, idCol, archiveSheet.getLastRow() - 1, 1).getValues()
    .findIndex(row => String(row[0] || '').trim() === orderId);
  const targetRow = existing >= 0 ? existing + 2 : findNextRowByColumn_(archiveSheet, idCol);
  orderSheet.getRange(rowNumber, 1, 1, orderSheet.getLastColumn())
    .copyTo(archiveSheet.getRange(targetRow, 1, 1, orderSheet.getLastColumn()));
  SpreadsheetApp.flush();
  orderSheet.deleteRow(rowNumber);
  SpreadsheetApp.flush();
}

// Called while holding the script lock. New orders carry a resumable confirmation journal.
function confirmOrder_(orderSheet, rowNumber) {
  ensureHeaders_(orderSheet, ['確認處理']);
  const order = getOrderFromRow_(orderSheet, rowNumber);
  if (!order.orderId) throw new Error('訂單缺少訂單編號');
  const journalCol = getHeaders_(orderSheet).indexOf('確認處理') + 1;
  const journalCell = orderSheet.getRange(rowNumber, journalCol);
  let journal = readConfirmationJournal_(journalCell.getValue());
  if (journal && journal.cancellation && journal.cancellation.phase === 'done') throw new Error('此訂單已取消並回補庫存，不可再次確認；請建立新訂單');
  if (journal && journal.phase === 'done') return;
  const fingerprint = JSON.stringify([order.items, order.subtotal, order.shipping, order.total, order.receiverName, order.receiverPhone, order.receiverAddress]);
  if (journal && journal.fingerprint !== fingerprint) throw new Error('確認處理中訂單內容已被修改，請先核對原始訂單');

  // Do not interleave inventory changes with an interrupted confirmation.
  const journals = orderSheet.getRange(2, journalCol, Math.max(1, orderSheet.getLastRow() - 1), 1).getValues();
  journals.forEach((row, index) => {
    if (index + 2 === rowNumber || !row[0]) return;
    const other = readConfirmationJournal_(row[0]);
    if (other && other.phase !== 'done') throw new Error('請先完成第 ' + (index + 2) + ' 列的確認處理');
  });
  if (!order.items || !order.items.length) throw new Error('訂單缺少商品JSON');
  const productsMap = buildProductsMap_(getProducts_());
  if (!journal) {
    // Existing legacy rows cannot prove whether stock/accounting was completed.
    if (detailsAlreadyExists_(order.orderId) || accountingAlreadyExists_(order.orderId)) {
      throw new Error('此舊訂單已有明細或記帳，但沒有確認紀錄；請先人工核對，避免重複扣庫存');
    }
    checkStock_(order.items);
    journal = { version: 1, phase: 'prepared', fingerprint, inventory: aggregateItems_(order.items).map(item => {
      const product = productsMap[String(item.id)];
      return { id: product.id, before: product.soldQty, after: product.soldQty + item.qty };
    }) };
    journalCell.setValue(JSON.stringify(journal));
    SpreadsheetApp.flush();
  }
  writeDetails_(order.orderId, order.time || new Date(), order, productsMap);
  writeAccounting_(order.orderId, order.time || new Date(), order, productsMap);
  SpreadsheetApp.flush();
  // Absolute targets make a retry safe even if a previous setValue succeeded but its reply failed.
  applyInventoryJournal_(journal.inventory);
  SpreadsheetApp.flush();
  journal.phase = 'done';
  journalCell.setValue(JSON.stringify(journal));
  SpreadsheetApp.flush();
}

function cancelOrder_(orderSheet, rowNumber) {
  ensureHeaders_(orderSheet, ['確認處理']);
  const order = getOrderFromRow_(orderSheet, rowNumber);
  if (!order.orderId) throw new Error('訂單缺少訂單編號');
  const journalCol = getHeaders_(orderSheet).indexOf('確認處理') + 1;
  const journalCell = orderSheet.getRange(rowNumber, journalCol);
  const journal = readConfirmationJournal_(journalCell.getValue());
  if (!journal) return;
  if (journal.phase !== 'done') throw new Error('請先完成此訂單的確認處理');
  if (journal.cancellation && journal.cancellation.phase === 'done') return;

  if (!journal.cancellation) {
    const currentMap = buildProductsMap_(getProducts_());
    journal.cancellation = {
      phase: 'prepared',
      inventory: aggregateItems_(order.items).map(item => {
        const product = currentMap[String(item.id)];
        if (!product) throw new Error('找不到商品：' + item.id);
        const after = product.soldQty - item.qty;
        if (after < 0) throw new Error('商品 ' + product.name + ' 的已售數量不足以回補，請先核對庫存');
        return { id: product.id, before: product.soldQty, after };
      })
    };
    journalCell.setValue(JSON.stringify(journal));
    SpreadsheetApp.flush();
  }
  applyInventoryJournal_(journal.cancellation.inventory);
  SpreadsheetApp.flush();
  journal.cancellation.phase = 'done';
  journalCell.setValue(JSON.stringify(journal));
  SpreadsheetApp.flush();
}

function readConfirmationJournal_(value) {
  if (!value) return null;
  let journal;
  try { journal = JSON.parse(String(value)); } catch (_) { throw new Error('確認處理紀錄格式錯誤，請勿清空紀錄'); }
  if (journal.version !== 1 || !['prepared', 'done'].includes(journal.phase) || !Array.isArray(journal.inventory)) throw new Error('確認處理紀錄格式錯誤');
  return journal;
}

function aggregateItems_(items) {
  const map = Object.create(null);
  items.forEach(item => {
    const id = String(item.id || '').trim();
    const qty = Number(item.qty);
    if (!id || !Number.isFinite(qty) || qty <= 0) throw new Error('商品數量或商品ID錯誤');
    if (!map[id]) map[id] = { ...item, id, qty: 0 };
    map[id].qty += qty;
    if (!Number.isFinite(map[id].qty)) throw new Error('商品數量過大');
  });
  return Object.keys(map).sort().map(id => map[id]);
}

function applyInventoryJournal_(entries) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PRODUCTS);
  const values = sheet.getDataRange().getValues();
  const headers = values[0].map(value => String(value).trim());
  const idCol = headers.indexOf('id'), soldCol = headers.indexOf('soldQty');
  if (idCol < 0 || soldCol < 0) throw new Error('商品主檔缺少 id 或 soldQty');
  entries.forEach(entry => {
    if (!Number.isFinite(entry.before) || !Number.isFinite(entry.after) || entry.before < 0 || entry.after < 0) throw new Error('庫存處理紀錄格式錯誤');
    const row = values.findIndex((value, index) => index > 0 && String(value[idCol]).trim() === entry.id);
    if (row < 0) throw new Error('找不到商品：' + entry.id);
    const current = toNumber_(values[row][soldCol], 0);
    if (current !== entry.before && current !== entry.after) throw new Error('商品 ' + entry.id + ' 的已售數量已被另外修改，請先核對庫存');
    if (current === entry.before) sheet.getRange(row + 1, soldCol + 1).setValue(entry.after);
  });
}

function accountingAlreadyExists_(orderId) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ACCOUNTING);
  if (!sheet || sheet.getLastRow() < 2) return false;
  const values = sheet.getDataRange().getValues();
  const col = values[0].map(String).indexOf('訂單編號');
  return col >= 0 && values.slice(1).some(row => String(row[col]) === String(orderId));
}

// Confirmation output is updated by stable row key, not appended again on retry.
function writeConfirmationRow_(sheet, orderId, key, rowObject) {
  ensureHeaders_(sheet, ['明細鍵']);
  const headers = getHeaders_(sheet);
  const values = sheet.getDataRange().getValues();
  const idCol = headers.indexOf('訂單編號'), keyCol = headers.indexOf('明細鍵');
  const index = values.findIndex((row, i) => i > 0 && String(row[idCol]) === String(orderId) && String(row[keyCol]) === key);
  const targetRow = index < 0 ? findNextRowByColumn_(sheet, idCol + 1) : index + 1;
  const obj = { ...rowObject, '明細鍵': key };
  const rowValues = headers.map((header, col) => Object.prototype.hasOwnProperty.call(obj, header) ? sheetValue_(obj[header]) : (index < 0 ? '' : values[index][col]));
  sheet.getRange(targetRow, 1, 1, rowValues.length).setValues([rowValues]);
}

// ===============================
// 後端重新計價
// ===============================

function applyPricingAndTotals_(rawPayload) {
  const products = getProducts_();
  const productsMap = buildProductsMap_(products);
  const settings = getWebsiteSettings_();

  const pricedItems = aggregateItems_(rawPayload.items).map(item => {
    const product = productsMap[String(item.id)];
    if (!product) throw new Error(`找不到商品：${item.name || item.id}`);

    const qty = Number(item.qty || 0);
    if (!Number.isFinite(qty) || qty <= 0) {
      throw new Error(`商品數量錯誤：${product.name}`);
    }

    const originalPrice = Number(product.price);
    if (!Number.isFinite(originalPrice) || originalPrice < 0) throw new Error('商品價格設定錯誤：' + product.name);
    const dealPrice = roundPrice_(originalPrice);
    const amount = dealPrice * qty;
    if (!Number.isFinite(amount)) throw new Error('商品金額過大：' + product.name);
    const shippingType = normalizeShippingType_(product.shippingType);

    return {
      id: product.id,
      name: product.name,
      qty,
      unit: product.unit,
      originalPrice,
      price: dealPrice,
      dealPrice,
      amount,
      total: amount,
      shippingType,
      accountCategory: product.accountCategory || '其他收入',
      priceType: '一般售價',
      partnerName: '',
      partnerCode: '',
      discountRate: 1
    };
  });

  const normalSubtotal = pricedItems
    .filter(item => item.shippingType === 'normal')
    .reduce((sum, item) => sum + item.amount, 0);

  const lowTempSubtotal = pricedItems
    .filter(item => item.shippingType === 'chilled' || item.shippingType === 'frozen')
    .reduce((sum, item) => sum + item.amount, 0);

  const hasNormal = pricedItems.some(item => item.shippingType === 'normal');
  const hasLowTemp = pricedItems.some(item => item.shippingType !== 'normal');

  if (hasNormal && hasLowTemp) {
    throw new Error('常溫商品與低溫商品請分開下單。冷藏與冷凍可以合併低溫宅配。');
  }

  let shippingMethod = rawPayload.shippingMethod || rawPayload.deliveryMethod || '宅配';
  let shipping = 0;

  if (hasLowTemp) {
    shippingMethod = '低溫宅配';
    if (Number(settings.shippingPolicyVersion) === 2) {
      shipping = lowTempSubtotal >= settings.lowTempTieredFreeThreshold
        ? 0
        : lowTempSubtotal >= settings.lowTempDiscountThreshold
          ? settings.lowTempDiscountFee
          : settings.lowTempShippingFee;
    } else {
      shipping = lowTempSubtotal >= settings.lowTempFreeShippingThreshold ? 0 : settings.lowTempShippingFee;
    }
  } else if (shippingMethod === '面交') {
    shipping = 0;
  } else {
    shippingMethod = '宅配';
    shipping = normalSubtotal >= settings.normalFreeShippingThreshold ? 0 : settings.normalShippingFee;
  }

  const subtotal = normalSubtotal + lowTempSubtotal;
  const total = subtotal + shipping;

  return {
    ...rawPayload,
    receiverName: rawPayload.receiverName || rawPayload.customerName || '',
    receiverPhone: rawPayload.receiverPhone || rawPayload.phone || '',
    receiverAddress: shippingMethod === '面交' ? '面交自取' : (rawPayload.receiverAddress || rawPayload.customerAddress || ''),
    shippingMethod,
    deliveryMethod: shippingMethod,
    shipping,
    shippingFee: shipping,
    subtotal,
    total,
    grandTotal: total,
    items: pricedItems,
    itemsText: buildItemsText_(pricedItems),
    priceType: '一般售價',
    partnerName: '',
    partnerCode: '',
    discountRate: 1
  };
}

function roundPrice_(value) {
  return Math.round(Number(value || 0));
}

// ===============================
// Google Calendar
// ===============================

function authorizeCalendar() {
  const calendarName = String(getWebsiteSettings_().calendarName || '倆口田訂單').trim() || '倆口田訂單';
  let calendars = CalendarApp.getCalendarsByName(calendarName);
  if (!calendars || !calendars.length) {
    CalendarApp.createCalendar(calendarName, {
      summary: '倆口田訂單與希望收貨日'
    });
  }
  return 'Calendar authorization OK';
}


function createCalendarEventForOrder_(orderId, payload) {
  const isSpecifiedReceipt = payload.receiptDateMode === '指定日期' && payload.preferredReceiptDate;
  const eventDateText = isSpecifiedReceipt ? payload.preferredReceiptDate : payload.estimatedShipDate;
  if (!eventDateText) {
    return { status: 'skipped', message: '沒有可建立的收貨日或出貨日' };
  }

  const settings = getWebsiteSettings_();
  const calendarName = String(settings.calendarName || '倆口田訂單').trim() || '倆口田訂單';
  let calendars = CalendarApp.getCalendarsByName(calendarName);
  let calendar = calendars && calendars.length ? calendars[0] : null;

  if (!calendar) {
    calendar = CalendarApp.createCalendar(calendarName, {
      summary: '倆口田訂單與出貨／收貨安排'
    });
  }

  const date = parseLocalDate_(eventDateText);
  if (!date) throw new Error(isSpecifiedReceipt ? '希望收貨日格式錯誤' : '預計出貨日格式錯誤');

  const eventType = isSpecifiedReceipt ? '收貨' : '出貨';
  const title = `${eventType}｜${payload.receiverName || '客人'}｜${payload.shippingMethod || ''}`;
  const description = [
    `訂單編號：${orderId}`,
    `客人：${payload.receiverName || ''}`,
    `電話：${payload.receiverPhone || ''}`,
    `配送方式：${payload.shippingMethod || ''}`,
    `地址：${payload.receiverAddress || ''}`,
    `付款方式：${payload.paymentMethod || ''}`,
    `希望收貨日：${payload.preferredReceiptDate || '不指定'}`,
    `預計出貨日：${payload.estimatedShipDate || ''}`,
    `總金額：${payload.total || 0} 元`,
    '',
    '商品：',
    payload.itemsText || '',
    '',
    `備註：${payload.note || '無'}`
  ].join('\n');

  const event = calendar.createAllDayEvent(title, date, { description });
  saveCalendarEventId_(orderId, event.getId());

  return { status: 'created', message: `已新增到「${calendarName}」`, eventId: event.getId() };
}

function parseLocalDate_(value) {
  const match = String(value || '').trim().match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!match) return null;
  const year = Number(match[1]);
  const month = Number(match[2]) - 1;
  const day = Number(match[3]);
  const date = new Date(year, month, day);
  if (date.getFullYear() !== year || date.getMonth() !== month || date.getDate() !== day) return null;
  return date;
}

function calculateNextShippingDate_(orderDate) {
  const base = orderDate instanceof Date ? new Date(orderDate.getTime()) : new Date(orderDate);
  if (isNaN(base.getTime())) throw new Error('訂單時間格式錯誤');

  let candidate = new Date(base.getFullYear(), base.getMonth(), base.getDate() + 1);
  while ([0, 5, 6].includes(candidate.getDay())) {
    candidate.setDate(candidate.getDate() + 1);
  }

  return formatLocalDate_(candidate);
}

function formatLocalDate_(date) {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  return `${year}-${month}-${day}`;
}

function saveCalendarEventId_(orderId, eventId) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ORDERS);
  if (!sheet) return;
  ensureHeaders_(sheet, ['行事曆事件ID']);
  const headers = getHeaders_(sheet);
  const idCol = headers.indexOf('訂單編號');
  const eventCol = headers.indexOf('行事曆事件ID');
  if (idCol < 0 || eventCol < 0) return;

  const values = sheet.getDataRange().getValues();
  const index = values.findIndex((row, i) => i > 0 && String(row[idCol]).trim() === String(orderId).trim());
  if (index < 0) return;
  sheet.getRange(index + 1, eventCol + 1).setValue(String(eventId || ''));
}

// ===============================
// 商品主檔
// ===============================

function getProducts_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PRODUCTS);
  if (!sheet) throw new Error('找不到商品主檔');

  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];

  const headers = values[0].map(h => String(h).trim());
  const rows = values.slice(1);

  return rows
    .map(row => rowToProduct_(headers, row))
    .filter(product => product.id && product.name && product.visible !== false)
    .sort((a, b) => {
      const aSold = isSoldOut_(a) ? 1 : 0;
      const bSold = isSoldOut_(b) ? 1 : 0;
      if (aSold !== bSold) return aSold - bSold;
      return Number(a.sortOrder || 999) - Number(b.sortOrder || 999);
    });
}

function rowToProduct_(headers, row) {
  const obj = {};
  headers.forEach((header, index) => {
    obj[header] = row[index];
  });

  const limitQty = toPositiveNumberOrNull_(obj.limitQty);
  const soldQty = toNumber_(obj.soldQty, 0);
  const remainingQty = limitQty === null ? null : Math.max(0, limitQty - soldQty);

  return {
    id: String(obj.id || '').trim(),
    name: String(obj.name || '').trim(),
    price: toNumber_(obj.price, 0),
    unit: String(obj.unit || '').trim() || '份',
    tag: String(obj.tag || '').trim(),
    desc: String(obj.desc || '').trim(),
    cookingInstructions: String(obj['建議料理方式'] || obj.cookingInstructions || '').trim(),
    imageUrl: normalizeProductImageUrl_(obj.imageUrl || obj.imageURL || obj.image || ''),
    shippingType: normalizeShippingType_(obj.shippingType || obj.category || obj.tag),
    accountCategory: String(obj.accountCategory || '').trim() || '其他收入',
    soldOut: toBoolean_(obj.soldOut),
    soldOutText: String(obj.soldOutText || '').trim(),
    visible: obj.visible === '' || obj.visible === undefined ? true : toBoolean_(obj.visible),
    sortOrder: toNumber_(obj.sortOrder, 999),
    limitQty,
    soldQty,
    remainingQty
  };
}

function buildProductsMap_(products) {
  const map = Object.create(null);
  products.forEach(product => {
    map[String(product.id)] = product;
  });
  return map;
}

// ===============================
// 寫入訂單總表
// ===============================

function writeOrder_(orderId, now, payload) {
  const sheet = getOrCreateSheet_(SHEET_ORDERS);

  const headers = [
    '訂單編號',
    '時間',
    '收件人',
    '電話',
    '地址',
    '配送方式',
    '商品總金額',
    '運費',
    '總金額',
    '價格類型',
    '合作夥伴名稱',
    '合作代碼',
    '折扣率',
    '商品明細',
    '商品JSON',
    '備註',
    '狀態',
    '付款狀態',
    '匯款末五碼',
    '確認處理',
    '付款方式',
    '收貨日模式',
    '希望收貨日',
    '預計出貨日',
    '行事曆事件ID'
  ];

  ensureHeaders_(sheet, headers);

  safeWriteObjectByOrderId_(sheet, {
    '訂單編號': orderId,
    '時間': now,
    '收件人': payload.receiverName || payload.customerName || '',
    '電話': payload.receiverPhone || payload.phone || '',
    '地址': payload.receiverAddress || '',
    '配送方式': payload.shippingMethod || payload.deliveryMethod || '',
    '商品總金額': payload.subtotal || 0,
    '運費': payload.shippingFee || payload.shipping || 0,
    '總金額': payload.total || 0,
    '價格類型': payload.priceType || '一般售價',
    '合作夥伴名稱': payload.partnerName || '',
    '合作代碼': payload.partnerCode || '',
    '折扣率': payload.discountRate || 1,
    '商品明細': payload.itemsText || buildItemsText_(payload.items),
    '商品JSON': JSON.stringify(payload.items || []),
    '備註': payload.note || '',
    '狀態': '新訂單',
    '付款狀態': '未付款',
    '匯款末五碼': '',
    '確認處理': '',
    '付款方式': payload.paymentMethod || '',
    '收貨日模式': payload.receiptDateMode || '不指定',
    '希望收貨日': payload.receiptDateMode === '指定日期' ? (payload.preferredReceiptDate || '') : '',
    '預計出貨日': payload.estimatedShipDate || '',
    '行事曆事件ID': ''
  });
}

function getOrderFromRow_(sheet, rowNumber) {
  const headers = getHeaders_(sheet);
  const row = sheet.getRange(rowNumber, 1, 1, sheet.getLastColumn()).getValues()[0];

  const obj = {};
  headers.forEach((header, index) => {
    obj[header] = row[index];
  });

  let items = [];

  try {
    items = JSON.parse(obj['商品JSON'] || '[]');
  } catch (err) {
    items = [];
  }

  return {
    orderId: obj['訂單編號'],
    time: obj['時間'],
    customerName: obj['收件人'],
    customerPhone: obj['電話'],
    receiverName: obj['收件人'],
    receiverPhone: obj['電話'],
    receiverAddress: obj['地址'],
    shippingMethod: obj['配送方式'],
    subtotal: Number(obj['商品總金額'] || 0),
    shippingFee: Number(obj['運費'] || 0),
    shipping: Number(obj['運費'] || 0),
    total: Number(obj['總金額'] || 0),
    priceType: obj['價格類型'] || '一般售價',
    partnerName: obj['合作夥伴名稱'] || '',
    partnerCode: obj['合作代碼'] || '',
    discountRate: Number(obj['折扣率'] || 1),
    itemsText: obj['商品明細'],
    items,
    note: obj['備註'],
    status: obj['狀態'],
    paymentMethod: obj['付款方式'] || '',
    receiptDateMode: obj['收貨日模式'] || '不指定',
    preferredReceiptDate: obj['希望收貨日'] || '',
    estimatedShipDate: obj['預計出貨日'] || '',
    calendarEventId: obj['行事曆事件ID'] || ''
  };
}

// ===============================
// 出貨明細
// ===============================

function writeDetails_(orderId, now, payload, productsMap) {
  const sheet = getOrCreateSheet_(SHEET_DETAILS);

  const headers = [
    '訂單編號',
    '時間',
    '商品ID',
    '商品名稱',
    '配送類型',
    '記帳分類',
    '原價',
    '成交單價',
    '單價',
    '數量',
    '單位',
    '小計',
    '價格類型',
    '合作夥伴名稱',
    '合作代碼',
    '折扣率',
    '收件人',
    '電話',
    '配送方式',
    '狀態'
  ];

  ensureHeaders_(sheet, headers);

  payload.items.forEach(item => {
    const product = productsMap[String(item.id)] || {};
    const shippingType = normalizeShippingType_(item.shippingType || product.shippingType);
    const originalPrice = Number(item.originalPrice || product.price || item.price || 0);
    const dealPrice = Number(item.price || item.dealPrice || 0);

    writeConfirmationRow_(sheet, orderId, '商品:' + item.id, {
      '訂單編號': orderId,
      '時間': now,
      '商品ID': item.id || '',
      '商品名稱': item.name || '',
      '配送類型': getShippingTypeLabel_(shippingType),
      '記帳分類': product.accountCategory || item.accountCategory || '其他收入',
      '原價': originalPrice,
      '成交單價': dealPrice,
      '單價': dealPrice,
      '數量': Number(item.qty || 0),
      '單位': item.unit || '',
      '小計': Number(item.amount || item.total || 0),
      '價格類型': item.priceType || payload.priceType || '一般售價',
      '合作夥伴名稱': item.partnerName || payload.partnerName || '',
      '合作代碼': item.partnerCode || payload.partnerCode || '',
      '折扣率': item.discountRate || payload.discountRate || 1,
      '收件人': payload.receiverName || payload.customerName || '',
      '電話': payload.receiverPhone || payload.customerPhone || payload.phone || '',
      '配送方式': payload.shippingMethod || payload.deliveryMethod || '',
      '狀態': '已確認'
    });
  });
}

function detailsAlreadyExists_(orderId) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_DETAILS);
  if (!sheet || sheet.getLastRow() < 2) return false;

  const headers = getHeaders_(sheet);
  const orderIdCol = headers.indexOf('訂單編號');
  if (orderIdCol === -1) return false;

  const values = sheet.getDataRange().getValues();

  return values.slice(1).some(row => String(row[orderIdCol]).trim() === String(orderId).trim());
}

// ===============================
// 記帳總表
// ===============================

function writeAccounting_(orderId, now, payload, productsMap) {
  const sheet = getOrCreateSheet_(SHEET_ACCOUNTING);

  const headers = [
    '日期',
    '收支',
    '大分類',
    '品項',
    '金額',
    '來源',
    '價格類型',
    '合作夥伴名稱',
    '合作代碼',
    '折扣率',
    '訂單編號',
    '備註',
    '狀態'
  ];

  ensureHeaders_(sheet, headers);

  payload.items.forEach(item => {
    const product = productsMap[String(item.id)] || {};

    writeConfirmationRow_(sheet, orderId, '商品:' + item.id, {
      '日期': now,
      '收支': '收入',
      '大分類': product.accountCategory || item.accountCategory || '其他收入',
      '品項': item.name || '',
      '金額': Number(item.amount || item.total || 0),
      '來源': payload.partnerName ? `線上下單｜${payload.partnerName}` : '線上下單',
      '價格類型': item.priceType || payload.priceType || '一般售價',
      '合作夥伴名稱': item.partnerName || payload.partnerName || '',
      '合作代碼': item.partnerCode || payload.partnerCode || '',
      '折扣率': item.discountRate || payload.discountRate || 1,
      '訂單編號': orderId,
      '備註': '商品收入自動寫入',
      '狀態': '已確認'
    });
  });

  const shippingFee = Number(payload.shippingFee || payload.shipping || 0);

  if (shippingFee > 0) {
    writeConfirmationRow_(sheet, orderId, '運費', {
      '日期': now,
      '收支': '收入',
      '大分類': '運費收入',
      '品項': '運費',
      '金額': shippingFee,
      '來源': payload.partnerName ? `線上下單｜${payload.partnerName}` : '線上下單',
      '價格類型': payload.priceType || '一般售價',
      '合作夥伴名稱': payload.partnerName || '',
      '合作代碼': payload.partnerCode || '',
      '折扣率': payload.discountRate || 1,
      '訂單編號': orderId,
      '備註': '運費自動寫入',
      '狀態': '已確認'
    });
  }
}

// ===============================
// 狀態同步
// ===============================

function syncOrderStatus_(orderSheet, rowNumber, newStatus) {
  const order = getOrderFromRow_(orderSheet, rowNumber);
  if (!order.orderId) return;

  syncStatusToSheet_(SHEET_DETAILS, order.orderId, newStatus);
  syncStatusToSheet_(SHEET_ACCOUNTING, order.orderId, newStatus);
}

function syncStatusToSheet_(sheetName, orderId, newStatus) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() < 2) return;

  const headers = getHeaders_(sheet);
  const orderIdCol = headers.indexOf('訂單編號') + 1;
  const statusCol = headers.indexOf('狀態') + 1;

  if (orderIdCol <= 0 || statusCol <= 0) return;

  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();

  values.forEach((row, index) => {
    if (String(row[orderIdCol - 1]).trim() === String(orderId).trim()) {
      sheet.getRange(index + 2, statusCol).setValue(newStatus);
    }
  });
}

// ===============================
// 庫存檢查與更新
// ===============================

function checkStock_(items) {
  const products = getProducts_();

  aggregateItems_(items).forEach(item => {
    const product = products.find(p => String(p.id) === String(item.id));
    if (!product) throw new Error(`找不到商品：${item.name || item.id}`);

    if (isSoldOut_(product)) {
      throw new Error(`商品已售完：${product.name}`);
    }

    if (product.remainingQty !== null && Number(item.qty || 0) > product.remainingQty) {
      throw new Error(`${product.name} 庫存不足，目前剩 ${product.remainingQty}${product.unit}`);
    }
  });
}

function updateProductSoldQty_(items) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PRODUCTS);
  if (!sheet) throw new Error('找不到商品主檔');

  const values = sheet.getDataRange().getValues();
  const headers = values[0].map(h => String(h).trim());

  const idCol = headers.indexOf('id');
  const soldQtyCol = headers.indexOf('soldQty');

  if (idCol === -1) throw new Error('商品主檔缺少 id 欄位');
  if (soldQtyCol === -1) throw new Error('商品主檔缺少 soldQty 欄位');

  items.forEach(item => {
    const rowIndex = values.findIndex((row, index) => {
      if (index === 0) return false;
      return String(row[idCol]).trim() === String(item.id).trim();
    });

    if (rowIndex === -1) return;

    const currentSoldQty = toNumber_(values[rowIndex][soldQtyCol], 0);
    const newSoldQty = currentSoldQty + Number(item.qty || 0);

    sheet.getRange(rowIndex + 1, soldQtyCol + 1).setValue(newSoldQty);
  });
}

// ===============================
// 防重複訂單
// ===============================

function isDuplicateOrder_(payload) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ORDERS);
  if (!sheet || sheet.getLastRow() < 2) return false;

  const values = sheet.getDataRange().getValues();
  const headers = values[0].map(h => String(h).trim());

  const timeCol = headers.indexOf('時間');
  const phoneCol = headers.indexOf('電話');
  const totalCol = headers.indexOf('總金額');
  const itemsCol = headers.indexOf('商品明細');

  if (timeCol === -1 || phoneCol === -1 || totalCol === -1 || itemsCol === -1) return false;

  const now = new Date();
  const phone = String(payload.receiverPhone || payload.phone || '').trim();
  const total = Number(payload.total || 0);
  const itemsText = payload.itemsText || buildItemsText_(payload.items);

  for (let i = values.length - 1; i >= 1; i--) {
    const orderTime = new Date(values[i][timeCol]);
    const diffMinutes = (now - orderTime) / 1000 / 60;

    if (!Number.isFinite(diffMinutes) || diffMinutes < 0 || diffMinutes > DUPLICATE_MINUTES) continue;

    const samePhone = String(values[i][phoneCol]).trim() === phone;
    const sameTotal = Number(values[i][totalCol]) === total;
    const sameItems = String(values[i][itemsCol]).trim() === String(itemsText).trim();

    if (samePhone && sameTotal && sameItems) return true;
  }

  return false;
}

// ===============================
// 安全寫入：找「訂單編號」最後有資料的位置後寫入
// ===============================

function safeWriteRowByOrderId_(sheet, rowValues) {
  const headers = getHeaders_(sheet);
  let orderIdColIndex = headers.indexOf('訂單編號');

  // 記帳總表也有訂單編號，但不一定在第1欄
  if (orderIdColIndex === -1) {
    orderIdColIndex = 0;
  }

  const targetRow = findNextRowByColumn_(sheet, orderIdColIndex + 1);

  sheet.getRange(targetRow, 1, 1, rowValues.length).setValues([rowValues]);
}

function safeWriteObjectByOrderId_(sheet, rowObject) {
  const headers = getHeaders_(sheet);
  let orderIdColIndex = headers.indexOf('訂單編號');

  if (orderIdColIndex === -1) {
    orderIdColIndex = 0;
  }

  const targetRow = findNextRowByColumn_(sheet, orderIdColIndex + 1);
  const rowValues = headers.map(header => {
    if (Object.prototype.hasOwnProperty.call(rowObject, header)) {
      return sheetValue_(rowObject[header]);
    }
    return '';
  });

  sheet.getRange(targetRow, 1, 1, rowValues.length).setValues([rowValues]);
}

function findNextRowByColumn_(sheet, colNumber) {
  const lastRow = Math.max(sheet.getLastRow(), 1);

  if (lastRow < 2) return 2;

  const values = sheet.getRange(2, colNumber, lastRow - 1, 1).getValues();

  let lastDataRow = 1;

  values.forEach((row, index) => {
    const value = String(row[0] || '').trim();
    if (value !== '') {
      lastDataRow = index + 2;
    }
  });

  return lastDataRow + 1;
}

// ===============================
// 工具函式
// ===============================


function normalizeProductImageUrl_(value) {
  const url = String(value || '').trim();
  if (!url) return '';

  // Google Drive 圖片嵌入前台時，thumbnail 格式比 uc?export=view 穩定。
  // 支援：
  // 1. https://drive.google.com/file/d/FILE_ID/view?usp=drive_link
  // 2. https://drive.google.com/open?id=FILE_ID
  // 3. https://drive.google.com/uc?export=view&id=FILE_ID
  let match = url.match(/drive\.google\.com\/file\/d\/([^/]+)/);
  if (match && match[1]) {
    return `https://drive.google.com/thumbnail?id=${match[1]}&sz=w1000`;
  }

  match = url.match(/[?&]id=([^&]+)/);
  if (url.includes('drive.google.com') && match && match[1]) {
    return `https://drive.google.com/thumbnail?id=${match[1]}&sz=w1000`;
  }

  return url;
}

function normalizeShippingType_(value) {
  const raw = String(value || '').trim().toLowerCase();

  if (['frozen', 'freeze', '冷凍'].includes(raw)) return 'frozen';
  if (['chilled', 'cold', 'refrigerated', '冷藏', '低溫'].includes(raw)) return 'chilled';

  return 'normal';
}

function getShippingTypeLabel_(type) {
  const normalized = normalizeShippingType_(type);
  if (normalized === 'frozen') return '冷凍';
  if (normalized === 'chilled') return '冷藏';
  return '常溫';
}

function isSoldOut_(product) {
  return product.soldOut === true || product.remainingQty === 0;
}

function buildItemsText_(items) {
  return (items || [])
    .map(item => {
      const qty = Number(item.qty || 0);
      const unit = item.unit || '';
      const amount = Number(item.amount || item.total || 0);
      const price = Number(item.price || item.dealPrice || 0);
      return `${item.name} x ${qty}${unit}（單價${price}）= ${amount}`;
    })
    .join('\n');
}

function createOrderId_() {
  const now = new Date();
  const prefix = Utilities.formatDate(now, 'Asia/Taipei', 'yyMMdd-HHmmss');
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ORDERS);
  const existing = sheet && sheet.getLastRow() > 1 ? new Set(sheet.getDataRange().getValues().slice(1).map(row => String(row[0]))) : new Set();
  for (let attempt = 0; attempt < 5; attempt++) {
    const suffix = String(Utilities.getUuid()).replace(/[^a-z0-9]/gi, '').slice(0, 4).toUpperCase().padEnd(4, '0');
    const id = prefix + '-' + suffix;
    if (!existing.has(id)) return id;
  }
  throw new Error('無法產生唯一訂單編號，請重新送出');
}

function getWebsiteSettings_() {
  const settings = { ...DEFAULT_WEBSITE_SETTINGS };
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_SETTINGS);
  if (!sheet || sheet.getLastRow() < 2) return settings;
  const values = sheet.getDataRange().getValues();
  const stringKeys = new Set([
    'shippingDays',
    'ctbcBankCode',
    'ctbcAccount',
    'ctbcAccountName',
    'ctbcBranch',
    'postBankCode',
    'postAccount',
    'postAccountName',
    'postBranch',
    'linePayInfo',
    'calendarName'
  ]);
  values.slice(1).forEach(row => {
    const key = String(row[0] || '').trim();
    if (!Object.prototype.hasOwnProperty.call(settings, key)) return;
    if (stringKeys.has(key)) {
      const value = String(row[1] ?? '').trim();
      if (value || key !== 'shippingDays') settings[key] = value;
      return;
    }
    const value = Number(row[1]);
    if (Number.isFinite(value) && value >= 0) settings[key] = value;
  });
  // Presence of the tiered fields means this backend supports the newer low-temp policy.
  settings.shippingPolicyVersion = 2;
  return settings;
}

function getOrCreateSheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function getHeaders_(sheet) {
  return sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => String(h).trim());
}

function ensureHeaders_(sheet, headers) {
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    return;
  }

  const currentHeaders = getHeaders_(sheet);

  if (currentHeaders.join('') === '') {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    return;
  }

  headers.forEach(header => {
    if (!currentHeaders.includes(header)) {
      sheet.getRange(1, sheet.getLastColumn() + 1).setValue(header);
    }
  });
}

function toNumber_(value, fallback) {
  const num = Number(value);
  return Number.isFinite(num) ? num : fallback;
}

function toPositiveNumberOrNull_(value) {
  if (value === '' || value === null || value === undefined) return null;

  const num = Number(value);
  if (!Number.isFinite(num) || num <= 0) return null;

  return num;
}

function toBoolean_(value) {
  if (value === true) return true;
  if (value === false) return false;

  const raw = String(value || '').trim().toLowerCase();

  return ['true', 'yes', 'y', '1', '是', '售完'].includes(raw);
}

function jsonOutput_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
// Keep user text literal in spreadsheet cells (including leading-zero phone numbers).
function sheetValue_(value) {
  return typeof value === 'string' && /^[=+@\-]|^0[0-9]/.test(value) ? "'" + value : value;
}
