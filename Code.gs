const SHEET_ID = '1n8b-_UyI4WqCYIbgdQZ-E7dLNon4Gb_VhJzormIHPeU';
const SECRET_KEY = 'Paverblocks@13'; // Password for opening the Web App & syncing

const TAB_HEADERS = {
  Invoices_Challans: [
    'Doc_Type', 'Invoice_Challan_No', 'Date', 'Buyer_Name', 'Buyer_Address', 'Buyer_State', 'Buyer_Code', 'Buyer_GSTIN',
    'Consignee_Name', 'Consignee_Address', 'Consignee_State', 'Consignee_Code', 'Delivery_Note', 'Payment_Terms',
    'Reference_No_Date', 'Other_References', 'Buyers_Order_No', 'Buyers_Order_Date', 'Dispatch_Doc_No',
    'Delivery_Note_Date', 'Dispatched_Through', 'Destination', 'Terms_of_Delivery', 'Total_Qty', 'Unit',
    'Taxable_Value', 'CGST_Amount', 'SGST_Amount', 'IGST_Amount', 'Total_Tax', 'Rounding_Off', 'Grand_Total', 'Status'
  ],
  Line_Items: [
    'Invoice_Challan_No', 'Sl_No', 'No_Kind_Pkgs', 'Description_Title', 'Sub_Description', 'HSN_SAC', 'Quantity', 'Unit', 'Rate', 'Taxable_Amount'
  ],
  Clients_Master: [
    'Client_ID', 'Party_Name', 'Address', 'State_Name', 'State_Code', 'GSTIN_UIN', 'Default_Destination', 'Payment_Terms'
  ],
  Items_Master: [
    'Product_ID', 'Description_Title', 'Default_Sub_Description', 'HSN_SAC', 'Default_Unit', 'Default_Rate', 'GST_Rate_Pct'
  ],
  Company_Settings: [
    'Unit_ID', 'Company_Name', 'Address', 'MSME_Reg_No', 'GSTIN_UIN', 'PAN', 'State_Name', 'State_Code',
    'Email', 'Bank_Holder', 'Bank_Name', 'Bank_AC_No', 'Bank_Branch_IFSC', 'Jurisdiction'
  ]
};

function ensureSheet(ss, name) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    if (TAB_HEADERS[name]) {
      sheet.appendRow(TAB_HEADERS[name]);
    }
  } else if (sheet.getLastRow() === 0 && TAB_HEADERS[name]) {
    sheet.appendRow(TAB_HEADERS[name]);
  }
  return sheet;
}

function doGet(e) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const p = (e && e.parameter) || {};
  let result;
  try {
    if (!SECRET_KEY || p.key !== SECRET_KEY) {
      result = { ok: false, error: 'Unauthorized: invalid password' };
    } else if (p.action === 'verify') {
      result = { ok: true, unlocked: true };
    } else if (p.write) {
      result = handleWrite(ss, JSON.parse(p.write));
    } else {
      result = buildFullPayload(ss);
    }
  } catch (err) {
    result = { ok: false, error: String(err) };
  }

  const json = JSON.stringify(result);
  if (p.callback) {
    return ContentService.createTextOutput(p.callback + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let result;
  try {
    const payload = JSON.parse(e.postData.contents);
    if (!SECRET_KEY || payload.key !== SECRET_KEY) {
      result = { ok: false, error: 'Unauthorized: invalid password' };
    } else if (payload.action === 'verify') {
      result = { ok: true, unlocked: true };
    } else {
      result = handleWrite(ss, payload);
    }
  } catch (err) {
    result = { ok: false, error: String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

function buildFullPayload(ss) {
  return {
    ok: true,
    data: {
      invoices: sheetToObjects(ensureSheet(ss, 'Invoices_Challans')),
      lineItems: sheetToObjects(ensureSheet(ss, 'Line_Items')),
      clients: sheetToObjects(ensureSheet(ss, 'Clients_Master')),
      products: sheetToObjects(ss.getSheetByName('Products_Master') || ensureSheet(ss, 'Items_Master')),
      company: sheetToObjects(ensureSheet(ss, 'Company_Settings'))
    }
  };
}

function handleWrite(ss, payload) {
  const act = payload.action;
  const itemMasterSheet = ss.getSheetByName('Products_Master') || ensureSheet(ss, 'Items_Master');

  if (act === 'upsertInvoice' || act === 'saveInvoice') {
    const invSheet = ensureSheet(ss, 'Invoices_Challans');
    const itemSheet = ensureSheet(ss, 'Line_Items');
    const r = payload.invoiceRow;
    const key = String(payload.matchNo || r[1] || '');
    const invRows = invSheet.getDataRange().getValues();
    let foundRow = -1;
    let totalRow = -1;
    for (let i = 1; i < invRows.length; i++) {
      if (String(invRows[i][0]) === 'Total') totalRow = i + 1;
      if (key && String(invRows[i][1]) === key) foundRow = i + 1;
    }
    if (foundRow > 0) {
      invSheet.getRange(foundRow, 3).setNumberFormat('@');
      invSheet.getRange(foundRow, 1, 1, r.length).setValues([r]);
    } else if (totalRow > 0) {
      invSheet.insertRowBefore(totalRow);
      invSheet.getRange(totalRow, 3).setNumberFormat('@');
      invSheet.getRange(totalRow, 1, 1, r.length).setValues([r]);
      refreshTotalsRow(invSheet, totalRow + 1);
    } else {
      invSheet.appendRow(r);
      invSheet.getRange(invSheet.getLastRow(), 3).setNumberFormat('@').setValue(String(r[2] || ''));
    }
    deleteRowsByCol(itemSheet, 0, key);
    if (r[1] !== key) deleteRowsByCol(itemSheet, 0, String(r[1]));
    (payload.itemRows || []).forEach(ir => itemSheet.appendRow(ir));
  } else if (act === 'deleteInvoice') {
    const key = String(payload.invNo || '');
    const invSheet = ensureSheet(ss, 'Invoices_Challans');
    deleteRowsByCol(invSheet, 1, key);
    const last = invSheet.getLastRow();
    if (last >= 2 && String(invSheet.getRange(last, 1).getValue()) === 'Total') {
      refreshTotalsRow(invSheet, last);
    }
    deleteRowsByCol(ensureSheet(ss, 'Line_Items'), 0, key);
  } else if (act === 'upsertClient' || act === 'saveClient') {
    upsertByCol(ensureSheet(ss, 'Clients_Master'), 0, String(payload.row[0]), payload.row);
  } else if (act === 'deleteClient') {
    deleteRowsByCol(ensureSheet(ss, 'Clients_Master'), 0, String(payload.id || ''));
  } else if (act === 'upsertProduct' || act === 'saveProduct' || act === 'upsertItem') {
    upsertByCol(itemMasterSheet, 0, String(payload.row[0]), payload.row);
  } else if (act === 'deleteProduct' || act === 'deleteItem') {
    deleteRowsByCol(itemMasterSheet, 0, String(payload.id || ''));
  } else if (act === 'upsertCompany') {
    upsertByCol(ensureSheet(ss, 'Company_Settings'), 0, String(payload.row[0]), payload.row);
  }
  return { ok: true };
}

function upsertByCol(sheet, colIdx, key, rowVals) {
  if (!sheet) return;
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][colIdx]) === key) {
      sheet.getRange(i + 1, 1, 1, rowVals.length).setValues([rowVals]);
      return;
    }
  }
  sheet.appendRow(rowVals);
}

function deleteRowsByCol(sheet, colIdx, key) {
  if (!sheet || !key) return;
  const rows = sheet.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][colIdx]) === key && String(rows[i][0]) !== 'Total') {
      sheet.deleteRow(i + 1);
    }
  }
}

function refreshTotalsRow(sheet, totalRowNum) {
  const endRow = totalRowNum - 1;
  if (endRow < 2) return;
  const cols = { X: 24, Z: 26, AA: 27, AB: 28, AC: 29, AD: 30, AE: 31, AF: 32 };
  Object.keys(cols).forEach(col => {
    sheet.getRange(totalRowNum, cols[col]).setFormula('=SUM(' + col + '2:' + col + endRow + ')');
  });
}

function sheetToObjects(sheet) {
  if (!sheet) return [];
  const tz = 'Asia/Kolkata';
  const rows = sheet.getDataRange().getValues();
  if (rows.length < 2) return [];
  const headers = rows[0];
  return rows.slice(1).filter(r => r[0] && r[0] !== 'Total').map(r => {
    const obj = {};
    headers.forEach((h, i) => {
      const v = r[i];
      obj[h] = (v instanceof Date) ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : v;
    });
    return obj;
  });
}
