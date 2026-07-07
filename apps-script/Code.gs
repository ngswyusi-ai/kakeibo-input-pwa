const SPREADSHEET_ID = "1PVCBQ1f5l0ghsdQlDl-_8or0JeZNUSZ1XjcgdIe3Qjo";
const SHEET_NAME = "transactions";
const APP_TOKEN = "d48088f447b935c2fd76220cb09a0da9";
const HEADERS = ["id", "日付", "年月", "項目", "詳細", "金額"];

function doGet() {
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("家計簿入力")
    .addMetaTag("viewport", "width=device-width, initial-scale=1, viewport-fit=cover");
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const payload = JSON.parse(e.postData.contents || "{}");
    if (APP_TOKEN && payload.token !== APP_TOKEN) {
      throw new Error("Invalid token");
    }

    const sheet = getTargetSheet_();
    ensureHeaders_(sheet);

    if (payload.action === "create") {
      const record = normalizeRecord_(payload.record);
      insertRecord_(sheet, record);
      return json_({ ok: true, record });
    }

    if (payload.action === "createMany") {
      const records = normalizeRecords_(payload.records);
      records.forEach((record) => insertRecord_(sheet, record));
      return json_({ ok: true, count: records.length, records });
    }

    return json_({ ok: false, error: "Only create actions are allowed" });
  } catch (error) {
    return json_({ ok: false, error: String(error) });
  } finally {
    lock.releaseLock();
  }
}

function createRecord(record) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const sheet = getTargetSheet_();
    ensureHeaders_(sheet);
    const normalized = normalizeRecord_(record);
    insertRecord_(sheet, normalized);
    return { ok: true, record: normalized };
  } catch (error) {
    return { ok: false, error: String(error) };
  } finally {
    lock.releaseLock();
  }
}

function createRecords(records) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const sheet = getTargetSheet_();
    ensureHeaders_(sheet);
    const normalized = normalizeRecords_(records);
    normalized.forEach((record) => insertRecord_(sheet, record));
    return { ok: true, count: normalized.length, records: normalized };
  } catch (error) {
    return { ok: false, error: String(error) };
  } finally {
    lock.releaseLock();
  }
}

function getTargetSheet_() {
  const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = spreadsheet.getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error(`Sheet not found: ${SHEET_NAME}`);
  return sheet;
}

function ensureHeaders_(sheet) {
  const current = sheet.getRange(1, 1, 1, HEADERS.length).getValues()[0];
  const hasHeaders = HEADERS.every((header, index) => current[index] === header);
  if (!hasHeaders) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    sheet.setFrozenRows(1);
  }
}

function normalizeRecord_(record) {
  if (!record) throw new Error("Missing record");
  const date = normalizeDateText_(record.date);
  const amount = Number(String(record.amount).replace(/[^\d.-]/g, ""));
  if (!date) throw new Error("Missing date");
  if (!Number.isFinite(amount)) throw new Error("Invalid amount");

  return {
    id: String(record.id || ""),
    date,
    month: String(record.month || date.slice(0, 7).replace("/", "-")),
    category: String(record.category || ""),
    detail: String(record.detail || ""),
    amount,
  };
}

function normalizeRecords_(records) {
  if (!Array.isArray(records) || !records.length) {
    throw new Error("Missing records");
  }
  return records.map(normalizeRecord_);
}

function insertRecord_(sheet, record) {
  const insertRow = findInsertRow_(sheet, record.date);
  const lastDataRow = getLastTransactionRow_(sheet);
  const targetRow = insertRow > lastDataRow ? lastDataRow + 1 : insertRow;

  if (targetRow <= lastDataRow) {
    sheet.insertRowBefore(targetRow);
  } else if (targetRow > sheet.getMaxRows()) {
    sheet.insertRowsAfter(sheet.getMaxRows(), 1);
  } else {
    sheet.getRange(targetRow, 2, 1, 5).clearContent();
  }
  restoreFormulas_(sheet, targetRow);
  sheet.getRange(targetRow, 2).setValue(parseDate_(record.date));
  sheet.getRange(targetRow, 4, 1, 3).setValues([[record.category, record.detail, record.amount]]);
  sheet.getRange(targetRow, 2).setNumberFormat("yyyy/mm/dd");
  sheet.getRange(targetRow, 6).setNumberFormat("#,##0");
}

function getLastTransactionRow_(sheet) {
  const maxRows = sheet.getMaxRows();
  if (maxRows < 2) return 1;

  const dates = sheet.getRange(2, 2, maxRows - 1, 1).getValues();
  for (let index = dates.length - 1; index >= 0; index -= 1) {
    if (normalizeDateText_(dates[index][0])) {
      return index + 2;
    }
  }
  return 1;
}

function findInsertRow_(sheet, dateText) {
  const lastRow = getLastTransactionRow_(sheet);
  if (lastRow < 2) return 2;

  const targetKey = dateKey_(dateText);
  const dates = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
  for (let index = 0; index < dates.length; index += 1) {
    const currentKey = dateKey_(dates[index][0]);
    if (currentKey > targetKey) {
      return index + 2;
    }
  }
  return lastRow + 1;
}

function normalizeDateText_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), "yyyy/MM/dd");
  }

  const text = String(value || "").trim().replaceAll("-", "/");
  const match = text.match(/^(\d{4})\/(\d{1,2})\/(\d{1,2})$/);
  if (!match) return "";
  return `${match[1]}/${match[2].padStart(2, "0")}/${match[3].padStart(2, "0")}`;
}

function parseDate_(dateText) {
  const normalized = normalizeDateText_(dateText);
  const parts = normalized.split("/").map(Number);
  return new Date(parts[0], parts[1] - 1, parts[2]);
}

function restoreFormulas_(sheet, row) {
  const formulaRows = Math.max(sheet.getMaxRows() - 1, 1);
  sheet.getRange(2, 1, formulaRows, 1).clearContent();
  sheet
    .getRange(2, 1)
    .setFormula('=ARRAYFORMULA(IF(B2:B="","","tx_"&TEXT(ROW(B2:B)-1,"00000")))');
  sheet.getRange(row, 3).setFormula(`=TEXT(B${row},"yyyy-mm")`);
}

function dateKey_(value) {
  return normalizeDateText_(value).replaceAll("/", "");
}

function json_(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}
