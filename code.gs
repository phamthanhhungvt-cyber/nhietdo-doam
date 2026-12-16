/**
 * HỆ THỐNG GIÁM SÁT NHIỆT ĐỘ & ĐỘ ẨM (BM.QTQL.35.02)
 * Backend Google Apps Script hỗ trợ đồng bộ 2 chiều (Pull / Upsert / BulkUpsert / Delete)
 */

const SHEET_NAME = "DuLieu_ToanVien";
const HEADERS = [
  "ID", "DeptID", "Khoa/Phòng", "RoomID", "Vị trí đo", "Mã thiết bị",
  "Ngày", "Tháng", "Buổi", "Giờ", "To đọc", "RH đọc",
  "To hiệu chính", "RH hiệu chính", "Trạng thái",
  "NV thực hiện", "NV kiểm tra", "Xử lý CAPA", "UpdatedAt"
];

function getOrCreateMasterSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    const headerRange = sheet.getRange(1, 1, 1, HEADERS.length);
    headerRange.setFontWeight("bold");
    headerRange.setBackground("#0f172a");
    headerRange.setFontColor("#ffffff");
  }
  return sheet;
}

/**
 * ĐỌC DỮ LIỆU TỪ GOOGLE SHEETS VỀ WEB (PULL)
 * Gọi qua GET: ?action=pull&month=2026-12 (hoặc bỏ month để lấy toàn bộ)
 */
function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : "pull";
    const filterMonth = (e && e.parameter && e.parameter.month) ? String(e.parameter.month).trim() : "";

    if (action === "ping") {
      return jsonResponse({ status: "ok", message: "Connected to Google Sheets" });
    }

    const sheet = getOrCreateMasterSheet();
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return jsonResponse({ status: "ok", records: [] });
    }

    const values = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
    const records = [];

    for (let i = 0; i < values.length; i++) {
      const row = values[i];
      const id = String(row[0] || "").trim();
      if (!id) continue;

      const dateStr = formatDateCell(row[6]);
      const monthStr = String(row[7] || dateStr.slice(0, 7)).trim();
      if (filterMonth && monthStr !== filterMonth) continue;

      const statusText = String(row[14] || "").trim();
      const isAlert = statusText === "VƯỢT NGƯỠNG";
      const capaText = String(row[17] || "").trim();

      records.push({
        id: id,
        deptId: String(row[1] || "").trim(),
        deptName: String(row[2] || "").trim(),
        roomId: String(row[3] || "").trim(),
        roomName: String(row[4] || "").trim(),
        deviceCode: String(row[5] || "").trim(),
        date: dateStr,
        month: monthStr,
        shift: String(row[8] || "").trim(),
        time: formatTimeCell(row[9]),
        rawTemp: Number(row[10]),
        rawHum: Number(row[11]),
        temp: Number(row[12]),
        hum: Number(row[13]),
        isAlert: isAlert,
        reasons: isAlert ? ["Vượt giới hạn chuẩn"] : [],
        staff: String(row[15] || "").trim(),
        checker: String(row[16] || "").trim(),
        capa: capaText,
        updatedAt: String(row[18] || new Date().toISOString()).trim()
      });
    }

    return jsonResponse({ status: "ok", records: records });
  } catch (err) {
    return jsonResponse({ status: "error", message: err.toString() });
  }
}

/**
 * GHI / CẬP NHẬT / XÓA DỮ LIỆU TỪ WEB LÊN GOOGLE SHEETS
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.tryLock(15000);

  try {
    const body = JSON.parse(e.postData.contents);
    const action = body.action || "upsert";
    const sheet = getOrCreateMasterSheet();

    if (action === "upsert" && body.record) {
      upsertRecordsBatch(sheet, [body.record]);
      return jsonResponse({ status: "ok", action: "upsert", id: body.record.id });
    }

    if (action === "bulkUpsert" && Array.isArray(body.records)) {
      upsertRecordsBatch(sheet, body.records);
      return jsonResponse({ status: "ok", action: "bulkUpsert", count: body.records.length });
    }

    if (action === "delete" && body.id) {
      deleteRecordById(sheet, String(body.id).trim());
      return jsonResponse({ status: "ok", action: "delete", id: body.id });
    }

    return jsonResponse({ status: "error", message: "Unsupported action" });
  } catch (err) {
    return jsonResponse({ status: "error", message: err.toString() });
  } finally {
    lock.releaseLock();
  }
}

function upsertRecordsBatch(sheet, recordList) {
  const lastRow = sheet.getLastRow();
  const idToRowMap = {};

  if (lastRow > 1) {
    const existingIds = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < existingIds.length; i++) {
      const idVal = String(existingIds[i][0] || "").trim();
      if (idVal) idToRowMap[idVal] = i + 2;
    }
  }

  recordList.forEach(function(rec) {
    if (!rec || !rec.id) return;
    const rowData = [
      rec.id,
      rec.deptId || "",
      rec.deptName || "",
      rec.roomId || "",
      rec.roomName || "",
      rec.deviceCode || "",
      rec.date || "",
      rec.month || (rec.date ? String(rec.date).slice(0, 7) : ""),
      rec.shift || "",
      rec.time || "",
      rec.rawTemp !== undefined ? rec.rawTemp : rec.temp,
      rec.rawHum !== undefined ? rec.rawHum : rec.hum,
      rec.temp,
      rec.hum,
      rec.isAlert ? "VƯỢT NGƯỠNG" : "Đạt",
      rec.staff || "",
      rec.checker || "",
      rec.capa || "",
      rec.updatedAt || new Date().toISOString()
    ];

    const targetRow = idToRowMap[rec.id];
    if (targetRow) {
      const range = sheet.getRange(targetRow, 1, 1, HEADERS.length);
      range.setValues([rowData]);
      range.setBackground(rec.isAlert ? "#fee2e2" : "#ffffff");
    } else {
      sheet.appendRow(rowData);
      const newRowIdx = sheet.getLastRow();
      idToRowMap[rec.id] = newRowIdx;
      if (rec.isAlert) {
        sheet.getRange(newRowIdx, 1, 1, HEADERS.length).setBackground("#fee2e2");
      }
    }
  });
}

function deleteRecordById(sheet, targetId) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return;
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) {
    if (String(ids[i][0] || "").trim() === targetId) {
      sheet.deleteRow(i + 2);
    }
  }
}

function formatDateCell(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  return String(val || "").trim();
}

function formatTimeCell(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), "HH:mm");
  }
  return String(val || "").trim();
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
