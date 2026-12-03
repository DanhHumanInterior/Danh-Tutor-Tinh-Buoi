/**
 * Google Apps Script backend cho "Danh Tutor Tính Buổi"
 * Gắn trực tiếp vào Google Sheet trên tài khoản danhxaynha@gmail.com
 *
 * Hướng dẫn triển khai (1 lần duy nhất):
 * 1. Mở Google Sheet "Danh Tutor Tính Buổi" trên tài khoản Danhxaynha
 * 2. Chọn Tiện ích mở rộng (Extensions) -> Apps Script
 * 3. Dán toàn bộ nội dung file này vào Code.gs và Lưu (Ctrl+S)
 * 4. Bấm Triển khai (Deploy) -> Tùy chọn triển khai mới (New deployment)
 *    - Loại: Ứng dụng web (Web app)
 *    - Thực thi với tư cách: Tôi (danhxaynha@gmail.com)
 *    - Ai có quyền truy cập: Bất kỳ ai (Anyone)
 * 5. Sao chép URL Web App dán vào phần Cài đặt trên web app.
 */

// Tuỳ chọn: đặt mã PIN bí mật nếu muốn bảo vệ API (để trống "" nếu không cần)
const SECRET_PIN = "";

const SHEET_CLASSES = "LopHoc";
const SHEET_SESSIONS = "ChamBuoi";

const CLASS_HEADERS = [
  "id",
  "name",
  "studentInfo",
  "tuitionFee",
  "schedulesJson",
  "lat",
  "lng",
  "radiusMeters",
  "addressNote",
  "active",
  "createdAt",
  "updatedAt"
];

const SESSION_HEADERS = [
  "id",
  "classId",
  "className",
  "tuitionFee",
  "date",
  "time",
  "dayLabel",
  "scheduleSlot",
  "checkedAtIso",
  "lat",
  "lng",
  "accuracy",
  "distanceMeters",
  "mapsUrl",
  "note"
];

function ensureSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let classesSheet = ss.getSheetByName(SHEET_CLASSES);
  if (!classesSheet) {
    classesSheet = ss.insertSheet(SHEET_CLASSES);
  }
  if (classesSheet.getLastRow() === 0) {
    classesSheet.appendRow(CLASS_HEADERS);
    classesSheet.getRange(1, 1, 1, CLASS_HEADERS.length).setFontWeight("bold");
    classesSheet.setFrozenRows(1);
  }

  let sessionsSheet = ss.getSheetByName(SHEET_SESSIONS);
  if (!sessionsSheet) {
    sessionsSheet = ss.insertSheet(SHEET_SESSIONS);
  }
  if (sessionsSheet.getLastRow() === 0) {
    sessionsSheet.appendRow(SESSION_HEADERS);
    sessionsSheet.getRange(1, 1, 1, SESSION_HEADERS.length).setFontWeight("bold");
    sessionsSheet.setFrozenRows(1);
  }

  return { ss, classesSheet, sessionsSheet };
}

function checkPin_(pin) {
  if (!SECRET_PIN) return true;
  return String(pin || "") === String(SECRET_PIN);
}

function jsonResponse_(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function readTable_(sheet, headers) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const values = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
  return values
    .filter((row) => row.some((cell) => cell !== ""))
    .map((row) => {
      const obj = {};
      headers.forEach((key, idx) => {
        obj[key] = row[idx];
      });
      return obj;
    });
}

function serializeClass_(c) {
  return [
    c.id || "",
    c.name || "",
    c.studentInfo || "",
    Number(c.tuitionFee) || 0,
    typeof c.schedules === "string" ? c.schedules : JSON.stringify(c.schedules || []),
    c.lat !== "" && c.lat !== null && c.lat !== undefined ? Number(c.lat) : "",
    c.lng !== "" && c.lng !== null && c.lng !== undefined ? Number(c.lng) : "",
    Number(c.radiusMeters) || 150,
    c.addressNote || "",
    c.active === false ? false : true,
    c.createdAt || new Date().toISOString(),
    c.updatedAt || new Date().toISOString()
  ];
}

function deserializeClass_(rowObj) {
  let schedules = [];
  try {
    schedules = JSON.parse(rowObj.schedulesJson || "[]");
  } catch (e) {
    schedules = [];
  }
  return {
    id: String(rowObj.id || ""),
    name: String(rowObj.name || ""),
    studentInfo: String(rowObj.studentInfo || ""),
    tuitionFee: Number(rowObj.tuitionFee) || 0,
    schedules: Array.isArray(schedules) ? schedules : [],
    lat: rowObj.lat === "" || rowObj.lat === null ? null : Number(rowObj.lat),
    lng: rowObj.lng === "" || rowObj.lng === null ? null : Number(rowObj.lng),
    radiusMeters: Number(rowObj.radiusMeters) || 150,
    addressNote: String(rowObj.addressNote || ""),
    active: rowObj.active !== false && rowObj.active !== "FALSE",
    createdAt: String(rowObj.createdAt || ""),
    updatedAt: String(rowObj.updatedAt || "")
  };
}

function serializeSession_(s) {
  return [
    s.id || "",
    s.classId || "",
    s.className || "",
    Number(s.tuitionFee) || 0,
    s.date || "",
    s.time || "",
    s.dayLabel || "",
    s.scheduleSlot || "",
    s.checkedAtIso || new Date().toISOString(),
    s.lat !== "" && s.lat !== null && s.lat !== undefined ? Number(s.lat) : "",
    s.lng !== "" && s.lng !== null && s.lng !== undefined ? Number(s.lng) : "",
    s.accuracy !== "" && s.accuracy !== null && s.accuracy !== undefined ? Number(s.accuracy) : "",
    s.distanceMeters !== "" && s.distanceMeters !== null && s.distanceMeters !== undefined ? Number(s.distanceMeters) : "",
    s.mapsUrl || "",
    s.note || ""
  ];
}

function findRowById_(sheet, id) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return -1;
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(id)) {
      return i + 2;
    }
  }
  return -1;
}

function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    if (!checkPin_(params.pin)) {
      return jsonResponse_({ ok: false, error: "Sai mã PIN bảo mật." });
    }
    const action = params.action || "getAll";
    const { classesSheet, sessionsSheet } = ensureSheets_();

    if (action === "ping") {
      return jsonResponse_({
        ok: true,
        account: Session.getEffectiveUser().getEmail() || "danhxaynha@gmail.com",
        spreadsheetName: SpreadsheetApp.getActiveSpreadsheet().getName()
      });
    }

    const classes = readTable_(classesSheet, CLASS_HEADERS).map(deserializeClass_);
    const sessions = readTable_(sessionsSheet, SESSION_HEADERS).map((s) => ({
      id: String(s.id || ""),
      classId: String(s.classId || ""),
      className: String(s.className || ""),
      tuitionFee: Number(s.tuitionFee) || 0,
      date: formatSheetDate_(s.date),
      time: formatSheetTime_(s.time),
      dayLabel: String(s.dayLabel || ""),
      scheduleSlot: String(s.scheduleSlot || ""),
      checkedAtIso: String(s.checkedAtIso || ""),
      lat: s.lat === "" || s.lat === null ? null : Number(s.lat),
      lng: s.lng === "" || s.lng === null ? null : Number(s.lng),
      accuracy: s.accuracy === "" || s.accuracy === null ? null : Number(s.accuracy),
      distanceMeters: s.distanceMeters === "" || s.distanceMeters === null ? null : Number(s.distanceMeters),
      mapsUrl: String(s.mapsUrl || ""),
      note: String(s.note || "")
    }));

    return jsonResponse_({ ok: true, classes, sessions });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  }
}

function formatSheetDate_(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, "Asia/Ho_Chi_Minh", "yyyy-MM-dd");
  }
  return String(val || "");
}

function formatSheetTime_(val) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, "Asia/Ho_Chi_Minh", "HH:mm:ss");
  }
  return String(val || "");
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    if (!checkPin_(body.pin)) {
      return jsonResponse_({ ok: false, error: "Sai mã PIN bảo mật." });
    }

    const action = body.action;
    const { classesSheet, sessionsSheet } = ensureSheets_();

    if (action === "upsertClass") {
      const cls = body.data;
      const rowValues = serializeClass_(cls);
      const existingRow = findRowById_(classesSheet, cls.id);
      if (existingRow > 0) {
        classesSheet.getRange(existingRow, 1, 1, CLASS_HEADERS.length).setValues([rowValues]);
      } else {
        classesSheet.appendRow(rowValues);
      }
      return jsonResponse_({ ok: true });
    }

    if (action === "deleteClass") {
      const existingRow = findRowById_(classesSheet, body.id);
      if (existingRow > 0) {
        classesSheet.deleteRow(existingRow);
      }
      return jsonResponse_({ ok: true });
    }

    if (action === "addSession") {
      const s = body.data;
      const existingRow = findRowById_(sessionsSheet, s.id);
      const rowValues = serializeSession_(s);
      if (existingRow > 0) {
        sessionsSheet.getRange(existingRow, 1, 1, SESSION_HEADERS.length).setValues([rowValues]);
      } else {
        sessionsSheet.appendRow(rowValues);
      }
      return jsonResponse_({ ok: true });
    }

    if (action === "deleteSession") {
      const existingRow = findRowById_(sessionsSheet, body.id);
      if (existingRow > 0) {
        sessionsSheet.deleteRow(existingRow);
      }
      return jsonResponse_({ ok: true });
    }

    if (action === "syncBatch") {
      const classes = Array.isArray(body.classes) ? body.classes : [];
      const sessions = Array.isArray(body.sessions) ? body.sessions : [];

      classes.forEach((cls) => {
        const rowValues = serializeClass_(cls);
        const existingRow = findRowById_(classesSheet, cls.id);
        if (existingRow > 0) {
          classesSheet.getRange(existingRow, 1, 1, CLASS_HEADERS.length).setValues([rowValues]);
        } else {
          classesSheet.appendRow(rowValues);
        }
      });

      sessions.forEach((s) => {
        const rowValues = serializeSession_(s);
        const existingRow = findRowById_(sessionsSheet, s.id);
        if (existingRow > 0) {
          sessionsSheet.getRange(existingRow, 1, 1, SESSION_HEADERS.length).setValues([rowValues]);
        } else {
          sessionsSheet.appendRow(rowValues);
        }
      });

      return jsonResponse_({ ok: true });
    }

    return jsonResponse_({ ok: false, error: "Hành động không hợp lệ: " + action });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  }
}
