/**
 * بک‌اند سرورلس سامانه «نوشدارو قبل مرگ سهراب» — نسخه نهایی ویراست‌شده
 * بستر: Google Apps Script + Google Sheets + Google Drive + Gmail
 */

const ADMIN_PASSWORD = "pishran1405"; // <--- پیش از انتشار، رمز عبور پنل مدیریت را تغییر دهید
const RECEIPTS_FOLDER_NAME = "Nooshdaroo_Receipts";

const SHEETS = {
  REGS: "Registrations",
  SETTINGS: "Settings",
  ANNS: "Announcements",
  RES: "Resources",
  CMTS: "Comments"
};

function normalizeDigits(str) {
  return String(str == null ? "" : str)
    .replace(/[۰-۹]/g, function (d) { return String("۰۱۲۳۴۵۶۷۸۹".indexOf(d)); })
    .replace(/[٠-٩]/g, function (d) { return String("٠١٢٣٤٥٦٧٨٩".indexOf(d)); });
}

function getSS() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureStructure(ss);
  return ss;
}

function ensureStructure(ss) {
  if (!ss.getSheetByName(SHEETS.REGS)) {
    const sh = ss.insertSheet(SHEETS.REGS);
    sh.appendRow([
      "trackingCode", "fullName", "university", "studentId",
      "major", "phone", "email", "receiptUrl", "status", "adminNote", "createdAt"
    ]);
  }
  if (!ss.getSheetByName(SHEETS.SETTINGS)) {
    const sh = ss.insertSheet(SHEETS.SETTINGS);
    sh.appendRow(["key", "value"]);
    const defaults = {
      registrationOpen: "true",
      capacity: "50",
      tuitionText: "۱۵۰٬۰۰۰ تومان",
      cardNumber: "۶۰۳۷-۹۹۷۵-۰۰۰۰-۱۲۳۴",
      cardOwner: "به نام برگزارکننده دوره",
      sessionsCount: "۴ نشست تعاملی",
      classLink: "",
      classNote: "ثبت‌نام شما تأیید شده است. لینک ورود به کلاس چند ساعت پیش از شروع نشست در همین بخش قرار می‌گیرد.",
      groupLink: "",
      autoApproveComments: "false",
      autoSendEmail: "true",
      emailApproveSubject: "تأیید ثبت‌نام در دوره نوشدارو قبل مرگ سهراب",
      emailApproveBody: "سلام {{نام}} عزیز،\n\nثبت‌نام شما با کد پیگیری {{کد_پیگیری}} تأیید شد.\nلینک گروه دوره: {{لینک_گروه}}\n\nبرای دریافت جزوه‌های پیش‌نیاز و لینک کلاس مجازی، کد پیگیری خود را در بخش پیگیری وضعیت سامانه وارد کنید.",
      emailRejectSubject: "نیاز به بررسی مجدد فیش واریزی — نوشدارو قبل مرگ سهراب",
      emailRejectBody: "سلام {{نام}} عزیز،\n\nفیش واریزی شما با کد پیگیری {{کد_پیگیری}} تأیید نشد.\nتوضیح: {{دلیل}}"
    };
    Object.keys(defaults).forEach((k) => sh.appendRow([k, defaults[k]]));
  }
  if (!ss.getSheetByName(SHEETS.ANNS)) {
    const sh = ss.insertSheet(SHEETS.ANNS);
    sh.appendRow(["id", "title", "text", "date", "active"]);
    sh.appendRow([
      "ann-1",
      "آغاز نام‌نویسی دوره",
      "ظرفیت دوره محدود است. پس از تأیید فیش، جزوه‌ها و لینک کلاس در بخش پیگیری فعال می‌شود.",
      Utilities.formatDate(new Date(), "Asia/Tehran", "yyyy/MM/dd"),
      "true"
    ]);
  }
  if (!ss.getSheetByName(SHEETS.RES)) {
    const sh = ss.insertSheet(SHEETS.RES);
    sh.appendRow(["id", "title", "description", "url"]);
  }
  if (!ss.getSheetByName(SHEETS.CMTS)) {
    const sh = ss.insertSheet(SHEETS.CMTS);
    sh.appendRow(["id", "alias", "text", "date", "approved"]);
  }
}

function doGet() {
  return jsonOut({ ok: true, service: "Nooshdaroo Portal API v6" });
}

function doPost(e) {
  try {
    const payload = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    const action = payload.action;
    const ss = getSS();

    switch (action) {
      case "getPublicData":
        return jsonOut(handlePublicData(ss));
      case "register":
        return jsonOut(handleRegister(ss, payload));
      case "track":
        return jsonOut(handleTrack(ss, payload));
      case "addComment":
        return jsonOut(handleAddComment(ss, payload));
      case "adminLogin":
        return jsonOut(handleAdminLogin(payload));
      case "adminGetAll":
        verifyToken(payload.token);
        return jsonOut(handleAdminGetAll(ss));
      case "adminUpdateStatus":
        verifyToken(payload.token);
        return jsonOut(handleUpdateStatus(ss, payload));
      case "adminDeleteRegistration":
        verifyToken(payload.token);
        return jsonOut(handleDeleteReg(ss, payload));
      case "adminSaveSettings":
        verifyToken(payload.token);
        return jsonOut(handleSaveSettings(ss, payload.settings || {}));
      case "adminSaveAnnouncements":
        verifyToken(payload.token);
        return jsonOut(handleSaveTable(ss, SHEETS.ANNS, ["id", "title", "text", "date", "active"], payload.announcements || []));
      case "adminSaveResources":
        verifyToken(payload.token);
        return jsonOut(handleSaveTable(ss, SHEETS.RES, ["id", "title", "description", "url"], payload.resources || []));
      case "adminUpdateComment":
        verifyToken(payload.token);
        return jsonOut(handleUpdateComment(ss, payload));
      default:
        throw new Error("عملیات نامعتبر است.");
    }
  } catch (err) {
    return jsonOut({ ok: false, error: err.message || String(err) });
  }
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function readSettings(ss) {
  const rows = ss.getSheetByName(SHEETS.SETTINGS).getDataRange().getValues();
  const obj = {};
  for (let i = 1; i < rows.length; i++) {
    const k = rows[i][0];
    let v = rows[i][1];
    if (v === "true" || v === true) v = true;
    else if (v === "false" || v === false) v = false;
    obj[k] = v;
  }
  return obj;
}

function readTable(ss, sheetName) {
  const rows = ss.getSheetByName(sheetName).getDataRange().getValues();
  if (rows.length < 2) return [];
  const headers = rows[0];
  return rows.slice(1).map((r) => {
    const item = {};
    headers.forEach((h, i) => {
      let v = r[i];
      if (v === "true" || v === true) v = true;
      else if (v === "false" || v === false) v = false;
      item[h] = v;
    });
    return item;
  });
}

function handlePublicData(ss) {
  const settings = readSettings(ss);
  const regs = readTable(ss, SHEETS.REGS);
  const approvedCount = regs.filter((r) => r.status === "approved").length;
  const capacity = Number(normalizeDigits(settings.capacity || 50)) || 50;

  return {
    ok: true,
    settings: {
      registrationOpen: Boolean(settings.registrationOpen),
      capacity,
      tuitionText: settings.tuitionText,
      cardNumber: settings.cardNumber,
      cardOwner: settings.cardOwner,
      sessionsCount: settings.sessionsCount
    },
    stats: {
      approvedCount,
      totalCount: regs.length,
      remaining: Math.max(0, capacity - approvedCount)
    },
    announcements: readTable(ss, SHEETS.ANNS).filter((a) => a.active),
    comments: readTable(ss, SHEETS.CMTS).filter((c) => c.approved).reverse()
  };
}

function saveReceiptToDrive(base64Data, trackingCode) {
  if (!base64Data || !base64Data.startsWith("data:image")) return "";
  const parts = base64Data.split(",");
  const mimeMatch = parts[0].match(/:(.*?);/);
  const mime = mimeMatch ? mimeMatch[1] : "image/jpeg";
  const bytes = Utilities.base64Decode(parts[1]);
  const blob = Utilities.newBlob(bytes, mime, trackingCode + "_receipt.jpg");

  const it = DriveApp.getFoldersByName(RECEIPTS_FOLDER_NAME);
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder(RECEIPTS_FOLDER_NAME);

  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getUrl();
}

function handleRegister(ss, p) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const fullName = String(p.fullName || "").trim();
    const university = String(p.university || "").trim();
    const studentId = normalizeDigits(p.studentId || "").trim();
    const major = String(p.major || "").trim();
    const phone = normalizeDigits(p.phone || "").trim();
    const email = String(p.email || "").trim();
    if (!fullName || !university || !studentId || !major || !phone || !email) {
      throw new Error("لطفاً تمامی فیلدهای ضروری را تکمیل کنید.");
    }

    const settings = readSettings(ss);
    const regs = readTable(ss, SHEETS.REGS);
    const approvedCount = regs.filter((r) => r.status === "approved").length;
    const capacity = Number(normalizeDigits(settings.capacity || 9999)) || 9999;
    if (!settings.registrationOpen || approvedCount >= capacity) {
      throw new Error("ظرفیت دوره تکمیل شده یا ثبت‌نام بسته است.");
    }

    const dup = regs.find(
      (r) => normalizeDigits(r.studentId).trim().toLowerCase() === studentId.toLowerCase() && r.status !== "rejected"
    );
    if (dup) {
      throw new Error("شماره دانشجویی شما پیش‌تر ثبت شده است. لطفاً وضعیت خود را از بخش پیگیری استعلام بگیرید.");
    }

    const existing = {};
    regs.forEach((r) => { existing[String(r.trackingCode)] = true; });
    let code = "";
    do {
      code = "NSH-" + Math.floor(10000 + Math.random() * 90000);
    } while (existing[code]);

    const receiptUrl = saveReceiptToDrive(p.receiptBase64, code);
    const nowStr = Utilities.formatDate(new Date(), "Asia/Tehran", "yyyy/MM/dd - HH:mm");

    // پیشوند آپاستروف برای جلوگیری از حذف صفر ابتدای شماره تماس و شماره دانشجویی در Google Sheets
    ss.getSheetByName(SHEETS.REGS).appendRow([
      code,
      fullName,
      university,
      "'" + studentId,
      major,
      "'" + phone,
      email,
      receiptUrl,
      "pending",
      "",
      nowStr
    ]);
    return { ok: true, trackingCode: code };
  } finally {
    lock.releaseLock();
  }
}

function handleTrack(ss, p) {
  const q = normalizeDigits(p.query || "").trim().toLowerCase();
  const regs = readTable(ss, SHEETS.REGS);
  const found = regs.slice().reverse().find(
    (r) =>
      normalizeDigits(r.trackingCode).toLowerCase() === q ||
      normalizeDigits(r.studentId).toLowerCase() === q
  );
  if (!found) throw new Error("ثبت‌نامی با این کد پیگیری یا شماره دانشجویی یافت نشد.");

  const res = {
    ok: true,
    record: {
      trackingCode: found.trackingCode,
      fullName: found.fullName,
      university: found.university,
      major: found.major,
      status: found.status,
      adminNote: found.adminNote,
      createdAt: found.createdAt
    }
  };
  if (found.status === "approved") {
    const settings = readSettings(ss);
    res.classInfo = {
      classLink: settings.classLink || "",
      classNote: settings.classNote || "",
      groupLink: settings.groupLink || ""
    };
    res.resources = readTable(ss, SHEETS.RES);
  }
  return res;
}

function handleAddComment(ss, p) {
  const settings = readSettings(ss);
  const approved = Boolean(settings.autoApproveComments);
  const dateStr = Utilities.formatDate(new Date(), "Asia/Tehran", "yyyy/MM/dd");
  const alias = String(p.alias || "").trim().slice(0, 40);
  const text = String(p.text || "").trim().slice(0, 450);
  if (!alias || !text) throw new Error("نام مستعار و متن دیدگاه الزامی است.");
  ss.getSheetByName(SHEETS.CMTS).appendRow([
    "cmt-" + Date.now(),
    alias,
    text,
    dateStr,
    approved ? "true" : "false"
  ]);
  return {
    ok: true,
    approved,
    message: approved
      ? "دیدگاه شما ثبت و منتشر شد."
      : "دیدگاه شما ثبت شد و پس از تأیید مدیر روی سامانه نمایش داده می‌شود."
  };
}

function handleAdminLogin(p) {
  if (p.password !== ADMIN_PASSWORD) throw new Error("رمز عبور نادرست است.");
  const token = Utilities.base64Encode(ADMIN_PASSWORD + "::nooshdaroo");
  return { ok: true, token };
}

function verifyToken(token) {
  const expected = Utilities.base64Encode(ADMIN_PASSWORD + "::nooshdaroo");
  if (token !== expected) throw new Error("نشست مدیریت نامعتبر است.");
}

function handleAdminGetAll(ss) {
  return {
    ok: true,
    settings: readSettings(ss),
    announcements: readTable(ss, SHEETS.ANNS),
    resources: readTable(ss, SHEETS.RES),
    registrations: readTable(ss, SHEETS.REGS).reverse(),
    comments: readTable(ss, SHEETS.CMTS).reverse()
  };
}

function applyTemplate(tpl, vars) {
  return String(tpl || "")
    .replace(/\{\{نام\}\}/g, vars.fullName || "")
    .replace(/\{\{کد_پیگیری\}\}/g, vars.trackingCode || "")
    .replace(/\{\{شماره_دانشجویی\}\}/g, vars.studentId || "")
    .replace(/\{\{لینک_گروه\}\}/g, vars.groupLink || "—")
    .replace(/\{\{دلیل\}\}/g, vars.reason || "—");
}

function handleUpdateStatus(ss, p) {
  const sh = ss.getSheetByName(SHEETS.REGS);
  const rows = sh.getDataRange().getValues();
  let targetRow = -1;
  let rec = null;

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(p.trackingCode)) {
      targetRow = i + 1;
      rec = {
        trackingCode: rows[i][0],
        fullName: rows[i][1],
        studentId: rows[i][3],
        email: rows[i][6]
      };
      break;
    }
  }
  if (targetRow === -1) throw new Error("رکورد یافت نشد.");

  sh.getRange(targetRow, 9).setValue(p.status);
  sh.getRange(targetRow, 10).setValue(p.adminNote || "");

  let emailSent = false;
  let emailError = "";
  const settings = readSettings(ss);
  if (settings.autoSendEmail && rec.email && (p.status === "approved" || p.status === "rejected")) {
    const vars = {
      fullName: rec.fullName,
      trackingCode: rec.trackingCode,
      studentId: rec.studentId,
      groupLink: settings.groupLink,
      reason: p.adminNote
    };
    const subject = applyTemplate(
      p.status === "approved" ? settings.emailApproveSubject : settings.emailRejectSubject,
      vars
    );
    const body = applyTemplate(
      p.status === "approved" ? settings.emailApproveBody : settings.emailRejectBody,
      vars
    );
    try {
      MailApp.sendEmail(rec.email, subject, body);
      emailSent = true;
    } catch (mailErr) {
      emailError = mailErr.message || String(mailErr);
    }
  }

  return { ok: true, emailSent, emailError };
}

function handleDeleteReg(ss, p) {
  const sh = ss.getSheetByName(SHEETS.REGS);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(p.trackingCode)) {
      sh.deleteRow(i + 1);
      return { ok: true };
    }
  }
  throw new Error("رکورد یافت نشد.");
}

function handleSaveSettings(ss, newSettings) {
  const sh = ss.getSheetByName(SHEETS.SETTINGS);
  const rows = sh.getDataRange().getValues();
  const map = {};
  for (let i = 1; i < rows.length; i++) map[rows[i][0]] = i + 1;

  Object.keys(newSettings).forEach((k) => {
    const val = typeof newSettings[k] === "boolean" ? String(newSettings[k]) : newSettings[k];
    if (map[k]) sh.getRange(map[k], 2).setValue(val);
    else sh.appendRow([k, val]);
  });
  return { ok: true };
}

function handleSaveTable(ss, sheetName, cols, items) {
  const sh = ss.getSheetByName(sheetName);
  sh.clearContents();
  const matrix = [cols];
  items.forEach((item) => {
    matrix.push(cols.map((c) => (typeof item[c] === "boolean" ? String(item[c]) : item[c] ?? "")));
  });
  sh.getRange(1, 1, matrix.length, cols.length).setValues(matrix);
  return { ok: true };
}

function handleUpdateComment(ss, p) {
  const sh = ss.getSheetByName(SHEETS.CMTS);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(p.id)) {
      if (p.delete) sh.deleteRow(i + 1);
      else sh.getRange(i + 1, 5).setValue(p.approved ? "true" : "false");
      return { ok: true };
    }
  }
  throw new Error("دیدگاه یافت نشد.");
}
