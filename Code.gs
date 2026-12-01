const SHEET_ID = "1eIaHRP7dVY3wBhFo2VYOrRFRI4jUlVy7FEr93GT0HgQ";

function doPost(e) {
  const data = JSON.parse(e.postData.contents);
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const admins = ss.getSheetByName("Admins") || ensureSheet(ss, "Admins", ["Email", "PasswordHash", "OtpCode", "OtpExpires"]);
  const licenses = ss.getSheetByName("Licenses") || ensureSheet(ss, "Licenses", ["HWID", "Key", "Type", "CreatedAt", "ExpiresAt", "Status"]);
  const history = ss.getSheetByName("KeyHistory") || ensureSheet(ss, "KeyHistory", ["Timestamp", "Action", "Key", "HWID", "Note"]);

  switch (data.action) {
    case "login":
      return json(handleLogin(admins, data.email, data.passwordHash));
    case "forgot_password":
      return json(handleForgotPassword(admins, data.email));
    case "reset_password":
      return json(handleResetPassword(admins, data.email, data.otp, data.newPasswordHash));
    case "add_admin":
      return json(handleAddAdmin(admins, data.email, data.passwordHash));
    case "save_license":
      cleanupExpired(licenses, history);
      licenses.appendRow([data.hwid, data.key, data.type, new Date().toISOString(), data.expiresAt || "NEVER", "ACTIVE"]);
      history.appendRow([new Date().toISOString(), "CREATED", data.key, data.hwid, data.type]);
      return json({ ok: true });
    case "revoke_key":
      return json(handleRevokeKey(licenses, history, data.key, data.note || "Vi phạm"));
    case "verify_and_bind":
      return json(handleVerifyAndBind(licenses, history, data.key, data.hwid));
    case "reset_hwid":
      return json(handleResetHwid(licenses, history, data.licenseKey, data.resetKey, data.newHwid));
    case "list_licenses":
      return json({ ok: true, rows: licenses.getDataRange().getValues().slice(1) });
    case "list_history":
      return json({ ok: true, rows: history.getDataRange().getValues().slice(1) });
    default:
      return json({ ok: false, error: "Unknown action" });
  }
}

function ensureSheet(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
  }
  return sh;
}

function handleResetHwid(licenses, history, licenseKey, resetKey, newHwid) {
  const rows = licenses.getDataRange().getValues();
  const now = new Date();
  let licRow = -1, resetRow = -1;

  for (let i = 1; i < rows.length; i++) {
    const k = String(rows[i][1]).trim();
    if (k === String(licenseKey).trim()) licRow = i;
    if (k === String(resetKey).trim()) resetRow = i;
  }

  if (resetRow === -1 || String(rows[resetRow][2]).trim() !== "RESET" || String(rows[resetRow][5] || "ACTIVE").trim() !== "ACTIVE") {
    return { ok: false, error: "Key Reset không hợp lệ hoặc đã được sử dụng!" };
  }
  if (licRow === -1 || String(rows[licRow][5] || "ACTIVE").trim() === "REVOKED") {
    return { ok: false, error: "License Key không tồn tại hoặc đã bị thu hồi!" };
  }

  const lastReset = rows[licRow][6];
  if (lastReset && (now - new Date(lastReset)) < 14 * 86400000) {
    return { ok: false, error: "Mỗi key chỉ được reset thiết bị 1 lần mỗi 14 ngày!" };
  }

  const targetHwid = newHwid && String(newHwid).trim() ? String(newHwid).trim().toUpperCase() : "AUTO";
  licenses.getRange(resetRow + 1, 6).setValue("USED");
  licenses.getRange(licRow + 1, 1).setValue(targetHwid);
  licenses.getRange(licRow + 1, 7).setValue(now.toISOString());
  history.appendRow([now.toISOString(), "HWID_RESET", licenseKey, targetHwid, "Dùng key reset: " + resetKey]);
  return { ok: true, message: "Reset thiết bị thành công! Bạn có thể kích hoạt lại trên máy mới." };
}

function handleVerifyAndBind(licenses, history, key, hwid) {
  const rows = licenses.getDataRange().getValues();
  const now = new Date();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][1]).trim() === String(key).trim()) {
      const boundHwid = String(rows[i][0]).trim();
      const type = String(rows[i][2]).trim();
      const exp = rows[i][4];
      const status = String(rows[i][5] || "ACTIVE").trim();

      if (status === "REVOKED") return { ok: false, error: "Key đã bị thu hồi do vi phạm chính sách!" };
      if (type === "1M" && exp && exp !== "NEVER" && new Date(exp) < now) {
        licenses.getRange(i + 1, 6).setValue("REVOKED");
        history.appendRow([now.toISOString(), "EXPIRED_REVOKED", key, boundHwid, "Hết hạn 1 tháng"]);
        return { ok: false, error: "Key 1 tháng đã hết hạn!" };
      }
      if (boundHwid === "AUTO" || boundHwid === "") {
        licenses.getRange(i + 1, 1).setValue(hwid);
        history.appendRow([now.toISOString(), "BOUND", key, hwid, "Gắn thiết bị lần đầu"]);
        return { ok: true };
      }
      if (boundHwid !== hwid) {
        licenses.getRange(i + 1, 6).setValue("REVOKED");
        history.appendRow([now.toISOString(), "VIOLATION_REVOKED", key, hwid, "Phát hiện 1 Key 2 máy (gốc: " + boundHwid + ")"]);
        return { ok: false, error: "Phát hiện 1 Key dùng trên 2 thiết bị! Key đã bị thu hồi." };
      }
      return { ok: true };
    }
  }
  return { ok: false, error: "Key không tồn tại trên hệ thống!" };
}

function handleRevokeKey(licenses, history, key, note) {
  const rows = licenses.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][1]).trim() === String(key).trim()) {
      licenses.getRange(i + 1, 6).setValue("REVOKED");
      history.appendRow([new Date().toISOString(), "REVOKED", key, rows[i][0], note]);
      return { ok: true, message: "Đã thu hồi key: " + key };
    }
  }
  return { ok: false, error: "Không tìm thấy key." };
}

function cleanupExpired(licenses, history) {
  const rows = licenses.getDataRange().getValues();
  const now = new Date();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (rows[i][2] === "1M" && rows[i][4] && new Date(rows[i][4]) < now) {
      history.appendRow([now.toISOString(), "EXPIRED_DELETED", rows[i][1], rows[i][0], "Hết hạn 1 tháng"]);
      licenses.deleteRow(i + 1);
    }
  }
}

function handleLogin(admins, email, passwordHash) {
  const rows = admins.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).toLowerCase() === String(email).toLowerCase() && rows[i][1] === passwordHash) {
      return { ok: true };
    }
  }
  return { ok: false, error: "Sai Gmail hoặc mật khẩu Admin." };
}

function handleForgotPassword(admins, email) {
  const rows = admins.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).toLowerCase() === String(email).toLowerCase()) {
      const otp = String(Math.floor(100000 + Math.random() * 900000));
      const exp = new Date(Date.now() + 10 * 60 * 1000).toISOString();
      admins.getRange(i + 1, 3).setValue(otp);
      admins.getRange(i + 1, 4).setValue(exp);
      MailApp.sendEmail(email, "Mini Game Hub - Mã OTP đặt lại mật khẩu Admin", `Mã OTP của bạn là: ${otp} (hiệu lực 10 phút).`);
      return { ok: true, message: "Đã gửi mã OTP về Gmail Admin." };
    }
  }
  return { ok: false, error: "Gmail không tồn tại trong danh sách Admin." };
}

function handleResetPassword(admins, email, otp, newPasswordHash) {
  const rows = admins.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).toLowerCase() === String(email).toLowerCase()) {
      if (String(rows[i][2]) !== String(otp) || new Date(rows[i][3]) < new Date()) {
        return { ok: false, error: "Mã OTP không đúng hoặc đã hết hạn." };
      }
      admins.getRange(i + 1, 2).setValue(newPasswordHash);
      admins.getRange(i + 1, 3).setValue("");
      return { ok: true, message: "Đổi mật khẩu thành công!" };
    }
  }
  return { ok: false, error: "Không tìm thấy Admin." };
}

function handleAddAdmin(admins, email, passwordHash) {
  admins.appendRow([email, passwordHash, "", ""]);
  return { ok: true, message: "Đã thêm Admin mới." };
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
