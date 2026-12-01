const SHEET_ID = "1eIaHRP7dVY3wBhFo2VYOrRFRI4jUlVy7FEr93GT0HgQ";

function doPost(e) {
  const data = JSON.parse(e.postData.contents);
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const admins = ensureSheet(ss, "Admins", ["Email", "PasswordHash", "OtpCode", "OtpExpires"]);
  const licenses = ensureSheet(ss, "Licenses", ["HWID", "Key", "Type", "CreatedAt", "ExpiresAt"]);

  cleanupExpired(licenses);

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
      licenses.appendRow([data.hwid, data.key, data.type, new Date().toISOString(), data.expiresAt || "NEVER"]);
      return json({ ok: true });
    case "list_licenses":
      return json({ ok: true, rows: licenses.getDataRange().getValues().slice(1) });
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

function cleanupExpired(licenses) {
  const rows = licenses.getDataRange().getValues();
  const now = new Date();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (rows[i][2] === "1M" && rows[i][4] && new Date(rows[i][4]) < now) {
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
