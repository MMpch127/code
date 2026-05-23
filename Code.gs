const SHEET_ID = '15qKMoxyTBEKD4hqYK_fzR5xhKlAzNZbfwHPxPXm5Pr4';
const FOLDER_ID = '1VjGwYxmRYdJbPh4cEyU1xtM-RyEKlIus';

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('ระบบบันทึกข้อมูลกลุ่มบริหารกิจการนักเรียน')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

function setupDatabase() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  createSheetIfMissing_(ss, 'users', ['timestamp', 'username', 'password_hash', 'display_name', 'role', 'status']);
  createSheetIfMissing_(ss, 'auth_logs', ['timestamp', 'action', 'username', 'detail']);
  createSheetIfMissing_(ss, 'events', ['timestamp', 'type', 'payload']);

  const users = ss.getSheetByName('users');
  if (users.getLastRow() === 1) {
    users.appendRow([new Date(), 'admin', hash_('12345678'), 'ผู้ดูแลระบบ', 'admin', 'active']);
  }
  return { ok: true };
}

function createSheetIfMissing_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.appendRow(headers);
  }
}

function hash_(text) {
  const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8);
  return raw.map(b => ('0' + (b & 0xFF).toString(16)).slice(-2)).join('');
}

function registerUser(payload) {
  const { username, password, displayName } = payload;
  if (!username || !password) throw new Error('กรุณากรอกชื่อผู้ใช้และรหัสผ่าน');
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const users = ss.getSheetByName('users');
  const data = users.getDataRange().getValues();
  const existed = data.slice(1).some(r => String(r[1]).toLowerCase() === String(username).toLowerCase());
  if (existed) throw new Error('ชื่อผู้ใช้นี้มีอยู่แล้ว');
  users.appendRow([new Date(), username, hash_(password), displayName || username, 'member', 'active']);
  appendAuthLog_('register', username, 'สมัครสมาชิกสำเร็จ');
  backupToDrive_('register', payload);
  return { ok: true, message: 'สมัครสมาชิกสำเร็จ' };
}

function resetPassword(payload) {
  const { username, newPassword } = payload;
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const users = ss.getSheetByName('users');
  const data = users.getDataRange().getValues();
  let foundRow = -1;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][1]).toLowerCase() === String(username).toLowerCase()) {
      foundRow = i + 1;
      break;
    }
  }
  if (foundRow === -1) throw new Error('ไม่พบชื่อผู้ใช้นี้');
  users.getRange(foundRow, 3).setValue(hash_(newPassword));
  appendAuthLog_('reset_password', username, 'รีเซ็ตรหัสผ่านสำเร็จ');
  backupToDrive_('reset_password', { username });
  return { ok: true, message: 'รีเซ็ตรหัสผ่านสำเร็จ' };
}

function adminLogin(payload) {
  const { username, password } = payload;
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const users = ss.getSheetByName('users');
  const data = users.getDataRange().getValues();
  const h = hash_(password || '');
  const user = data.slice(1).find(r => String(r[1]).toLowerCase() === String(username).toLowerCase() && r[2] === h && r[4] === 'admin');
  appendAuthLog_(user ? 'admin_login_success' : 'admin_login_failed', username || '-', 'เข้าสู่ระบบผู้ดูแล');
  return { ok: !!user };
}

function appendAuthLog_(action, username, detail) {
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName('auth_logs');
  sh.appendRow([new Date(), action, username, detail]);
}

function backupToDrive_(type, payload) {
  const folder = DriveApp.getFolderById(FOLDER_ID);
  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
  folder.createFile(`${type}_${stamp}.json`, JSON.stringify({ timestamp: new Date(), type, payload }, null, 2), MimeType.PLAIN_TEXT);
}

function getDashboardSummary() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const auth = ss.getSheetByName('auth_logs').getDataRange().getValues();
  const events = ss.getSheetByName('events').getLastRow() - 1;
  const registerCount = auth.slice(1).filter(r => r[1] === 'register').length;
  const resetCount = auth.slice(1).filter(r => r[1] === 'reset_password').length;
  return {
    registerCount,
    resetCount,
    events: Math.max(events, 0),
    onlineCount: Math.floor(Math.random() * 20) + 5,
  };
}
