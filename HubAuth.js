/** VIBGYOR Control Center: IDs and passwords are checked there, not in this app's sheet. */
const HUB_URL = 'https://script.google.com/macros/s/AKfycbxTx2q9ri1BFTnKXEW17euSr-3dNHCzfzRh9zZgbRRZS4qHa2bMRDJyEeMOOzQSAbde/exec';
const HUB_SYSTEM_ID = 'ATTENDANCE';

function hubCall_(body) {
  body.systemId = HUB_SYSTEM_ID;
  const res = UrlFetchApp.fetch(HUB_URL, {
    method: 'post', contentType: 'application/json', payload: JSON.stringify(body), muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) throw new Error('Control Center is not reachable (' + res.getResponseCode() + ').');
  return JSON.parse(res.getContentText());
}

/** Run ONCE from the editor to allow this project to call the Control Center. */
function authorizeHub() {
  Logger.log(UrlFetchApp.fetch(HUB_URL, { method: 'post', contentType: 'application/json', payload: '{"action":"ping"}' }).getContentText());
}

/** Attendance login screen: Control Center username / email + password. */
function login(identifier, password) {
  try {
    const r = hubCall_({ action: 'login', identifier: String(identifier || '').trim(), password: String(password || '') });
    if (!r.ok) {
      const who = String(identifier).substring(0, 40);
      logActivity_("", "Account", "Login failed", r.error + " (ID '" + who + "')", { result: "Failed", actorName: who });
      return { status: "error", message: r.error };
    }
    return attendanceUser_(r.user, "Logged in");
  } catch (e) {
    Logger.log('login error: ' + e.message);
    return { status: "error", message: 'Server error: ' + e.message };
  }
}

/** Opened from the Control Center with ?sso=... */
function ssoLogin(sso) {
  try {
    const r = hubCall_({ action: 'sso_verify', sso: String(sso || '') });
    if (!r.ok) return { status: "error", message: r.error };
    return attendanceUser_(r.user, "Logged in from Control Center");
  } catch (e) {
    Logger.log('ssoLogin error: ' + e.message);
    return { status: "error", message: 'Server error: ' + e.message };
  }
}

/**
 * Finds the employee for a Control Center user. Employee ID = username or user ID (U0002), any case; else same email.
 * Name and role stay as written in the Employees sheet.
 */
function attendanceUser_(hubUser, note) {
  const data = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Employees").getDataRange().getValues();
  const col = empCols_(data[0]);
  const norm = function (v) { return String(v || '').trim().toLowerCase(); };
  const username = norm(hubUser.username), userId = norm(hubUser.userId), email = norm(hubUser.email);
  const rows = data.slice(1);
  const row = rows.filter(function (r) { return username && norm(r[col.id]) === username; })[0]
           || rows.filter(function (r) { return userId && norm(r[col.id]) === userId; })[0]
           || rows.filter(function (r) { return email && norm(r[col.email]) === email; })[0];
  if (!row) return { status: "error", message: "No employee record for '" + hubUser.username + "'. Ask the admin to add it in Attendance." };
  logActivity_(String(row[col.id]), "Account", "Login", note);
  return { status: "success", employeeId: row[col.id], name: row[col.name], role: row[col.role] };
}
