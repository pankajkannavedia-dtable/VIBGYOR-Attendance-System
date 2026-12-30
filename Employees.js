/**
 * EMPLOYEE MANAGEMENT (admin only): list, add, edit, remove.
 * Employees sheet: columns are found by their header name (ID, Name, Password, Role, Email); if a header
 * isn't recognised the original positions are used (A id, B name, C password, D role, F email).
 * Employee_Locations: A Employee ID, B Location Name, C Latitude, D Longitude.
 * Removing an employee deletes the login and their punch locations. Their attendance history stays
 * (it is needed for payroll and audit).
 */

function empIsEmail_(s) { return !s || /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(s); }

/** Column positions (0-based) of the Employees sheet, by header name with the old positions as fallback. */
function empCols_(header) {
  const norm = function (x) { return String(x).toLowerCase().replace(/[\s_.]+/g, ''); };
  const find = function (re, dflt) {
    for (let i = 0; i < header.length; i++) { if (re.test(norm(header[i]))) return i; }
    return dflt;
  };
  return { id: 0, name: find(/name/, 1), pass: find(/pass|pwd/, 2), role: find(/^role$|^usertype$/, 3), email: find(/mail/, 5) };
}

function empLocsRead_(ss) {
  const locs = {};
  const ls = ss.getSheetByName("Employee_Locations");
  if (ls && ls.getLastRow() > 1) {
    const ld = ls.getDataRange().getValues();
    for (let i = 1; i < ld.length; i++) {
      const k = String(ld[i][0]).trim().toUpperCase();
      if (!k) continue;
      (locs[k] = locs[k] || []).push({ name: String(ld[i][1]), lat: String(ld[i][2]), lon: String(ld[i][3]) });
    }
  }
  return locs;
}

function adminGetEmployees(requesterId) {
  try {
    if (!regIsAdmin_(requesterId)) throw new Error("Only an admin can manage employees.");
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const rows = ss.getSheetByName("Employees").getDataRange().getValues();
    const c = empCols_(rows[0]);
    const locs = empLocsRead_(ss);
    const out = [];
    for (let i = 1; i < rows.length; i++) {
      const id = String(rows[i][0]).trim();
      if (!id) continue;
      out.push({
        employeeId: id, name: String(rows[i][c.name]), role: String(rows[i][c.role] || ''), email: String(rows[i][c.email] || ''),
        locations: locs[id.toUpperCase()] || []
      });
    }
    return out;
  } catch (e) {
    throw new Error("adminGetEmployees failed: " + e.message);
  }
}

/** Employees and punch locations are added, edited and deactivated in the Control Center. */
