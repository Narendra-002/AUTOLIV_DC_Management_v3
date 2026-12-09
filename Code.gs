/**
 * AUTOLIV DC Management v3 - Google Apps Script + Google Sheets Database
 * Paste this entire file into Extensions > Apps Script of your Google Sheet.
 * Deploy > New deployment > Web app > Execute as: Me, Who has access: Anyone.
 */
const API_KEY = "CHANGE_THIS_SECRET_KEY"; // Must match API_KEY in config.js
const SHEET_DC = "DC_Records";
const SHEET_PARTS = "Part_Master";
const SHEET_USERS = "Users";
const SHEET_SETTINGS = "Settings";

function getDb_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  let shDc = ss.getSheetByName(SHEET_DC);
  if (!shDc) {
    shDc = ss.insertSheet(SHEET_DC);
    shDc.getRange(1, 1, 1, 4).setValues([["id", "updatedAt", "deleted", "json"]]);
    shDc.setFrozenRows(1);
  }

  let shParts = ss.getSheetByName(SHEET_PARTS);
  if (!shParts) {
    shParts = ss.insertSheet(SHEET_PARTS);
    shParts.getRange(1, 1, 1, 3).setValues([["partNumber", "updatedAt", "json"]]);
    shParts.setFrozenRows(1);
  }

  let shUsers = ss.getSheetByName(SHEET_USERS);
  if (!shUsers) {
    shUsers = ss.insertSheet(SHEET_USERS);
    shUsers.getRange(1, 1, 1, 8).setValues([["username", "password", "email", "role", "canEdit", "canDelete", "failedAttempts", "lockedUntil"]]);
    shUsers.setFrozenRows(1);
    shUsers.appendRow(["Autoliv", "Autoliv123", "", "admin", true, true, 0, ""]);
  }

  let shSet = ss.getSheetByName(SHEET_SETTINGS);
  if (!shSet) {
    shSet = ss.insertSheet(SHEET_SETTINGS);
    shSet.getRange(1, 1, 1, 2).setValues([["key", "json"]]);
    shSet.setFrozenRows(1);
  }

  return { ss, shDc, shParts, shUsers, shSet };
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const p = (e && e.parameter) || {};
    if (p.key !== API_KEY) return out_({ ok: false, error: "bad_key" });
    const db = getDb_();
    const since = p.since || "";
    
    // Incremental or full sync for DCs
    const dcLast = db.shDc.getLastRow();
    const dcs = [];
    if (dcLast >= 2) {
      const vals = db.shDc.getRange(2, 1, dcLast - 1, 4).getValues();
      vals.forEach(r => {
        const upd = String(r[1] || "");
        if (!since || upd > since) {
          try {
            dcs.push({ id: String(r[0]), updatedAt: upd, deleted: Boolean(r[2]), data: r[3] ? JSON.parse(r[3]) : null });
          } catch (_) {}
        }
      });
    }

    // Parts
    const pLast = db.shParts.getLastRow();
    const parts = [];
    if (pLast >= 2) {
      db.shParts.getRange(2, 1, pLast - 1, 3).getValues().forEach(r => {
        try { if (r[2]) parts.push(JSON.parse(r[2])); } catch (_) {}
      });
    }

    // Settings
    const sLast = db.shSet.getLastRow();
    const settings = {};
    if (sLast >= 2) {
      db.shSet.getRange(2, 1, sLast - 1, 2).getValues().forEach(r => {
        try { if (r[0] && r[1]) settings[String(r[0])] = JSON.parse(r[1]); } catch (_) {}
      });
    }

    // Users (safe fields only)
    const uLast = db.shUsers.getLastRow();
    const users = [];
    if (uLast >= 2) {
      db.shUsers.getRange(2, 1, uLast - 1, 8).getValues().forEach(r => {
        if (r[0]) {
          users.push({
            username: String(r[0]),
            email: String(r[2] || ""),
            role: String(r[3] || "staff"),
            canEdit: Boolean(r[4]),
            canDelete: Boolean(r[5]),
            lockedUntil: String(r[7] || "")
          });
        }
      });
    }

    return out_({
      ok: true,
      serverTime: new Date().toISOString(),
      incremental: Boolean(since),
      dcs,
      parts,
      settings,
      users
    });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const body = JSON.parse(e.postData.contents);
    if (body.key !== API_KEY) return out_({ ok: false, error: "bad_key" });
    lock.waitLock(30000);
    const db = getDb_();
    const now = new Date().toISOString();

    // --- AUTH: LOGIN ---
    if (body.action === "login") {
      const uName = String(body.username || "").trim();
      const pass = String(body.password || "");
      const uLast = db.shUsers.getLastRow();
      if (uLast < 2) return out_({ ok: false, error: "invalid_credentials" });
      const rows = db.shUsers.getRange(2, 1, uLast - 1, 8).getValues();
      for (let i = 0; i < rows.length; i++) {
        if (String(rows[i][0]).toLowerCase() === uName.toLowerCase()) {
          const lockedUntil = rows[i][7] ? new Date(rows[i][7]).getTime() : 0;
          if (lockedUntil > Date.now()) {
            const mins = Math.ceil((lockedUntil - Date.now()) / 60000);
            return out_({ ok: false, error: "locked", message: "Account locked due to failed attempts. Try again in " + mins + " min." });
          }
          if (String(rows[i][1]) === pass) {
            db.shUsers.getRange(i + 2, 7, 1, 2).setValues([[0, ""]]);
            return out_({
              ok: true,
              user: {
                username: String(rows[i][0]),
                email: String(rows[i][2] || ""),
                role: String(rows[i][3] || "staff"),
                canEdit: Boolean(rows[i][4]),
                canDelete: Boolean(rows[i][5])
              }
            });
          } else {
            const attempts = (Number(rows[i][6]) || 0) + 1;
            const lockStr = attempts >= 5 ? new Date(Date.now() + 15 * 60000).toISOString() : "";
            db.shUsers.getRange(i + 2, 7, 1, 2).setValues([[attempts >= 5 ? 0 : attempts, lockStr]]);
            return out_({
              ok: false,
              error: attempts >= 5 ? "locked" : "invalid_credentials",
              message: attempts >= 5 ? "Too many failed attempts. Account locked for 15 minutes." : ("Invalid password. Attempt " + attempts + " of 5.")
            });
          }
        }
      }
      return out_({ ok: false, error: "invalid_credentials", message: "User ID not found." });
    }

    // --- AUTH: FORGOT PASSWORD ---
    if (body.action === "forgotPassword") {
      const query = String(body.identifier || "").trim().toLowerCase();
      const uLast = db.shUsers.getLastRow();
      if (uLast < 2) return out_({ ok: false, error: "not_found", message: "No matching user or email found." });
      const rows = db.shUsers.getRange(2, 1, uLast - 1, 8).getValues();
      for (let i = 0; i < rows.length; i++) {
        const u = String(rows[i][0] || "").trim();
        const em = String(rows[i][2] || "").trim();
        if (u.toLowerCase() === query || (em && em.toLowerCase() === query)) {
          if (!em) return out_({ ok: false, error: "no_email", message: "No recovery email registered for this User ID. Contact Admin." });
          const tempPass = "ALV-" + Math.floor(100000 + Math.random() * 900000);
          db.shUsers.getRange(i + 2, 2).setValue(tempPass);
          db.shUsers.getRange(i + 2, 7, 1, 2).setValues([[0, ""]]);
          try {
            MailApp.sendEmail({
              to: em,
              subject: "AUTOLIV ERP - Password Recovery",
              body: "Hello " + u + ",\n\nYour temporary login credentials for AUTOLIV DC Management:\nUser ID: " + u + "\nTemporary Password: " + tempPass + "\n\nPlease sign in and update your password in User Settings."
            });
            return out_({ ok: true, message: "Temporary password sent to " + em.replace(/(.{2}).+(@.+)/, "$1***$2") });
          } catch (mailErr) {
            return out_({ ok: false, error: "mail_failed", message: "Email service error: " + String(mailErr) });
          }
        }
      }
      return out_({ ok: false, error: "not_found", message: "No matching User ID or Email found." });
    }

    // --- USERS: SAVE / UPDATE / UNLOCK ---
    if (body.action === "saveUser") {
      const u = body.user || {};
      const uname = String(u.username || "").trim();
      if (!uname) return out_({ ok: false, error: "missing_username" });
      const uLast = db.shUsers.getLastRow();
      let foundRow = 0;
      if (uLast >= 2) {
        const rows = db.shUsers.getRange(2, 1, uLast - 1, 8).getValues();
        for (let i = 0; i < rows.length; i++) {
          if (String(rows[i][0]).toLowerCase() === uname.toLowerCase()) { foundRow = i + 2; break; }
        }
      }
      if (foundRow) {
        const cur = db.shUsers.getRange(foundRow, 1, 1, 8).getValues()[0];
        const newPass = u.password ? String(u.password) : cur[1];
        db.shUsers.getRange(foundRow, 1, 1, 8).setValues([[
          uname, newPass, u.email !== undefined ? u.email : cur[2],
          u.role || cur[3], u.canEdit !== undefined ? Boolean(u.canEdit) : cur[4],
          u.canDelete !== undefined ? Boolean(u.canDelete) : cur[5],
          u.unlock ? 0 : cur[6], u.unlock ? "" : cur[7]
        ]]);
      } else {
        db.shUsers.appendRow([uname, String(u.password || "Autoliv123"), String(u.email || ""), String(u.role || "staff"), Boolean(u.canEdit), Boolean(u.canDelete), 0, ""]);
      }
      return out_({ ok: true });
    }

    // --- DC: SAVE / UPDATE ---
    if (body.action === "saveDc") {
      const dc = body.dc;
      const id = String(dc.dcNumber || "").trim().toUpperCase();
      if (!id) return out_({ ok: false, error: "missing_dc_number" });
      const dcLast = db.shDc.getLastRow();
      let foundRow = 0;
      if (dcLast >= 2) {
        const ids = db.shDc.getRange(2, 1, dcLast - 1, 2).getValues();
        for (let i = 0; i < ids.length; i++) {
          if (String(ids[i][0]).toUpperCase() === id) { foundRow = i + 2; break; }
        }
      }
      if (body.createOnly && foundRow) {
        const isDeleted = Boolean(db.shDc.getRange(foundRow, 3).getValue());
        if (!isDeleted) return out_({ ok: false, error: "duplicate" });
      }
      dc.updatedAt = now;
      const rowVals = [[id, now, false, JSON.stringify(dc)]];
      if (foundRow) db.shDc.getRange(foundRow, 1, 1, 4).setValues(rowVals);
      else db.shDc.appendRow(rowVals[0]);
      return out_({ ok: true, updatedAt: now });
    }

    // --- DC: DELETE (Soft-delete for incremental sync) ---
    if (body.action === "deleteDc") {
      const id = String(body.dcNumber || "").trim().toUpperCase();
      const dcLast = db.shDc.getLastRow();
      if (dcLast >= 2) {
        const ids = db.shDc.getRange(2, 1, dcLast - 1, 1).getValues();
        for (let i = 0; i < ids.length; i++) {
          if (String(ids[i][0]).toUpperCase() === id) {
            db.shDc.getRange(i + 2, 2, 1, 3).setValues([[now, true, ""]]);
            break;
          }
        }
      }
      return out_({ ok: true, updatedAt: now });
    }

    // --- DC: BULK IMPORT ---
    if (body.action === "importDcs") {
      const list = body.dcs || [];
      const dcLast = db.shDc.getLastRow();
      const map = {};
      if (dcLast >= 2) {
        db.shDc.getRange(2, 1, dcLast - 1, 1).getValues().forEach((r, idx) => { map[String(r[0]).toUpperCase()] = idx + 2; });
      }
      const appendList = [];
      list.forEach(dc => {
        const id = String(dc.dcNumber || "").trim().toUpperCase();
        if (!id) return;
        dc.updatedAt = now;
        if (map[id]) {
          db.shDc.getRange(map[id], 1, 1, 4).setValues([[id, now, false, JSON.stringify(dc)]]);
        } else {
          map[id] = -1;
          appendList.push([id, now, false, JSON.stringify(dc)]);
        }
      });
      if (appendList.length) {
        db.shDc.getRange(db.shDc.getLastRow() + 1, 1, appendList.length, 4).setValues(appendList);
      }
      return out_({ ok: true, updatedAt: now });
    }

    // --- DC: CLEAR ALL ---
    if (body.action === "clearAllDcs") {
      const dcLast = db.shDc.getLastRow();
      if (dcLast >= 2) db.shDc.getRange(2, 1, dcLast - 1, 4).clearContent();
      return out_({ ok: true, updatedAt: now });
    }

    // --- PART MASTER ---
    if (body.action === "savePart") {
      const p = body.part;
      const pn = String(p.partNumber || "").trim().toUpperCase();
      const pLast = db.shParts.getLastRow();
      let foundRow = 0;
      if (pLast >= 2) {
        const vals = db.shParts.getRange(2, 1, pLast - 1, 1).getValues();
        for (let i = 0; i < vals.length; i++) {
          if (String(vals[i][0]).toUpperCase() === pn) { foundRow = i + 2; break; }
        }
      }
      p.updatedAt = now;
      if (foundRow) db.shParts.getRange(foundRow, 1, 1, 3).setValues([[pn, now, JSON.stringify(p)]]);
      else db.shParts.appendRow([pn, now, JSON.stringify(p)]);
      return out_({ ok: true });
    }

    if (body.action === "deletePart") {
      const pn = String(body.partNumber || "").trim().toUpperCase();
      const pLast = db.shParts.getLastRow();
      if (pLast >= 2) {
        const vals = db.shParts.getRange(2, 1, pLast - 1, 1).getValues();
        for (let i = 0; i < vals.length; i++) {
          if (String(vals[i][0]).toUpperCase() === pn) { db.shParts.deleteRow(i + 2); break; }
        }
      }
      return out_({ ok: true });
    }

    // --- SETTINGS (Addresses, Saved Customers, Logo, Signatory) ---
    if (body.action === "saveSettings") {
      const sKey = String(body.settingKey || "general");
      const sLast = db.shSet.getLastRow();
      let foundRow = 0;
      if (sLast >= 2) {
        const vals = db.shSet.getRange(2, 1, sLast - 1, 1).getValues();
        for (let i = 0; i < vals.length; i++) {
          if (String(vals[i][0]) === sKey) { foundRow = i + 2; break; }
        }
      }
      if (foundRow) db.shSet.getRange(foundRow, 1, 1, 2).setValues([[sKey, JSON.stringify(body.value)]]);
      else db.shSet.appendRow([sKey, JSON.stringify(body.value)]);
      return out_({ ok: true });
    }

    return out_({ ok: false, error: "unknown_action" });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}
