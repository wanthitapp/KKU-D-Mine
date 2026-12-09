// KKU D-Mine backend (Google Apps Script) - ผูกกับ Google Sheets ที่จะเก็บตาราง Evidence
const CLIENT_ID = "ใส่ Google OAuth Client ID";
const DOMAINS = ["kkumail.com"];
const HEAD = ["id", "owner", "title", "category", "skill", "level", "type", "link", "desc", "visibility", "updated"];
function sheet_() { const ss = SpreadsheetApp.getActiveSpreadsheet(); let sh = ss.getSheetByName("Evidence"); if (!sh) { sh = ss.insertSheet("Evidence"); sh.appendRow(HEAD); } return sh; }
function user_(token) {
  const r = UrlFetchApp.fetch("https://oauth2.googleapis.com/tokeninfo?id_token=" + encodeURIComponent(token), { muteHttpExceptions: true });
  const t = JSON.parse(r.getContentText());
  const ok = t.aud === CLIENT_ID && t.email_verified === "true" && Number(t.exp) * 1000 > Date.now() && DOMAINS.some(d => String(t.email).toLowerCase().endsWith("@" + d));
  if (!ok) throw new Error("ไม่ได้รับอนุญาต");
  return String(t.email).toLowerCase();
}
function clean_(it) {
  const s = (v, n) => { const x = String(v || "").slice(0, n); return /^[=+\-@]/.test(x) ? "'" + x : x; };
  const link = String(it.link || "").slice(0, 500);
  if (link && !/^https?:\/\//i.test(link)) throw new Error("ลิงก์ไม่ถูกต้อง");
  return { title: s(it.title, 120), category: s(it.category, 40), skill: s(it.skill, 80), level: Math.min(5, Math.max(1, Number(it.level) || 1)), type: s(it.type, 20), link: link, desc: s(it.desc, 1000), visibility: it.visibility === "public" ? "public" : "private" };
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const b = JSON.parse(e.postData.contents), owner = user_(b.token), sh = sheet_();
    const rows = sh.getDataRange().getValues().slice(1); let res = {};
    if (b.action === "list") res = { items: rows.filter(r => r[1] === owner).map(r => Object.fromEntries(HEAD.map((h, i) => [h, r[i]]))) };
    else if (b.action === "save") {
      const c = clean_(b.item || {}); if (!c.title) throw new Error("กรุณาระบุชื่อผลงาน");
      const id = (b.item && b.item.id) || Utilities.getUuid();
      const row = [id, owner, c.title, c.category, c.skill, c.level, c.type, c.link, c.desc, c.visibility, new Date().toISOString()];
      const i = rows.findIndex(r => r[0] === id);
      if (i >= 0) { if (rows[i][1] !== owner) throw new Error("ไม่ได้รับอนุญาต"); sh.getRange(i + 2, 1, 1, HEAD.length).setValues([row]); } else sh.appendRow(row);
    } else if (b.action === "remove") {
      const i = rows.findIndex(r => r[0] === b.id && r[1] === owner); if (i < 0) throw new Error("ไม่พบผลงาน"); sh.deleteRow(i + 2);
    } else throw new Error("คำสั่งไม่ถูกต้อง");
    return out_(Object.assign({ ok: true }, res));
  } catch (err) { return out_({ ok: false, error: String(err.message || err) }); } finally { lock.releaseLock(); }
}