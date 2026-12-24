// Lunch menu: Google Apps Script backend
// Paste into the Google Sheet: Extensions → Apps Script.
// After saving: Deploy → Manage deployments → ✏️ Edit → Version: "New version" → Deploy
// (editing the existing deployment keeps the same /exec URL).
//
// First admin: reload the sheet, then use the menu  Lunch Menu → Create admin user.
// Users, sessions and photo reading work the same way as in the tote scanner.

var ORDERS = "Orders";
var MENU = "Menu";
var SETTINGS = "Settings";
var USERS = "Users";
var SESSIONS = "Sessions";

// The סלט column isn't filled any more (salads are a main dish or a side). It stays so that
// the columns of existing rows don't shift.
var ORDER_HEADERS = ["תאריך", "שם מלא", "מספר עובד", "פינת שף/מנה עיקרית", "תוספת", "סלט", "עודכן", "Username", "הערות"];
var MENU_HEADERS = ["Date", "Section", "Kind", "Item"];
var SETTING_HEADERS = ["Key", "Value"];
var USER_HEADERS = ["Username", "Name", "Role", "Active", "Salt", "Hash", "Created", "Employee number"];
var SESSION_HEADERS = ["TokenHash", "Username", "Created", "LastSeen", "Device"];

var TZ = "Asia/Jerusalem";
var DEFAULT_CUTOFF = "10:00";  // last time to order for the same day; admins change it in the app
var SALAD_PREFIX = "סלט בהרכבה: ";
var IMAGE_FOLDER = "תפריטים";  // the uploaded menu images, next to the sheet in Drive

var SESSION_DAYS = 365;      // how long a phone stays signed in
var MAX_FAILED_LOGINS = 15;  // then locked for 15 minutes
var HASH_ROUNDS = 500;

// ============ Web app entry points ============

var LOCKED = { saveOrder: 1, saveMenu: 1, deleteMenu: 1, saveSettings: 1, saveUser: 1, logout: 1 };

function doPost(e) {
  var data;
  try {
    data = JSON.parse(e.postData.contents);
  } catch (err) {
    return json_({ ok: false, error: "bad request" });
  }

  sheetMemo_ = {};
  rowsMemo_ = {};

  // Only actions that change rows need the lock
  var lock = null;
  try {
    if (LOCKED[data.action]) {
      lock = LockService.getScriptLock();
      lock.waitLock(20000);
    }
    switch (data.action) {
      case "login":        return json_(login_(data));
      case "logout":       return json_(logout_(data));
      case "today":        return json_(today_(data));
      case "saveOrder":    return json_(saveOrder_(data));
      case "ocr":          return json_(ocr_(data));
      case "saveMenu":     return json_(saveMenu_(data));
      case "deleteMenu":   return json_(deleteMenu_(data));
      case "getMenu":      return json_(getMenu_(data));
      case "orders":       return json_(orders_(data));
      case "getSettings":  return json_(getSettings_(data));
      case "saveSettings": return json_(saveSettings_(data));
      case "listUsers":    return json_(listUsers_(data));
      case "saveUser":     return json_(saveUser_(data));
      default:             return json_({ ok: false, error: "unknown action" });
    }
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  } finally {
    if (lock) { try { SpreadsheetApp.flush(); } catch (e2) {} lock.releaseLock(); }
  }
}

// Opening the /exec URL in a browser confirms the script is live
function doGet() {
  return json_({ ok: true, status: "lunch-menu running" });
}

// ============ Ordering (employees) ============
// The server decides what "today" is, so nobody can order ahead or change a past day.

function now_() { return new Date(); }
function todayKey_() { return Utilities.formatDate(now_(), TZ, "yyyy-MM-dd"); }
function isOpen_(cutoff) { return !cutoff || Utilities.formatDate(now_(), TZ, "HH:mm") < cutoff; }

function today_(data) {
  var auth = auth_(data);
  if (!auth) return authFailed_();
  var date = todayKey_(), s = settings_();
  var row = findOrder_(date, auth.user.username);
  return {
    ok: true, user: publicUser_(auth.user), date: date, cutoff: s.cutoff, open: isOpen_(s.cutoff),
    items: dayItems_(date, s), order: row ? orderOut_(row.values) : null
  };
}

function saveOrder_(data) {
  var auth = auth_(data);
  if (!auth) return authFailed_();
  var date = todayKey_(), s = settings_();
  if (data.date !== date) return { ok: false, stale: true, error: "התפריט התחלף. טענו את הדף מחדש" };
  if (!isOpen_(s.cutoff)) return { ok: false, stale: true, error: "ההזמנות להיום נסגרו בשעה " + s.cutoff };

  var items = dayItems_(date, s);
  if (!items.length) return { ok: false, error: "אין תפריט להיום" };
  var pick = {}, bad = false;
  ["main", "side"].forEach(function (kind) {
    var text = String(data[kind] || "");
    if (text && !items.some(function (it) { return it.kind === kind && it.text === text; })) bad = true;
    pick[kind] = text;
  });
  if (bad) return { ok: false, stale: true, error: "התפריט עודכן. בחרו שוב" };
  var note = String(data.note || "").replace(/\s+/g, " ").trim().slice(0, 200);
  if (!pick.main) return { ok: false, error: "יש לבחור מנה עיקרית" };

  var u = auth.user;
  var values = [date, u.name || u.username, u.number, pick.main, pick.side, ""].map(text_).concat([now_(), text_(u.username), text_(note)]);
  var row = findOrder_(date, u.username), sheet = sheet_(ORDERS, ORDER_HEADERS);
  if (row) sheet.getRange(row.row, 1, 1, values.length).setValues([values]);
  else sheet.appendRow(values);
  dirty_(ORDERS);
  return { ok: true, order: { main: pick.main, side: pick.side, note: note } };
}

function findOrder_(date, username) {
  var rows = readRows_(ORDERS, ORDER_HEADERS);
  for (var i = rows.length - 1; i >= 0; i--) {   // today's rows are at the bottom
    if (day_(rows[i].values[0]) === date && orderUser_(rows[i].values) === username) return rows[i];
  }
  return null;
}

// Rows written before the Username column was added had the username as the employee number
function orderUser_(v) { return key_(v[7]) || key_(v[2]); }

function orderOut_(v) {
  return { date: day_(v[0]), name: String(v[1]), number: String(v[2]), username: orderUser_(v), main: String(v[3]), side: String(v[4]), note: String(v[8] === undefined ? "" : v[8]) };
}

// ============ Menu, orders and settings (admins) ============

function admin_(data) {
  var auth = auth_(data);
  if (!auth) return authFailed_();
  if (auth.user.role !== "admin") return { ok: false, error: "אין הרשאת מנהל" };
  return null;
}

// Menu lines for one day, plus the sides that are always available
function dayItems_(date, settings) {
  var items = menuRows_().filter(function (m) { return m.date === date; })
    .map(function (m) {
      // A build-your-own salad is one of the main dishes. Its name is written out in full, because
      // the same topping (שניצל עוף שומשום) is also a regular main dish.
      var salad = m.section === "salad" && (m.kind === "main" || m.kind === "salad");
      return { section: m.section, kind: salad ? "main" : m.kind === "salad" ? "side" : m.kind, text: salad ? SALAD_PREFIX + m.text : m.text, label: m.text };
    });
  if (!items.length) return [];
  settings.sides.forEach(function (text) {
    if (!items.some(function (it) { return it.kind === "side" && it.text === text; })) {
      items.push({ section: "fixed", kind: "side", text: text });
    }
  });
  return items;
}

function menuRows_() {
  return readRows_(MENU, MENU_HEADERS).map(function (r) {
    return { date: day_(r.values[0]), section: String(r.values[1]), kind: String(r.values[2]), text: String(r.values[3]) };
  });
}

function getMenu_(data) {
  var no = admin_(data);
  if (no) return no;
  // From this week's Sunday on, so a menu with a wrong date can still be fixed or deleted
  var today = todayKey_(), t = new Date(today + "T00:00:00Z"), days = {};
  var from = new Date(t.getTime() - t.getUTCDay() * 86400000).toISOString().slice(0, 10);
  menuRows_().forEach(function (m) {
    if (m.date < from) return;
    (days[m.date] = days[m.date] || []).push({ section: m.section, kind: m.kind, text: m.text });
  });
  return { ok: true, today: today, days: Object.keys(days).sort().map(function (d) { return { date: d, items: days[d] }; }) };
}

// Replaces the menu of the given days; other days stay as they are
function saveMenu_(data) {
  var no = admin_(data);
  if (no) return no;
  var KINDS = { main: 1, side: 1, info: 1 }, SECTIONS = { chef: 1, mains: 1, salad: 1 };
  var fresh = [], replaced = {};
  var days = Array.isArray(data.days) ? data.days : [];
  for (var i = 0; i < days.length; i++) {
    var d = days[i];
    if (!/^\d{4}-\d{2}-\d{2}$/.test(d.date)) return { ok: false, error: "תאריך לא תקין" };
    if (replaced[d.date]) return { ok: false, error: "אותו תאריך מופיע פעמיים" };
    replaced[d.date] = true;
    var seen = {}, count = 0;
    (d.items || []).forEach(function (it) {
      var text = clean_(it.text);
      var key = (it.section === "salad" ? "salad:" : "") + it.kind + text;
      if (!text || !KINDS[it.kind] || !SECTIONS[it.section] || seen[key]) return;
      seen[key] = true;
      if (it.kind !== "info") count++;
      fresh.push({ date: d.date, section: it.section, kind: it.kind, text: text });
    });
    if (!count) return { ok: false, error: "אין מנות ליום " + d.date };
  }
  if (!fresh.length) return { ok: false, error: "התפריט ריק" };

  writeMenu_(menuRows_().filter(function (m) { return !replaced[m.date]; }).concat(fresh));

  // Orders already placed for dishes that are no longer on the menu
  var s = settings_(), affected = [];
  readRows_(ORDERS, ORDER_HEADERS).forEach(function (r) {
    var o = orderOut_(r.values);
    if (!replaced[o.date]) return;
    var items = dayItems_(o.date, s);
    var gone = ["main", "side"].some(function (k) {
      return o[k] && !items.some(function (it) { return it.kind === k && it.text === o[k]; });
    });
    if (gone) affected.push(o.name);
  });

  var imageSaved = true;
  if (data.image) { try { saveImage_(data.image, days[0].date); } catch (e) { imageSaved = false; } }
  return { ok: true, affected: affected, imageSaved: imageSaved };
}

// Rewrites the whole Menu tab, sorted by date
function writeMenu_(menu) {
  var sheet = sheet_(MENU, MENU_HEADERS), last = sheet.getLastRow();
  var rows = menu.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; })
    .map(function (m) { return [m.date, m.section, m.kind, m.text].map(text_); });
  var missing = rows.length + 1 - sheet.getMaxRows();
  if (missing > 0) sheet.insertRowsAfter(sheet.getMaxRows(), missing);
  if (rows.length) sheet.getRange(2, 1, rows.length, MENU_HEADERS.length).setValues(rows);
  if (last > rows.length + 1) sheet.getRange(rows.length + 2, 1, last - rows.length - 1, MENU_HEADERS.length).clearContent();
  dirty_(MENU);
}

// Deletes one day's menu. Orders already placed for that day stay in the Orders tab.
function deleteMenu_(data) {
  var no = admin_(data);
  if (no) return no;
  var all = menuRows_(), keep = all.filter(function (m) { return m.date !== data.date; });
  if (keep.length === all.length) return { ok: false, error: "אין תפריט בתאריך הזה" };
  writeMenu_(keep);
  return { ok: true };
}

function saveImage_(base64, date) {
  var parents = DriveApp.getFileById(SpreadsheetApp.getActiveSpreadsheet().getId()).getParents();
  var parent = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
  var found = parent.getFoldersByName(IMAGE_FOLDER);
  var folder = found.hasNext() ? found.next() : parent.createFolder(IMAGE_FOLDER);
  folder.createFile(Utilities.newBlob(Utilities.base64Decode(base64), "image/jpeg", "menu-" + date + ".jpg"));
}

// Orders between two dates, with the active employees so missing ones can be listed
function orders_(data) {
  var no = admin_(data);
  if (no) return no;
  var today = todayKey_(), from = String(data.from || today), to = String(data.to || from);
  var menuDays = {};
  menuRows_().forEach(function (m) { if (m.date >= from && m.date <= to) menuDays[m.date] = true; });
  return {
    ok: true, today: today, from: from, to: to, menuDays: Object.keys(menuDays).sort(),
    orders: readRows_(ORDERS, ORDER_HEADERS).map(function (r) { return orderOut_(r.values); })
      .filter(function (o) { return o.date >= from && o.date <= to; }),
    users: allUsers_().filter(function (u) { return u.active; }).map(publicUser_)
  };
}

function settings_() {
  var raw = {};
  readRows_(SETTINGS, SETTING_HEADERS).forEach(function (r) { raw[r.values[0]] = String(r.values[1]); });
  return {
    cutoff: raw.cutoff === undefined ? DEFAULT_CUTOFF : raw.cutoff,
    sides: (raw.sides || "").split("\n").map(clean_).filter(String)
  };
}

function getSettings_(data) {
  var no = admin_(data);
  if (no) return no;
  var s = settings_();
  return { ok: true, cutoff: s.cutoff, sides: s.sides };
}

function saveSettings_(data) {
  var no = admin_(data);
  if (no) return no;
  var cutoff = String(data.cutoff || "");
  if (cutoff && !/^([01]\d|2[0-3]):[0-5]\d$/.test(cutoff)) return { ok: false, error: "שעה לא תקינה" };
  var sides = (Array.isArray(data.sides) ? data.sides : []).map(clean_).filter(String);
  sheet_(SETTINGS, SETTING_HEADERS).getRange(2, 1, 2, 2)
    .setValues([["cutoff", text_(cutoff)], ["sides", text_(sides.join("\n"))]]);
  dirty_(SETTINGS);
  return getSettings_(data);
}

function clean_(s) { return String(s || "").replace(/\s+/g, " ").trim().slice(0, 80); }
function text_(s) { return "'" + s; }   // always stored as text, never as a date, number or formula
function day_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, "yyyy-MM-dd") : String(v); }

// ============ Reading the menu from an image ============
// Google's text recognition runs when Drive converts an image into a Google Doc.
// The app sends one image per day column, so lines from different days never mix.
// The Doc is deleted permanently right after reading. Needs the "Drive API" service
// added in the Apps Script editor (Services → + → Drive API).

var OCR_PREFIX = "lunch-ocr-tmp-";

function ocr_(data) {
  var no = admin_(data);
  if (no) return no;
  if (!data.image) return { ok: false, error: "missing image" };
  if (typeof Drive === "undefined") return { ok: false, error: "קריאת תמונות לא הופעלה בשרת (Drive API)" };

  var blob = Utilities.newBlob(Utilities.base64Decode(data.image), "image/jpeg", "menu.jpg");
  var name = OCR_PREFIX + Date.now() + "-" + Math.floor(Math.random() * 1e6);
  var id = null;
  try {
    id = createOcrDoc_(name, blob);
    return { ok: true, text: DocumentApp.openById(id).getBody().getText() };
  } finally {
    if (id) { try { Drive.Files.remove(id); } catch (e) {} }   // permanent delete, skips the trash
    cleanupOcrLeftovers_();
  }
}

// "iw" is Google's older code for Hebrew. Drive refuses a language code it doesn't know with
// "Invalid Value", so the next option is tried; without a hint Google detects the language itself.
var OCR_LANGUAGES = ["iw", "he", ""];

function createOcrDoc_(name, blob) {
  for (var i = 0; ; i++) {
    try {
      return createOcrDocIn_(name, blob, OCR_LANGUAGES[i]);
    } catch (e) {
      if (i === OCR_LANGUAGES.length - 1 || !/invalid value/i.test(String(e && e.message || e))) throw e;
    }
  }
}

function createOcrDocIn_(name, blob, language) {
  var options = {};
  if (language) options.ocrLanguage = language;
  if (Drive.Files.create) {   // Drive API v3 (default for new projects)
    options.fields = "id";
    return Drive.Files.create({ name: name, mimeType: MimeType.GOOGLE_DOCS }, blob, options).id;
  }
  options.ocr = true;
  return Drive.Files.insert({ title: name }, blob, options).id;   // v2
}

// Removes temporary OCR files left behind by an interrupted request (checked every 15 minutes)
function cleanupOcrLeftovers_() {
  var cache = CacheService.getScriptCache();
  if (cache.get("ocrClean")) return;
  cache.put("ocrClean", "1", 900);
  try {
    var cutoff = Date.now() - 5 * 60000, files;
    if (Drive.Files.create) {
      files = (Drive.Files.list({ q: "name contains '" + OCR_PREFIX + "' and trashed = false", fields: "files(id,createdTime)", pageSize: 100 }).files || [])
        .map(function (f) { return { id: f.id, t: new Date(f.createdTime).getTime() }; });
    } else {
      files = (Drive.Files.list({ q: "title contains '" + OCR_PREFIX + "' and trashed = false", maxResults: 100 }).items || [])
        .map(function (f) { return { id: f.id, t: new Date(f.createdDate).getTime() }; });
    }
    files.forEach(function (f) { if (f.t < cutoff) { try { Drive.Files.remove(f.id); } catch (e) {} } });
  } catch (e) {}
}

// ============ Sign-in and users ============

function login_(data) {
  var username = normUser_(data.username);   // the username or the employee number
  var password = String(data.password || "");
  if (!username || !password) return { ok: false, error: "יש להזין מספר עובד או שם משתמש, וסיסמה" };

  var cache = CacheService.getScriptCache();
  var failKey = "fail:" + username;
  var fails = Number(cache.get(failKey) || 0);
  if (fails >= MAX_FAILED_LOGINS) return { ok: false, error: "יותר מדי ניסיונות. נסו שוב בעוד 15 דקות" };

  var u = findUser_(username) || findByNumber_(username);
  if (!u || hash_(u.salt, password) !== u.hash) {
    cache.put(failKey, String(fails + 1), 900);
    return { ok: false, error: "פרטי הכניסה שגויים" };
  }
  if (!u.active) return { ok: false, error: "המשתמש מושבת. פנו למנהל" };
  cache.remove(failKey);

  var token = Utilities.getUuid().replace(/-/g, "") + Utilities.getUuid().replace(/-/g, "");
  var now = new Date();
  var th = sha_(token);
  sheet_(SESSIONS, SESSION_HEADERS).appendRow(["'" + th, "'" + u.username, now, now, "'" + String(data.device || "")]);
  dirty_(SESSIONS);
  cacheSession_(th, u.username, now.getTime());
  return { ok: true, token: token, user: publicUser_(u) };
}

function logout_(data) {
  if (data.token) deleteSessions_(function (row) { return row[0] === sha_(data.token); });
  return { ok: true };
}

function listUsers_(data) {
  var auth = auth_(data);
  if (!auth) return authFailed_(data);
  if (auth.user.role !== "admin") return { ok: false, error: "אין הרשאת מנהל" };

  var lastSeen = {};
  readRows_(SESSIONS, SESSION_HEADERS).forEach(function (r) {
    var t = r.values[3] instanceof Date ? r.values[3].getTime() : 0;
    if (!lastSeen[r.values[1]] || t > lastSeen[r.values[1]]) lastSeen[r.values[1]] = t;
  });

  var users = readRows_(USERS, USER_HEADERS).map(function (r) {
    var u = rowToUser_(r.values);
    var p = publicUser_(u);
    p.active = u.active;
    p.lastSeen = lastSeen[u.username] ? new Date(lastSeen[u.username]).toISOString() : "";
    return p;
  });
  return { ok: true, users: users, me: auth.user.username };
}

function saveUser_(data) {
  var auth = auth_(data);
  if (!auth) return authFailed_(data);
  if (auth.user.role !== "admin") return { ok: false, error: "אין הרשאת מנהל" };

  var u = data.user || {};
  var number = u.number === undefined ? undefined : normUser_(u.number);
  var username = normUser_(u.username) || number;
  if (!/^[a-z0-9._-]{2,30}$/.test(username)) {
    return { ok: false, error: "שם משתמש או מספר עובד: 2–30 תווים (ספרות, או אותיות באנגלית)" };
  }
  var role = u.role === "admin" ? "admin" : "user";
  var active = u.active !== false;
  var password = String(u.password || "");
  if (password && password.length < 4) return { ok: false, error: "סיסמה: לפחות 4 תווים" };

  if (username === auth.user.username && (role !== "admin" || !active)) {
    return { ok: false, error: "לא ניתן להסיר הרשאת מנהל או להשבית את המשתמש שלך" };
  }

  var result = upsertUser_(username, String(u.name || "").trim(), role, active, password, !!u.isNew, number);
  if (!result.ok) return result;

  // Disabling a user or resetting their password signs them out everywhere
  if (!active || password) {
    deleteSessions_(function (row) { return key_(row[1]) === key_(username); });
  }
  // Send the updated list back so the admin screen doesn't need a second request
  return listUsers_(data);
}

function authFailed_() {
  return { ok: false, auth: false, reason: authFail_ };
}

// ============ Users & sessions ============
// Sessions and users are kept in Google's cache for 10 minutes, so most
// requests don't need to read the Users / Sessions tabs at all.
// Changes made through the app clear the cache right away; changes typed
// directly into the Users tab take up to 10 minutes to apply.

var CACHE_SECONDS = 600;

function cacheSession_(tokenHash, username, createdMs) {
  CacheService.getScriptCache().put("sess:" + tokenHash, JSON.stringify({ u: username, c: createdMs }), CACHE_SECONDS);
}

var authFail_ = "";   // why the last auth_ call failed, sent back to the app

function auth_(data, touch) {
  authFail_ = "no_token";
  if (!data.token) return null;
  var th = sha_(data.token);
  var cache = CacheService.getScriptCache();
  var hit = touch ? null : cache.get("sess:" + th);
  var username, created;

  if (hit) {
    hit = JSON.parse(hit);
    username = hit.u; created = hit.c;
  } else {
    var rows = readRows_(SESSIONS, SESSION_HEADERS), found = null;
    for (var i = 0; i < rows.length; i++) {
      if (rows[i].values[0] === th) { found = rows[i]; break; }
    }
    if (!found) { authFail_ = "session_not_found"; return null; }
    username = key_(found.values[1]);
    created = found.values[2] instanceof Date ? found.values[2].getTime() : 0;
    if (touch) {
      sheet_(SESSIONS, SESSION_HEADERS).getRange(found.row, 4).setValue(new Date());
      dirty_(SESSIONS);
    }
    cacheSession_(th, username, created);
  }

  if (Date.now() - created > SESSION_DAYS * 86400000) { authFail_ = "expired"; return null; }
  var user = findUser_(username);
  if (!user) { authFail_ = "user_not_found:" + username; return null; }
  if (!user.active) { authFail_ = "inactive:" + username; return null; }
  authFail_ = "";
  return { user: user };
}

// number: the employee number; undefined keeps the current one
function upsertUser_(username, name, role, active, password, mustBeNew, number) {
  var problem = numberProblem_(username, number);
  if (problem) return { ok: false, error: problem };
  var sheet = sheet_(USERS, USER_HEADERS);
  var rows = readRows_(USERS, USER_HEADERS);   // fresh from the sheet: row numbers must be exact
  var result = null;
  for (var i = 0; i < rows.length && !result; i++) {
    if (key_(rows[i].values[0]) !== key_(username)) continue;
    if (mustBeNew) return { ok: false, error: "המשתמש כבר קיים" };
    var row = rows[i].row;
    sheet.getRange(row, 2, 1, 3).setValues([["'" + name, role, active]]);
    if (number !== undefined) sheet.getRange(row, 8).setValue(text_(number));
    if (password) {
      var salt = Utilities.getUuid();
      sheet.getRange(row, 5, 1, 2).setValues([[salt, "'" + hash_(salt, password)]]);
    }
    result = { ok: true };
  }
  if (!result) {
    if (!password) return { ok: false, error: "למשתמש חדש חובה להגדיר סיסמה" };
    var s = Utilities.getUuid();
    sheet.appendRow(["'" + username, "'" + name, role, active, s, "'" + hash_(s, password), new Date(),
      text_(number !== undefined ? number : defaultNumber_(username))]);
    result = { ok: true };
  }
  dirty_(USERS);
  CacheService.getScriptCache().remove("users2");
  return result;
}

// Someone who signs in with their employee number has it as the username too
function defaultNumber_(username) { return /^\d+$/.test(username) ? username : ""; }

// An employee number identifies one person, both in the orders and when signing in
function numberProblem_(username, number) {
  if (!number) return "";
  if (!/^[a-z0-9._-]{1,30}$/.test(number)) return "מספר עובד לא תקין";
  var taken = allUsers_().some(function (u) {
    return u.username !== key_(username) && (key_(u.number) === number || u.username === number);
  });
  return taken ? "מספר העובד כבר שייך למשתמש אחר" : "";
}

function findByNumber_(number) {
  return allUsers_().filter(function (u) { return u.number && key_(u.number) === number; })[0] || null;
}

function allUsers_() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get("users2");
  if (hit) return JSON.parse(hit);
  var users = readRows_(USERS, USER_HEADERS).map(function (r) { return rowToUser_(r.values); });
  cache.put("users2", JSON.stringify(users), CACHE_SECONDS);
  return users;
}

// Employee numbers like 80567 come back from Sheets as numbers: always compare as text
function key_(v) { return String(v === null || v === undefined ? "" : v).trim().toLowerCase(); }

function findUser_(username) {
  var k = key_(username);
  var users = allUsers_();
  for (var i = 0; i < users.length; i++) {
    if (key_(users[i].username) === k) return users[i];
  }
  return null;
}

function rowToUser_(v) {
  return {
    username: key_(v[0]),
    name: String(v[1] || ""),
    role: v[2] === "admin" ? "admin" : "user",
    active: v[3] === true || String(v[3]).toUpperCase() === "TRUE",
    salt: String(v[4]),
    hash: String(v[5]),
    number: String(v[7] === undefined || v[7] === "" ? defaultNumber_(key_(v[0])) : v[7]).trim()
  };
}

function publicUser_(u) {
  return { username: u.username, number: u.number, name: u.name || u.username, role: u.role };
}

function deleteSessions_(match) {
  var sheet = sheet_(SESSIONS, SESSION_HEADERS);
  var rows = readRows_(SESSIONS, SESSION_HEADERS);
  var cache = CacheService.getScriptCache();
  for (var i = rows.length - 1; i >= 0; i--) {
    if (match(rows[i].values)) {
      sheet.deleteRow(rows[i].row);
      cache.remove("sess:" + rows[i].values[0]);
    }
  }
  dirty_(SESSIONS);
}

// ============ Sheet helpers ============

// Per-request memory: each tab is opened and read at most once per request
var sheetMemo_ = {};
var rowsMemo_ = {};
function dirty_(name) { delete rowsMemo_[name]; }

function sheet_(name, headers) {
  if (sheetMemo_[name]) return sheetMemo_[name];
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    var first = ss.getSheets()[0];
    if (name === ORDERS && first.getLastRow() === 0) {
      sheet = first.setName(name);       // reuse an empty first tab
    } else {
      sheet = ss.insertSheet(name);
    }
  }
  // Make sure the header row is complete (older versions had fewer columns).
  // Checked at most every 6 hours, not on every request.
  var cache = CacheService.getScriptCache();
  var hdrKey = "hdr:" + name + ":" + headers.length;
  if (!cache.get(hdrKey) || sheet.getLastRow() === 0) {
    var current = sheet.getLastColumn() ? sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0] : [];
    if (current.length < headers.length || current[0] !== headers[0]) {
      if (sheet.getLastRow() === 0) sheet.appendRow(headers);
      else if (current[0] === headers[0]) sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      else { sheet.insertRowBefore(1); sheet.getRange(1, 1, 1, headers.length).setValues([headers]); }
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold");
    }
    cache.put(hdrKey, "1", 21600);
  }
  sheetMemo_[name] = sheet;
  return sheet;
}

function readRows_(name, headers) {
  if (rowsMemo_[name]) return rowsMemo_[name];
  var sheet = sheet_(name, headers);
  var last = sheet.getLastRow();
  if (last < 2) return [];
  var values = sheet.getRange(2, 1, last - 1, headers.length).getValues();
  var out = [];
  for (var i = 0; i < values.length; i++) {
    if (values[i][0] !== "") out.push({ row: i + 2, values: values[i] });
  }
  rowsMemo_[name] = out;
  return out;
}

// ============ Utilities ============

function hash_(salt, password) {
  var h = password;
  for (var i = 0; i < HASH_ROUNDS; i++) {
    h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + h, Utilities.Charset.UTF_8));
  }
  return h;
}

function sha_(text) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(text), Utilities.Charset.UTF_8));
}

function normUser_(s) {
  return String(s || "").trim().toLowerCase();
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ============ Sheet menu: create the first admin ============

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Lunch Menu")
    .addItem("Create admin user", "createAdmin")
    .addSeparator()
    .addItem("Import users from the Import tab", "importUsers")
    .addSeparator()
    .addItem("Check photo reading setup", "checkPhotoSetup")
    .addToUi();
}

// Running this once also asks for the Drive / Docs permissions photo reading needs
function checkPhotoSetup() {
  var ui = SpreadsheetApp.getUi();
  if (typeof Drive === "undefined") {
    ui.alert("Photo reading is not enabled yet.\n\nIn the Apps Script editor: Services (left side) → + → Drive API → Add.\n" +
             "Then save, redeploy (Manage deployments → ✏️ → New version) and run this check again.");
    return;
  }
  var doc = DocumentApp.create(OCR_PREFIX + "check");   // proves Docs access, then removed right away
  Drive.Files.remove(doc.getId());
  ui.alert("Photo reading is ready. ✓\nRemember to redeploy (Manage deployments → ✏️ → New version) if you haven't yet.");
}

// ============ Sheet menu: bulk import users ============
// Paste the list into the "Import" tab, one employee per row, then run the menu item.
// Username is optional: without it, people sign in with their employee number.
// Existing users are updated; blank Name / Password / Role cells keep their current values.
// New users with a blank password get a random 6-digit one, written into the row.

var IMPORT = "Import";
var IMPORT_HEADERS = ["Employee number", "Name", "Password", "Role", "Username", "Result"];

function importUsers() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(IMPORT);

  // A tab from the first version (Username, Name, Password, Role, Result) gets the new column
  if (sheet && sheet.getRange(1, 1).getValues()[0][0] === "Username") {
    sheet.insertColumnBefore(5);
    sheet.getRange(1, 1, 1, 6).setValues([IMPORT_HEADERS]);
  }
  if (!sheet || sheet.getLastRow() < 2) {
    if (!sheet) {
      sheet = ss.insertSheet(IMPORT);
      sheet.appendRow(IMPORT_HEADERS);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, IMPORT_HEADERS.length).setFontWeight("bold");
      sheet.getRange("A:E").setNumberFormat("@");   // keep numbers like 0123 as typed
    }
    ss.setActiveSheet(sheet);
    ui.alert("Paste the employees into the Import tab, one per row:\n" +
             "Employee number, Name, Password, Role (user / admin, or עובד / מנהל), Username.\n\n" +
             "Password empty = a random one. Role empty = user. Username empty = the employee number.\n" +
             "Then run this menu item again.");
    return;
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  var created = 0, updated = 0, failed = 0;
  try {
    var n = sheet.getLastRow() - 1;
    var rows = sheet.getRange(2, 1, n, 5).getDisplayValues();
    var seen = {};
    var passwords = [], results = [];

    for (var i = 0; i < rows.length; i++) {
      var number = normUser_(rows[i][0]);
      var name = String(rows[i][1]).trim();
      var password = String(rows[i][2]).trim();
      var roleText = String(rows[i][3]).trim().toLowerCase();
      var typed = normUser_(rows[i][4]);
      // A row without a username updates whoever already has that employee number
      var existing = typed ? findUser_(typed) : number ? findByNumber_(number) || findUser_(number) : null;
      var username = typed || (existing ? existing.username : number);
      var result;

      if (!username) {
        result = name ? "✗ חסר מספר עובד" : "";
      } else if (!/^[a-z0-9._-]{2,30}$/.test(username)) {
        result = "✗ מספר עובד או שם משתמש לא תקין";
      } else if (seen[username]) {
        result = "✗ מופיע פעמיים ברשימה";
      } else if (password && password.length < 4) {
        result = "✗ סיסמה קצרה מ-4 תווים";
      } else if (!name && !existing) {
        result = "✗ חסר שם";
      } else {
        seen[username] = true;
        // Empty Role / Name cells keep an existing user's current values
        var role = (roleText === "admin" || roleText === "מנהל") ? "admin"
                 : (roleText === "user" || roleText === "עובד") ? "user"
                 : existing ? existing.role : "user";
        if (!name) name = existing.name;
        var wasEmpty = !password;
        if (!existing && !password) password = String(Math.floor(100000 + Math.random() * 900000));
        // Keep an existing user's active state
        var r = upsertUser_(username, name, role, existing ? existing.active : true, password, false, number || undefined);
        if (!r.ok) {
          result = "✗ " + r.error;
          if (wasEmpty) password = "";
        } else {
          if (existing && password) deleteSessions_(function (row) { return key_(row[1]) === key_(username); });
          result = existing ? (password ? "✓ עודכן + סיסמה חדשה" : "✓ עודכן") : "✓ נוצר";
        }
      }
      if (result.charAt(0) === "✓") { if (result.indexOf("נוצר") > 0) created++; else updated++; }
      else if (result) failed++;
      passwords.push([password]);
      results.push([result]);
    }
    sheet.getRange(2, 3, n, 1).setNumberFormat("@").setValues(passwords);
    sheet.getRange(2, 6, n, 1).setValues(results);
  } finally {
    lock.releaseLock();
  }

  ui.alert("Created: " + created + "   Updated: " + updated + "   Errors: " + failed + "\n\n" +
           "See the Result column. After handing out the passwords, delete the passwords " +
           "from the Import tab (or delete the tab).");
}

function createAdmin() {
  var ui = SpreadsheetApp.getUi();
  var r1 = ui.prompt("Create admin", "Username (English letters / numbers):", ui.ButtonSet.OK_CANCEL);
  if (r1.getSelectedButton() !== ui.Button.OK) return;
  var username = normUser_(r1.getResponseText());
  if (!/^[a-z0-9._-]{2,30}$/.test(username)) { ui.alert("Invalid username"); return; }

  var r2 = ui.prompt("Create admin", "Password (at least 4 characters):", ui.ButtonSet.OK_CANCEL);
  if (r2.getSelectedButton() !== ui.Button.OK) return;
  var password = r2.getResponseText();
  if (password.length < 4) { ui.alert("Password too short"); return; }

  var r3 = ui.prompt("Create admin", "Display name (optional):", ui.ButtonSet.OK_CANCEL);
  if (r3.getSelectedButton() !== ui.Button.OK) return;

  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    upsertUser_(username, r3.getResponseText().trim(), "admin", true, password, false);
  } finally {
    lock.releaseLock();
  }
  ui.alert("Admin \"" + username + "\" is ready. Sign in to the app with it.");
}
