/**
 * Матрица Эйзенхауэра — синхронизация через эту таблицу.
 * Несколько пользователей: у каждого свой ключ и свой лист.
 * Старый ключ по-прежнему открывает лист «Задачи» (владелец).
 * Вставьте весь файл в Apps Script и сохраните, затем обновите развёртывание
 * новой версией. URL веб-приложения при этом не меняется.
 */

var DEFAULT_SHEET = "Задачи";
var HEADERS = ["ID", "Текст", "Квадрат", "Выполнена", "Создана", "Изменена", "Удалена", "Порядок"];
var ZONES = ["inbox", "do", "plan", "delegate", "drop"];
var QUAD_LABELS = {
  inbox: "Входящие",
  do: "Сделать",
  plan: "Запланировать",
  delegate: "Делегировать",
  drop: "Убрать"
};
var LABEL_TO_ZONE = {
  "Входящие": "inbox",
  "Сделать": "do",
  "Запланировать": "plan",
  "Делегировать": "delegate",
  "Убрать": "drop"
};
var OWNER_NAME = "Артем";
var SHEET_PREFIX = "Задачи — ";

function doGet() {
  return json_({ ok: true, service: "eisenhower" });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    if (isMissingPost_(e)) {
      return json_({ ok: false, error: "empty" });
    }
    var body = JSON.parse(e.postData.contents);
    var props = PropertiesService.getScriptProperties();
    migrateOwner_(props);

    if (body.action === "init") {
      return handleInit_(props, body);
    }
    if (body.action === "sync") {
      return handleSync_(props, body);
    }
    if (body.action === "invite") {
      return handleInvite_(props, body);
    }
    return json_({ ok: false, error: "bad_action" });
  } catch (err) {
    return json_({ ok: false, error: errorText_(err) });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.TEXT);
}

function isMissingPost_(e) {
  if (!e) return true;
  if (!e.postData) return true;
  if (!e.postData.contents) return true;
  return false;
}

function errorText_(err) {
  if (!err) return "error";
  if (err.message) return String(err.message);
  return String(err);
}

function isValidKey(key) {
  if (typeof key !== "string") return false;
  return /^[A-Za-z0-9_-]{32,128}$/.test(key);
}

function firstTime_(a, b, c) {
  var x = Number(a);
  if (x) return x;
  x = Number(b);
  if (x) return x;
  x = Number(c);
  if (x) return x;
  return 0;
}

function textOrEmpty_(v) {
  if (v == null) return "";
  return String(v);
}

function zoneOrInbox_(quadrant) {
  if (ZONES.indexOf(quadrant) !== -1) return quadrant;
  var mapped = LABEL_TO_ZONE[quadrant];
  if (mapped) return mapped;
  return "inbox";
}

function isDoneValue_(v) {
  if (v === true) return true;
  if (v === "Да") return true;
  if (v === "да") return true;
  if (v === "TRUE") return true;
  if (v === "true") return true;
  if (v === 1) return true;
  if (v === "1") return true;
  return false;
}

function normalizeTask(t) {
  if (!t) return null;
  if (t.id == null) return null;
  if (String(t.id) === "") return null;
  var deletedAt = 0;
  if (t.deletedAt) deletedAt = Number(t.deletedAt);
  var created = firstTime_(t.created, 0, 0);
  var updatedAt = firstTime_(t.updatedAt, deletedAt, created);
  return {
    id: String(t.id),
    text: textOrEmpty_(t.text).replace(/\s+/g, " ").trim().slice(0, 400),
    quadrant: zoneOrInbox_(t.quadrant),
    done: isDoneValue_(t.done),
    created: created,
    order: firstTime_(t.order, 0, 0),
    updatedAt: updatedAt,
    deletedAt: firstTime_(deletedAt, 0, 0)
  };
}

function winner(a, b) {
  if (a.updatedAt !== b.updatedAt) return a.updatedAt > b.updatedAt ? a : b;
  var aDel = a.deletedAt ? 1 : 0;
  var bDel = b.deletedAt ? 1 : 0;
  if (aDel !== bDel) return aDel ? a : b;
  if (a.deletedAt !== b.deletedAt) return a.deletedAt > b.deletedAt ? a : b;
  return a.id <= b.id ? a : b;
}

function asArray_(v) {
  if (Array.isArray(v)) return v;
  return [];
}

function mergeTasks(a, b) {
  var map = {};
  var list = [].concat(asArray_(a)).concat(asArray_(b));
  for (var i = 0; i < list.length; i++) {
    var t = normalizeTask(list[i]);
    if (!t) continue;
    var prev = map[t.id];
    map[t.id] = prev ? winner(prev, t) : t;
  }
  return Object.keys(map).map(function (id) { return map[id]; });
}

function getBook_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error("Откройте скрипт из таблицы через Расширения → Apps Script");
  return ss;
}

function parseUsers_(raw) {
  if (!raw) return {};
  try {
    var data = JSON.parse(raw);
    if (data) {
      if (typeof data === "object") return data;
    }
  } catch (err) {}
  return {};
}

function saveUsers_(props, users) {
  props.setProperty("USERS", JSON.stringify(users));
}

function migrateOwner_(props) {
  var ownerKey = props.getProperty("SYNC_KEY");
  var users = parseUsers_(props.getProperty("USERS"));
  if (!ownerKey) return;
  if (users[ownerKey]) return;
  users[ownerKey] = { name: OWNER_NAME, sheet: DEFAULT_SHEET, role: "owner" };
  saveUsers_(props, users);
}

function lookupUser_(props, key) {
  if (!isValidKey(key)) return null;
  migrateOwner_(props);
  var users = parseUsers_(props.getProperty("USERS"));
  if (users[key]) return users[key];
  var ownerKey = props.getProperty("SYNC_KEY");
  if (ownerKey) {
    if (ownerKey === key) {
      return { name: OWNER_NAME, sheet: DEFAULT_SHEET, role: "owner" };
    }
  }
  return null;
}

function isOwner_(user) {
  if (!user) return false;
  if (user.role === "owner") return true;
  return false;
}

function profile_(user) {
  return { role: user.role, name: user.name, sheet: user.sheet };
}

function handleInit_(props, body) {
  if (!isValidKey(body.key)) return json_({ ok: false, error: "bad_key" });
  var ownerKey = props.getProperty("SYNC_KEY");
  if (!ownerKey) {
    props.setProperty("SYNC_KEY", body.key);
    var users = {};
    users[body.key] = { name: OWNER_NAME, sheet: DEFAULT_SHEET, role: "owner" };
    saveUsers_(props, users);
    ensureSheet_(DEFAULT_SHEET);
    return json_({ ok: true, init: true, role: "owner", name: OWNER_NAME, sheet: DEFAULT_SHEET });
  }
  var user = lookupUser_(props, body.key);
  if (user) {
    var out = profile_(user);
    out.ok = true;
    out.init = false;
    return json_(out);
  }
  return json_({ ok: false, error: "already_initialized" });
}

function handleSync_(props, body) {
  var user = lookupUser_(props, body.key);
  if (!user) return json_({ ok: false, error: "forbidden" });
  var incoming = asArray_(body.tasks);
  if (incoming.length > 2000) return json_({ ok: false, error: "too_many" });
  var merged = mergeTasks(incoming, readTasks_(user.sheet));
  writeTasks_(user.sheet, merged);
  var out = profile_(user);
  out.ok = true;
  out.tasks = merged;
  return json_(out);
}

function sanitizeName_(name) {
  var s = textOrEmpty_(name).replace(/\s+/g, " ").trim();
  s = s.replace(/[\\\/\?\*\[\]:]/g, "").trim();
  if (s.length > 40) s = s.slice(0, 40).trim();
  return s;
}

function usedSheets_(users) {
  var used = {};
  used[DEFAULT_SHEET] = true;
  used["Инструкция"] = true;
  var keys = Object.keys(users);
  for (var i = 0; i < keys.length; i++) {
    var sheet = users[keys[i]].sheet;
    if (sheet) used[sheet] = true;
  }
  return used;
}

function uniqueSheetName_(users, base) {
  var used = usedSheets_(users);
  if (!used[base]) return base;
  var n = 2;
  while (n < 100) {
    var candidate = base + " " + n;
    if (!used[candidate]) return candidate;
    n = n + 1;
  }
  return base + " " + String(Date.now());
}

function handleInvite_(props, body) {
  var owner = lookupUser_(props, body.key);
  if (!isOwner_(owner)) return json_({ ok: false, error: "forbidden" });
  if (!isValidKey(body.newKey)) return json_({ ok: false, error: "bad_key" });
  var users = parseUsers_(props.getProperty("USERS"));
  if (users[body.newKey]) return json_({ ok: false, error: "key_exists" });
  var ownerKey = props.getProperty("SYNC_KEY");
  if (ownerKey) {
    if (ownerKey === body.newKey) return json_({ ok: false, error: "key_exists" });
  }
  var name = sanitizeName_(body.name);
  if (!name) return json_({ ok: false, error: "bad_name" });
  var sheet = uniqueSheetName_(users, SHEET_PREFIX + name);
  ensureSheet_(sheet);
  users[body.newKey] = { name: name, sheet: sheet, role: "user" };
  saveUsers_(props, users);
  return json_({
    ok: true,
    role: "user",
    name: name,
    sheet: sheet,
    key: body.newKey
  });
}

function ensureSheet_(sheetName) {
  var ss = getBook_();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) sheet = ss.insertSheet(sheetName);
  var width = HEADERS.length;
  var header = sheet.getRange(1, 1, 1, width).getValues()[0];
  var mismatch = false;
  for (var i = 0; i < width; i++) {
    if (String(textOrEmpty_(header[i])) !== HEADERS[i]) {
      mismatch = true;
      break;
    }
  }
  if (mismatch) sheet.getRange(1, 1, 1, width).setValues([HEADERS]);
  return sheet;
}

function parseTime_(v) {
  if (v === 0) return 0;
  if (!v) return 0;
  if (Object.prototype.toString.call(v) === "[object Date]") {
    if (!isNaN(v.getTime())) return v.getTime();
  }
  if (typeof v === "number") {
    if (isFinite(v)) return v;
  }
  var t = Date.parse(String(v));
  if (isNaN(t)) return 0;
  return t;
}

function iso_(ms) {
  if (!ms) return "";
  return new Date(Number(ms)).toISOString();
}

function readTasks_(sheetName) {
  var sheet = ensureSheet_(sheetName);
  var last = sheet.getLastRow();
  if (last < 2) return [];
  var values = sheet.getRange(2, 1, last - 1, HEADERS.length).getValues();
  var out = [];
  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    if (!row[0]) continue;
    var t = normalizeTask({
      id: row[0],
      text: row[1],
      quadrant: row[2],
      done: row[3],
      created: parseTime_(row[4]),
      updatedAt: parseTime_(row[5]),
      deletedAt: parseTime_(row[6]),
      order: row[7]
    });
    if (t) out.push(t);
  }
  return out;
}

function writeTasks_(sheetName, tasks) {
  var sheet = ensureSheet_(sheetName);
  var last = sheet.getLastRow();
  if (last > 1) sheet.getRange(2, 1, last - 1, HEADERS.length).clearContent();
  if (!tasks.length) return;
  var rows = tasks.slice().sort(function (a, b) {
    var ad = a.deletedAt ? 1 : 0;
    var bd = b.deletedAt ? 1 : 0;
    if (ad !== bd) return ad - bd;
    if (a.quadrant !== b.quadrant) return a.quadrant < b.quadrant ? -1 : 1;
    var ao = firstTime_(a.order, 0, 0);
    var bo = firstTime_(b.order, 0, 0);
    return ao - bo;
  }).map(function (t) {
    var label = QUAD_LABELS[t.quadrant];
    if (!label) label = t.quadrant;
    return [
      t.id,
      t.text,
      label,
      t.done ? "Да" : "",
      iso_(t.created),
      iso_(t.updatedAt),
      iso_(t.deletedAt),
      firstTime_(t.order, 0, 0)
    ];
  });
  sheet.getRange(2, 1, rows.length, HEADERS.length).setValues(rows);
}
