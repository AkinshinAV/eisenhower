/**
 * Матрица Эйзенхауэра — синхронизация через эту таблицу.
 * Вставьте этот файл в Расширения → Apps Script, затем опубликуйте как веб-приложение:
 * выполнять от моего имени, доступ «все».
 * Ключ синхронизации задаёт сайт при первом подключении, в репозиторий он не входит.
 */

var SHEET_NAME = "Задачи";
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

function doGet() {
  return json_({ ok: true, service: "eisenhower" });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    if (!e || !e.postData || !e.postData.contents) {
      return json_({ ok: false, error: "empty" });
    }
    var body = JSON.parse(e.postData.contents);
    var props = PropertiesService.getScriptProperties();
    var stored = props.getProperty("SYNC_KEY");

    if (body.action === "init") {
      if (!isValidKey(body.key)) return json_({ ok: false, error: "bad_key" });
      if (!stored) {
        props.setProperty("SYNC_KEY", body.key);
        ensureSheet_();
        return json_({ ok: true, init: true });
      }
      if (stored === body.key) return json_({ ok: true, init: false });
      return json_({ ok: false, error: "already_initialized" });
    }

    if (body.action === "sync") {
      if (!stored || stored !== body.key) return json_({ ok: false, error: "forbidden" });
      var incoming = Array.isArray(body.tasks) ? body.tasks : [];
      if (incoming.length > 2000) return json_({ ok: false, error: "too_many" });
      var merged = mergeTasks(incoming, readTasks_());
      writeTasks_(merged);
      return json_({ ok: true, tasks: merged });
    }

    return json_({ ok: false, error: "bad_action" });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.TEXT);
}

function isValidKey(key) {
  return typeof key === "string" && /^[A-Za-z0-9_-]{32,128}$/.test(key);
}

function normalizeTask(t) {
  if (!t || t.id == null || String(t.id) === "") return null;
  var deletedAt = t.deletedAt ? Number(t.deletedAt) : 0;
  var created = Number(t.created) || 0;
  var updatedAt = Number(t.updatedAt) || deletedAt || created || 0;
  var quadrant = t.quadrant;
  if (ZONES.indexOf(quadrant) === -1) {
    quadrant = LABEL_TO_ZONE[quadrant] || "inbox";
  }
  var done = t.done === true || t.done === "Да" || t.done === "да" ||
    t.done === "TRUE" || t.done === "true" || t.done === 1 || t.done === "1";
  return {
    id: String(t.id),
    text: String(t.text || "").replace(/\s+/g, " ").trim().slice(0, 400),
    quadrant: quadrant,
    done: !!done,
    created: created,
    order: Number(t.order) || 0,
    updatedAt: updatedAt,
    deletedAt: deletedAt || 0
  };
}

function winner(a, b) {
  if (a.updatedAt !== b.updatedAt) return a.updatedAt > b.updatedAt ? a : b;
  if (!!a.deletedAt !== !!b.deletedAt) return a.deletedAt ? a : b;
  if (a.deletedAt !== b.deletedAt) return a.deletedAt > b.deletedAt ? a : b;
  return a.id <= b.id ? a : b;
}

function mergeTasks(a, b) {
  var map = {};
  var list = [].concat(Array.isArray(a) ? a : []).concat(Array.isArray(b) ? b : []);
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

function ensureSheet_() {
  var ss = getBook_();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  var width = HEADERS.length;
  var header = sheet.getRange(1, 1, 1, width).getValues()[0];
  var mismatch = false;
  for (var i = 0; i < width; i++) {
    if (String(header[i] || "") !== HEADERS[i]) { mismatch = true; break; }
  }
  if (mismatch) sheet.getRange(1, 1, 1, width).setValues([HEADERS]);
  return sheet;
}

function parseTime_(v) {
  if (!v && v !== 0) return 0;
  if (Object.prototype.toString.call(v) === "[object Date]" && !isNaN(v.getTime())) return v.getTime();
  if (typeof v === "number" && isFinite(v)) return v;
  var t = Date.parse(String(v));
  return isNaN(t) ? 0 : t;
}

function iso_(ms) {
  if (!ms) return "";
  return new Date(Number(ms)).toISOString();
}

function readTasks_() {
  var sheet = ensureSheet_();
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

function writeTasks_(tasks) {
  var sheet = ensureSheet_();
  var last = sheet.getLastRow();
  if (last > 1) sheet.getRange(2, 1, last - 1, HEADERS.length).clearContent();
  if (!tasks.length) return;
  var rows = tasks.slice().sort(function (a, b) {
    var ad = a.deletedAt ? 1 : 0;
    var bd = b.deletedAt ? 1 : 0;
    if (ad !== bd) return ad - bd;
    if (a.quadrant !== b.quadrant) return a.quadrant < b.quadrant ? -1 : 1;
    return (a.order || 0) - (b.order || 0);
  }).map(function (t) {
    return [
      t.id,
      t.text,
      QUAD_LABELS[t.quadrant] || t.quadrant,
      t.done ? "Да" : "",
      iso_(t.created),
      iso_(t.updatedAt),
      iso_(t.deletedAt),
      t.order || 0
    ];
  });
  sheet.getRange(2, 1, rows.length, HEADERS.length).setValues(rows);
}
