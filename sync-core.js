(function (root, factory) {
  var api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.EisenhowerSync = api;
})(typeof self !== "undefined" ? self : this, function () {
  var ZONES = ["inbox", "do", "plan", "delegate", "drop"];
  var QUAD_LABELS = {
    inbox: "Входящие",
    do: "Сделать",
    plan: "Запланировать",
    delegate: "Делегировать",
    drop: "Убрать"
  };
  var LABEL_TO_ZONE = {};
  ZONES.forEach(function (id) {
    LABEL_TO_ZONE[QUAD_LABELS[id]] = id;
  });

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


  function sanitizeName(name) {
    var s = String(name == null ? "" : name).replace(/\s+/g, " ").trim();
    s = s.replace(/[\\\/\?\*\[\]:]/g, "").trim();
    if (s.length > 40) s = s.slice(0, 40).trim();
    return s;
  }

  function isValidKey(key) {
    return typeof key === "string" && /^[A-Za-z0-9_-]{32,128}$/.test(key);
  }

  function isWebAppUrl(url) {
    if (typeof url !== "string") return false;
    var u = url.trim();
    if (/^https:\/\/script\.google\.com\/macros\/s\/[A-Za-z0-9_-]+\/exec$/.test(u)) return true;
    if (/^https:\/\/script\.google\.com\/a\/macros\/[^/]+\/s\/[A-Za-z0-9_-]+\/exec$/.test(u)) return true;
    if (/^https?:\/\/(localhost|127\.0\.0\.1)(:\d+)?\/exec\/?$/.test(u)) return true;
    return false;
  }

  function makeSyncLink(origin, url, key) {
    var base = String(origin || "").replace(/\/$/, "");
    if (!/\/eisenhower$/i.test(base) && base.indexOf("github.io") !== -1) {
      /* origin may already include the path */
    }
    return base + (base.slice(-1) === "/" ? "" : "/") + "#u=" +
      encodeURIComponent(url) + "&k=" + encodeURIComponent(key);
  }

  function parseSyncLink(href) {
    if (!href) return null;
    try {
      var hash = href;
      var hashAt = href.indexOf("#");
      if (hashAt !== -1) hash = href.slice(hashAt + 1);
      if (hash.charAt(0) === "#") hash = hash.slice(1);
      var q = new URLSearchParams(hash);
      var url = (q.get("u") || "").trim();
      var key = (q.get("k") || "").trim();
      if (isWebAppUrl(url) && isValidKey(key)) return { url: url, key: key };
    } catch (e) {}
    return null;
  }

  return {
    ZONES: ZONES,
    QUAD_LABELS: QUAD_LABELS,
    LABEL_TO_ZONE: LABEL_TO_ZONE,
    normalizeTask: normalizeTask,
    mergeTasks: mergeTasks,
    winner: winner,
    sanitizeName: sanitizeName,
    isValidKey: isValidKey,
    isWebAppUrl: isWebAppUrl,
    makeSyncLink: makeSyncLink,
    parseSyncLink: parseSyncLink
  };
});
