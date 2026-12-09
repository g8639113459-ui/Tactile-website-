/** @OnlyCurrentDoc */
/*
 * Tactile Factory OS - data service.
 *
 * Keeps every row of the Factory OS app in the "docs" tab of this spreadsheet and serves it to the website.
 * Nobody signs in: whoever has the web app link of this script can read and change the factory's data.
 * Only the owner key (meta tab, B2) can remove many rows at once.
 *
 * One-time setup: run setup(), then Deploy > New deployment > Web app > Execute as: Me, Who has access: Anyone.
 * Do not edit the docs tab by hand while the factory is working.
 */

const DOCS = "docs", META = "meta";
const HEAD = ["path", "v", "deleted", "updated", "json", "json2", "json3", "json4", "json5", "json6", "json7", "json8"];
const PIECE = 40000;                       // one cell holds up to 50,000 characters; a row's JSON is split into pieces of this size
const MAX_DOC = PIECE * 8;                 // largest row that can be saved
const MAX_OPS = 600;                       // most changes in one request
const FREE_DELETES = 40;                   // more deletes than this in one request need the owner key
const PATH_OK = /^fos_[A-Za-z]{1,40}\/[A-Za-z0-9_\-]{1,150}$/;
const FEED = "fos_meta/activity", FEED_MAX = 25;
const CACHE_SECS = 21600;
const KEEP_DELETED_DAYS = 45;

function doGet() {
  return out_({ ok: true, service: "Tactile Factory OS data service" });
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, code: "invalid_argument", message: "The request could not be read." }); }
  try {
    if (!req || typeof req !== "object") return out_({ ok: false, code: "invalid_argument", message: "The request could not be read." });
    let res;
    if (req.a === "pull") res = pull_(req);
    else if (req.a === "push") res = push_(req);
    else if (req.a === "owner") res = { ok: true };
    else return out_({ ok: false, code: "invalid_argument", message: "Unknown request." });
    if (req.o !== undefined) res.owner = isOwner_(req.o);
    return out_(res);
  } catch (err) {
    return out_({ ok: false, code: "unavailable", message: String((err && err.message) || err) });
  }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_(name) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) throw new Error("The \"" + name + "\" tab is missing. Run setup() once in the script editor.");
  return sh;
}

/** Run once from the script editor. Safe to run again: it never removes data. */
function setup() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  let docs = book.getSheetByName(DOCS);
  if (!docs) docs = book.insertSheet(DOCS);
  if (docs.getMaxColumns() < HEAD.length) docs.insertColumnsAfter(docs.getMaxColumns(), HEAD.length - docs.getMaxColumns());
  docs.getRange(1, 1, 1, HEAD.length).setValues([HEAD]);
  docs.setFrozenRows(1);
  docs.getRange("A:A").setNumberFormat("@");
  docs.getRange("D:L").setNumberFormat("@");
  docs.getRange("B:C").setNumberFormat("0");
  let meta = book.getSheetByName(META);
  if (!meta) meta = book.insertSheet(META);
  const have = meta.getRange("A1:B5").getValues();
  const rows = [
    ["version", Number(have[0][1]) || 0],
    ["owner key", have[1][1] || Utilities.getUuid().replace(/-/g, "")],
    ["purged before version", Number(have[2][1]) || 0],
    ["epoch", have[3][1] || Utilities.getUuid().replace(/-/g, "").slice(0, 12)],
    ["about", "Tactile Factory OS data service. The docs tab holds one row of the app per line. Do not edit it by hand while the factory is working."],
  ];
  meta.getRange("B2").setNumberFormat("@");
  meta.getRange("B4").setNumberFormat("@");
  meta.getRange("A1:B5").setValues(rows);
  SpreadsheetApp.flush();
  CacheService.getScriptCache().remove("v");
  CacheService.getScriptCache().remove("meta");
  return "Factory OS data service is ready. Version " + rows[0][1] + ".";
}

/** version, owner key, purged-before version and epoch, read from the sheet and remembered for a few minutes. */
function meta_(fresh) {
  const cache = CacheService.getScriptCache();
  if (!fresh) {
    const c = cache.get("meta");
    if (c) { try { return JSON.parse(c); } catch (err) { /* read it again */ } }
  }
  const m = sheet_(META).getRange("B1:B4").getValues();
  const out = { v: Number(m[0][0]) || 0, owner: String(m[1][0] || ""), purged: Number(m[2][0]) || 0, epoch: String(m[3][0] || "") };
  cache.put("meta", JSON.stringify({ owner: out.owner, purged: out.purged, epoch: out.epoch }), CACHE_SECS);
  return out;
}

/**
 * The version is kept in the script's cache so that a check for news needs no spreadsheet read.
 * It is stored only while holding the lock, so a save that is half done can never leave an old version behind.
 */
function warm_() {
  const cache = CacheService.getScriptCache();
  if (cache.get("v") !== null) return;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(50)) return;
  try { cache.put("v", String(Number(sheet_(META).getRange("B1").getValue()) || 0), CACHE_SECS); } finally { lock.releaseLock(); }
}

function isOwner_(key) {
  if (!key || typeof key !== "string" || key.length < 16) return false;
  const m = meta_(false);
  return !!m.owner && key === m.owner;
}

function parse_(r) {
  let s = String(r[4] || "");
  for (let i = 5; i < HEAD.length; i++) { const piece = String(r[i] || ""); if (piece) s += piece.slice(1); }
  if (!s) return undefined;
  try { const d = JSON.parse(s); return d && typeof d === "object" && !Array.isArray(d) ? d : undefined; } catch (err) { return undefined; }
}

/** What changed after version `since`. since 0, a different epoch, or a version older than the purge line gives everything. */
function pull_(req) {
  let since = Number(req.since) || 0;
  const cache = CacheService.getScriptCache();
  if (since > 0 && !req.force) {
    const cv = cache.get("v"), cm = cache.get("meta");
    if (cv !== null && cv !== "" && cv !== undefined && Number(cv) === since && cm) {
      try { if (JSON.parse(cm).epoch === req.e) return { ok: true, v: since, e: req.e, docs: [] }; } catch (err) { /* fall through to the sheet */ }
    }
  }
  const m = meta_(true);                    // the version is read before the rows, so a save in between is seen again next time, never missed
  if (req.e !== m.epoch || since > m.v || since < m.purged) since = 0;
  const full = since === 0;
  const sh = sheet_(DOCS), last = sh.getLastRow(), docs = [];
  if (last >= 2) {
    let first = 2, count = last - 1;
    if (!full) {
      const vs = sh.getRange(2, 2, last - 1, 1).getValues();
      let lo = -1, hi = -1;
      for (let i = 0; i < vs.length; i++) if (Number(vs[i][0]) > since) { if (lo < 0) lo = i; hi = i; }
      if (lo < 0) { warm_(); return { ok: true, v: m.v, e: m.epoch, docs: [] }; }
      first = lo + 2; count = hi - lo + 1;
    }
    const rows = sh.getRange(first, 1, count, HEAD.length).getValues();
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i], p = String(r[0] || ""), v = Number(r[1]) || 0;
      if (!p || (!full && v <= since)) continue;
      const gone = Number(r[2]) === 1;
      if (gone) { if (!full) docs.push({ p: p, v: v, d: null }); continue; }
      const d = parse_(r);
      if (d !== undefined) docs.push({ p: p, v: v, d: d });
    }
  }
  warm_();
  const res = { ok: true, v: m.v, e: m.epoch, docs: docs };
  if (full) res.full = true;
  return res;
}

/** Cut a long text into cell-sized pieces without splitting a two-part character (an emoji, for one) across cells. */
function pieces_(s) {
  const out = [];
  let i = 0;
  while (i < s.length) {
    let j = Math.min(s.length, i + PIECE);
    if (j < s.length) { const c = s.charCodeAt(j); if (c >= 0xDC00 && c <= 0xDFFF) j--; }
    out.push(s.slice(i, j));
    i = j;
  }
  return out;
}

function row_(op, v, now) {
  const row = [op.p, v, op.x ? 1 : 0, now];
  const parts = op.x ? [] : pieces_(op.s);
  row.push(parts[0] || "");
  // every further piece starts with "~", so that a piece can never be read by the sheet as a formula, a number or a date
  for (let i = 1; i < HEAD.length - 4; i++) row.push(parts[i] ? "~" + parts[i] : "");
  return row;
}

/** Two devices added to the activity feed at the same moment: keep both sets of entries, newest first. */
function mergeFeed_(mine, theirs) {
  const seen = {}, out = [];
  (Array.isArray(mine) ? mine : []).concat(Array.isArray(theirs) ? theirs : []).forEach(function (a) {
    if (!a || typeof a !== "object") return;
    const k = JSON.stringify(a);
    if (seen[k]) return;
    seen[k] = 1;
    out.push(a);
  });
  out.sort(function (a, b) { return (Number(b.at) || 0) - (Number(a.at) || 0); });
  return out.slice(0, FEED_MAX);
}

/** Save a batch of changes, then answer like pull_ so the sender also learns what others changed. */
function push_(req) {
  const ops = req.ops;
  if (!Array.isArray(ops) || !ops.length) return pull_(req);
  if (ops.length > MAX_OPS) return { ok: false, code: "invalid_argument", message: "Too many changes in one request." };
  const byPath = {}, order = [];
  for (let i = 0; i < ops.length; i++) {
    const op = ops[i];
    if (!op || typeof op.p !== "string" || !PATH_OK.test(op.p)) return { ok: false, code: "invalid_argument", message: "A change has no valid name.", p: op && typeof op.p === "string" ? op.p : undefined };
    const one = { p: op.p, x: !!op.x, b: Number(op.b) };
    if (!one.x) {
      if (!op.d || typeof op.d !== "object" || Array.isArray(op.d)) return { ok: false, code: "invalid_argument", message: "A change carries no data.", p: op.p };
      one.d = op.d;
      one.s = JSON.stringify(op.d);
      if (one.s.length > MAX_DOC - 16) return { ok: false, code: "invalid_argument", message: "One entry is too large to save.", p: op.p };
    }
    if (!(op.p in byPath)) order.push(op.p);
    byPath[op.p] = one;                     // the last change to a row in one request wins
  }
  let deletes = 0;
  for (let i = 0; i < order.length; i++) if (byPath[order[i]].x) deletes++;
  if (deletes > FREE_DELETES && !isOwner_(req.o)) return { ok: false, code: "owner_needed", message: "Only the owner can remove this many entries at once." };

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return { ok: false, code: "unavailable", message: "The data service is busy. Trying again." };
  try {
    CacheService.getScriptCache().remove("v");
    const sh = sheet_(DOCS), metaCell = sheet_(META).getRange("B1");
    const v = (Number(metaCell.getValue()) || 0) + 1;
    const last = sh.getLastRow(), at = {}, free = [];
    if (last >= 2) {
      const paths = sh.getRange(2, 1, last - 1, 1).getValues();
      for (let i = 0; i < paths.length; i++) { const p = String(paths[i][0] || ""); if (p) at[p] = i + 2; else free.push(i + 2); }
    }
    const feed = byPath[FEED];
    if (feed && !feed.x && at[FEED] && isFinite(feed.b)) {
      const cur = sh.getRange(at[FEED], 1, 1, HEAD.length).getValues()[0];
      if (Number(cur[2]) !== 1 && Number(cur[1]) > feed.b) {         // someone else saved the feed after this device last saw it
        const theirs = parse_(cur);
        if (theirs && Array.isArray(theirs.items) && Array.isArray(feed.d.items)) {
          const merged = {};
          Object.keys(feed.d).forEach(function (k) { merged[k] = feed.d[k]; });
          merged.items = mergeFeed_(feed.d.items, theirs.items);
          const s = JSON.stringify(merged);
          if (s.length <= MAX_DOC - 16) feed.s = s;
        }
      }
    }
    const now = new Date().toISOString(), fresh = [], updates = [], gone = [];
    for (let i = 0; i < order.length; i++) {
      const op = byPath[order[i]];
      // a deleted row keeps its last data on the sheet until the clean-up, so a mistake can still be undone by hand
      if (op.x) { if (at[op.p]) gone.push([at[op.p], [op.p, v, 1, now]]); continue; }   // deleting something never saved leaves nothing to record
      const row = row_(op, v, now);
      if (at[op.p]) updates.push([at[op.p], row]); else fresh.push(row);
    }
    while (fresh.length && free.length) updates.push([free.shift(), fresh.shift()]);   // lines of rows removed long ago are used again
    writeRows_(sh, updates, HEAD.length);
    writeRows_(sh, gone, 4);
    if (fresh.length) {
      const start = last < 1 ? 2 : last + 1, room = sh.getMaxRows() - start + 1;
      if (room < fresh.length) sh.insertRowsAfter(sh.getMaxRows(), Math.max(fresh.length - room, 500));
      sh.getRange(start, 1, fresh.length, HEAD.length).setValues(fresh);
    }
    SpreadsheetApp.flush();
    metaCell.setValue(v);                   // the version moves only after the rows are in
    SpreadsheetApp.flush();
    CacheService.getScriptCache().put("v", String(v), CACHE_SECS);
    if (v % 200 === 0) { try { purge_(sh); } catch (err) { /* tried again later */ } }
  } finally {
    lock.releaseLock();
  }
  const res = pull_({ since: req.since, e: req.e, force: true });
  res.pushed = order.length;
  return res;
}

/** Write changed lines. A few are written one group at a time; many are written in one go, so a big save stays fast. */
function writeRows_(sh, updates, width) {
  if (!updates.length) return;
  updates.sort(function (a, b) { return a[0] - b[0]; });
  const groups = [];
  for (let i = 0; i < updates.length; i++) {
    const g = groups[groups.length - 1];
    if (g && updates[i][0] === g.row + g.rows.length) g.rows.push(updates[i][1]); else groups.push({ row: updates[i][0], rows: [updates[i][1]] });
  }
  if (groups.length <= 12) {
    groups.forEach(function (g) { sh.getRange(g.row, 1, g.rows.length, width).setValues(g.rows); });
    return;
  }
  const top = updates[0][0], n = updates[updates.length - 1][0] - top + 1;
  const block = sh.getRange(top, 1, n, width), all = block.getValues();
  updates.forEach(function (u) { all[u[0] - top] = u[1]; });
  block.setValues(all);
}

/**
 * Deleted rows are kept for 45 days so that every device hears of the deletion. After that their lines are emptied and used again.
 * Lines never move, so a device that is reading at the same moment cannot miss anything.
 */
function purge_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const rows = sh.getRange(2, 1, last - 1, 4).getValues(), cut = Date.now() - KEEP_DELETED_DAYS * 24 * 3600 * 1000;
  const blank = HEAD.map(function () { return ""; }), updates = [];
  let line = 0;
  for (let i = 0; i < rows.length; i++) {
    if (!rows[i][0] || Number(rows[i][2]) !== 1) continue;
    const t = Date.parse(String(rows[i][3]));
    if (!(t < cut)) continue;
    line = Math.max(line, Number(rows[i][1]) || 0);
    updates.push([i + 2, blank]);
  }
  if (!updates.length) return 0;
  // the line is moved first: a device that last asked before it is sent everything, so it never needs the removed lines
  const cell = sheet_(META).getRange("B3");
  cell.setValue(Math.max(Number(cell.getValue()) || 0, line));
  SpreadsheetApp.flush();
  CacheService.getScriptCache().remove("meta");
  writeRows_(sh, updates, HEAD.length);
  SpreadsheetApp.flush();
  return updates.length;
}
