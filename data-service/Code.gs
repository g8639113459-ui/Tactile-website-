/** @OnlyCurrentDoc */
/*
 * Tactile Factory OS - data service.
 *
 * Keeps every row of the Factory OS app in the "docs" tab of this spreadsheet and serves it to the website.
 * Nobody signs in. When the meta tab holds a team code (B6), every request must carry it or the owner code (B7).
 * With B6 empty, whoever has this web app's address (the long team link) can use it.
 * Only the owner code or the owner key (B2) can remove many rows at once.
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
const CACHE_SECS = 21600, META_SECS = 120;
const KEEP_DELETED_DAYS = 45;

function doGet() {
  return out_({ ok: true, service: "Tactile Factory OS data service" });
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, code: "invalid_argument", message: "The request could not be read." }); }
  try {
    if (!req || typeof req !== "object") return out_({ ok: false, code: "invalid_argument", message: "The request could not be read." });
    const role = role_(req.c);
    if (!role) { Utilities.sleep(1000); return out_({ ok: false, code: "bad_code", message: "The code in this link is not right." }); }
    const owner = role === "owner" || isOwner_(req.o);
    let res;
    if (req.a === "pull") res = pull_(req);
    else if (req.a === "push") res = push_(req, owner);
    else if (req.a === "owner") res = { ok: true };
    else if (req.a === "art") res = art_(req);
    else if (req.a === "upload") res = upload_(req);
    else if (req.a === "pics") res = pics_(req);
    else if (req.a === "pic") res = savePic_(req);
    else return out_({ ok: false, code: "invalid_argument", message: "Unknown request." });
    res.owner = owner;
    if (res.ok) res.t = meta_(false).team;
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
  const have = meta.getRange("A1:B7").getValues();
  const rows = [
    ["version", Number(have[0][1]) || 0],
    ["owner key", have[1][1] || Utilities.getUuid().replace(/-/g, "")],
    ["purged before version", Number(have[2][1]) || 0],
    ["epoch", have[3][1] || Utilities.getUuid().replace(/-/g, "").slice(0, 12)],
    ["about", "Tactile Factory OS data service. The docs tab holds one row of the app per line. Do not edit it by hand while the factory is working."],
    ["team code", String(have[5][1] || "").toUpperCase()],   // fill in (8 letters) to require a code on every request
    ["owner code", String(have[6][1] || code_()).toUpperCase()],
  ];
  const files = meta.getRange("A8:B8").getValues()[0];
  if (!files[1]) meta.getRange("A8").setValue("files folder id");
  meta.getRange("B2").setNumberFormat("@");
  meta.getRange("B4").setNumberFormat("@");
  meta.getRange("B6:B7").setNumberFormat("@");
  meta.getRange("A1:B7").setValues(rows);
  SpreadsheetApp.flush();
  CacheService.getScriptCache().remove("v");
  CacheService.getScriptCache().remove("meta");
  return "Factory OS data service is ready. Version " + rows[0][1] + ".";
}

/** An 8-letter code without letters that look alike (no 0, O, 1, I, L). */
function code_() {
  const A = "ABCDEFGHJKMNPQRSTUVWXYZ23456789";
  const hex = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, "");
  let s = "";
  for (let i = 0; s.length < 8; i += 2) s += A.charAt(parseInt(hex.substr(i, 2), 16) % A.length);
  return s;
}

/** "team", "owner" or null for the code a request carries. A new code works at once; an old one stops within 2 minutes of being changed. */
function role_(c) {
  let m = meta_(false);
  if (m.team === undefined) m = meta_(true);
  // No team code on the meta tab (B6 empty): the service is open to whoever has its address, as with the long team link.
  if (!m.team) { c = String(c || "").trim().toUpperCase(); return m.ownerCode && c === m.ownerCode ? "owner" : "team"; }
  c = String(c || "").trim().toUpperCase();
  if (!/^[A-Z2-9]{6,12}$/.test(c)) return null;
  if (m.team === undefined || (c !== m.team && c !== m.ownerCode)) m = meta_(true);
  if (m.ownerCode && c === m.ownerCode) return "owner";
  if (m.team && c === m.team) return "team";
  return null;
}

/** version, owner key, purged-before version, epoch and the two codes, read from the sheet and remembered for a few hours. */
function meta_(fresh) {
  const cache = CacheService.getScriptCache();
  if (!fresh) {
    const c = cache.get("meta");
    if (c) { try { return JSON.parse(c); } catch (err) { /* read it again */ } }
  }
  const m = sheet_(META).getRange("B1:B7").getValues();
  const out = { v: Number(m[0][0]) || 0, owner: String(m[1][0] || ""), purged: Number(m[2][0]) || 0, epoch: String(m[3][0] || ""),
    team: String(m[5][0] || "").trim().toUpperCase(), ownerCode: String(m[6][0] || "").trim().toUpperCase() };
  cache.put("meta", JSON.stringify({ owner: out.owner, purged: out.purged, epoch: out.epoch, team: out.team, ownerCode: out.ownerCode }), META_SECS);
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
function push_(req, owner) {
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
  if (deletes > FREE_DELETES && !owner) return { ok: false, code: "owner_needed", message: "Only the owner can remove this many entries at once." };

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


/* ---------------- Artwork files ---------------- */

const READ_MAX = 45 * 1024 * 1024;        // larger files are listed but not read
const FOLDER_MAX = 60;                    // files read from one folder link
const PIC_MAX = 12;                       // pictures in one request
const PIC_BYTES = 70000;                  // largest picture passed on; it must also fit one cache entry
const BIG_PIC = 4 * 1024 * 1024;          // Drive's own picture can be large: one is passed to a device, which sends back a small one
const PREVIEWS = "_previews";             // small pictures made by the uploading phone or PC, inside Production Files
const UPLOAD_MAX = 48 * 1024 * 1024;      // base64 characters in one upload (a file of about 36 MB)

/** File or folder id from a Google Drive link (or a bare id). */
function ids_(link) {
  link = String(link || "").trim();
  let m = /\/folders\/([A-Za-z0-9_\-]{10,})/.exec(link);
  if (m) return { folder: m[1] };
  m = /\/d\/([A-Za-z0-9_\-]{10,})/.exec(link) || /[?&]id=([A-Za-z0-9_\-]{10,})/.exec(link) || /^([A-Za-z0-9_\-]{20,})$/.exec(link);
  return m ? { file: m[1] } : null;
}

/** zlib (FlateDecode) data to bytes, for compressed parts of PDFs. */
function zinflate_(u) {
  let raw = u;
  if ((u[0] & 0x0f) === 8 && ((u[0] << 8) | u[1]) % 31 === 0) raw = u.subarray(2);
  for (let size = Math.max(65536, raw.length * 8); size <= 64 * 1024 * 1024; size *= 4) {
    const out = TINF(raw, new Uint8Array(size));
    if (out.length < size) return out;
  }
  throw new Error("too large");
}

/** Name, link and size of one Drive file. Only the size of the artwork is read from it. */
function measure_(file, pic) {
  const out = { id: file.getId(), name: file.getName(), mime: file.getMimeType(), url: file.getUrl(), bytes: file.getSize(), pages: [] };
  if (!/pdf|image\/(jpeg|png)/i.test(out.mime) && !/\.(pdf|jpe?g|png)$/i.test(out.name)) { out.note = "Only PDF, JPEG and PNG files are read."; return out; }
  if (pic) {                                // pic: { big: how many large pictures may still go in this answer }
    try {
      const t = file.getThumbnail(), d = picData_(t ? t.getBytes() : null, PIC_BYTES);
      if (d) out.pic = d;
      else if (pic.big > 0) { const b = picData_(t ? t.getBytes() : null, BIG_PIC); if (b) { pic.big--; out.bigpic = b; } }
    } catch (err) { /* no picture yet */ }
  }
  if (out.bytes > READ_MAX) { out.note = "Over 45 MB: too large to read here. Type the size in."; return out; }
  try {
    const r = ART.read(file.getBlob().getDataAsString("ISO-8859-1"), zinflate_);
    out.kind = r.kind; out.pages = r.pages;
    if (r.note) out.note = r.note;
    if (r.dpi) out.dpi = r.dpi;
    if (r.px) out.px = r.px;
  } catch (err) { out.note = "The size could not be read. Type it in."; }
  return out;
}

/** Sizes of the artwork behind a Drive link: one file, or every PDF, JPEG and PNG in a folder. */
function art_(req) {
  const id = ids_(req.link);
  if (!id) return { ok: false, code: "invalid_argument", message: "That is not a Google Drive link." };
  const start = Date.now();
  try {
    if (id.folder) {
      const folder = DriveApp.getFolderById(id.folder), it = folder.getFiles(), files = [], pic = { big: 1 };
      let more = false;
      while (it.hasNext()) {
        const f = it.next();
        if (!/pdf|image\/(jpeg|png)/i.test(f.getMimeType())) continue;
        if (files.length >= FOLDER_MAX || Date.now() - start > 240000) { more = true; break; }
        files.push(measure_(f, files.length < 8 ? pic : null));
      }
      files.sort(function (a, b) { return a.name < b.name ? -1 : a.name > b.name ? 1 : 0; });
      return { ok: true, folder: folder.getName(), files: files, more: more };
    }
    return { ok: true, files: [measure_(DriveApp.getFileById(id.file), { big: 1 })] };
  } catch (err) {
    return { ok: false, code: "not_found", message: "This Drive link cannot be opened. It must be in, or shared with, the factory's Google account." };
  }
}

/** The "Production Files" folder next to this spreadsheet, made on first use. */
function filesRoot_() {
  const cell = sheet_(META).getRange("B8"), id = String(cell.getValue() || "");
  if (id) { try { return DriveApp.getFolderById(id); } catch (err) { /* made again below */ } }
  const parents = DriveApp.getFileById(SpreadsheetApp.getActiveSpreadsheet().getId()).getParents();
  const home = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
  const found = home.getFoldersByName("Production Files");
  const root = found.hasNext() ? found.next() : home.createFolder("Production Files");
  sheet_(META).getRange("A8").setValue("files folder id");
  cell.setNumberFormat("@").setValue(root.getId());
  return root;
}

/** Save one artwork file sent from a phone or PC into Production Files > client. */
function upload_(req) {
  const data = String(req.data || "");
  if (!data || data.length > UPLOAD_MAX) return { ok: false, code: "invalid_argument", message: "Files over 36 MB cannot be sent from here. Put them in Drive and paste the link." };
  let bytes;
  try { bytes = Utilities.base64Decode(data); } catch (err) { return { ok: false, code: "invalid_argument", message: "The file could not be read." }; }
  let head = "";
  for (let i = 0; i < Math.min(bytes.length, 1100); i++) head += String.fromCharCode(bytes[i] & 255);
  const kind = ART.kind(head);
  if (!kind) return { ok: false, code: "invalid_argument", message: "Only PDF, JPEG and PNG files can be saved." };
  const mime = kind === "pdf" ? "application/pdf" : kind === "png" ? "image/png" : "image/jpeg";
  const name = (String(req.name || "artwork").replace(/[\\/:*?"<>|\u0000-\u001f]+/g, "-").trim() || "artwork").slice(0, 150);
  const client = (String(req.client || "").replace(/[\\/:*?"<>|\u0000-\u001f]+/g, "-").trim() || "No client").slice(0, 80);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { ok: false, code: "unavailable", message: "The data service is busy. Trying again." };
  let folder;
  try {
    const root = filesRoot_(), found = root.getFoldersByName(client);
    folder = found.hasNext() ? found.next() : root.createFolder(client);
  } finally { lock.releaseLock(); }
  const file = folder.createFile(Utilities.newBlob(bytes, mime, name));
  const out = { ok: true, file: { id: file.getId(), name: file.getName(), url: file.getUrl(), bytes: file.getSize() } };
  const thumb = String(req.thumb || "");
  if (thumb && thumb.length <= 96000) {     // the small picture is optional: the file is saved either way
    try {
      const tb = Utilities.base64Decode(thumb);
      if (tb.length <= PIC_BYTES && picMime_(tb) === "image/jpeg" && lock.tryLock(10000)) {
        let box;
        try { box = previews_(true); } finally { lock.releaseLock(); }
        box.createFile(Utilities.newBlob(tb, "image/jpeg", file.getId() + ".jpg"));
        out.file.pic = true;
      }
    } catch (err) { /* without its picture */ }
  }
  return out;
}

/** The folder of small pictures inside Production Files. */
function previews_(create) {
  const root = filesRoot_(), found = root.getFoldersByName(PREVIEWS);
  return found.hasNext() ? found.next() : create ? root.createFolder(PREVIEWS) : null;
}

/** "image/jpeg" or "image/png" by the first bytes, else "". */
function picMime_(b) {
  if (b && b.length > 3 && (b[0] & 255) === 0xFF && (b[1] & 255) === 0xD8) return "image/jpeg";
  if (b && b.length > 7 && (b[0] & 255) === 0x89 && (b[1] & 255) === 0x50 && (b[2] & 255) === 0x4E && (b[3] & 255) === 0x47) return "image/png";
  return "";
}

/** JPEG or PNG bytes of at most max bytes as a data: address, or null. */
function picData_(bytes, max) {
  if (!bytes || !bytes.length || bytes.length > max) return null;
  const mime = picMime_(bytes);
  return mime ? "data:" + mime + ";base64," + Utilities.base64Encode(bytes) : null;
}
function dataUrl_(blob) { return blob ? picData_(blob.getBytes(), PIC_BYTES) : null; }

/** True when a job, sign or other entry of the factory's data names this Drive file. */
function attached_(id) {
  return sheet_(DOCS).createTextFinder(id).findNext() !== null;
}

/**
 * Small pictures of artwork, by Drive file id, so the artwork shows on every screen without anyone signing in to Drive.
 * Only for PDF, JPEG and PNG files that the factory's data names. The picture is the small one a device made,
 * else Drive's own picture of the file. Drive's picture is often large: then one per request goes out under "big",
 * the device makes a small one from it and sends it back (savePic_), and the rest are named under "later".
 */
function pics_(req) {
  const ids = Array.isArray(req.ids) ? req.ids.slice(0, PIC_MAX) : [], pics = {}, cache = CacheService.getScriptCache();
  let box;                                  // looked up once, and only when a picture is not in the cache
  let bigLeft = 1;
  const big = {}, later = [];
  for (let i = 0; i < ids.length; i++) {
    const id = ids[i];
    if (typeof id !== "string" || !/^[A-Za-z0-9_-]{20,80}$/.test(id)) continue;
    const hit = cache.get("pic:" + id);
    if (hit) { pics[id] = hit === "-" ? null : hit; continue; }
    let data = null, held = false;
    try {
      if (attached_(id)) {
        if (box === undefined) box = previews_(false);
        if (box) { const own = box.getFilesByName(id + ".jpg"); if (own.hasNext()) data = dataUrl_(own.next().getBlob()); }
        if (!data) {
          const file = DriveApp.getFileById(id);
          if (/pdf|image\/(jpeg|png)/i.test(file.getMimeType())) {
            const t = file.getThumbnail(), bytes = t ? t.getBytes() : null;
            data = picData_(bytes, PIC_BYTES);
            if (!data && bytes && bytes.length <= BIG_PIC && picMime_(bytes)) {
              held = true;
              if (bigLeft > 0) { bigLeft--; big[id] = picData_(bytes, BIG_PIC); } else later.push(id);
            }
          }
        }
      }
    } catch (err) { data = null; held = false; }
    if (held) continue;                     // not a miss: a small picture is on its way
    pics[id] = data;
    try { cache.put("pic:" + id, data || "-", data ? CACHE_SECS : 120); } catch (err) { /* read again next time */ }
  }
  const out = { ok: true, pics: pics };
  if (bigLeft < 1) out.big = big;
  if (later.length) out.later = later;
  return out;
}

/** Keep the small picture a device made from Drive's large one. Only for a file the factory's data names; the first one stays. */
function savePic_(req) {
  const id = String(req.id || ""), thumb = String(req.thumb || "");
  const no = { ok: false, code: "invalid_argument", message: "The picture could not be saved." };
  if (!/^[A-Za-z0-9_-]{20,80}$/.test(id) || !thumb || thumb.length > 96000) return no;
  let tb;
  try { tb = Utilities.base64Decode(thumb); } catch (err) { return no; }
  if (tb.length > PIC_BYTES || picMime_(tb) !== "image/jpeg") return no;
  try { if (!attached_(id)) throw new Error("not named"); DriveApp.getFileById(id); } catch (err) { return { ok: false, code: "not_found", message: "No job names this file." }; }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { ok: false, code: "unavailable", message: "The data service is busy. Trying again." };
  let kept;
  try {
    const box = previews_(true), have = box.getFilesByName(id + ".jpg");
    kept = have.hasNext() ? have.next() : box.createFile(Utilities.newBlob(tb, "image/jpeg", id + ".jpg"));
  } finally { lock.releaseLock(); }
  try { const d = dataUrl_(kept.getBlob()); if (d) CacheService.getScriptCache().put("pic:" + id, d, CACHE_SECS); } catch (err) { /* read from the folder next time */ }
  return { ok: true };
}

/* ---------------- Artwork size reader (see artsize.js) ---------------- */
/*
 * Artwork size reader for Factory OS. Plain JavaScript, used in two places: the website (files picked on a phone or PC)
 * and the data service script (Drive links). It reads only the size of each artwork:
 *   PDF  : every page's TrimBox (else MediaBox), inherited boxes, UserUnit and Rotate, also in compressed object streams
 *   JPEG : pixels and dpi (JFIF, else EXIF)
 *   PNG  : pixels and dpi (pHYs)
 * Sizes are in millimetres. Nothing else in the file is looked at.
 *
 * ART.read(text, inflate) -> { kind, pages: [{ w, h }], px?: { w, h }, dpi?, note? }
 *   text    : the file as a latin1 string (one character per byte)
 *   inflate : function (Uint8Array) -> Uint8Array, for FlateDecode (zlib) streams
 */
var ART = (function () {
  var PT = 25.4 / 72;

  function num(x) { var n = Number(x); return isFinite(n) ? n : NaN; }
  function bytesOf(s, a, b) { var u = new Uint8Array(b - a); for (var i = a; i < b; i++) u[i - a] = s.charCodeAt(i) & 255; return u; }
  function strOf(u) { var out = "", step = 0x8000; for (var i = 0; i < u.length; i += step) out += String.fromCharCode.apply(null, Array.prototype.slice.call(u.subarray(i, i + step))); return out; }

  function kind(s) {
    if (s.slice(0, 1024).indexOf("%PDF-") >= 0) return "pdf";
    if (s.charCodeAt(0) === 0xFF && s.charCodeAt(1) === 0xD8) return "jpeg";
    if (s.slice(0, 8) === "\x89PNG\r\n\x1a\n") return "png";
    return "";
  }

  /* ---------- PDF ---------- */
  function box(dict, name, objs, depth) {
    var m = new RegExp("/" + name + "\\s*\\[\\s*([-+\\d.]+)\\s+([-+\\d.]+)\\s+([-+\\d.]+)\\s+([-+\\d.]+)\\s*\\]").exec(dict);
    if (m) return [num(m[1]), num(m[2]), num(m[3]), num(m[4])];
    var r = new RegExp("/" + name + "\\s+(\\d+)\\s+\\d+\\s+R").exec(dict);
    if (r && objs[r[1]] && depth < 3) {
      var a = /\[\s*([-+\d.]+)\s+([-+\d.]+)\s+([-+\d.]+)\s+([-+\d.]+)\s*\]/.exec(objs[r[1]]);
      if (a) return [num(a[1]), num(a[2]), num(a[3]), num(a[4])];
    }
    return null;
  }
  function inherited(dict, key, objs) {
    var d = dict;
    for (var i = 0; i < 20 && d; i++) {
      var b = key === "Rotate" || key === "UserUnit" ? (new RegExp("/" + key + "\\s+([-+\\d.]+)").exec(d) || null) : box(d, key, objs, 0);
      if (b) return key === "Rotate" || key === "UserUnit" ? num(b[1]) : b;
      var p = /\/Parent\s+(\d+)\s+\d+\s+R/.exec(d);
      d = p ? objs[p[1]] : null;
    }
    return null;
  }
  function streamAt(s, from) {
    var k = s.indexOf("stream", from);
    if (k < 0) return null;
    var a = k + 6;
    if (s.charAt(a) === "\r") a++;
    if (s.charAt(a) === "\n") a++;
    var e = s.indexOf("endstream", a);
    if (e < 0) return null;
    return [a, e];
  }
  function pdf(s, inflate) {
    var objs = {}, order = [], re = /(\d+)\s+(\d+)\s+obj\b/g, m;
    var marks = [];
    while ((m = re.exec(s))) marks.push([m.index, m[1], re.lastIndex]);
    for (var i = 0; i < marks.length; i++) {
      var end = i + 1 < marks.length ? marks[i + 1][0] : s.length;
      var body = s.slice(marks[i][2], end);
      var eo = body.indexOf("endobj");
      if (eo >= 0) body = body.slice(0, eo);
      var st = body.indexOf("stream");
      var head = st >= 0 ? body.slice(0, st) : body;
      if (!(marks[i][1] in objs)) order.push(marks[i][1]);
      objs[marks[i][1]] = head;
      // compressed object streams hold the page dictionaries of most modern PDFs
      if (/\/Type\s*\/ObjStm/.test(head) && /\/FlateDecode/.test(head) && inflate) {
        var sp = streamAt(s, marks[i][2] + st);
        if (!sp) continue;
        var raw = bytesOf(s, sp[0], sp[1]), out;
        try { out = strOf(inflate(raw)); } catch (e) { continue; }
        var n = parseInt((/\/N\s+(\d+)/.exec(head) || [])[1], 10), first = parseInt((/\/First\s+(\d+)/.exec(head) || [])[1], 10);
        if (!(n > 0) || !(first >= 0)) continue;
        var nums = out.slice(0, first).trim().split(/\s+/);
        for (var k = 0; k < n; k++) {
          var on = nums[2 * k], off = parseInt(nums[2 * k + 1], 10), nx = k + 1 < n ? parseInt(nums[2 * k + 3], 10) : out.length - first;
          if (on === undefined || !(off >= 0)) continue;
          if (!(on in objs)) order.push(on);
          objs[on] = out.slice(first + off, first + nx);
        }
      }
    }
    var pages = [];
    order.forEach(function (id) {
      var d = objs[id];
      if (!/\/Type\s*\/Page(?![a-zA-Z])/.test(d)) return;
      var b = inherited(d, "TrimBox", objs) || inherited(d, "MediaBox", objs);
      if (!b) return;
      var uu = inherited(d, "UserUnit", objs) || 1, rot = ((inherited(d, "Rotate", objs) || 0) % 360 + 360) % 360;
      var w = Math.abs(b[2] - b[0]) * PT * uu, h = Math.abs(b[3] - b[1]) * PT * uu;
      if (rot === 90 || rot === 270) { var t = w; w = h; h = t; }
      if (w > 0 && h > 0) pages.push({ w: Math.round(w * 10) / 10, h: Math.round(h * 10) / 10 });
    });
    return pages.length ? { kind: "pdf", pages: pages } : { kind: "pdf", pages: [], note: "The page size could not be read. Type it in." };
  }

  /* ---------- JPEG ---------- */
  function u16(s, i, le) { var a = s.charCodeAt(i) & 255, b = s.charCodeAt(i + 1) & 255; return le ? a | (b << 8) : (a << 8) | b; }
  function u32(s, i, le) { return le ? (u16(s, i, true) + u16(s, i + 2, true) * 65536) : (u16(s, i) * 65536 + u16(s, i + 2)); }
  function exifDpi(s, a) {
    // a: start of the TIFF header inside the APP1 segment
    var le = s.slice(a, a + 2) === "II", ifd = a + u32(s, a + 4, le), n = u16(s, ifd, le), x = null, unit = 2;
    for (var i = 0; i < n && i < 200; i++) {
      var e = ifd + 2 + i * 12, tag = u16(s, e, le);
      if (tag === 0x011A) { var off = a + u32(s, e + 8, le), d = u32(s, off + 4, le); if (d) x = u32(s, off, le) / d; }
      if (tag === 0x0128) unit = u16(s, e + 8, le);
    }
    if (!x) return null;
    return unit === 3 ? x * 2.54 : unit === 2 ? x : null;
  }
  function jpeg(s) {
    var i = 2, dpi = null, edpi = null, w = 0, h = 0;
    while (i + 4 < s.length) {
      if ((s.charCodeAt(i) & 255) !== 0xFF) { i++; continue; }
      var mk = s.charCodeAt(i + 1) & 255;
      if (mk === 0xD8 || mk === 0x01 || (mk >= 0xD0 && mk <= 0xD7) || mk === 0xFF) { i += mk === 0xFF ? 1 : 2; continue; }
      var len = u16(s, i + 2);
      if (mk === 0xE0 && s.slice(i + 4, i + 9) === "JFIF\0") {
        var unit = s.charCodeAt(i + 11) & 255, xd = u16(s, i + 12);
        if (xd > 1 && unit === 1) dpi = xd; else if (xd > 1 && unit === 2) dpi = xd * 2.54;
      }
      if (mk === 0xE1 && s.slice(i + 4, i + 10) === "Exif\0\0") { try { edpi = exifDpi(s, i + 10); } catch (e) { /* no dpi */ } }
      if ((mk >= 0xC0 && mk <= 0xCF) && mk !== 0xC4 && mk !== 0xC8 && mk !== 0xCC) { h = u16(s, i + 5); w = u16(s, i + 7); break; }
      if (mk === 0xDA || mk === 0xD9) break;
      i += 2 + len;
    }
    return img("jpeg", w, h, dpi || edpi);
  }
  function png(s) {
    var w = u32(s, 16), h = u32(s, 20), dpi = null, i = 8;
    while (i + 12 <= s.length && i < 4 * 1024 * 1024) {
      var len = u32(s, i), type = s.slice(i + 4, i + 8);
      if (type === "pHYs" && (s.charCodeAt(i + 16) & 255) === 1) dpi = u32(s, i + 8) * 0.0254;
      if (type === "IDAT" || type === "IEND") break;
      i += 12 + len;
    }
    return img("png", w, h, dpi);
  }
  function img(k, w, h, dpi) {
    if (!(w > 0 && h > 0)) return { kind: k, pages: [], note: "The picture size could not be read. Type it in." };
    var known = dpi && dpi >= 10 && dpi <= 4800;
    var d = known ? dpi : 72;
    return { kind: k, px: { w: w, h: h }, dpi: Math.round(d), pages: [{ w: Math.round(w / d * 254) / 10, h: Math.round(h / d * 254) / 10 }],
      note: known ? "" : "No print size saved in the picture: size taken at 72 dpi. Check it." };
  }

  function read(s, inflate) {
    var k = kind(s);
    if (k === "pdf") return pdf(s, inflate);
    if (k === "jpeg") return jpeg(s);
    if (k === "png") return png(s);
    return { kind: "", pages: [], note: "Only PDF, JPEG and PNG files are read." };
  }

  // sq ft of one page at a scale (1 = full size, 10 = drawn at 1:10)
  function sqft(p, scale) { return (p.w * scale) * (p.h * scale) / 92903.04; }

  return { read: read, kind: kind, sqft: sqft, strOf: strOf, bytesOf: bytesOf };
})();

/* ---------------- tiny-inflate 1.0.3, MIT licence, (c) 2015-present Devon Govett ---------------- */
const TINF = (function () {
var TINF_OK = 0;
var TINF_DATA_ERROR = -3;

function Tree() {
  this.table = new Uint16Array(16);   /* table of code length counts */
  this.trans = new Uint16Array(288);  /* code -> symbol translation table */
}

function Data(source, dest) {
  this.source = source;
  this.sourceIndex = 0;
  this.tag = 0;
  this.bitcount = 0;
  
  this.dest = dest;
  this.destLen = 0;
  
  this.ltree = new Tree();  /* dynamic length/symbol tree */
  this.dtree = new Tree();  /* dynamic distance tree */
}

/* --------------------------------------------------- *
 * -- uninitialized global data (static structures) -- *
 * --------------------------------------------------- */

var sltree = new Tree();
var sdtree = new Tree();

/* extra bits and base tables for length codes */
var length_bits = new Uint8Array(30);
var length_base = new Uint16Array(30);

/* extra bits and base tables for distance codes */
var dist_bits = new Uint8Array(30);
var dist_base = new Uint16Array(30);

/* special ordering of code length codes */
var clcidx = new Uint8Array([
  16, 17, 18, 0, 8, 7, 9, 6,
  10, 5, 11, 4, 12, 3, 13, 2,
  14, 1, 15
]);

/* used by tinf_decode_trees, avoids allocations every call */
var code_tree = new Tree();
var lengths = new Uint8Array(288 + 32);

/* ----------------------- *
 * -- utility functions -- *
 * ----------------------- */

/* build extra bits and base tables */
function tinf_build_bits_base(bits, base, delta, first) {
  var i, sum;

  /* build bits table */
  for (i = 0; i < delta; ++i) bits[i] = 0;
  for (i = 0; i < 30 - delta; ++i) bits[i + delta] = i / delta | 0;

  /* build base table */
  for (sum = first, i = 0; i < 30; ++i) {
    base[i] = sum;
    sum += 1 << bits[i];
  }
}

/* build the fixed huffman trees */
function tinf_build_fixed_trees(lt, dt) {
  var i;

  /* build fixed length tree */
  for (i = 0; i < 7; ++i) lt.table[i] = 0;

  lt.table[7] = 24;
  lt.table[8] = 152;
  lt.table[9] = 112;

  for (i = 0; i < 24; ++i) lt.trans[i] = 256 + i;
  for (i = 0; i < 144; ++i) lt.trans[24 + i] = i;
  for (i = 0; i < 8; ++i) lt.trans[24 + 144 + i] = 280 + i;
  for (i = 0; i < 112; ++i) lt.trans[24 + 144 + 8 + i] = 144 + i;

  /* build fixed distance tree */
  for (i = 0; i < 5; ++i) dt.table[i] = 0;

  dt.table[5] = 32;

  for (i = 0; i < 32; ++i) dt.trans[i] = i;
}

/* given an array of code lengths, build a tree */
var offs = new Uint16Array(16);

function tinf_build_tree(t, lengths, off, num) {
  var i, sum;

  /* clear code length count table */
  for (i = 0; i < 16; ++i) t.table[i] = 0;

  /* scan symbol lengths, and sum code length counts */
  for (i = 0; i < num; ++i) t.table[lengths[off + i]]++;

  t.table[0] = 0;

  /* compute offset table for distribution sort */
  for (sum = 0, i = 0; i < 16; ++i) {
    offs[i] = sum;
    sum += t.table[i];
  }

  /* create code->symbol translation table (symbols sorted by code) */
  for (i = 0; i < num; ++i) {
    if (lengths[off + i]) t.trans[offs[lengths[off + i]]++] = i;
  }
}

/* ---------------------- *
 * -- decode functions -- *
 * ---------------------- */

/* get one bit from source stream */
function tinf_getbit(d) {
  /* check if tag is empty */
  if (!d.bitcount--) {
    /* load next tag */
    d.tag = d.source[d.sourceIndex++];
    d.bitcount = 7;
  }

  /* shift bit out of tag */
  var bit = d.tag & 1;
  d.tag >>>= 1;

  return bit;
}

/* read a num bit value from a stream and add base */
function tinf_read_bits(d, num, base) {
  if (!num)
    return base;

  while (d.bitcount < 24) {
    d.tag |= d.source[d.sourceIndex++] << d.bitcount;
    d.bitcount += 8;
  }

  var val = d.tag & (0xffff >>> (16 - num));
  d.tag >>>= num;
  d.bitcount -= num;
  return val + base;
}

/* given a data stream and a tree, decode a symbol */
function tinf_decode_symbol(d, t) {
  while (d.bitcount < 24) {
    d.tag |= d.source[d.sourceIndex++] << d.bitcount;
    d.bitcount += 8;
  }
  
  var sum = 0, cur = 0, len = 0;
  var tag = d.tag;

  /* get more bits while code value is above sum */
  do {
    cur = 2 * cur + (tag & 1);
    tag >>>= 1;
    ++len;

    sum += t.table[len];
    cur -= t.table[len];
  } while (cur >= 0);
  
  d.tag = tag;
  d.bitcount -= len;

  return t.trans[sum + cur];
}

/* given a data stream, decode dynamic trees from it */
function tinf_decode_trees(d, lt, dt) {
  var hlit, hdist, hclen;
  var i, num, length;

  /* get 5 bits HLIT (257-286) */
  hlit = tinf_read_bits(d, 5, 257);

  /* get 5 bits HDIST (1-32) */
  hdist = tinf_read_bits(d, 5, 1);

  /* get 4 bits HCLEN (4-19) */
  hclen = tinf_read_bits(d, 4, 4);

  for (i = 0; i < 19; ++i) lengths[i] = 0;

  /* read code lengths for code length alphabet */
  for (i = 0; i < hclen; ++i) {
    /* get 3 bits code length (0-7) */
    var clen = tinf_read_bits(d, 3, 0);
    lengths[clcidx[i]] = clen;
  }

  /* build code length tree */
  tinf_build_tree(code_tree, lengths, 0, 19);

  /* decode code lengths for the dynamic trees */
  for (num = 0; num < hlit + hdist;) {
    var sym = tinf_decode_symbol(d, code_tree);

    switch (sym) {
      case 16:
        /* copy previous code length 3-6 times (read 2 bits) */
        var prev = lengths[num - 1];
        for (length = tinf_read_bits(d, 2, 3); length; --length) {
          lengths[num++] = prev;
        }
        break;
      case 17:
        /* repeat code length 0 for 3-10 times (read 3 bits) */
        for (length = tinf_read_bits(d, 3, 3); length; --length) {
          lengths[num++] = 0;
        }
        break;
      case 18:
        /* repeat code length 0 for 11-138 times (read 7 bits) */
        for (length = tinf_read_bits(d, 7, 11); length; --length) {
          lengths[num++] = 0;
        }
        break;
      default:
        /* values 0-15 represent the actual code lengths */
        lengths[num++] = sym;
        break;
    }
  }

  /* build dynamic trees */
  tinf_build_tree(lt, lengths, 0, hlit);
  tinf_build_tree(dt, lengths, hlit, hdist);
}

/* ----------------------------- *
 * -- block inflate functions -- *
 * ----------------------------- */

/* given a stream and two trees, inflate a block of data */
function tinf_inflate_block_data(d, lt, dt) {
  while (1) {
    var sym = tinf_decode_symbol(d, lt);

    /* check for end of block */
    if (sym === 256) {
      return TINF_OK;
    }

    if (sym < 256) {
      d.dest[d.destLen++] = sym;
    } else {
      var length, dist, offs;
      var i;

      sym -= 257;

      /* possibly get more bits from length code */
      length = tinf_read_bits(d, length_bits[sym], length_base[sym]);

      dist = tinf_decode_symbol(d, dt);

      /* possibly get more bits from distance code */
      offs = d.destLen - tinf_read_bits(d, dist_bits[dist], dist_base[dist]);

      /* copy match */
      for (i = offs; i < offs + length; ++i) {
        d.dest[d.destLen++] = d.dest[i];
      }
    }
  }
}

/* inflate an uncompressed block of data */
function tinf_inflate_uncompressed_block(d) {
  var length, invlength;
  var i;
  
  /* unread from bitbuffer */
  while (d.bitcount > 8) {
    d.sourceIndex--;
    d.bitcount -= 8;
  }

  /* get length */
  length = d.source[d.sourceIndex + 1];
  length = 256 * length + d.source[d.sourceIndex];

  /* get one's complement of length */
  invlength = d.source[d.sourceIndex + 3];
  invlength = 256 * invlength + d.source[d.sourceIndex + 2];

  /* check length */
  if (length !== (~invlength & 0x0000ffff))
    return TINF_DATA_ERROR;

  d.sourceIndex += 4;

  /* copy block */
  for (i = length; i; --i)
    d.dest[d.destLen++] = d.source[d.sourceIndex++];

  /* make sure we start next block on a byte boundary */
  d.bitcount = 0;

  return TINF_OK;
}

/* inflate stream from source to dest */
function tinf_uncompress(source, dest) {
  var d = new Data(source, dest);
  var bfinal, btype, res;

  do {
    /* read final block flag */
    bfinal = tinf_getbit(d);

    /* read block type (2 bits) */
    btype = tinf_read_bits(d, 2, 0);

    /* decompress block */
    switch (btype) {
      case 0:
        /* decompress uncompressed block */
        res = tinf_inflate_uncompressed_block(d);
        break;
      case 1:
        /* decompress block with fixed huffman trees */
        res = tinf_inflate_block_data(d, sltree, sdtree);
        break;
      case 2:
        /* decompress block with dynamic huffman trees */
        tinf_decode_trees(d, d.ltree, d.dtree);
        res = tinf_inflate_block_data(d, d.ltree, d.dtree);
        break;
      default:
        res = TINF_DATA_ERROR;
    }

    if (res !== TINF_OK)
      throw new Error('Data error');

  } while (!bfinal);

  if (d.destLen < d.dest.length) {
    if (typeof d.dest.slice === 'function')
      return d.dest.slice(0, d.destLen);
    else
      return d.dest.subarray(0, d.destLen);
  }
  
  return d.dest;
}

/* -------------------- *
 * -- initialization -- *
 * -------------------- */

/* build fixed huffman trees */
tinf_build_fixed_trees(sltree, sdtree);

/* build extra bits and base tables */
tinf_build_bits_base(length_bits, length_base, 4, 3);
tinf_build_bits_base(dist_bits, dist_base, 2, 1);

/* fix a special case */
length_bits[28] = 0;
length_base[28] = 258;
return tinf_uncompress;
})();
