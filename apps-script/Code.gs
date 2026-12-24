/** SMC Additional Classrooms Portal - DEA Hafizabad.
 *  Only doGet, doPost and api are callable from outside; names ending in _ are private. */
var SHEET_ID = 'PUT_SHEET_ID_HERE';
var FIRST_ROW = 3;                       // row 1 = title, row 2 = headings
var C = { sr:1, emis:2, name:3, wing:4, district:5, tehsil:6, rooms:7, funds:8, spent:9, unspent:10,
          progress:11, remaining:12, extra:13, remarks:14, head:15, submittedAt:16, status:17,
          note:18, verifiedBy:19, verifiedAt:20 };
// core = item from the original proforma (must be answered); others are optional
var ITEMS = [
  { k:'foundation',   n:'Foundation',          d:'completed' },
  { k:'dpc',          n:'DPC',                 d:'completed' },
  { k:'brick',        n:'Brick work',          d:'completed' },
  { k:'lintel',       n:'Lintel',              d:'completed' },
  { k:'slab',         n:'Slab',                d:'completed', core:true },
  { k:'roof',         n:'Roof work',           d:'completed', core:true },
  { k:'parapet',      n:'Parapet wall',        d:'completed' },
  { k:'inplaster',    n:'Inner plaster',       d:'completed', core:true },
  { k:'outplaster',   n:'Outer plaster',       d:'completed', core:true },
  { k:'floor',        n:'Floor work',          d:'completed', core:true },
  { k:'doors',        n:'Doors and windows',   d:'installed', core:true },
  { k:'electric',     n:'Electric work',       d:'completed', core:true },
  { k:'fans',         n:'Fans and lights',     d:'installed', core:true },
  { k:'inpaint',      n:'Inner paint',         d:'completed', core:true },
  { k:'outpaint',     n:'Outer paint',         d:'completed', core:true },
  { k:'plinth',       n:'Plinth protection',   d:'completed' },
  { k:'ramp',         n:'Ramp',                d:'completed' }
];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('SMC Classrooms Portal, DEA Hafizabad')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
function doPost(e) {
  var out;
  try { var b = JSON.parse(e.postData.contents); out = api(b.action, b.payload); }
  catch (err) { out = { ok:false, error:'The request could not be read. Reload the page and try again.' }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
function api(action, p) {
  var routes = { school:school_, submit:submit_, deoWings:deoWings_, deoOpen:deoOpen_, deoDecide:deoDecide_, deoSign:deoSign_ };
  if (!Object.prototype.hasOwnProperty.call(routes, action)) return { ok:false, error:'Unknown request.' };
  try { return { ok:true, data:routes[action](p || {}) }; }
  catch (err) {
    if (err && err.user) return { ok:false, error:err.message };
    console.error(err && err.stack || err);
    return { ok:false, error:'The portal could not finish that. Wait a minute and try again.' };
  }
}

/* ---------- school head ---------- */
function school_(p) {
  var r = findRow_(emis_(p.emis));
  return { school:r.rec, items:ITEMS };
}
function submit_(p) {
  var code = emis_(p.emis), marks = p.marks || {}, done = [], pending = [];
  ITEMS.forEach(function (it) {
    var v = marks[it.k];
    if (v === 'done') done.push(it.n + ' ' + it.d);
    else if (v === 'pending') pending.push(it.n + ' pending');
    else if (it.core) fail_('Mark "' + it.n + '" as completed or pending.');
  });
  var other = text_(p.other, 200).replace(/,/g, ';');
  if (other) pending.push('Other: ' + other);
  var spent = money_(p.spent, 'Expenditure'), extra = money_(p.extra, 'Additional funds');
  if (extra > 0 && !pending.length) fail_('Additional funds need at least one pending item.');
  var head = text_(p.head, 80); if (!head) fail_('Enter the name of the school head.');
  var sig = png_(p.signature), remarks = text_(p.remarks, 500);
  return locked_(function () {
    var r = findRow_(code);
    if (r.rec.status === 'Verified') fail_('Your DEO has already verified this report, so it is locked. Ask the DEO office to return it if it needs a change.');
    if (spent > r.rec.funds) fail_('Expenditure cannot be more than the funds transferred (Rs. ' + r.rec.funds + ').');
    var now = now_(), s = r.sheet;
    // column J (unspent balance) is a sheet formula and is never overwritten
    s.getRange(r.row, C.spent).setValue(spent);
    s.getRange(r.row, C.progress, 1, 10).setValues([[done.join(', '), pending.join(', '), extra, safe_(remarks), safe_(head), now, 'Submitted', '', '', '']]);
    saveSig_(String(code), head, now, sig);
    dropSig_('DEO ' + code);
    if (r.rec.status !== 'Submitted') dropSig_(r.rec.wing);
    SpreadsheetApp.flush();
    return { school:findRow_(code).rec, items:ITEMS };
  });
}

/* ---------- DEO ---------- */
function deoWings_() {
  return logins_().map(function (l) { return { wing:l.wing, title:l.title }; });
}
function deoOpen_(p) { return deoView_(auth_(p)); }
function deoDecide_(p) {
  var l = auth_(p), code = emis_(p.emis), note = text_(p.note, 300);
  if (p.decision !== 'verify' && p.decision !== 'return') fail_('Choose verify or return.');
  if (p.decision === 'return' && !note) fail_('Write what the school must correct.');
  var verify = p.decision === 'verify', name = text_(p.name, 80), sig = '';
  if (verify) { if (!name) fail_('Enter the name of the DEO.'); sig = png_(p.signature); }
  return locked_(function () {
    var r = findRow_(code);
    if (r.rec.wing !== l.wing) fail_('This school is not in your wing.');
    if (r.rec.status !== 'Submitted' && !(p.decision === 'return' && r.rec.status === 'Verified')) fail_('This school has no report waiting for a decision.');
    if (r.rec.submittedAt !== p.submittedAt) fail_('The school changed its report after you opened it. Reload the list and check it again.');
    var now = now_();
    r.sheet.getRange(r.row, C.status, 1, 4).setValues([verify
      ? ['Verified', '', safe_(name + ', ' + l.title), now] : ['Returned', safe_(note), '', '']]);
    if (verify) saveSig_('DEO ' + code, name, now, sig); else dropSig_('DEO ' + code);
    dropSig_(l.wing);                    // the list changed, so an earlier DEO signature no longer covers it
    SpreadsheetApp.flush();
    return deoView_(l);
  });
}
function deoSign_(p) {
  var l = auth_(p), name = text_(p.name, 80), sig = png_(p.signature);
  if (!name) fail_('Enter the name of the DEO.');
  return locked_(function () {
    var v = deoView_(l), key = function (x) { return x.emis + '@' + x.verifiedAt; };
    var ver = v.schools.filter(function (s) { return s.status === 'Verified'; });
    if (!ver.length || ver.length !== v.schools.length) fail_('The consolidated list can be signed only when all ' + v.schools.length + ' schools are verified. ' + (v.schools.length - ver.length) + ' are left.');
    if (ver.map(key).sort().join() !== (p.covers || []).slice().sort().join()) fail_('The list changed after you opened it. Reload it, check it and sign again.');
    saveSig_(l.wing, name, now_(), sig);
    SpreadsheetApp.flush();
    return deoView_(l);
  });
}
function deoView_(l) {
  var sigs = sigs_();
  var schools = rows_().filter(function (r) { return r.wing === l.wing; }).map(function (r) {
    var s = sigs[String(r.emis)]; r.signature = s ? s.png : '';
    var d = r.status === 'Verified' && sigs['DEO ' + r.emis]; r.deoSignature = d ? d.png : ''; return r;
  });
  return { wing:l.wing, title:l.title, items:ITEMS, schools:schools, signed:sigs[l.wing] || null };
}
function auth_(p) {
  var l = logins_().filter(function (x) { return x.wing === String(p.wing); })[0];
  if (!l) fail_('Choose your office.');
  var cache = CacheService.getScriptCache(), key = 'miss_' + l.wing, miss = Number(cache.get(key) || 0);
  if (miss >= 8) fail_('Too many wrong PINs. Try again after 10 minutes.');
  if (!l.pin || String(p.pin || '').trim() !== l.pin) { cache.put(key, String(miss + 1), 600); fail_('That PIN is not correct for this office.'); }
  if (miss) cache.remove(key);
  return l;
}

/* ---------- sheet access ---------- */
function book_() { return SpreadsheetApp.openById(SHEET_ID); }
function rows_() {
  var s = book_().getSheetByName('Data'), n = s.getLastRow() - FIRST_ROW + 1;
  if (n < 1) return [];
  var rg = s.getRange(FIRST_ROW, 1, n, C.verifiedAt), v = rg.getValues(), t = rg.getDisplayValues();
  return v.map(function (r, i) { return rec_(r, t[i]); });
}
function rec_(v, t) {
  var g = function (c) { return String(t[c - 1]).trim(); }, num = function (c) { return Number(v[c - 1]) || 0; };
  var o = { emis:num(C.emis), name:g(C.name), wing:g(C.wing), district:g(C.district), tehsil:g(C.tehsil), rooms:num(C.rooms),
    funds:num(C.funds), status:g(C.status), progress:g(C.progress), remaining:g(C.remaining), remarks:g(C.remarks), head:g(C.head),
    submittedAt:g(C.submittedAt), note:g(C.note), verifiedBy:g(C.verifiedBy), verifiedAt:g(C.verifiedAt), marks:{}, other:'' };
  o.spent = o.status ? num(C.spent) : null;
  o.unspent = o.status ? o.funds - o.spent : null;
  o.extra = o.status ? num(C.extra) : null;
  var have = o.progress.split(', ').concat(o.remaining.split(', '));
  ITEMS.forEach(function (it) {
    if (have.indexOf(it.n + ' ' + it.d) >= 0) o.marks[it.k] = 'done';
    else if (have.indexOf(it.n + ' pending') >= 0) o.marks[it.k] = 'pending';
  });
  var m = o.remaining.match(/(?:^|, )Other: (.*)$/); if (m) o.other = m[1];
  return o;
}
function findRow_(code) {
  var all = rows_();
  for (var i = 0; i < all.length; i++) if (all[i].emis === code) return { rec:all[i], row:FIRST_ROW + i, sheet:book_().getSheetByName('Data') };
  fail_('EMIS code ' + code + ' is not in the list of schools with SMC classrooms. Check the code.');
}
function logins_() {
  return book_().getSheetByName('DEO Logins').getDataRange().getDisplayValues().slice(1)
    .filter(function (r) { return r[0]; }).map(function (r) { return { wing:r[0].trim(), title:r[1].trim(), pin:r[2].trim() }; });
}
function sigs_() {
  var o = {};
  book_().getSheetByName('Signatures').getDataRange().getDisplayValues().slice(1).forEach(function (r) { if (r[0]) o[r[0]] = { name:r[1], at:r[2], png:r[3] }; });
  return o;
}
function sigRow_(s, key) {
  var v = s.getDataRange().getDisplayValues();
  for (var i = 1; i < v.length; i++) if (v[i][0] === key) return i + 1;
  return 0;
}
function saveSig_(key, name, at, png) {
  var s = book_().getSheetByName('Signatures'), row = sigRow_(s, key) || s.getLastRow() + 1;
  s.getRange(row, 1, 1, 4).setValues([[key, safe_(name), at, png]]);
}
function dropSig_(key) {
  var s = book_().getSheetByName('Signatures'), row = sigRow_(s, key);
  if (row) s.deleteRow(row);
}

/* ---------- checks ---------- */
function fail_(m) { var e = new Error(m); e.user = true; throw e; }
function emis_(x) { var s = String(x == null ? '' : x).trim(); if (!/^\d{8}$/.test(s)) fail_('Enter the 8-digit EMIS code.'); return Number(s); }
function money_(x, label) {
  var s = String(x == null ? '' : x).replace(/,/g, '').trim();
  if (!/^\d{1,10}$/.test(s)) fail_(label + ' must be a whole number in rupees. Write 0 if there is none.');
  return Number(s);
}
function text_(x, max) { return String(x == null ? '' : x).replace(/\s+/g, ' ').trim().slice(0, max); }
function safe_(s) { return /^[=+\-@]/.test(s) ? "'" + s : s; }   // stops typed text becoming a sheet formula
function png_(x) {
  var s = String(x || '');
  if (!/^data:image\/png;base64,[A-Za-z0-9+\/=]{100,}$/.test(s)) fail_('Sign in the signature box.');
  if (s.length > 45000) fail_('The signature is too detailed to save. Clear it and sign again.');
  return s;
}
function now_() { return Utilities.formatDate(new Date(), 'Asia/Karachi', 'dd-MM-yyyy HH:mm:ss'); }
function locked_(fn) {
  var l = LockService.getScriptLock();
  if (!l.tryLock(20000)) fail_('Many schools are saving right now. Try again in a minute.');
  try { return fn(); } finally { l.releaseLock(); }
}
