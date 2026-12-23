// Paste into Google Sheet > Extensions > Apps Script, replacing everything. Keep YOUR two keys on the KEY lines.
// After pasting: run authorize once, then Deploy > Manage deployments > pencil > Version: New version > Deploy.
const KEY = 'CHANGE-THIS-ADMIN-KEY';
const TREASURER_KEY = 'CHANGE-THIS-TREASURER-KEY';   // can only change Accounts, Payments and Notices
const FOLDER = 'Cyprus 2027 Photos';
const GALLERIES = ['Travel Day','Round 1','Round 2','Round 3','Round 4','Awards Night','Team Photos','General'];
const MAX_B64 = 34000000;
const ACTIONS = ['replaceRound','append','replaceAll','update','delete'];
const PRIVATE_TABS = ['Accounts','Payments','Notices','Passports'];   // stored in the PRIVATE spreadsheet, never in the public Sheet
const TREASURER_TABS = ['Accounts','Payments','Notices'];
const TOKEN_DAYS = 14, MAX_TRIES = 5, LOCK_SECONDS = 900;
const props = PropertiesService.getScriptProperties();

function authorize() { folder(); priv(); SpreadsheetApp.getActiveSpreadsheet(); } // run once: creates the photo folder and the private spreadsheet

const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

/* ---------- private store, PINs and tokens ---------- */
function priv() {
  const id = props.getProperty('PRIVATE_ID');
  if (id) return SpreadsheetApp.openById(id);
  const ss = SpreadsheetApp.create('Cyprus 2027 PRIVATE - do not share');
  props.setProperty('PRIVATE_ID', ss.getId()); return ss;
}
function secret() { let s = props.getProperty('SECRET'); if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('SECRET', s); } return s; }
const hex = bytes => bytes.map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
const hashPin = (player, pin) => hex(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, secret() + '|' + String(player).toLowerCase() + '|' + pin));
function normPin(s) {   // a birthday in any common layout becomes ddmmyyyy (day, month, year); anything else keeps its digits
  s = String(s || '').trim(); let m = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(s);
  if (m) return m[3].padStart(2,'0') + m[2].padStart(2,'0') + m[1];
  m = /^(\d{1,2})[\/.\- ](\d{1,2})[\/.\- ](\d{4})$/.exec(s);
  if (m) return m[1].padStart(2,'0') + m[2].padStart(2,'0') + m[3];
  const d = s.replace(/\D/g, '');
  if (d.length === 8) {
    const ok = x => +x.slice(0,2) >= 1 && +x.slice(0,2) <= 31 && +x.slice(2,4) >= 1 && +x.slice(2,4) <= 12 && +x.slice(4) >= 1900 && +x.slice(4) <= 2100;
    if (ok(d)) return d;                                   // DDMMYYYY (the UK way round)
    const ymd = d.slice(6) + d.slice(4,6) + d.slice(0,4); if (ok(ymd)) return ymd;            // YYYYMMDD
    const ydm = d.slice(4,6) + d.slice(6) + d.slice(0,4); if (ok(ydm)) return ydm;            // YYYYDDMM
  }
  return d;
}
function sign(body) { return hex(Utilities.computeHmacSha256Signature(body, secret())); }
function makeToken(player) { const body = Utilities.base64EncodeWebSafe(JSON.stringify({p:player, e:Date.now() + TOKEN_DAYS*864e5})); return body + '.' + sign(body); }
function whoIs(token) {
  try { const [body, sig] = String(token || '').split('.'); if (!body || sig !== sign(body)) return null;
    const o = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(body)).getDataAsString()); return o.e > Date.now() ? o.p : null; } catch (e) { return null; }
}
function sheetOf(ss, name, headers) { let sh = ss.getSheetByName(name); if (!sh) { sh = ss.insertSheet(name); if (headers) sh.getRange(1,1,1,headers.length).setValues([headers]); } return sh; }
function rowsOf(ss, name) {
  const sh = ss.getSheetByName(name); if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getDataRange().getDisplayValues(), h = v.shift().map(String);
  return v.filter(r => r.some(x => x !== '')).map(r => Object.fromEntries(h.map((k,i) => [k, r[i]])));
}
function upsert(ss, tab, headers, player, fields) {
  const sh = sheetOf(ss, tab, headers), has = rowsOf(ss, tab).some(r => r.Player === player);
  edit(sh, has ? {action:'update', rows:[{match:{Player:player}, set:fields}]} : {action:'append', rows:[Object.assign({Player:player}, fields)]});
}
function validPlayer(name) { return rowsOf(SpreadsheetApp.getActiveSpreadsheet(), 'Players').some(r => r.Name === name); }

function myData(player) {
  const p = priv(), mine = r => r.Player === player;
  return {
    account: rowsOf(p, 'Accounts').find(mine) || null,
    payments: rowsOf(p, 'Payments').filter(mine),
    notices: rowsOf(p, 'Notices').filter(r => r.Player === player || /^(everyone|all)$/i.test(r.Player || '')),
    passport: rowsOf(p, 'Passports').find(mine) || null
  };
}
function unlock(b) {
  const player = String(b.player || ''), cache = CacheService.getScriptCache(), fk = 'f:' + player;
  if (!validPlayer(player)) return {ok:false, error:'Pick your name first'};
  if (Number(cache.get(fk) || 0) >= MAX_TRIES) return {ok:false, error:'Too many wrong tries. Please wait 15 minutes and try again.'};
  const pin = rowsOf(priv(), 'Pins').find(r => r.Player === player);
  if (!pin) return {ok:false, nopin:true, error:'Your PIN has not been set up yet. Ask the organiser.'};
  if (hashPin(player, normPin(b.pin)) !== pin.Hash) { const n = Number(cache.get(fk) || 0) + 1; cache.put(fk, String(n), LOCK_SECONDS); return {ok:false, error:'That PIN is not right.' + (n >= MAX_TRIES ? ' Locked for 15 minutes.' : ' ' + (MAX_TRIES - n) + ' tries left.')}; }
  cache.remove(fk); return {ok:true, token:makeToken(player), data:myData(player)};
}
function savePassport(b) {
  const player = whoIs(b.token); if (!player) return {ok:false, expired:true, error:'Please unlock again.'};
  const f = b.fields || {}, clean = (v, n) => String(v || '').replace(/[<>]/g, '').trim().slice(0, n), iso = v => /^\d{4}-\d{2}-\d{2}$/.test(String(v || '')) ? String(v) : '';
  const rec = {FullName:clean(f.FullName,120), DOB:iso(f.DOB), PassportNumber:clean(f.PassportNumber,20).toUpperCase().replace(/\s+/g,''), Expiry:iso(f.Expiry), Nationality:clean(f.Nationality,60), Updated:new Date().toISOString().slice(0,16).replace('T',' ')};
  if (rec.FullName.length < 2 || !rec.DOB || rec.PassportNumber.length < 5 || !rec.Expiry) return {ok:false, error:'Please fill in your full name, date of birth, passport number and expiry date.'};
  upsert(priv(), 'Passports', ['Player','FullName','DOB','PassportNumber','Expiry','Nationality','Updated'], player, rec);
  return {ok:true, passport:Object.assign({Player:player}, rec)};
}
function setPins(b) {   // admin: rows [{Player, Pin}] where Pin is a birthday or any code
  const bad = [], ok = []; (b.rows || []).forEach(r => { const p = normPin(r.Pin);
    if (!validPlayer(r.Player) || p.length < 4) bad.push(r.Player); else { upsert(priv(), 'Pins', ['Player','Hash','Kind','Set'], r.Player, {Hash:hashPin(r.Player, p), Kind:b.kind || 'birthday', Set:new Date().toISOString().slice(0,10)}); ok.push(r.Player); } });
  return {ok:true, set:ok, bad:bad};
}
function genPins(b) {   // admin: makes a random 6 digit PIN for each player named and returns it once
  const res = []; (b.players || []).forEach(n => { if (!validPlayer(n)) return; const pin = String(Math.floor(100000 + Math.random()*900000));
    upsert(priv(), 'Pins', ['Player','Hash','Kind','Set'], n, {Hash:hashPin(n, pin), Kind:'generated', Set:new Date().toISOString().slice(0,10)}); res.push({Player:n, Pin:pin}); });
  return {ok:true, pins:res};
}
function readTab(b, isAdmin) {
  if (b.tab === 'Pins') return isAdmin ? {ok:true, rows:rowsOf(priv(), 'Pins').map(r => ({Player:r.Player, Kind:r.Kind, Set:r.Set}))} : {ok:false, error:'Admin only'};
  if (PRIVATE_TABS.indexOf(b.tab) < 0) return {ok:false, error:'Unknown tab'};
  return {ok:true, rows:rowsOf(priv(), b.tab)};
}

/* ---------- sheet editing (one function, inside a lock) ---------- */
// append | replaceRound | replaceAll | update: rows=[{match,set}] | delete: rows=[{match}]
function edit(sh, b) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const act = b.action, rows = b.rows || [], lastCol = sh.getLastColumn();
    let head = lastCol ? sh.getRange(1,1,1,lastCol).getValues()[0].map(String) : [];
    const need = act === 'update' ? rows.map(r => r.set || {}) : (act === 'delete' ? [] : rows);
    let changed = !lastCol;
    [...new Set(need.flatMap(o => Object.keys(o)))].forEach(k => { if (head.indexOf(k) < 0) { head.push(k); changed = true; } });
    if (changed && head.length) sh.getRange(1,1,1,head.length).setValues([head]);
    const cols = head.length, last = sh.getLastRow(), ix = k => head.indexOf(k);
    let data = last > 1 && cols ? sh.getRange(2,1,last-1,cols).getDisplayValues() : [];
    const hit = (row, m) => { const mk = Object.keys(m || {}); return mk.length > 0 && mk.every(k => ix(k) >= 0 && String(row[ix(k)]) === String(m[k])); };
    if (act === 'replaceRound') { const ri = ix('Round'); data = data.filter(r => String(r[ri]) !== String(b.round)); }
    else if (act === 'replaceAll') data = [];
    else if (act === 'update') rows.forEach(r => data.forEach(row => { if (hit(row, r.match)) Object.keys(r.set || {}).forEach(k => row[ix(k)] = String(r.set[k])); }));
    else if (act === 'delete') rows.forEach(r => { const i = data.findIndex(row => hit(row, r.match)); if (i >= 0) data.splice(i, 1); });
    if (act === 'append' || act === 'replaceRound' || act === 'replaceAll') data = data.concat(rows.map(o => head.map(h => o[h] === undefined ? '' : o[h])));
    if (last > 1 && cols) sh.getRange(2,1,last-1,cols).clearContent();
    if (data.length) { const r = sh.getRange(2,1,data.length,cols); r.setNumberFormat('@'); r.setValues(data.map(x => x.map(String))); }
  } finally { lock.releaseLock(); }
}

function folder() { const it = DriveApp.getFoldersByName(FOLDER); return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER); }

function upload(b) {
  if (!/^(image|video)\//.test(String(b.mime))) return {ok:false, error:'Only photos and videos can be uploaded'};
  if (!b.data || b.data.length > MAX_B64) return {ok:false, error:'That file is too big. Videos must be under 25 MB'};
  const gallery = GALLERIES.indexOf(b.gallery) >= 0 ? b.gallery : 'General';
  const name = String(b.name || 'upload').replace(/[^\w.\- ]/g, '_').slice(0, 80);
  const f = folder().createFile(Utilities.newBlob(Utilities.base64Decode(b.data), b.mime, Date.now() + '_' + name));
  try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); }
  catch (e) { return {ok:false, error:'Drive would not allow link sharing for this account'}; }
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Photos');
  if (!sh) return {ok:false, error:'No tab called Photos'};
  edit(sh, {action:'append', rows:[{Gallery:gallery, URL:'https://drive.google.com/file/d/' + f.getId() + '/view',
    Caption:String(b.caption || '').slice(0,200), Uploader:String(b.uploader || '').slice(0,60), Type:String(b.mime).indexOf('video') === 0 ? 'video' : 'image'}]});
  return {ok:true};
}

function doGet() { return out({ok:true, version:'organiser-v5'}); }

function doPost(e) { try { return handle(e); } catch (err) { return out({ok:false, error:String(err && err.message || err)}); } }

function handle(e) {
  let b; try { b = JSON.parse(e.postData.contents); } catch (x) { return out({ok:false, error:'Bad request'}); }
  // open to players
  if (b.action === 'upload') return out(upload(b));
  if (b.action === 'unlock') return out(unlock(b));
  if (b.action === 'me') { const p = whoIs(b.token); return out(p ? {ok:true, data:myData(p)} : {ok:false, expired:true}); }
  if (b.action === 'savePassport') return out(savePassport(b));
  // keyed
  const isAdmin = b.key === KEY, tre = TREASURER_KEY !== 'CHANGE-THIS-TREASURER-KEY' && b.key === TREASURER_KEY;
  if (!isAdmin && !tre) return out({ok:false, error:'Wrong key'});
  if (b.action === 'read') return out(tre && !isAdmin && TREASURER_TABS.indexOf(b.tab) < 0 ? {ok:false, error:'The treasurer key can only read money tabs'} : readTab(b, isAdmin));
  if (b.action === 'setPins' || b.action === 'genPins') return out(isAdmin ? (b.action === 'setPins' ? setPins(b) : genPins(b)) : {ok:false, error:'Admin only'});
  if (ACTIONS.indexOf(b.action) < 0) return out({ok:false, error:'Unknown action'});
  if (!isAdmin && TREASURER_TABS.indexOf(b.tab) < 0) return out({ok:false, error:'The treasurer key can only change money tabs'});
  if (b.tab === 'Pins') return out({ok:false, error:'Use the PINs tab to change PINs'});
  const ss = PRIVATE_TABS.indexOf(b.tab) >= 0 ? priv() : SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(b.tab);
  if (!sh) { if (b.action === 'append' || b.action === 'replaceAll') sh = ss.insertSheet(b.tab); else return out({ok:false, error:'No tab called ' + b.tab}); }
  edit(sh, b);
  return out({ok:true});
}
