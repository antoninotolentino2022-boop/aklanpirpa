/**
 * PIRPA ONE-ENCODE — Google Apps Script backend (v2)
 * Sheets: Roster · Users · Records · Log   |   Drive: /PIRPA One-Encode Files/<quarter>/<district>/<school>/
 * Deploy: new Google Sheet ▸ Extensions ▸ Apps Script ▸ paste ▸ run setup() once ▸ Deploy ▸ Web app
 *         (Execute as: Me · Who has access: Anyone) ▸ copy the /exec URL into js/config.js.
 *
 * ACCOUNTS (who manages whom)
 *   super     (creator / full admin) – sees and can edit everything, manages every account incl. division
 *   division  (SMME admin)   – imports the school roster, manages district and viewer accounts, sees all
 *   viewer    (SDS/ASDS/CES) – sees all, changes nothing
 *   district  (PSDS, District PIRPA coordinator) – manages its schools' users, resets their PINs, validates
 *   school    (School Head, PIRPA encoder)       – encodes; can add or reset users of its own school
 * Sign-in = School ID (or district name, or AKLAN) + personal 6-digit PIN. PINs are stored hashed.
 */
const PART_SIZE = 45000, PARTS = 20, TOKEN_HOURS = 12, MAX_TRIES = 6;

const ss_ = () => SpreadsheetApp.getActiveSpreadsheet();
const sheet_ = name => ss_().getSheetByName(name);
const props_ = () => PropertiesService.getScriptProperties();
const pin_ = () => String(Math.floor(100000 + Math.random() * 900000));
const hash_ = pin => Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, props_().getProperty('SECRET') + '|' + pin).map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
const json_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

/* ---------------------------------------------------------------- setup
   1) Run setup()               → creates the sheets, the Numancia roster (check the School IDs!), district + division accounts.
   2) Correct column A of Roster (real School IDs). Add other districts' schools if you like.
   3) Run createSchoolAccounts() → one School Head account per school. All new PINs appear in the "Initial PINs" sheet.
   Run createSchoolAccounts() again anytime you add schools; existing accounts are not touched. */
function setup() {
  const ss = ss_();
  const make = (name, header) => { let sh = ss.getSheetByName(name); if (!sh) sh = ss.insertSheet(name); if (sh.getLastRow() === 0) { sh.appendRow(header); sh.setFrozenRows(1); sh.getRange(1, 1, 1, header.length).setFontWeight('bold'); } return sh; };
  if (!props_().getProperty('SECRET')) props_().setProperty('SECRET', Utilities.getUuid() + Utilities.getUuid());
  if (!props_().getProperty('FOLDER')) props_().setProperty('FOLDER', DriveApp.createFolder('PIRPA One-Encode Files').getId());
  const roster = make('Roster', ['SchoolID', 'ShortName (as in the templates)', 'FullName', 'District', 'Levels (ES/IS/SEC)', 'Active']);
  roster.getRange('A:A').setNumberFormat('@');
  make('Users', ['UserID', 'Role', 'Scope', 'Name', 'Position', 'PinHash', 'Active', 'Created', 'LastLogin']);
  const parts = []; for (let i = 1; i <= PARTS; i++) parts.push('JSON ' + i);
  make('Records', ['Key', 'SchoolID', 'District', 'Quarter', 'Status', 'Updated', 'UpdatedBy'].concat(parts));
  make('Log', ['Time', 'User', 'Action', 'Detail']);
  make('Initial PINs', ['Role', 'Sign-in ID', 'Name', 'PIN', '← give each PIN to its owner, then delete the row']);
  if (roster.getLastRow() === 1) {
    // Numancia, as in the official district template. ⚠ Only 114919 is a real School ID — correct the others before step 3.
    [['114913', 'ALBASAN ES', 'Albasan Elementary School', 'NUMANCIA', 'ES'], ['114914', 'ALIPUTOS ES', 'Aliputos Elementary School', 'NUMANCIA', 'ES'], ['114915', 'BADIO ES', 'Badio Elementary School', 'NUMANCIA', 'ES'], ['114916', 'BUBOG ES', 'Bubog Elementary School', 'NUMANCIA', 'ES'], ['114917', 'BULWANG IS', 'Bulwang Integrated School', 'NUMANCIA', 'IS'], ['114919', 'CAMANCI SUR ES', 'Camanci Sur Elementary School', 'NUMANCIA', 'ES'], ['114918', 'CAMANCI NORTE ES', 'Camanci Norte Elementary School', 'NUMANCIA', 'ES'], ['114920', 'DONGON ES', 'Dongon Elementary School', 'NUMANCIA', 'ES'], ['114921', 'NAVITAS ES', 'Navitas Elementary School', 'NUMANCIA', 'ES'], ['114922', 'PUSIW ES', 'Pusiw Elementary School', 'NUMANCIA', 'ES'], ['114923', 'LAGUINBANUA IS', 'Laguinbanua Integrated School', 'NUMANCIA', 'IS'], ['302000', 'NIS', 'Numancia Integrated School', 'NUMANCIA', 'IS'], ['302001', 'NNSF', 'Numancia National School of Fisheries', 'NUMANCIA', 'SEC']]
      .forEach(r => roster.appendRow(r.concat(['TRUE'])));
  }
  const u = users_();
  if (!u.some(x => x.role === 'division')) pinNote_(newUser_('division', 'AKLAN', 'SMME – Division PIRPA Admin', 'Senior Education Program Specialist'));
  Array.from(new Set(roster_().map(r => r.district))).forEach(d => { if (!users_().some(x => x.role === 'district' && x.scope === d)) pinNote_(newUser_('district', d, 'District of ' + d, 'Public Schools District Supervisor')); });
  SpreadsheetApp.flush();
}
function createSchoolAccounts() { // one School Head account per roster school and one account per district, only where none exists yet; written in one batch
  const have = new Set(users_().map(x => x.role + '|' + String(x.scope).toUpperCase())), rows = [], pins = [], when = new Date();
  const add = (role, scope, name, position) => { scope = String(scope).toUpperCase(); if (have.has(role + '|' + scope)) return; have.add(role + '|' + scope); const pin = pin_();
    rows.push(['U' + Utilities.getUuid().slice(0, 8), role, scope, name, position, hash_(pin), true, when, '']); pins.push([role, scope, name, pin]); };
  const roster = roster_();
  roster.forEach(s => add('school', s.id, 'School Head – ' + s.name, 'School Head'));
  Array.from(new Set(roster.map(r => r.district))).forEach(d => add('district', d, 'District of ' + d, 'Public Schools District Supervisor'));
  if (rows.length) { const u = sheet_('Users'); u.getRange(u.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows); const p = sheet_('Initial PINs'); p.getRange(p.getLastRow() + 1, 1, pins.length, 4).setValues(pins); }
  Logger.log('Created ' + rows.length + ' accounts (' + rows.filter(r => r[1] === 'school').length + ' school, ' + rows.filter(r => r[1] === 'district').length + ' district). PINs are in the "Initial PINs" sheet.');
}
function pinNote_(u) { sheet_('Initial PINs').appendRow([u.role, u.scope, u.name, u.pin]); }
/* Run this ONCE from the Apps Script editor (select it in the function dropdown ▸ Run) to create a
   full-access creator/super-admin account. Check the execution log (View ▸ Logs, or Ctrl+Enter) for the PIN;
   it is also added to the "Initial PINs" sheet. Sign in on the Division tab with this ID and that PIN. */
function createSuperAdmin() {
  const id = 'TOLENTINO', name = 'Antoniño F. Tolentino', position = 'Creator / Super Admin';
  const u = newUser_('super', id, name, position); pinNote_(u);
  Logger.log('Super admin created. Sign in on the Division tab with ID ' + id + ' and PIN ' + u.pin);
  return u;
}
function newUser_(role, scope, name, position) {
  const pin = pin_(); const id = 'U' + Utilities.getUuid().slice(0, 8);
  sheet_('Users').appendRow([id, role, String(scope).toUpperCase(), name, position, hash_(pin), true, new Date(), '']);
  return { id, role, scope: String(scope).toUpperCase(), name, position, pin };
}

/* ---------------------------------------------------------------- entry */
function doGet() { return json_({ ok: true, service: 'PIRPA One-Encode', time: new Date().toISOString() }); }
function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    const fn = ACTIONS[req.action]; if (!fn) throw new Error('Unknown action');
    const who = (req.action === 'login' || req.action === 'publicRoster') ? null : verify_(req.token);
    return json_(Object.assign({ ok: true }, fn(req, who)));
  } catch (err) { return json_({ ok: false, error: String(err && err.message || err) }); }
}

/* ---------------------------------------------------------------- auth */
function sign_(p) { const body = Utilities.base64EncodeWebSafe(JSON.stringify(p)); return body + '.' + Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(body, props_().getProperty('SECRET'))); }
function verify_(token) {
  if (!token) throw new Error('Please sign in again.');
  const [body, sig] = String(token).split('.');
  if (sig !== Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(body, props_().getProperty('SECRET')))) throw new Error('Session is not valid. Please sign in again.');
  const p = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(body)).getDataAsString());
  if (Date.now() > p.exp) throw new Error('Session expired. Please sign in again.');
  if (p.role === 'school' && !roster_().some(x => x.id === String(p.schoolId))) throw new Error('Your School ID was updated. Please sign out and sign in again with your new School ID.');
  return p;
}
function roster_() {
  return sheet_('Roster').getDataRange().getValues().slice(1).filter(r => r[0] && String(r[5]).toUpperCase() !== 'FALSE')
    .map(r => ({ id: String(r[0]), name: String(r[1]), full: String(r[2]), district: String(r[3]).toUpperCase(), levels: String(r[4] || 'ES') }));
}
function users_() { return sheet_('Users').getDataRange().getValues().slice(1).map((r, i) => ({ row: i + 2, id: r[0], role: r[1], scope: String(r[2]).toUpperCase(), name: r[3], position: r[4], hash: r[5], active: r[6] === true || String(r[6]).toUpperCase() === 'TRUE', created: r[7], lastLogin: r[8] })); }
function districtOf_(schoolId) { const s = roster_().find(x => x.id === String(schoolId)); return s ? s.district : (String(schoolId).startsWith('D-') ? String(schoolId).slice(2) : ''); }
function canSee_(who, schoolId) {
  if (who.role === 'super' || who.role === 'division' || who.role === 'viewer') return true;
  const d = districtOf_(schoolId);
  if (who.role === 'district') return d === who.district;
  return who.role === 'school' && String(schoolId) === who.schoolId;
}
function canWrite_(who, schoolId) { return who.role !== 'viewer' && (who.role === 'super' || who.role !== 'division' || String(schoolId).startsWith('D-')) && canSee_(who, schoolId); }
function canManage_(who, u) {
  if (who.role === 'super' || who.role === 'division') return true;
  if (who.role === 'district') return (u.role === 'school' && districtOf_(u.scope) === who.district) || (u.role === 'district' && u.scope === who.district);
  if (who.role === 'school') return u.role === 'school' && u.scope === who.schoolId;
  return false;
}
const log_ = (who, action, detail) => { try { sheet_('Log').appendRow([new Date(), who ? who.name + ' (' + (who.schoolId || who.district || who.role) + ')' : '', action, detail]); } catch (e) { } };

/* ---------------------------------------------------------------- records */
const findRow_ = key => { const f = sheet_('Records').getRange('A:A').createTextFinder(key).matchEntireCell(true).findNext(); return f ? f.getRow() : 0; };
const readRow_ = row => { const v = sheet_('Records').getRange(row, 1, 1, 7 + PARTS).getValues()[0]; const o = JSON.parse(v.slice(7).join('')); if (v[1] !== '' && o && typeof o === 'object') o.schoolId = String(v[1]); return o; };

function photoFolder_(schoolId, quarter) {
  const sub = (p, n) => { const it = p.getFoldersByName(n); return it.hasNext() ? it.next() : p.createFolder(n); };
  const s = roster_().find(x => x.id === String(schoolId)) || { id: schoolId, name: '' };
  return sub(sub(sub(sub(DriveApp.getFolderById(props_().getProperty('FOLDER')), quarter), districtOf_(schoolId) || 'OTHER'), (s.id + ' ' + s.name).trim()), 'photos');
}

const ACTIONS = {
  publicRoster() { const r = roster_(), d = new Set(r.map(x => x.district)); users_().forEach(u => { if (u.active && u.role === 'district' && u.scope) d.add(u.scope); }); return { roster: r, districts: Array.from(d) }; }, // districts with an account show at sign-in even before their schools are added
  login(req) {
    const id = String(req.id || '').trim().toUpperCase(), pin = String(req.pin || '').trim();
    const cache = CacheService.getScriptCache(), ck = 'tries:' + id, tries = +(cache.get(ck) || 0);
    if (tries >= MAX_TRIES) throw new Error('Too many wrong PINs. Try again after 15 minutes, or ask your district to reset your PIN.');
    const h = hash_(pin);
    const u = users_().find(x => x.active && x.scope === id && x.hash === h && (req.role === 'division' ? (x.role === 'division' || x.role === 'viewer' || x.role === 'super') : x.role === req.role));
    if (!u) { cache.put(ck, String(tries + 1), 900); throw new Error('Wrong ID or PIN.'); }
    cache.remove(ck); sheet_('Users').getRange(u.row, 9).setValue(new Date());
    const s = u.role === 'school' ? roster_().find(x => x.id === u.scope) : null;
    if (u.role === 'school' && !s) throw new Error('This school is not active in the roster.');
    const session = { uid: u.id, role: u.role, name: u.name, position: u.position, schoolId: s ? s.id : undefined, district: s ? s.district : (u.role === 'district' ? u.scope : undefined), schoolName: s ? s.full : undefined, exp: Date.now() + TOKEN_HOURS * 3600e3 };
    session.token = sign_(session); log_(session, 'login', '');
    return { session, roster: roster_() };
  },
  getRecord(req, who) { if (!canSee_(who, req.schoolId)) throw new Error('Not allowed.'); const row = findRow_(req.schoolId + '|' + req.quarter); return { record: row ? readRow_(row) : null }; },
  saveRecord(req, who) {
    const rec = req.record, sid = String(rec.schoolId);
    if (!canWrite_(who, sid)) throw new Error('Not allowed to save this record.');
    const key = sid + '|' + rec.quarter; const old = findRow_(key) ? readRow_(findRow_(key)) : null;
    if (who.role === 'school' && rec.status === 'validated' && (!old || old.status !== 'validated')) rec.status = 'submitted';
    rec.district = districtOf_(sid) || rec.district; rec.updated = new Date().toISOString(); rec.updatedBy = who.name;
    const txt = JSON.stringify(rec); if (txt.length > PART_SIZE * PARTS) throw new Error('Record too large. Remove a photo or shorten long texts.');
    const parts = []; for (let i = 0; i < PARTS; i++) parts.push(txt.slice(i * PART_SIZE, (i + 1) * PART_SIZE));
    const values = [key, sid, rec.district, rec.quarter, rec.status || '', rec.updated, who.name].concat(parts);
    let row = findRow_(key);
    if (row) sheet_('Records').getRange(row, 1, 1, values.length).setValues([values]);
    else { // only creating a new row needs the lock; updates of different schools run in parallel
      const lock = LockService.getScriptLock(); lock.waitLock(20000);
      try { row = findRow_(key); if (row) sheet_('Records').getRange(row, 1, 1, values.length).setValues([values]); else sheet_('Records').appendRow(values); } finally { lock.releaseLock(); }
    }
    if (!old || old.status !== rec.status) log_(who, 'status', key + ' → ' + rec.status);
    return { updated: rec.updated };
  },
  listRecords(req, who) {
    const sh = sheet_('Records'), last = sh.getLastRow(); if (last < 2) return { records: [] };
    const meta = sh.getRange(2, 1, last - 1, 4).getValues();
    const want = [];
    meta.forEach((r, i) => {
      if (!r[0] || (req.quarter && r[3] !== req.quarter) || (req.district && r[2] !== req.district)) return;
      if (String(r[3]).startsWith('PHOTOS') || (r[3] === 'PROFILE' && !req.profiles)) return;
      if (!canSee_(who, String(r[1]))) return;
      want.push(i);
    });
    if (!want.length) return { records: [] };
    const a = want[0], b = want[want.length - 1]; // rows of one quarter sit together, so one block read is enough
    const block = sh.getRange(a + 2, 8, b - a + 1, PARTS).getValues(); const out = [];
    want.forEach(i => { try { const o = JSON.parse(block[i - a].join('')); o.schoolId = String(meta[i][1]); out.push(o); } catch (e) { } });
    return { records: out };
  },
  deleteRecord(req, who) {
    if (!canWrite_(who, req.schoolId) && who.role !== 'division') throw new Error('Not allowed.');
    const row = findRow_(req.schoolId + '|' + req.quarter); if (row) { if (readRow_(row).status === 'validated' && who.role !== 'division' && who.role !== 'super') throw new Error('Validated records can only be removed by the division.'); sheet_('Records').deleteRow(row); log_(who, 'delete', req.schoolId + ' ' + req.quarter); }
    return {};
  },
  uploadFile(req, who) {
    if (!canWrite_(who, req.schoolId)) throw new Error('Not allowed.');
    const sub = (p, n) => { const it = p.getFoldersByName(n); return it.hasNext() ? it.next() : p.createFolder(n); };
    const s = roster_().find(x => x.id === String(req.schoolId)) || { id: req.schoolId, name: '' };
    const folder = sub(sub(sub(DriveApp.getFolderById(props_().getProperty('FOLDER')), req.quarter), districtOf_(req.schoolId)), (s.id + ' ' + s.name).trim());
    const old = folder.getFilesByName(req.name); while (old.hasNext()) old.next().setTrashed(true);
    const f = folder.createFile(Utilities.newBlob(Utilities.base64Decode(req.data), req.mime, req.name));
    return { url: f.getUrl(), id: f.getId() };
  },
  getFile(req, who) { // a school's own uploaded file (presentation, report, M&E tool), only if its record points to it
    if (!canSee_(who, req.schoolId)) throw new Error('Not allowed.');
    const row = findRow_(req.schoolId + '|' + req.quarter), rec = row ? readRow_(row) : null;
    const own = rec && rec.own ? Object.keys(rec.own).map(k => rec.own[k]).find(o => o && o.id === req.id) : null;
    if (!own) throw new Error('File not found.');
    const b = DriveApp.getFileById(req.id).getBlob();
    return { name: own.name || b.getName(), mime: b.getContentType(), data: Utilities.base64Encode(b.getBytes()) };
  },
  /* ---------------- photos: kept in Drive, only file ids and captions in the sheet ---------------- */
  savePhotos(req, who) {
    if (!canWrite_(who, req.schoolId)) throw new Error('Not allowed.');
    const folder = photoFolder_(req.schoolId, req.quarter);
    const it = folder.getFiles(); while (it.hasNext()) it.next().setTrashed(true);
    const list = (req.photos || []).slice(0, 6).map((p, i) => {
      const m = String(p.data || '').match(/^data:(image\/[\w+.-]+);base64,(.*)$/); if (!m) return null;
      const f = folder.createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], 'photo-' + (i + 1) + '.jpg'));
      return { id: f.getId(), caption: p.caption || '' };
    }).filter(Boolean);
    ACTIONS.saveRecord({ record: { schoolId: req.schoolId, quarter: 'PHOTOS:' + req.quarter, status: '', photos: list } }, who);
    return { count: list.length };
  },
  getPhotos(req, who) {
    if (!canSee_(who, req.schoolId)) throw new Error('Not allowed.');
    const row = findRow_(req.schoolId + '|PHOTOS:' + req.quarter); if (!row) return { photos: [] };
    const list = readRow_(row).photos || [];
    return { photos: list.map(p => { try { const b = DriveApp.getFileById(p.id).getBlob(); return { data: 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes()), caption: p.caption }; } catch (e) { return null; } }).filter(Boolean) };
  },
  /* ---------------- accounts ---------------- */
  listUsers(req, who) {
    return { users: users_().filter(u => canManage_(who, u)).map(u => ({ id: u.id, role: u.role, scope: u.scope, name: u.name, position: u.position, active: u.active, lastLogin: u.lastLogin ? new Date(u.lastLogin).toISOString() : '' })) };
  },
  saveUser(req, who) {
    const x = req.user; x.scope = String(x.scope || '').toUpperCase();
    if (!['school', 'district', 'division', 'viewer', 'super'].includes(x.role)) throw new Error('Unknown role.');
    if (x.role === 'super' && who.role !== 'super') throw new Error('Only a super admin can create another super admin.');
    if (!canManage_(who, x)) throw new Error('You cannot manage this account.');
    if (x.id) { const u = users_().find(y => y.id === x.id); if (!u || !canManage_(who, u)) throw new Error('Account not found.'); sheet_('Users').getRange(u.row, 4, 1, 4).setValues([[x.name, x.position, u.hash, x.active !== false]]); log_(who, 'user-edit', x.name); return { user: x }; }
    const nu = newUser_(x.role, x.scope, x.name, x.position); log_(who, 'user-add', nu.name + ' ' + nu.scope); return { user: nu, pin: nu.pin };
  },
  resetPin(req, who) {
    const u = users_().find(y => y.id === req.id); if (!u || !canManage_(who, u)) throw new Error('You cannot reset this PIN.');
    const pin = pin_(); sheet_('Users').getRange(u.row, 6).setValue(hash_(pin)); CacheService.getScriptCache().remove('tries:' + u.scope); log_(who, 'pin-reset', u.name); return { pin };
  },
  changeOwnPin(req, who) {
    const u = users_().find(y => y.id === who.uid); if (!u || u.hash !== hash_(String(req.oldPin))) throw new Error('Current PIN is wrong.');
    if (!/^\d{6}$/.test(String(req.newPin))) throw new Error('PIN must be 6 digits.');
    sheet_('Users').getRange(u.row, 6).setValue(hash_(String(req.newPin))); return {};
  },
  importRoster(req, who) {
    if (who.role !== 'division' && who.role !== 'super') throw new Error('Only the division can import the roster.');
    const sh = sheet_('Roster'); const cur = roster_(); const added = [], pins = [];
    req.rows.forEach(r => {
      const id = String(r.id).trim(); if (!id) return;
      const row = sh.getRange('A:A').createTextFinder(id).matchEntireCell(true).findNext();
      const vals = [id, r.name, r.full, String(r.district).toUpperCase(), r.levels || 'ES', 'TRUE'];
      if (row) sh.getRange(row.getRow(), 1, 1, 6).setValues([vals]); else { sh.appendRow(vals); added.push(id); }
      if (!users_().some(u => u.role === 'school' && u.scope === id)) { const u = newUser_('school', id, 'School Head – ' + r.name, 'School Head'); pins.push({ id, name: r.full, district: vals[3], pin: u.pin }); }
      const d = vals[3]; if (!users_().some(u => u.role === 'district' && u.scope === d)) { const u = newUser_('district', d, 'District of ' + d, 'Public Schools District Supervisor'); pins.push({ id: d, name: 'District of ' + d, district: d, pin: u.pin }); }
    });
    log_(who, 'roster-import', req.rows.length + ' rows'); return { added: added.length, pins, roster: roster_() };
  }
};

/* ---------------------------------------------------------------- fix a School ID later
   Type the old and new IDs below, choose fixSchoolId in the menu, click Run. Roster, accounts and records all follow. */
const FIX_OLD_ID = '', FIX_NEW_ID = '';
function fixSchoolId() {
  const o = String(FIX_OLD_ID).trim(), n = String(FIX_NEW_ID).trim(); if (!o || !n) throw new Error('Type FIX_OLD_ID and FIX_NEW_ID first.');
  const rep = (name, col) => { const sh = sheet_(name); const v = sh.getRange(2, col, Math.max(sh.getLastRow() - 1, 1), 1).getValues(); let k = 0; v.forEach((r, i) => { if (String(r[0]) === o) { sh.getRange(i + 2, col).setValue(n); k++; } }); return k; };
  const a = rep('Roster', 1), b = rep('Users', 3), c = rep('Records', 2);
  const sh = sheet_('Records'); const keys = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 1).getValues(); keys.forEach((r, i) => { if (String(r[0]).startsWith(o + '|')) sh.getRange(i + 2, 1).setValue(n + String(r[0]).slice(o.length)); });
  const all = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 7 + PARTS).getValues(); let d = 0;
  all.forEach((v, i) => { if (String(v[1]) !== n) return; try { const rec = JSON.parse(v.slice(7).join('')); if (String(rec.schoolId) === n) return; rec.schoolId = n; const t = JSON.stringify(rec); const parts = []; for (let k = 0; k < PARTS; k++) parts.push(t.slice(k * PART_SIZE, (k + 1) * PART_SIZE)); sh.getRange(i + 2, 8, 1, PARTS).setValues([parts]); d++; } catch (e) { } });
  Logger.log('Record contents updated: ' + d);
  Logger.log('Roster ' + a + ', accounts ' + b + ', records ' + c + ' changed from ' + o + ' to ' + n);
}

/* ---------------------------------------------------------------- automatic clean-up
   Keeps the last KEEP_QUARTERS quarters in the sheet (fast), moves older ones to a JSON archive file in Drive
   (nothing is deleted for good), and trashes photos older than KEEP_PHOTO_QUARTERS (Drive trash keeps them 30 days).
   Run installMonthlyCleanup() once; it then runs by itself on the 1st of every month. */
const KEEP_QUARTERS = 5, KEEP_PHOTO_QUARTERS = 2;
function archiveOldQuarters() {
  const sh = sheet_('Records'), last = sh.getLastRow(); if (last < 2) return;
  const meta = sh.getRange(2, 1, last - 1, 4).getValues();
  const qs = Array.from(new Set(meta.map(r => String(r[3])).filter(q => /^\d{4}-Q\d$/.test(q)))).sort();
  const keep = qs.slice(-KEEP_QUARTERS), old = qs.filter(q => !keep.includes(q));
  const root = DriveApp.getFolderById(props_().getProperty('FOLDER'));
  const sub = (p, n) => { const it = p.getFoldersByName(n); return it.hasNext() ? it.next() : p.createFolder(n); };
  old.forEach(q => {
    const rows = []; meta.forEach((r, i) => { const rq = String(r[3]); if (rq === q || rq === 'PHOTOS:' + q) rows.push(i + 2); });
    if (!rows.length) return;
    const data = rows.map(r => sh.getRange(r, 1, 1, 7 + PARTS).getValues()[0]).map(v => { try { return JSON.parse(v.slice(7).join('')); } catch (e) { return null; } }).filter(Boolean);
    sub(root, 'Archive').createFile('PIRPA-' + q + '-records.json', JSON.stringify(data), 'application/json');
    rows.reverse().forEach(r => sh.deleteRow(r));
    log_({ name: 'system' }, 'archive', q + ': ' + data.length + ' records moved to Drive/Archive');
  });
  const photoKeep = qs.slice(-KEEP_PHOTO_QUARTERS);
  qs.filter(q => !photoKeep.includes(q)).forEach(q => { const it = root.getFoldersByName(q); while (it.hasNext()) { const f = it.next(); const ds = f.getFolders(); while (ds.hasNext()) { const d = ds.next(); const ss = d.getFolders(); while (ss.hasNext()) { const p = ss.next().getFoldersByName('photos'); while (p.hasNext()) p.next().setTrashed(true); } } } });
}
function installMonthlyCleanup() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'archiveOldQuarters').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('archiveOldQuarters').timeBased().onMonthDay(1).atHour(2).create();
}

/* ---------------------------------------------------------------- sign-in sheets
   makeSignInSheets() → one PDF per district in Drive: /PIRPA One-Encode Files/Sign-in sheets (private)/
   Page 1: the district's own sign-ins and a list of its schools. Then cut-apart slips, one per school account.
   Only PINs from "Initial PINs" that still match an active account are printed; anything else says "ask for a reset". */
function makeSignInSheets() {
  const esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const users = users_().filter(u => u.active && (u.role === 'school' || u.role === 'district'));
  const pins = sheet_('Initial PINs').getDataRange().getValues().slice(1);
  const valid = {}; // user id → PIN that matches its stored hash
  pins.forEach(p => { const pin = String(p[3]).trim(); if (!/^\d{6}$/.test(pin)) return; const h = hash_(pin);
    users.forEach(u => { if (u.role === String(p[0]) && u.scope === String(p[1]).toUpperCase() && u.hash === h) valid[u.id] = pin; }); });
  const roster = roster_(), districts = Array.from(new Set(roster.map(r => r.district))).sort();
  const sub = (p, n) => { const it = p.getFoldersByName(n); return it.hasNext() ? it.next() : p.createFolder(n); };
  const folder = sub(DriveApp.getFolderById(props_().getProperty('FOLDER')), 'Sign-in sheets (private)');
  const APP = 'tinyurl.com/aklanpirpa', stamp = Utilities.formatDate(new Date(), 'Asia/Manila', 'MMMM d, yyyy');
  const pinCell = u => valid[u.id] ? '<b class="pin">' + valid[u.id] + '</b>' : '<span class="miss">ask for a PIN reset</span>';
  const css = `<style>
    body{font-family:Arial,sans-serif;font-size:11pt;color:#1d2b3a;margin:0}
    h1{font-size:20pt;margin:0 0 2pt;color:#0b4f8a} .sub{color:#555;margin:0 0 10pt}
    .warn{border:2px solid #c0392b;color:#c0392b;padding:6pt 8pt;font-weight:bold;margin:0 0 12pt}
    h2{font-size:13pt;color:#0b4f8a;margin:14pt 0 4pt}
    table.list{border-collapse:collapse;width:100%} table.list td,table.list th{border:1px solid #b8c4d0;padding:4pt 6pt;text-align:left;font-size:10.5pt}
    table.list th{background:#e8f0f8} .pin{font-family:'Courier New',monospace;font-size:12pt;letter-spacing:1pt}
    .miss{color:#c0392b;font-style:italic;font-size:9.5pt}
    table.slips{border-collapse:separate;border-spacing:8pt;width:100%} table.slips td{width:50%;vertical-align:top;border:1.5px dashed #7a8a9a;padding:8pt 10pt;page-break-inside:avoid}
    .s-app{color:#0b4f8a;font-weight:bold;font-size:12pt} .s-school{font-weight:bold;font-size:12pt;margin:4pt 0 1pt} .s-small{font-size:9pt;color:#555}
    .s-row{margin:5pt 0 0;font-size:11pt} .s-row .pin{font-size:15pt}
    .s-steps{font-size:8.5pt;color:#333;margin:6pt 0 0;padding-left:14pt}
    .brk{page-break-before:always}
  </style>`;
  const made = [];
  districts.forEach(d => {
    const schools = roster.filter(r => r.district === d);
    const dUsers = users.filter(u => u.role === 'district' && u.scope === d);
    const sUsers = schools.map(s => ({ s, list: users.filter(u => u.role === 'school' && u.scope === s.id) }));
    const slips = [];
    sUsers.forEach(({ s, list }) => list.forEach(u => slips.push(`<div class="s-app">PIRPA One-Encode · ${APP}</div>
      <div class="s-school">${esc(s.full || s.name)}</div><div class="s-small">District of ${esc(d)} · ${esc(u.name)}</div>
      <div class="s-row">District: <b>${esc(d)}</b></div><div class="s-row">Sign-in ID (School ID): <b class="pin">${esc(s.id)}</b></div>
      <div class="s-row">PIN: ${pinCell(u)}</div>
      <ol class="s-steps"><li>Open ${APP}</li><li>Choose your district, type your School ID and PIN</li><li>After signing in, tap <b>Accounts</b> › <b>Change my PIN</b></li><li>Keep this slip private. Forgot the PIN? Ask your PSDS.</li></ol>`)));
    let grid = ''; for (let i = 0; i < slips.length; i += 2) grid += '<tr><td>' + slips[i] + '</td><td>' + (slips[i + 1] || '') + '</td></tr>';
    const html = `<html><head><meta charset="utf-8">${css}</head><body>
      <h1>PIRPA One-Encode · District of ${esc(d)}</h1><p class="sub">Sign-in credentials · prepared ${stamp} · ${APP}</p>
      <div class="warn">CONFIDENTIAL. Give each slip only to its school. Ask everyone to change their PIN after the first sign-in.</div>
      <h2>District sign-in</h2><table class="list"><tr><th>Name</th><th>Position</th><th>Sign-in ID</th><th>PIN</th></tr>
      ${dUsers.map(u => `<tr><td>${esc(u.name)}</td><td>${esc(u.position)}</td><td><b>${esc(d)}</b></td><td>${pinCell(u)}</td></tr>`).join('') || '<tr><td colspan="4" class="miss">No district account yet.</td></tr>'}</table>
      <h2>Schools (${schools.length})</h2><table class="list"><tr><th>#</th><th>School ID</th><th>School</th><th>Account</th><th>PIN</th></tr>
      ${sUsers.map(({ s, list }, i) => (list.length ? list : [null]).map((u, j) => `<tr><td>${j ? '' : i + 1}</td><td>${esc(s.id)}</td><td>${esc(s.full || s.name)}</td><td>${u ? esc(u.name) : '<span class="miss">no account</span>'}</td><td>${u ? pinCell(u) : ''}</td></tr>`).join('')).join('')}</table>
      <div class="brk"></div><h2>Slips to cut and hand out</h2><table class="slips">${grid}</table></body></html>`;
    const name = 'PIRPA sign-in – ' + d + '.pdf';
    const old = folder.getFilesByName(name); while (old.hasNext()) old.next().setTrashed(true);
    folder.createFile(Utilities.newBlob(html, 'text/html', 'x.html').getAs('application/pdf').setName(name));
    const n = sUsers.reduce((a, x) => a + x.list.length, 0), ok = sUsers.reduce((a, x) => a + x.list.filter(u => valid[u.id]).length, 0);
    made.push(d + ': ' + schools.length + ' schools, ' + ok + '/' + n + ' school PINs, ' + dUsers.filter(u => valid[u.id]).length + '/' + dUsers.length + ' district PINs');
  });
  Logger.log('Folder: ' + folder.getUrl() + '\n' + made.join('\n'));
}

/* Reset a PIN from the editor: set RESET_ID to a School ID or district name, then run resetOnePin.
   Gives every active account with that sign-in ID a new PIN (see the log and the "Initial PINs" sheet) and lifts the 15-minute lockout. */
const RESET_ID = '502570';
function resetOnePin() {
  const id = String(RESET_ID).trim().toUpperCase(), list = users_().filter(u => u.active && u.scope === id);
  if (!list.length) throw new Error('No active account for ' + id);
  const p = sheet_('Initial PINs');
  list.forEach(u => { const pin = pin_(); sheet_('Users').getRange(u.row, 6).setValue(hash_(pin)); p.appendRow([u.role, u.scope, u.name, pin]); Logger.log(u.name + ' (' + u.scope + ') → new PIN ' + pin); });
  CacheService.getScriptCache().remove('tries:' + id);
}

/* One-time fix, Dec 9 2026: Camanci Sur's Q4 Phil-IRI GST held only enrolment (no screening this quarter).
   Clears "tested" and "at/below cut-off", the stray MOSY entries and the two characterizations built on them. */
function fixCamanciSurPhilIri() {
  const key = '114919|2026-Q4', row = findRow_(key); if (!row) throw new Error('No record ' + key);
  const rec = readRow_(row);
  ['philEng', 'philFil'].forEach(id => { const k = rec.kpi[id] || {};
    Object.keys(k).forEach(f => { if (/\.(tested|gst)_/.test(f) || /_mosy$/.test(f)) k[f] = ''; });
    if (rec.notes && rec.notes[id]) rec.notes[id].charac = ''; });
  rec.updated = new Date().toISOString(); rec.updatedBy = 'Super Admin (Phil-IRI fix)';
  const txt = JSON.stringify(rec), parts = []; for (let i = 0; i < PARTS; i++) parts.push(txt.slice(i * PART_SIZE, (i + 1) * PART_SIZE));
  sheet_('Records').getRange(row, 1, 1, 7 + PARTS).setValues([[key, rec.schoolId, rec.district, rec.quarter, rec.status || '', rec.updated, rec.updatedBy].concat(parts)]);
  Logger.log(JSON.stringify({ philEng: rec.kpi.philEng, philFil: rec.kpi.philFil, notes: [rec.notes.philEng, rec.notes.philFil] }));
}

/* One-time fix, Dec 10 2026: Camanci Sur's Q4 reasons for over-achievement (5 accomplished vs target 3 in every KRA). */
function fixCamanciSurUnderOver() {
  const key = '114919|2026-Q4', row = findRow_(key); if (!row) throw new Error('No record ' + key);
  const rec = readRow_(row);
  rec.sections.underOver = [{
    physical: 'Over-achievement in all five KRAs: 5 outputs and 5 activities were delivered against a target of 3 each. The school took on additional activities as opportunities came during the quarter, such as the Schools Press Conference, the Stakeholders\' Appreciation Awards, Kinder assessment, Key Stage 2 literacy training, and partnerships with the OVP and AKELCO.',
    operational: 'None. Funds were 100% obligated and liquidated.',
    policy: 'None.',
    mgmt: 'No',
    reason: 'Targets were set conservatively at the start of the quarter. Strong teacher participation, active stakeholder support and early MOOE planning made the extra outputs possible within the same budget.'
  }];
  rec.updated = new Date().toISOString(); rec.updatedBy = 'Super Admin (reasons for over-achievement)';
  const txt = JSON.stringify(rec), parts = []; for (let i = 0; i < PARTS; i++) parts.push(txt.slice(i * PART_SIZE, (i + 1) * PART_SIZE));
  sheet_('Records').getRange(row, 1, 1, 7 + PARTS).setValues([[key, rec.schoolId, rec.district, rec.quarter, rec.status || '', rec.updated, rec.updatedBy].concat(parts)]);
  Logger.log(JSON.stringify(rec.sections.underOver));
}

/* One-time fill, Dec 10 2026: Laguinbanua IS's Q4 Top Three Highlights, written from its own Q4 numbers (only if still blank). */
function fillLaguinbanuaTop3() {
  const key = '502570|2026-Q4', row = findRow_(key); if (!row) throw new Error('No record ' + key);
  const rec = readRow_(row);
  if ((rec.sections.top3 || []).some(r => String(r.target || '').trim() || String(r.actual || '').trim())) throw new Error('Top 3 already has entries; nothing changed.');
  rec.sections.top3 = [
    { target: 'Recognition of learners, teachers and the School Head in district and division competitions', actual: '127 awards earned: 75 by learners (50 district, 25 division), 50 by teachers and 2 by the School Head' },
    { target: 'Active stakeholder participation and resource generation', actual: '21 stakeholders took part, with donations amounting to ₱120,673' },
    { target: 'Learners reading at or near grade level (CRLA)', actual: '121 of 205 CRLA results (59%) are transitioning or reading at grade level; 24 of 40 Grade 2 learners (60%) read at grade level in Filipino' }
  ];
  rec.updated = new Date().toISOString(); rec.updatedBy = 'Super Admin (Top 3 Highlights)';
  const txt = JSON.stringify(rec), parts = []; for (let i = 0; i < PARTS; i++) parts.push(txt.slice(i * PART_SIZE, (i + 1) * PART_SIZE));
  sheet_('Records').getRange(row, 1, 1, 7 + PARTS).setValues([[key, rec.schoolId, rec.district, rec.quarter, rec.status || '', rec.updated, rec.updatedBy].concat(parts)]);
  Logger.log(JSON.stringify(rec.sections.top3));
}

/* One-time fixes, Dec 10 2026 (old values are logged so they can be put back):
   NIS: Grade 5 Phil-IRI tested capped at the 145 enrolled; Summary row 4 financial target set to what was accomplished.
   Laguinbanua IS: PSDS trained removed (reported by the district). */
function fixNisAndLaguinbanua() {
  const save = (key, rec, by) => { const row = findRow_(key); rec.updated = new Date().toISOString(); rec.updatedBy = by;
    const txt = JSON.stringify(rec), parts = []; for (let i = 0; i < PARTS; i++) parts.push(txt.slice(i * PART_SIZE, (i + 1) * PART_SIZE));
    sheet_('Records').getRange(row, 1, 1, 7 + PARTS).setValues([[key, rec.schoolId, rec.district, rec.quarter, rec.status || '', rec.updated, rec.updatedBy].concat(parts)]); };
  const nisKey = '500035|2026-Q4', nis = readRow_(findRow_(nisKey)), was = {};
  ['philEng', 'philFil'].forEach(id => { const k = nis.kpi[id], e = Number(k['G5.enrol_bosy']), t = Number(k['G5.tested_bosy']);
    if (e && t > e) { was[id + ' G5 tested'] = t; k['G5.tested_bosy'] = e; } });
  const s4 = (nis.sections.summary || [])[3];
  if (s4 && Number(s4.finAcc) && !Number(s4.finTarget)) { was['summary row 4 finTarget'] = s4.finTarget || ''; s4.finTarget = Number(s4.finAcc); }
  save(nisKey, nis, 'Super Admin (data fixes)');
  const lagKey = '502570|2026-Q4', lag = readRow_(findRow_(lagKey)), tr = lag.kpi.trained || {};
  ['psds.m', 'psds.f'].forEach(f => { if (tr[f] !== '' && tr[f] != null && Number(tr[f])) { was['Laguinbanua trained ' + f] = tr[f]; tr[f] = ''; } });
  save(lagKey, lag, 'Super Admin (data fixes)');
  Logger.log('Old values: ' + JSON.stringify(was));
}
