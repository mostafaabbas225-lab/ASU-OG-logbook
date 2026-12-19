/**
 * Ain Shams OB/GYN Resident Logbook – unit sync receiver
 * Paste into: Google Sheet > Extensions > Apps Script. Then Deploy as Web app.
 * Change UNIT_CODE below to your own secret code and give it to your residents.
 */
const UNIT_CODE = 'CHANGE-ME';          // residents' code (sending data)
const MANAGER_CODE = 'CHANGE-ME-TOO';
const MANAGER_NAME = 'L. Dr. Mostafa Mohamed Abbas Mohamed';   // how the unit manager appears on approvals  // your private code (viewing the dashboard). Never share it.

const SHEETS = {
  'Residents':  {head:['Resident','Grade','Unit','Mentor','Last sync','Total cases','Cases (current year)','Current-year progress %','Targets met','Most behind on','Last case date','Attendance entries','Installed','Platform','Device'], text:false},
  'Progress':   {head:['Resident','Unit','Year','Requirement','Required','Credited','Remaining','Breakdown by role','Device'], text:false},
  'Cases':      {head:['Resident','Unit','Year','Date','File no.','Place','Diagnosis','Procedure','Role','Supervisor','Comments','Logged at','Entry ID','Raw','Device'], text:true},
  'Attendance': {head:['Resident','Unit','Year','Date','Activity','Topic','Tutor','Entry ID','Raw','Device'], text:true}
};

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'mine') return mine(p);
  if (!p.mgr) return out({ok:true, app:'asu-logbook-sync', v:2});
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const viewer = whoIs(ss, String(p.mgr));
  if (!viewer) return out({ok:false, error:'Wrong or inactive access code'});
  logAccess(ss, viewer, p.action === 'resident' ? 'Opened resident ' + (p.device || '') : 'Opened dashboard');
  const role = viewer === 'Unit manager' ? 'manager' : 'staff';
  if (p.action === 'summary') return out({ok:true, viewer: viewer, role: role, me: displayName(viewer), pending: pendingFor(ss, viewer), residents: readSheet(ss, 'Residents'),
    evals: readSheet(ss, 'Evaluations').map(e => ({'Device': e['Device'], 'Type': e['Type'], 'Decision': e['Decision'], 'Saved at': e['Saved at']}))});
  if (p.action === 'resident') {
    const dev = String(p.device || '');
    const mine = r => String(r['Device']) === dev;
    return out({ok:true, progress: readSheet(ss, 'Progress').filter(mine), cases: readSheet(ss, 'Cases').filter(mine), att: readSheet(ss, 'Attendance').filter(mine), evals: readSheet(ss, 'Evaluations').filter(mine), appr: apprList(ss, dev), comments: commList(ss, dev)});
  }
  return out({ok:false, error:'Unknown action'});
}

/* ---------- staff access ---------- */
const STAFF_SHEET = 'Staff access';
const STAFF_HEAD = ['Name','Rank','Access code','Active (Yes/No)','Last viewed'];
const STAFF_LIST = [
  ['Prof. Dr.','Professor emeritus',['Hassanein Ali Marei Makhlouf','Essam Mohamed Khater','Maher Abdel-Razek Ahmed Emran','Ahmed Rashed Mohamed Rashed','Sherif Saleh El-Gheitany','Mohamed Ibrahim Mohamed Amer','Amr Nadim','Alaa El-Din Abdel-Aziz El-Feky','Salah Taha Ahmed Fayed','Magdy Hassan Ahmed Kolaib','Hatem Hussein Radwan El-Gamal','Ihab Abdel-Fattah','Fekreya Ahmed Mohamed Salama']],
  ['Prof. Dr.','Professor',['Karam Mohamed Bayoumi','Nashwa El-Saeed Hassan','Walid Mohamed El-Bassiouny','Mortada El-Sayed Ahmed','Mohamed Abdel-Latif Abdel-Halim','Amr Sayed Helmy','Mohamed Mahmoud Abdel-Aleem','Noha Rabie','Radwa El-Rashidy','Noha Abdel-Sattar']],
  ['A. Prof. Dr.','Assistant professor',['Nermeen Ahmed Mostafa El-Ghareeb','Reda Mokhtar Kamal Ghanem','Mohamed Saeed Khallaf El-Sayed','Alaa Mohamed Atef Abdel-Malek']],
  ['L. Dr.','Lecturer',['Mostafa Mohamed Abbas Mohamed','Mohamed Ibrahim Ahmed Ibrahim','Mahmoud Nabil Abdallah Mohamed Moussa','Nader Mohamed Ibrahim Mohamed','Mohamed Soliman Hussein','Gehad Sayed Abdel-Rahman','Mohamed Samir Nomany Ismail','Alaa Mostafa','Safaa El-Hosseiny']],
  ['AL Dr.','Assistant lecturer',['Esraa Hussein Fouad','Sara Abdel-Razek','Abdel-Rahman El-Abbasy','Amr Adel Shawky Mahmoud','Esraa Ali Abdel-Hamid Mohamed','Nermeen Mohamed','Aya El-Sayed']]];

function newCode() {
  const a = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789'; let c = '';
  for (let i = 0; i < 6; i++) c += a[Math.floor(Math.random() * a.length)];
  return 'U5-' + c;
}

/** Creates the Staff access page once, pre-filled with the unit staff (all switched off). */
function staffSheet(ss) {
  let sh = ss.getSheetByName(STAFF_SHEET);
  if (sh) return sh;
  sh = ss.insertSheet(STAFF_SHEET);
  const rows = [];
  STAFF_LIST.forEach(([t, rank, names]) => names.forEach(n => rows.push([t + ' ' + n, rank, newCode(), 'No', ''])));
  sh.getRange(1,1,1,STAFF_HEAD.length).setValues([STAFF_HEAD]).setFontWeight('bold').setBackground('#13306b').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  sh.getRange(2,1,rows.length,STAFF_HEAD.length).setNumberFormat('@').setValues(rows);
  sh.getRange(2,4,rows.length,1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Yes','No'],true).build());
  sh.autoResizeColumns(1, STAFF_HEAD.length);
  return sh;
}

/** Returns the viewer's name for a valid code, or '' when the code is wrong or switched off. */
function whoIs(ss, code) {
  if (!code) return '';
  if (code.trim().toUpperCase() === String(MANAGER_CODE).trim().toUpperCase() && MANAGER_CODE !== 'CHANGE-ME-TOO') return 'Unit manager';
  const sh = staffSheet(ss);
  const n = sh.getLastRow() - 1;
  if (n < 1) return '';
  const v = sh.getRange(2,1,n,STAFF_HEAD.length).getValues();
  for (let i = 0; i < v.length; i++) {
    if (String(v[i][2]).trim().toUpperCase() === code.trim().toUpperCase() && /^y/i.test(String(v[i][3]))) {
      sh.getRange(i + 2, 5).setValue(new Date());
      return String(v[i][0]);
    }
  }
  return '';
}

function logAccess(ss, who, what) {
  let sh = ss.getSheetByName('Access log');
  if (!sh) { sh = ss.insertSheet('Access log'); sh.appendRow(['Time','Who','What']); sh.getRange(1,1,1,3).setFontWeight('bold').setBackground('#13306b').setFontColor('#ffffff'); sh.setFrozenRows(1); }
  sh.appendRow([new Date(), who, what]);
}

/* ---------- evaluations ---------- */
const EVAL_BASE = ['Saved at','Evaluator','Type','Resident','Device','Period','Evaluation date','Rotation from','Rotation to','Overall','Patient care','Medical knowledge','Communication','Professionalism','Surgical skills','Decision','Strengths','To improve','Scores (JSON)'];
function saveEval(d) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const viewer = whoIs(ss, String(d.mgr || ''));
  if (!viewer) return out({ok:false, error:'Wrong or inactive access code'});
  if (d.type === 'Final' && viewer !== 'Unit manager') return out({ok:false, error:'Only the unit manager can save the final evaluation'});
  const head = EVAL_BASE.concat(d.itemHead || []);
  let sh = ss.getSheetByName('Evaluations');
  if (!sh) sh = ss.insertSheet('Evaluations');
  sh.getRange(1,1,1,head.length).setValues([head]).setFontWeight('bold').setBackground('#13306b').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  const st = d.stats || {};
  const row = [new Date(), viewer, d.type === 'Final' ? 'Final' : 'Interim', d.resident || '', String(d.device || ''), d.period || '', d.date || '', d.from || '', d.to || '',
    st.avg, st.A, st.B, st.C, st.D, st.E, d.decision || '', d.strengths || '', d.improve || '', JSON.stringify(d.scores || {})].concat(d.itemRow || []);
  // no duplicates: a new final replaces the previous final; an evaluator's evaluation for a period replaces their earlier one for that period
  if (sh.getLastRow() > 1) {
    const v = sh.getRange(2,1,sh.getLastRow()-1,6).getValues();
    for (let i = v.length - 1; i >= 0; i--) {
      const same = String(v[i][4]) === String(d.device);
      if (same && d.type === 'Final' && v[i][2] === 'Final') sh.deleteRow(i + 2);
      else if (same && d.type !== 'Final' && v[i][2] !== 'Final' && String(v[i][1]) === viewer && String(v[i][5]) === String(d.period || '')) sh.deleteRow(i + 2);
    }
  }
  sh.appendRow(row);
  logAccess(ss, viewer, (d.type === 'Final' ? 'Final evaluation: ' : 'Evaluation: ') + (d.resident || ''));
  return out({ok:true});
}

/* ---------- one resident = one person, across phones and Safari / home-screen copies ---------- */
function mine(p) {
  if (String(p.code) !== UNIT_CODE) return out({ok:false, error:'Wrong unit code'});
  const ss = SpreadsheetApp.getActiveSpreadsheet(), key = String(p.key || '');
  if (!key) return out({ok:false, error:'Missing key'});
  const raw = n => readSheet(ss, n).filter(r => String(r['Device']) === key).map(r => { try { return JSON.parse(r['Raw']); } catch (x) { return null; } }).filter(Boolean);
  const del = readSheet(ss, 'Deleted').filter(r => String(r['Key']) === key).map(r => String(r['Entry ID']));
  return out({ok:true, v:2, cases: raw('Cases'), att: raw('Attendance'), del: del, appr: apprList(ss, key), comments: commList(ss, key)});
}

function rememberDeleted(ss, key, ids) {
  if (!ids.length) return;
  let sh = ss.getSheetByName('Deleted');
  if (!sh) { sh = ss.insertSheet('Deleted'); sh.appendRow(['Key','Entry ID','Deleted at']); sh.setFrozenRows(1); }
  const have = new Set(readSheet(ss, 'Deleted').filter(r => String(r['Key']) === key).map(r => String(r['Entry ID'])));
  const add = ids.map(String).filter(i => !have.has(i)).map(i => [key, i, new Date()]);
  if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, 3).setNumberFormat('@').setValues(add);
}

function rekeyEvals(ss, from, to) {
  const sh = ss.getSheetByName('Evaluations');
  if (!sh || sh.getLastRow() < 2) return;
  const rg = sh.getRange(2, 5, sh.getLastRow() - 1, 1), v = rg.getValues();
  let ch = false;
  v.forEach(r => { if (String(r[0]) === from) { r[0] = to; ch = true; } });
  if (ch) rg.setValues(v);
}

/* ---------- approvals (replace the paper signature) ---------- */
const APPR_HEAD = ['Entry ID','Key','Kind','Version','Approved by','Approved at','Resident','Entry'];
const norm = x => String(x || '').toLowerCase().replace(/[^a-z0-9\u0600-\u06ff]+/g, ' ').trim();
function displayName(viewer) { return viewer === 'Unit manager' ? MANAGER_NAME : viewer; }
function verOf(raw) { try { const o = JSON.parse(raw || '{}'); return String(o.upd || o.ts || ''); } catch (x) { return ''; } }
function apprMap(ss) { const m = {}; readSheet(ss, 'Approvals').forEach(a => m[String(a['Entry ID'])] = a); return m; }
function apprList(ss, key) {
  return readSheet(ss, 'Approvals').filter(a => String(a['Key']) === String(key))
    .map(a => ({id: String(a['Entry ID']), ver: String(a['Version']), by: a['Approved by'], at: a['Approved at']}));
}
/** Entries where this staff member was named as supervisor / tutor and that are not yet approved in their current form. */
function pendingFor(ss, viewer) {
  const me = norm(displayName(viewer)), ap = apprMap(ss), out = [];
  readSheet(ss, 'Cases').forEach(r => {
    if (norm(r['Supervisor']) !== me) return;
    const id = String(r['Entry ID']), v = verOf(r['Raw']);
    if (ap[id] && String(ap[id]['Version']) === v) return;
    out.push({id: id, key: String(r['Device']), kind: 'case', ver: v, resident: r['Resident'], date: String(r['Date']),
      what: r['Procedure'] + ' · ' + String(r['Role']).split(' (')[0], detail: r['Place'] + ' · #' + r['File no.'] + ' · ' + r['Diagnosis']});
  });
  readSheet(ss, 'Attendance').forEach(r => {
    if (norm(r['Tutor']) !== me) return;
    const id = String(r['Entry ID']), v = verOf(r['Raw']);
    if (ap[id] && String(ap[id]['Version']) === v) return;
    out.push({id: id, key: String(r['Device']), kind: 'att', ver: v, resident: r['Resident'], date: String(r['Date']),
      what: r['Activity'] + (r['Topic'] ? ': ' + r['Topic'] : ''), detail: ''});
  });
  return out.sort((a, b) => b.date.localeCompare(a.date));
}
function saveApprovals(d) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const viewer = whoIs(ss, String(d.mgr || ''));
  if (!viewer) return out({ok:false, error:'Wrong or inactive access code'});
  const by = displayName(viewer), items = (d.items || []).filter(i => i && i.id);
  if (!items.length) return out({ok:true, n:0});
  let sh = ss.getSheetByName('Approvals');
  if (!sh) sh = ss.insertSheet('Approvals');
  sh.getRange(1,1,1,APPR_HEAD.length).setValues([APPR_HEAD]).setFontWeight('bold').setBackground('#13306b').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  const ids = new Set(items.map(i => String(i.id)));
  const n = sh.getLastRow() - 1;
  const keep = n > 0 ? sh.getRange(2,1,n,APPR_HEAD.length).getValues().filter(r => !ids.has(String(r[0]))) : [];
  const now = new Date();
  const rows = keep.concat(items.map(i => [String(i.id), String(i.key || ''), i.kind || 'case', String(i.ver || ''), by, now, i.resident || '', i.summary || '']));
  if (n > 0) sh.getRange(2,1,n,APPR_HEAD.length).clearContent();
  sh.getRange(2,1,rows.length,APPR_HEAD.length).setNumberFormat('@').setValues(rows.map(r => r.map(x => x instanceof Date ? Utilities.formatDate(x, 'Africa/Cairo', 'yyyy-MM-dd HH:mm') : String(x))));
  logAccess(ss, by, 'Approved ' + items.length + ' entr' + (items.length === 1 ? 'y' : 'ies') + (items[0].resident ? ' for ' + items[0].resident : ''));
  return out({ok:true, n: items.length, by: by});
}

/* ---------- comments from unit staff on a resident's entry ---------- */
const COMM_HEAD = ['Comment ID','Entry ID','Key','Kind','By','At','Comment','Resident','Entry'];
function commList(ss, key) {
  return readSheet(ss, 'Comments').filter(c => String(c['Key']) === String(key))
    .map(c => ({cid: String(c['Comment ID']), id: String(c['Entry ID']), by: c['By'], at: String(c['At']), text: String(c['Comment'])}));
}
function saveComment(d) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const viewer = whoIs(ss, String(d.mgr || ''));
  if (!viewer) return out({ok:false, error:'Wrong or inactive access code'});
  const text = String(d.text || '').trim().slice(0, 1000);
  if (!text || !d.id) return out({ok:false, error:'Empty comment'});
  let sh = ss.getSheetByName('Comments');
  if (!sh) { sh = ss.insertSheet('Comments'); sh.getRange(1,1,1,COMM_HEAD.length).setValues([COMM_HEAD]).setFontWeight('bold').setBackground('#13306b').setFontColor('#ffffff'); sh.setFrozenRows(1); }
  const cid = String(d.cid || Utilities.getUuid());
  if (readSheet(ss, 'Comments').some(c => String(c['Comment ID']) === cid)) return out({ok:true, cid: cid});   // already saved (offline retry)
  const at = Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyyy-MM-dd HH:mm');
  sh.getRange(sh.getLastRow() + 1, 1, 1, COMM_HEAD.length).setNumberFormat('@')
    .setValues([[cid, String(d.id), String(d.key || ''), d.kind || 'case', displayName(viewer), at, text, d.resident || '', d.summary || '']]);
  logAccess(ss, displayName(viewer), 'Comment on ' + (d.resident || '') + ': ' + (d.summary || ''));
  return out({ok:true, cid: cid, by: displayName(viewer), at: at});
}

/** One-off maintenance: move everything saved under one resident key to another (merging two accounts of the same person). */
function mergeResidentKeys(from, to) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const moveCol = (name, col) => { const sh = ss.getSheetByName(name); if (!sh || sh.getLastRow() < 2) return 0;
    const h = sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0], c = h.indexOf(col) + 1; if (!c) return 0;
    const rg = sh.getRange(2, c, sh.getLastRow() - 1, 1), v = rg.getValues(); let n = 0;
    v.forEach(r => { if (String(r[0]) === from) { r[0] = to; n++; } }); if (n) rg.setValues(v); return n; };
  const moved = {cases: moveCol('Cases','Device'), att: moveCol('Attendance','Device'), evals: moveCol('Evaluations','Device'),
    approvals: moveCol('Approvals','Key'), comments: moveCol('Comments','Key'), deleted: moveCol('Deleted','Key')};
  ['Residents','Progress'].forEach(n => { if (ss.getSheetByName(n)) replaceRows(ss, n, from, []); });
  Logger.log(JSON.stringify(moved));
  return moved;
}

function readSheet(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getDataRange().getValues(), h = v[0];
  return v.slice(1).map(r => Object.fromEntries(h.map((k, i) => [k, r[i]])));
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.action === 'eval') return saveEval(d);
    if (d.action === 'approve') return saveApprovals(d);
    if (d.action === 'comment') return saveComment(d);
    if (String(d.code) !== UNIT_CODE) return out({ok:false, error:'Wrong unit code'});
    const dev = String(d.device || '');
    if (!dev) return out({ok:false, error:'Missing device id'});
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    // merge older copies of this resident (old device ids, or an earlier name) into this one
    (d.old || []).map(String).filter(o => o && o !== dev).forEach(o => {
      ['Residents','Progress','Cases','Attendance'].forEach(n => { if (ss.getSheetByName(n)) replaceRows(ss, n, o, []); });
      rekeyEvals(ss, o, dev);
    });
    rememberDeleted(ss, dev, d.del || []);
    replaceRows(ss, 'Residents',  dev, d.resident || []);
    replaceRows(ss, 'Progress',   dev, d.progress || []);
    replaceRows(ss, 'Cases',      dev, d.cases || []);
    replaceRows(ss, 'Attendance', dev, d.att || []);
    return out({ok:true, at:new Date().toISOString()});
  } catch (err) {
    return out({ok:false, error:String(err)});
  } finally {
    lock.releaseLock();
  }
}

/** Replace all rows that came from this phone with its latest full copy. */
function replaceRows(ss, name, dev, rows) {
  const cfg = SHEETS[name], head = cfg.head, W = head.length;
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  sh.getRange(1,1,1,W).setValues([head]).setFontWeight('bold').setBackground('#13306b').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  const n = sh.getLastRow() - 1;
  const old = n > 0 ? sh.getRange(2,1,n,Math.max(W, sh.getLastColumn())).getValues().map(r => r.slice(0, W)) : [];
  // rows from older versions kept their device id in an earlier column: find it as the last non-empty cell
  const devOf = r => { for (let i = r.length - 1; i >= 0; i--) if (r[i] !== '') return String(r[i]); return ''; };
  const keep = old.filter(r => devOf(r) !== dev && String(r[W-1]) !== dev).map(r => {
    // rows written before a column was added: move their device id into the Device column
    let li = r.length - 1; while (li >= 0 && r[li] === '') li--;
    if (li >= 0 && li !== W - 1) { r[W-1] = r[li]; r[li] = ''; }
    return r;
  });
  const fresh = rows.map(r => { const x = r.slice(0, W-1); while (x.length < W-1) x.push(''); x.push(dev); return x; });
  const all = keep.concat(fresh);
  // sort by resident, then date / year
  all.sort((a,b) => String(a[0]).localeCompare(String(b[0])) || String(a[3]).localeCompare(String(b[3])));
  if (n > 0) sh.getRange(2,1,n,Math.max(W, sh.getLastColumn())).clearContent();
  if (all.length) {
    const rg = sh.getRange(2,1,all.length,W);
    if (cfg.text) rg.setNumberFormat('@');   // keep file numbers & dates exactly as typed
    rg.setValues(all);
  }
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
