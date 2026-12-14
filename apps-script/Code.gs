/**
 * Ain Shams OB/GYN Resident Logbook – unit sync receiver
 * Paste into: Google Sheet > Extensions > Apps Script. Then Deploy as Web app.
 * Change UNIT_CODE below to your own secret code and give it to your residents.
 */
const UNIT_CODE = 'CHANGE-ME';

const SHEETS = {
  'Residents':  {head:['Resident','Grade','Unit','Mentor','Last sync','Total cases','Cases (current year)','Current-year progress %','Targets met','Most behind on','Last case date','Attendance entries','Device'], text:false},
  'Progress':   {head:['Resident','Unit','Year','Requirement','Required','Credited','Remaining','Breakdown by role','Device'], text:false},
  'Cases':      {head:['Resident','Unit','Year','Date','File no.','Place','Diagnosis','Procedure','Role','Supervisor','Comments','Logged at','Entry ID','Device'], text:true},
  'Attendance': {head:['Resident','Unit','Year','Date','Activity','Topic','Tutor','Entry ID','Device'], text:true}
};

function doGet() { return out({ok:true, app:'asu-logbook-sync'}); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (String(d.code) !== UNIT_CODE) return out({ok:false, error:'Wrong unit code'});
    const dev = String(d.device || '');
    if (!dev) return out({ok:false, error:'Missing device id'});
    const ss = SpreadsheetApp.getActiveSpreadsheet();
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
  if (sh.getLastRow() === 0) {
    sh.getRange(1,1,1,W).setValues([head]).setFontWeight('bold').setBackground('#13306b').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  const n = sh.getLastRow() - 1;
  const keep = n > 0 ? sh.getRange(2,1,n,W).getValues().filter(r => String(r[W-1]) !== dev) : [];
  const fresh = rows.map(r => { const x = r.slice(0, W-1); while (x.length < W-1) x.push(''); x.push(dev); return x; });
  const all = keep.concat(fresh);
  // sort by resident, then date / year
  all.sort((a,b) => String(a[0]).localeCompare(String(b[0])) || String(a[3]).localeCompare(String(b[3])));
  if (n > 0) sh.getRange(2,1,n,W).clearContent();
  if (all.length) {
    const rg = sh.getRange(2,1,all.length,W);
    if (cfg.text) rg.setNumberFormat('@');   // keep file numbers & dates exactly as typed
    rg.setValues(all);
  }
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
