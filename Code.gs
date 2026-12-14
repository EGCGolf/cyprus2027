// Paste into the Google Sheet: Extensions > Apps Script. Change the key, then Deploy > New deployment > Web app
// (Execute as: Me, Who has access: Anyone). Copy the web app URL into config.js as ADMIN_URL.
const KEY = 'CHANGE-THIS-ADMIN-KEY';

function doPost(e) {
  const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
  let b; try { b = JSON.parse(e.postData.contents); } catch (x) { return out({ok:false, error:'Bad request'}); }
  if (b.key !== KEY) return out({ok:false, error:'Wrong admin key'});
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(b.tab);
  if (!sh) return out({ok:false, error:'No tab called ' + b.tab});
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const cols = sh.getLastColumn(), head = sh.getRange(1,1,1,cols).getValues()[0].map(String);
    let keep = [];
    if (b.action === 'replaceRound' || b.action === 'append') {
      const last = sh.getLastRow();
      keep = last > 1 ? sh.getRange(2,1,last-1,cols).getDisplayValues() : [];
      if (b.action === 'replaceRound') { const ri = head.indexOf('Round'); keep = keep.filter(r => String(r[ri]) !== String(b.round)); }
    } else return out({ok:false, error:'Unknown action'});
    const all = keep.concat(b.rows.map(o => head.map(h => o[h] === undefined ? '' : o[h])));
    if (sh.getLastRow() > 1) sh.getRange(2,1,sh.getLastRow()-1,cols).clearContent();
    if (all.length) { const r = sh.getRange(2,1,all.length,cols); r.setNumberFormat('@'); r.setValues(all.map(x => x.map(String))); }
    return out({ok:true});
  } finally { lock.releaseLock(); }
}
