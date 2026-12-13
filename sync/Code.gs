// Daily Score sync: keeps your days in a Google Sheet so Safari, the Home Screen icon
// and the Shortcut's imports all see the same data.
// Setup: paste into a new Apps Script project, then
// Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
// The first app that connects (Daily Score › Setup › Sync, or ...daily-score/#connect=<web app URL>)
// claims a random key; after that only requests carrying that key are answered.

function doGet(e) { return handle_(e, null); }
function doPost(e) {
  let body = {};
  try { body = JSON.parse(e.postData.contents || '{}'); } catch (err) { return out_({error: 'bad json'}); }
  return handle_(e, body);
}

function handle_(e, body) {
  const props = PropertiesService.getScriptProperties();
  const p = e.parameter || {};
  if (p.claim) {
    if (props.getProperty('key')) return out_({error: 'already connected; use the setup link from a connected app'});
    const key = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
    props.setProperty('key', key);
    return out_({key: key});
  }
  const KEY = props.getProperty('key');
  if (!KEY || p.k !== KEY) return out_({error: 'wrong key'});
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_();
    const st = read_(sh);
    if (body) {
      const days = body.days || {};
      for (const k in days) {
        if (!/^\d{4}-\d\d-\d\d$/.test(k)) continue;
        const d = days[k], old = st.data[k];
        if (!old || (d.u || 0) > (old.u || 0)) write_(sh, st, k, d);
      }
      if (body.set && (body.setU || 0) > ((st.data.settings || {}).setU || 0))
        write_(sh, st, 'settings', {set: body.set, setU: body.setU});
    }
    const s = st.data.settings || {};
    const days = {};
    for (const k in st.data) if (k !== 'settings') days[k] = st.data[k];
    return out_({days: days, set: s.set || null, setU: s.setU || 0});
  } finally { lock.releaseLock(); }
}

function sheet_() {
  const p = PropertiesService.getScriptProperties();
  let ss = null;
  const id = p.getProperty('sheet');
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (err) {} }
  if (!ss) {
    ss = SpreadsheetApp.create('Daily Score data');
    p.setProperty('sheet', ss.getId());
    const sh = ss.getSheets()[0];
    sh.getRange('A:A').setNumberFormat('@');
    sh.appendRow(['day', 'updated', 'data']);
  }
  return ss.getSheets()[0];
}

// The day key is kept inside the JSON too, so Sheets can't turn it into a date.
function read_(sh) {
  const v = sh.getDataRange().getValues(), data = {}, rows = {};
  for (let i = 1; i < v.length; i++) {
    try { const o = JSON.parse(v[i][2]); data[o._k] = o.d; rows[o._k] = i + 1; } catch (err) {}
  }
  return {data: data, rows: rows};
}

function write_(sh, st, k, d) {
  const row = [k, new Date(), JSON.stringify({_k: k, d: d})];
  if (st.rows[k]) sh.getRange(st.rows[k], 1, 1, 3).setValues([row]);
  else { sh.appendRow(row); st.rows[k] = sh.getLastRow(); }
  st.data[k] = d;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
