/**
 * English Quest – records backend (Google Apps Script web app).
 * Stores homework progress in the "english-quest-records" Google Sheet.
 * Deploy: Deploy → New deployment → Web app · Execute as: Me · Who has access: Anyone.
 * No secrets live here: the teacher PIN and student keys are in the Sheet.
 */
const SHEET_ID = '1UUY0izrLlS0swNbg0L-d5v8XwIpMxalN2w3xVGy67Kw';
const MAX_STATE = 45000; // a cell holds up to 50,000 characters

function ss_() { return SpreadsheetApp.openById(SHEET_ID); }
function sh_(name) { return ss_().getSheetByName(name); }
function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function student_(key) {
  if (!key) return null;
  const rows = sh_('students').getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) if (String(rows[i][0]) === String(key)) return { key: String(rows[i][0]), name: String(rows[i][1]) };
  return null;
}
function pinOk_(pin) {
  const rows = sh_('settings').getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) if (rows[i][0] === 'teacher_pin') return String(rows[i][1]).trim() === String(pin || '').trim() && String(pin || '').length >= 4;
  return false;
}
function progressRows_() {
  const sh = sh_('progress');
  const rows = sh.getDataRange().getValues();
  return { sh, rows };
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    if (p.action === 'load') {
      const st = student_(p.key);
      if (!st) return out_({ ok: false, error: 'unknown_student' });
      const { rows } = progressRows_();
      const progress = {};
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][0]) !== st.key) continue;
        let state = null;
        try { state = JSON.parse(rows[i][8] || 'null'); } catch (err) { state = null; }
        progress[rows[i][2]] = { step: rows[i][3], total: rows[i][4], status: rows[i][5], updated: rows[i][6], completed: rows[i][7], state };
      }
      return out_({ ok: true, student: st.name, progress });
    }
    if (p.action === 'teacher') {
      if (!pinOk_(p.pin)) return out_({ ok: false, error: 'bad_pin' });
      const { rows } = progressRows_();
      const progress = rows.slice(1).filter(r => r[0]).map(r => {
        let state = null;
        try { state = JSON.parse(r[8] || 'null'); } catch (err) { state = null; }
        return { student: r[1], mission: r[2], step: r[3], total: r[4], status: r[5], updated: r[6], completed: r[7], misses: state && state.misses || {}, writing: state && state.writing || {} };
      });
      const ev = sh_('events').getDataRange().getValues();
      const events = ev.slice(Math.max(1, ev.length - 300)).reverse().map(r => ({ time: r[0], student: r[2], mission: r[3], step: r[4], task: r[5], event: r[6], detail: r[7] }));
      return out_({ ok: true, progress, events });
    }
    return out_({ ok: true, service: 'english-quest' });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const st = student_(body.key);
    if (!st) return out_({ ok: false, error: 'unknown_student' });
    if (body.action !== 'save' || !body.mission) return out_({ ok: false, error: 'bad_request' });
    const now = new Date();
    let state = JSON.stringify(body.state || {});
    if (state.length > MAX_STATE) state = JSON.stringify({ misses: (body.state || {}).misses || {}, writing: (body.state || {}).writing || {}, truncated: true });
    const status = body.status === 'done' ? 'done' : 'in progress';
    const { sh, rows } = progressRows_();
    let rowIndex = -1;
    for (let i = 1; i < rows.length; i++) if (String(rows[i][0]) === st.key && String(rows[i][2]) === String(body.mission)) { rowIndex = i + 1; break; }
    const prevCompleted = rowIndex > 0 ? rows[rowIndex - 1][7] : '';
    const completed = status === 'done' ? (prevCompleted || now) : prevCompleted;
    const finalStatus = prevCompleted ? 'done' : status;
    const values = [[st.key, st.name, String(body.mission), Number(body.step) || 0, Number(body.total) || 0, finalStatus, now, completed, state]];
    if (rowIndex > 0) sh.getRange(rowIndex, 1, 1, 9).setValues(values);
    else sh.appendRow(values[0]);
    (body.events || []).slice(0, 20).forEach(ev => {
      sh_('events').appendRow([now, st.key, st.name, String(body.mission), Number(ev.step) + 1 || '', String(ev.task || ''), String(ev.event || ''), String(ev.detail || '').slice(0, 2000)]);
    });
    return out_({ ok: true });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (err) {}
  }
}
