/* FoamFeed field data collector: Google Apps Script bound to the "FoamFeed field data" Sheet.
 * Deployed as a web app (execute as: owner, access: anyone). The FoamFeed web app POSTs anonymous records here:
 *   {type:'event', ...}   one double feed / jam / sticky pill (full settings snapshot)
 *   {type:'session', ...} per-setup totals since the last flush (feeds, doubles, jams...) = the denominators
 * GET ?op=summary -> per pill x settings totals (JSON), GET ?op=events&n=200 -> latest events.
 * Rows are plain columns so the Sheet itself is readable; cfg = full settings JSON (one row per settings hash).
 */
const EV_COLS = ['received', 'time', 'kind', 'pill', 'shape', 'size_mm', 'cfg', 'country', 'tz', 'lang', 'install', 'source', 'app',
  'rpm', 'vib_mode', 'foam', 'shore', 'thick_mm', 'safety_push_mm', 'gate_open_on', 'detail'];
const SE_COLS = ['received', 'time', 'cfg', 'pill', 'shape', 'size_mm', 'country', 'install', 'source', 'app',
  'feeds', 'pills', 'doubles', 'doubles_true', 'jams', 'jam_cycles', 'sticky', 'sticky_freed', 'timeouts', 'sim_s'];
const CF_COLS = ['cfg', 'first_seen', 'pill', 'settings_json'];
const NUM = ['feeds', 'pills', 'doubles', 'doubles_true', 'jams', 'jam_cycles', 'sticky', 'sticky_freed', 'timeouts', 'sim_s'];
const MAX_BODY = 20000;

function sheet_(name, cols) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(); let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(cols); sh.setFrozenRows(1); sh.getRange(1, 1, 1, cols.length).setFontWeight('bold'); }
  return sh;
}
const str_ = (v, n) => String(v == null ? '' : v).slice(0, n || 200);
const num_ = v => { const x = Number(v); return isFinite(x) ? x : 0; };
const json_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

function doPost(e) {
  try {
    const body = e && e.postData && e.postData.contents || '';
    if (body.length > MAX_BODY) return json_({ ok: false, err: 'too big' });
    const d = JSON.parse(body), recs = Array.isArray(d) ? d.slice(0, 50) : [d], now = new Date();
    const lock = LockService.getScriptLock(); lock.waitLock(10000);
    try {
      for (const r of recs) {
        if (!r || typeof r !== 'object' || !/^[0-9a-f]{8,16}$/.test(String(r.cfg || ''))) continue;
        if (r.settings) { const cf = sheet_('configs', CF_COLS), have = cf.getRange(1, 1, Math.max(1, cf.getLastRow()), 1).getValues().some(x => x[0] === r.cfg);
          if (!have) cf.appendRow([r.cfg, now, str_(r.pill), str_(JSON.stringify(r.settings), 30000)]); }
        if (r.type === 'event') sheet_('events', EV_COLS).appendRow(EV_COLS.map(k => k === 'received' ? now : k === 'detail' ? str_(JSON.stringify(r.detail || {}), 4000) : str_(r[k])));
        else if (r.type === 'session') sheet_('sessions', SE_COLS).appendRow(SE_COLS.map(k => k === 'received' ? now : NUM.indexOf(k) >= 0 ? num_(r[k]) : str_(r[k])));
      }
    } finally { lock.releaseLock(); }
    return json_({ ok: true });
  } catch (err) { return json_({ ok: false, err: String(err) }); }
}

function rows_(name) { const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name); if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getDataRange().getValues(), h = v.shift(); return v.map(r => Object.fromEntries(h.map((k, i) => [k, r[i]]))); }

function doGet(e) {
  const op = e && e.parameter && e.parameter.op || 'summary';
  if (op === 'events') { const n = Math.min(1000, num_(e.parameter.n) || 200), ev = rows_('events').slice(-n).reverse();
    return json_({ ok: true, events: ev }); }
  const by = {};
  for (const r of rows_('sessions')) { const k = r.cfg; const a = by[k] || (by[k] = { cfg: k, pill: r.pill, shape: r.shape, size_mm: r.size_mm, installs: {}, countries: {} });
    for (const f of NUM) a[f] = (a[f] || 0) + num_(r[f]); a.installs[r.install] = 1; a.countries[r.country] = 1; }
  const cf = {}; for (const r of rows_('configs')) cf[r.cfg] = r.settings_json;
  const out = Object.values(by).map(a => Object.assign(a, { installs: Object.keys(a.installs).length, countries: Object.keys(a.countries).filter(Boolean), settings: cf[a.cfg] || null }));
  return json_({ ok: true, updated: new Date(), configs: out });
}

/* Run once from the editor (Run > setup) to create the tabs and grant permissions. */
function setup() { sheet_('events', EV_COLS); sheet_('sessions', SE_COLS); sheet_('configs', CF_COLS);
  const s1 = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Sheet1'); if (s1 && s1.getLastRow() === 0) SpreadsheetApp.getActiveSpreadsheet().deleteSheet(s1); }
