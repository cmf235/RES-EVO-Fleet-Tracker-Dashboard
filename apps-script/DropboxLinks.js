/**
 * EVO Fleet Tracker - automatic layout links from Dropbox.
 *
 * Every 15 minutes this looks in "Rigup Docs and Drawings" for each fleet's
 * RIG UP pad, picks the newest Pad / Monoline / Pump Down / DWG files, and
 * hands the dashboard a view-only link to each one.
 *
 * It does nothing until Dropbox is connected (see connectDropbox).
 *
 *   connectDropbox()    - run once to connect (run it twice: before and after pasting the code)
 *   syncDropboxLinks()  - run now instead of waiting for the timer
 *   checkDropbox()      - show what is linked right now
 *   disconnectDropbox() - turn it off; the dashboard goes back to the sheet's links only
 */
var DBX_FOLDER = '/RES Main/Evolution Well Services/Rigup Docs and Drawings';
var DBX_SCOPES = 'account_info.read files.metadata.read sharing.read sharing.write';
var DBX_SKIP = ['10'];                                                // fleets hidden on the dashboard (CONFIG.hiddenFleets): never share their files
var DBX_KINDS = { padlayout: ['padlayout'], monoline: ['monoline', 'drawing'], pumpdrawing: ['pumpdrawing'], dwg: ['dwg'] };

/* ---------- connect / disconnect ---------- */

function connectDropbox() {
  var P = PropertiesService.getScriptProperties();
  var key = (P.getProperty('DROPBOX_APP_KEY') || '').trim();
  var code = (P.getProperty('DROPBOX_CODE') || '').trim();
  if (!key) return dbxSay_('STEP 1: add a Script Property named DROPBOX_APP_KEY with the App key from the Dropbox App Console, then run connectDropbox again.');

  if (!code) {
    var v = (Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
    P.setProperty('DBX_VERIFIER', v);
    var ch = Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, v)).replace(/=+$/, '');
    return dbxSay_('STEP 2: open this address, press Allow, and save the code it shows as a Script Property named DROPBOX_CODE. Then run connectDropbox again.\n\n'
      + 'https://www.dropbox.com/oauth2/authorize?client_id=' + encodeURIComponent(key) + '&response_type=code&token_access_type=offline&code_challenge_method=S256&code_challenge=' + ch
      + '&scope=' + encodeURIComponent(DBX_SCOPES));
  }

  var r = UrlFetchApp.fetch('https://api.dropboxapi.com/oauth2/token', { method: 'post', muteHttpExceptions: true,
    payload: { grant_type: 'authorization_code', code: code, client_id: key, code_verifier: P.getProperty('DBX_VERIFIER') || '' } });
  P.deleteProperty('DROPBOX_CODE');                                  // a code works once
  var t = dbxJson_(r);
  if (r.getResponseCode() !== 200 || !t.refresh_token) return dbxSay_('Dropbox did not accept that code (' + (t.error_description || t.error || r.getResponseCode()) + '). Run connectDropbox again for a new address.');
  P.setProperty('DBX_REFRESH', t.refresh_token);
  P.deleteProperty('DBX_VERIFIER');
  CacheService.getScriptCache().remove('dbxToken');
  dbxForget_();
  dbxTimer_(true);
  return dbxSay_('CONNECTED. ' + syncDropboxLinks());
}

function disconnectDropbox() {
  dbxTimer_(false);
  try { dbx_('auth/token/revoke', null); } catch (e) {}
  dbxForget_();
  PropertiesService.getScriptProperties().deleteProperty('DBX_REFRESH');
  var c = CacheService.getScriptCache(); c.remove('dbxToken'); c.remove('dashData');
  return dbxSay_('Disconnected. The dashboard now uses only the links in the sheet.');
}

function checkDropbox() {
  var all = PropertiesService.getScriptProperties().getProperties();
  var out = [all.DBX_REFRESH ? 'Connected. Last check: ' + (all.DBX_STATUS || 'none yet') : 'Not connected.'];
  Object.keys(all).filter(function (k) { return /^DBX_AUTO_/.test(k); }).sort().forEach(function (k) {
    var a = JSON.parse(all[k]);
    out.push('Fleet #' + k.slice(9) + '  ' + a.pad + '  <- ' + a.folder + Object.keys(a.files).map(function (f) { return '\n     ' + f + ': ' + a.files[f].name; }).join(''));
  });
  return dbxSay_(out.join('\n'));
}

function dbxTimer_(on) {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'syncDropboxLinks') ScriptApp.deleteTrigger(t); });
  if (on) ScriptApp.newTrigger('syncDropboxLinks').timeBased().everyMinutes(15).create();
}

function dbxForget_() {
  var P = PropertiesService.getScriptProperties();
  P.getKeys().forEach(function (k) { if (/^DBX_(AUTO_|LINKS$|CURSOR$|PADS$|FULL$|STATUS$|ROOT$)/.test(k)) P.deleteProperty(k); });
}

function dbxSay_(s) { Logger.log(s); return s; }

/* ---------- Dropbox calls ---------- */

function dbxJson_(r) { try { return JSON.parse(r.getContentText()) || {}; } catch (e) { return {}; } }

function dbxToken_() {
  var c = CacheService.getScriptCache(), t = c.get('dbxToken');
  if (t) return t;
  var P = PropertiesService.getScriptProperties();
  var r = UrlFetchApp.fetch('https://api.dropboxapi.com/oauth2/token', { method: 'post', muteHttpExceptions: true,
    payload: { grant_type: 'refresh_token', refresh_token: P.getProperty('DBX_REFRESH') || '', client_id: (P.getProperty('DROPBOX_APP_KEY') || '').trim() } });
  var j = dbxJson_(r);
  if (!j.access_token) throw new Error('Dropbox sign-in no longer works (' + (j.error_description || j.error || r.getResponseCode()) + '). Run connectDropbox again.');
  c.put('dbxToken', j.access_token, Math.min(21600, Math.max(60, (j.expires_in || 14400) - 600)));
  return j.access_token;
}

/** One API call. Returns {code, body}; throws only when nothing useful came back. */
function dbx_(fn, body) {
  for (var i = 0; i < 2; i++) {
    var h = { Authorization: 'Bearer ' + dbxToken_() };
    if (fn !== 'users/get_current_account' && fn !== 'auth/token/revoke') h['Dropbox-API-Path-Root'] = JSON.stringify({ '.tag': 'namespace_id', namespace_id: dbxRoot_() });
    var o = { method: 'post', muteHttpExceptions: true, headers: h, contentType: 'application/json', payload: JSON.stringify(body || null) };   // Dropbox wants "null", not an empty body
    var r = UrlFetchApp.fetch('https://api.dropboxapi.com/2/' + fn, o), code = r.getResponseCode();
    if (code === 401 && i === 0 && !/missing_scope/.test(r.getContentText())) { CacheService.getScriptCache().remove('dbxToken'); continue; }
    if (code === 200 || code === 409) return { code: code, body: dbxJson_(r) };
    throw new Error('Dropbox ' + fn + ' failed (' + code + '): ' + r.getContentText().slice(0, 300));
  }
}

/** The team's top folder, so "/RES Main/..." resolves the same way it does on dropbox.com. */
function dbxRoot_() {
  var P = PropertiesService.getScriptProperties(), id = P.getProperty('DBX_ROOT');
  if (!id) {
    id = String(((dbx_('users/get_current_account', null).body || {}).root_info || {}).root_namespace_id || '');
    if (!id) throw new Error('Dropbox did not return the team folder id.');
    P.setProperty('DBX_ROOT', id);
  }
  return id;
}

/** View-only "anyone with the link" address for one file. Reuses the file's existing public link when it has one. */
function dbxPublicLink_(id) {
  function open(l) { var p = (l && l.link_permissions) || {}; return ((p.resolved_visibility || p.effective_audience || {})['.tag'] === 'public') && l.url; }
  var have = dbx_('sharing/list_shared_links', { path: id, direct_only: true }).body.links || [];
  for (var i = 0; i < have.length; i++) if (open(have[i])) return have[i].url;
  if (have.length) return '';                                        // someone restricted this file's link on purpose: leave it alone
  var r = dbx_('sharing/create_shared_link_with_settings', { path: id, settings: { audience: 'public', access: 'viewer', allow_download: true } });
  return (r.code === 200 && open(r.body)) || '';
}

/* ---------- the 15-minute check ---------- */

function syncDropboxLinks() {
  var P = PropertiesService.getScriptProperties();
  if (!P.getProperty('DBX_REFRESH')) return dbxSay_('Dropbox is not connected.');
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return dbxSay_('Another check is already running.');
  try {
    var fleets = buildDashboardData(SpreadsheetApp.getActiveSpreadsheet()).fleets.filter(function (f) { return DBX_SKIP.indexOf(String(f.num)) === -1; }).map(function (f) { return { num: String(f.num), pad: (f.rigUp || {}).pad || '', op: (f.rigUp || {}).location || '' }; });
    var pads = JSON.stringify(fleets), now = Date.now();
    var daily = now - Number(P.getProperty('DBX_FULL') || 0) > 23.5 * 3600 * 1000;    // once a day re-check every link from scratch

    if (!daily && pads === P.getProperty('DBX_PADS') && !dbxChanged_(P)) return dbxDone_(P, 'no changes');

    var files = dbxList_(P), links = daily ? {} : JSON.parse(P.getProperty('DBX_LINKS') || '{}'), keep = {}, notes = [], changed = false;
    fleets.forEach(function (f) {
      var got = dbxPick_(files, f.op, f.pad), k = 'DBX_AUTO_' + f.num, was = P.getProperty(k), a = null;
      if (got.folder) {
        a = { pad: f.pad, folder: got.folder, files: {}, names: got.names };
        Object.keys(got.out).forEach(function (kind) {
          var x = got.out[kind], url = links[x.id];
          if (!url) { try { url = dbxPublicLink_(x.id); } catch (e) { notes.push(x.name + ': ' + e.message); } }
          if (url) { a.files[kind] = { url: url, name: x.name }; keep[x.id] = url; } else notes.push('no public link for ' + x.name);
        });
      } else if (f.pad) notes.push('#' + f.num + ' ' + f.pad + ': ' + (got.ambiguous && got.ambiguous.length > 1 ? 'more than one matching folder' : 'no matching folder'));
      var next = a ? JSON.stringify(a) : null;
      if (next !== was) { changed = true; if (next) P.setProperty(k, next); else P.deleteProperty(k); }
    });
    P.setProperty('DBX_LINKS', JSON.stringify(keep));
    P.setProperty('DBX_PADS', pads);
    if (daily) P.setProperty('DBX_FULL', String(now));
    if (changed) CacheService.getScriptCache().remove('dashData');
    return dbxDone_(P, (changed ? 'links updated' : 'links already current') + (notes.length ? ' (' + notes.join('; ') + ')' : ''));
  } finally { lock.releaseLock(); }
}

function dbxDone_(P, s) {
  P.setProperty('DBX_STATUS', Utilities.formatDate(new Date(), 'America/New_York', 'MMM d, h:mm a') + ' - ' + s.slice(0, 2000));
  return dbxSay_(s);
}

/** One cheap call: has anything in the drawings folder changed since last time? */
function dbxChanged_(P) {
  var c = P.getProperty('DBX_CURSOR'); if (!c) return true;
  var r = dbx_('files/list_folder/continue', { cursor: c });
  return r.code !== 200 || r.body.has_more || (r.body.entries || []).length > 0;
}

function dbxList_(P) {
  var out = [], r = dbx_('files/list_folder', { path: DBX_FOLDER, recursive: true, limit: 2000 });
  for (;;) {
    if (r.code !== 200) throw new Error('Could not read the drawings folder: ' + (r.body.error_summary || r.code));
    (r.body.entries || []).forEach(function (e) {
      if (e['.tag'] === 'file') out.push({ id: e.id, name: e.name, path: String(e.path_display).slice(DBX_FOLDER.length + 1), t: e.client_modified });
    });
    if (!r.body.has_more) break;
    r = dbx_('files/list_folder/continue', { cursor: r.body.cursor });
  }
  P.setProperty('DBX_CURSOR', r.body.cursor);
  return out;
}

/* ---------- matching rules (plain functions) ---------- */

function dbxNorm_(s) { return String(s || '').toLowerCase().replace(/\b(pad|farms?)\b/g, ' ').replace(/[^a-z0-9]/g, '').replace(/(.)\1+/g, '$1'); }
function dbxVer_(n) { var m = /\bver(?:sion)?\.?\s*(\d+)(?:\.(\d+))?/i.exec(n); return m ? (+m[1]) * 1000 + (+(m[2] || 0)) : 0; }

function dbxKind_(name) {
  var ext = ((/\.(\w+)$/.exec(name) || [])[1] || '').toLowerCase(), b = name.replace(/\.\w+$/, '').trim();
  if (ext === 'dwg') return 'dwg';
  if (!/^(pdf|png|jpe?g)$/.test(ext)) return '';
  if (/letter|tally|haul|route|wellhead|deployed|equipment|quote|zoom/i.test(b)) return '';
  if (/pump\s*down/i.test(b)) return 'pumpdrawing';
  if (/pad\s*layout/i.test(b)) return 'padlayout';
  if (/mono\s*line/i.test(b)) return 'monoline';
  if (/\bver(?:sion)?\.?\s*\d+(?:\.\d+)?(?:\s*-\s*HQ)?$/i.test(b)) return 'monoline';   // "EQT - Barely Wine - Ver 1.1"
  return '';
}

/** files: [{id,name,path:"OPERATOR/Job folder/file",t}] -> exactly one job folder for the pad, or nothing. */
function dbxPick_(files, op, pad) {
  var p = dbxNorm_(pad), by = {};
  if (p.length < 4) return { folder: null, out: {} };
  files.forEach(function (x) { var s = x.path.split('/'); if (s.length >= 3) { var k = s[0] + '/' + s[1]; (by[k] = by[k] || []).push({ x: x, top: s.length === 3 }); } });
  var hits = Object.keys(by).filter(function (k) { var j = k.split('/')[1]; return dbxNorm_(j).indexOf(p) !== -1 && !/archive|^_/i.test(j) && !/archive|^_/i.test(k.split('/')[0]); });
  if (hits.length > 1 && dbxNorm_(op)) {
    var o = hits.filter(function (k) { return dbxNorm_(k).indexOf(dbxNorm_(op)) !== -1; });
    if (o.length) hits = o;
  }
  if (hits.length !== 1) return { folder: null, ambiguous: hits, out: {} };
  var out = {}, names = [];
  by[hits[0]].forEach(function (y) {
    var x = y.x, k = dbxKind_(x.name); if (!k) return;
    if (names.join('').length < 5000) names.push(dbxNorm_(x.name));
    if (!y.top) return;                                              // only files sitting directly in the job folder (skips Old, Archived...)
    var s = [dbxVer_(x.name), /\.pdf$/i.test(x.name) ? 2 : /HQ/.test(x.name) ? 1 : 0, x.t], c = out[k];
    if (!c || s[0] > c.s[0] || (s[0] === c.s[0] && (s[1] > c.s[1] || (s[1] === c.s[1] && s[2] > c.s[2])))) out[k] = { s: s, x: x };
  });
  Object.keys(out).forEach(function (k) { out[k] = out[k].x; });
  return { folder: hits[0], out: out, names: names };
}

/* ---------- what the dashboard gets ---------- */

var __dbxAll = null;
/**
 * Combine the sheet's links with the Dropbox ones for this fleet's rig up pad.
 *  - A sheet link stays when it is for this pad and is the same or a newer version.
 *  - Otherwise the Dropbox file is used.
 *  - A sheet link left over from another job is not shown once this pad's folder is found.
 * With no folder for the pad (or Dropbox not connected) the sheet's links are returned untouched.
 */
function autoLinks_(fleet, files) {
  try {
    if (!__dbxAll) __dbxAll = PropertiesService.getScriptProperties().getProperties();
    var raw = __dbxAll['DBX_AUTO_' + String(fleet.num).replace(/[^0-9]/g, '')]; if (!raw) return files;
    var a = JSON.parse(raw), pad = (fleet.rigUp || {}).pad || '', p = dbxNorm_(pad);
    if (!p || p !== dbxNorm_(a.pad)) return files;                   // pad was just changed in the sheet: wait for the next check
    var out = {}; Object.keys(files).forEach(function (k) { out[k] = files[k]; });
    Object.keys(DBX_KINDS).forEach(function (kind) {
      var keys = DBX_KINDS[kind], cur = keys.filter(function (k) { return out[k] && out[k].url; })[0], auto = a.files[kind];
      var name = cur ? dbxUrlName_(out[cur].url) : '', n = dbxNorm_(name);
      var ours = cur && (!name || n.indexOf(p) !== -1 || a.names.indexOf(n) !== -1);   // no readable name = can't tell, so trust the sheet
      if (ours && !(auto && name && dbxVer_(auto.name) > dbxVer_(name))) return;
      keys.forEach(function (k) { delete out[k]; });
      if (auto) out[kind] = { url: directLink_(auto.url, kind !== 'dwg'), auto: true };
    });
    return out;
  } catch (e) { return files; }                                      // never break the feed over this
}

/** "…/EQT-Barely-Wine-Ver-1.1.pdf?rlkey=…" -> "EQT Barely Wine Ver 1.1.pdf" (Dropbox links only) */
function dbxUrlName_(u) {
  if (!/dropbox/i.test(u)) return '';
  var m = /\/([^\/?#]+\.\w{2,4})(?:[?#]|$)/.exec(String(u).trim()); if (!m) return '';
  var s = m[1]; try { s = decodeURIComponent(s); } catch (e) {}
  return s.replace(/[-_+]+/g, ' ');
}
