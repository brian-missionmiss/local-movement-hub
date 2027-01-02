// Hub files live in one SharePoint site. This function is the only door to them.
//
// Who may see a file is decided by the database: every request looks the file up with the person's own sign-in, so the
// rules in supabase/hub_files.sql (and the board document rules) apply. The file must also sit in the SharePoint folder
// that belongs to its audience, so a row can never be pointed at a file from another folder.
//
// Environment variables (Vercel project settings):
//   MS_CLIENT_ID       application (client) ID from Microsoft Entra
//   MS_CLIENT_SECRET   client secret value. Expires; note the date in the administration guide
//   MS_TENANT          optional, default missionmississippi.org
//   MS_SITE            optional, default missionmississippi.sharepoint.com:/sites/HubFiles

const SB_URL = 'https://rjscdzpriwhgcukynnto.supabase.co';
const SB_KEY = 'sb_publishable_sFV0SWRaHsfY2bAD1fqgig_rdp7B1qU';
const GRAPH = 'https://graph.microsoft.com/v1.0';
const MAX_BYTES = 100 * 1024 * 1024;
const TYPES = ['pdf', 'doc', 'docx', 'xls', 'xlsx', 'ppt', 'pptx', 'txt', 'csv', 'png', 'jpg', 'jpeg', 'gif', 'webp', 'mp3', 'mp4'];
const UUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const ITEM = /^[A-Za-z0-9!_-]{5,200}$/;
const FOLDER = { public: 'Public', coordinator: 'Coordinators', admin: 'Admin', board: 'Board' };

class Fail extends Error { constructor(status, msg) { super(msg); this.status = status; } }

const cfg = () => ({
  id: process.env.MS_CLIENT_ID, secret: process.env.MS_CLIENT_SECRET,
  tenant: process.env.MS_TENANT || 'missionmississippi.org',
  site: process.env.MS_SITE || 'missionmississippi.sharepoint.com:/sites/HubFiles',
});

// ── Supabase, always as the person asking
async function sb(path, token, opts = {}) {
  const r = await fetch(SB_URL + path, { ...opts, headers: { apikey: SB_KEY, ...(token ? { Authorization: 'Bearer ' + token } : {}), 'Content-Type': 'application/json', ...(opts.headers || {}) } });
  const t = await r.text(); let j = null; try { j = t ? JSON.parse(t) : null; } catch (e) { /* not json */ }
  return { ok: r.ok, status: r.status, json: j };
}
async function whoAmI(token) {
  if (!token) return null;
  const u = await sb('/auth/v1/user', token);
  if (!u.ok || !u.json || !u.json.id) return null;
  const p = await sb('/rest/v1/lm_profiles?id=eq.' + encodeURIComponent(u.json.id) + '&select=id,role,active,is_super_admin,movement_id', token);
  const row = p.ok && Array.isArray(p.json) ? p.json[0] : null;
  return row && row.active === true ? row : null;
}
async function findRow(src, id, token) {
  if (!UUID.test(id || '')) throw new Fail(400, 'That file link is not valid.');
  const q = src === 'board' ? 'lm_board_documents?select=id,title,item_id' : 'lm_files?select=id,title,audience,movement_id,item_id';
  const r = await sb('/rest/v1/' + q + '&id=eq.' + id, token);
  const row = r.ok && Array.isArray(r.json) ? r.json[0] : null;
  if (!row || !ITEM.test(row.item_id || '')) throw new Fail(404, 'That file was not found, or your sign-in does not include it.');
  return row;
}

// ── Microsoft Graph, as the Hub
let _tok = null, _drive = null;
async function msToken(c) {
  if (_tok && _tok.key === c.id + c.tenant && _tok.until > Date.now()) return _tok.value;
  const r = await fetch('https://login.microsoftonline.com/' + encodeURIComponent(c.tenant) + '/oauth2/v2.0/token', {
    method: 'POST', body: new URLSearchParams({ grant_type: 'client_credentials', client_id: c.id, client_secret: c.secret, scope: 'https://graph.microsoft.com/.default' }),
  });
  const j = await r.json().catch(() => ({}));
  if (!r.ok || !j.access_token) { console.error('Microsoft sign-in failed', r.status, j.error, (j.error_codes || []).join()); throw new Fail(502, 'The Hub could not sign in to SharePoint. Ask a super admin to check the connection.'); }
  _tok = { key: c.id + c.tenant, value: j.access_token, until: Date.now() + (Number(j.expires_in || 3600) - 300) * 1000 };
  return _tok.value;
}
async function graph(c, path, opts = {}) {
  const r = await fetch(GRAPH + path, { ...opts, headers: { Authorization: 'Bearer ' + await msToken(c), 'Content-Type': 'application/json' } });
  const t = await r.text(); let j = null; try { j = t ? JSON.parse(t) : null; } catch (e) { /* not json */ }
  if (!r.ok) console.error('Graph', opts.method || 'GET', r.status, j && j.error && j.error.code);
  return { ok: r.ok, status: r.status, json: j };
}
async function driveId(c) {
  if (_drive && _drive.site === c.site) return _drive.id;
  const r = await graph(c, '/sites/' + c.site + ':/drive?$select=id');
  if (!r.ok || !r.json || !r.json.id) throw new Fail(502, 'The Hub could not reach its SharePoint site. Ask a super admin to check the connection.');
  _drive = { site: c.site, id: r.json.id };
  return _drive.id;
}
const enc = p => p.split('/').map(encodeURIComponent).join('/');

// The folder check. Files in subfolders of the right folder are fine, so staff can tidy up inside SharePoint.
function inFolder(src, row, item) {
  const raw = (item.parentReference && item.parentReference.path) || '';
  const i = raw.indexOf('root:/'); if (i < 0) return false;
  let p = raw.slice(i + 6); try { p = decodeURIComponent(p); } catch (e) { /* already plain */ }
  const parts = p.split('/');
  if (src !== 'board' && row.audience === 'movement') return parts[0] === 'Movements' && !!parts[1] && parts[1].endsWith('(' + row.movement_id.slice(0, 8) + ')');
  const want = FOLDER[src === 'board' ? 'board' : row.audience];
  return !!want && parts[0] === want;
}
async function getItem(c, src, row) {
  const d = await driveId(c);
  const r = await graph(c, '/drives/' + d + '/items/' + row.item_id);
  if (r.status === 404) throw new Fail(404, 'That file is no longer in SharePoint.');
  if (!r.ok) throw new Fail(502, 'SharePoint did not answer. Please try again.');
  if (!inFolder(src, row, r.json || {})) throw new Fail(403, 'That file has been moved to a different SharePoint folder, so the Hub will not open it.');
  return { d, item: r.json };
}

function cleanName(n) {
  let s = String(n || '').normalize('NFC').replace(/[\u0000-\u001f"*:<>?/\\|#%]+/g, ' ').replace(/\s+/g, ' ').trim().replace(/^[.~ ]+/, '');
  const dot = s.lastIndexOf('.'), ext = dot > 0 ? s.slice(dot + 1).toLowerCase() : '';
  if (!TYPES.includes(ext)) throw new Fail(400, 'That kind of file is not allowed. Use a PDF, Office file, picture, text, audio or video file.');
  const base = s.slice(0, dot).replace(/[. ]+$/, '').slice(0, 120) || 'File';
  return base + '.' + ext;
}
async function ensureFolder(c, d, parent, name) {
  const path = (parent ? parent + '/' : '') + name;
  const g = await graph(c, '/drives/' + d + '/root:/' + enc(path) + '?$select=id');
  if (g.ok) return path;
  const r = await graph(c, '/drives/' + d + (parent ? '/root:/' + enc(parent) + ':/children' : '/root/children'), {
    method: 'POST', body: JSON.stringify({ name, folder: {}, '@microsoft.graph.conflictBehavior': 'fail' }),
  });
  if (!r.ok && r.status !== 409) throw new Fail(502, 'SharePoint would not create the folder. Please try again.');
  return path;
}

async function start(c, b, token) {
  const me = await whoAmI(token);
  if (!me) throw new Fail(401, 'Please sign in again.');
  const admin = me.role === 'admin', sup = admin && me.is_super_admin === true;
  const aud = b.audience;
  if (aud === 'board') { if (!sup) throw new Fail(403, 'Only super admins can add board files.'); }
  else if (aud === 'movement') {
    if (!UUID.test(b.movement_id || '')) throw new Fail(400, 'Choose a movement.');
    if (!admin && !(me.role === 'coordinator' && me.movement_id === b.movement_id)) throw new Fail(403, 'You can add files only to your own movement.');
  } else if (aud === 'public' || aud === 'coordinator' || aud === 'admin') { if (!admin) throw new Fail(403, 'Only admins can add files there.'); }
  else throw new Fail(400, 'Choose who can see this file.');

  const size = Number(b.size);
  if (!Number.isFinite(size) || size <= 0) throw new Fail(400, 'That file is empty.');
  if (size > MAX_BYTES) throw new Fail(400, 'That file is too large. The limit is 100 MB.');
  const name = cleanName(b.name);

  const d = await driveId(c);
  let folder;
  if (aud === 'movement') {
    const m = await sb('/rest/v1/lm_movements?select=id,city,county_name&id=eq.' + b.movement_id, token);
    const mv = m.ok && Array.isArray(m.json) ? m.json[0] : null;
    if (!mv) throw new Fail(404, 'That movement was not found.');
    const label = String(mv.county_name || mv.city || 'Movement').replace(/[^\p{L}\p{N} .'-]+/gu, ' ').trim().slice(0, 60);
    await ensureFolder(c, d, '', 'Movements');
    // Reuse the folder when the movement has been renamed: the ID in brackets is what counts.
    const tag = '(' + mv.id.slice(0, 8) + ')';
    const kids = await graph(c, '/drives/' + d + '/root:/Movements:/children?$select=name,folder&$top=200');
    const old = kids.ok && (kids.json.value || []).find(k => k.folder && k.name.endsWith(tag));
    folder = old ? 'Movements/' + old.name : await ensureFolder(c, d, 'Movements', label + ' ' + tag);
  } else folder = await ensureFolder(c, d, '', FOLDER[aud]);

  const s = await graph(c, '/drives/' + d + '/root:/' + enc(folder + '/' + name) + ':/createUploadSession', {
    method: 'POST', body: JSON.stringify({ item: { '@microsoft.graph.conflictBehavior': 'rename' } }),
  });
  if (!s.ok || !s.json || !s.json.uploadUrl) throw new Fail(502, 'SharePoint would not start the upload. Please try again.');
  return { uploadUrl: s.json.uploadUrl, name };
}

async function open(c, src, id, mode, token) {
  const row = await findRow(src, id, token);
  const { d, item } = await getItem(c, src, row);
  if (mode === 'preview') {
    const p = await graph(c, '/drives/' + d + '/items/' + row.item_id + '/preview', { method: 'POST', body: '{}' });
    if (p.ok && p.json && p.json.getUrl) return { url: p.json.getUrl, kind: 'preview', name: item.name };
  }
  const url = item['@microsoft.graph.downloadUrl'];
  if (!url) throw new Fail(502, 'SharePoint did not return the file. Please try again.');
  return { url, kind: 'download', name: item.name };
}

async function remove(c, src, id, token) {
  const row = await findRow(src, id, token);
  let found = null;
  try { found = await getItem(c, src, row); } catch (e) { if (e.status === 502) throw e; }   // missing or moved: still tidy the list
  const r = await sb('/rest/v1/' + (src === 'board' ? 'lm_board_documents' : 'lm_files') + '?id=eq.' + row.id, token, { method: 'DELETE', headers: { Prefer: 'return=representation' } });
  if (!r.ok || !Array.isArray(r.json) || !r.json.length) throw new Fail(403, 'You cannot delete that file.');
  if (!found) return { ok: true, kept: true };
  const x = await graph(c, '/drives/' + found.d + '/items/' + row.item_id, { method: 'DELETE' });   // goes to the site's recycle bin
  return { ok: true, kept: !x.ok && x.status !== 404 };
}

module.exports = async (req, res) => {
  res.setHeader('Cache-Control', 'no-store');
  const c = cfg(), ready = !!(c.id && c.secret);
  try {
    if (req.method === 'GET') {            // a plain link to a public file
      if (!ready) throw new Fail(503, 'File storage is not connected yet.');
      const q = req.query || {};
      const o = await open(c, 'file', String(q.id || ''), q.preview ? 'preview' : 'download', null);
      res.setHeader('Location', o.url); return res.status(302).end();
    }
    if (req.method !== 'POST') throw new Fail(405, 'Not allowed.');
    const token = (req.headers.authorization || '').replace(/^Bearer\s+/i, '') || null;
    let b = req.body || {}; if (typeof b === 'string') { try { b = JSON.parse(b || '{}'); } catch (e) { throw new Fail(400, 'Bad request.'); } }
    if (b.action === 'status') return res.status(200).json({ connected: ready });
    if (!ready) throw new Fail(503, 'File storage is not connected yet.');
    const src = b.src === 'board' ? 'board' : 'file';
    if (b.action === 'start') return res.status(200).json(await start(c, b, token));
    if (b.action === 'open') return res.status(200).json(await open(c, src, String(b.id || ''), b.mode === 'preview' ? 'preview' : 'download', token));
    if (b.action === 'remove') return res.status(200).json(await remove(c, src, String(b.id || ''), token));
    throw new Fail(400, 'Unknown action.');
  } catch (e) {
    if (!(e instanceof Fail)) console.error(e);
    return res.status(e instanceof Fail ? e.status : 500).json({ error: e instanceof Fail ? e.message : 'Something went wrong. Please try again.' });
  }
};
