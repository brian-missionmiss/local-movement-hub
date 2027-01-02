// Checks the rules in api/files.js against stand-ins for Supabase and Microsoft. Run: node --test tests/files.test.js
const test = require('node:test'), assert = require('node:assert');
process.env.MS_CLIENT_ID = 'app'; process.env.MS_CLIENT_SECRET = 'x';
const handler = require('../api/files.js');
const MER = 'aaaaaaaa-0000-4000-8000-000000000001', TUP = 'bbbbbbbb-0000-4000-8000-000000000002', ID = n => '00000000-0000-4000-8000-00000000000' + n;
const people = {
  coord: { id: ID('c'), role: 'coordinator', active: true, movement_id: MER }, off: { id: ID('d'), role: 'coordinator', active: false, movement_id: MER },
  admin: { id: ID('a'), role: 'admin', active: true, is_super_admin: false }, sup: { id: ID('e'), role: 'admin', active: true, is_super_admin: true }, board: { id: ID('b'), role: 'board', active: true },
};
const rows = {
  [ID(1)]: { id: ID(1), title: 'Public', audience: 'public', movement_id: null, item_id: 'ITEM-PUB', see: () => true },
  [ID(2)]: { id: ID(2), title: 'Meridian', audience: 'movement', movement_id: MER, item_id: 'ITEM-MER', see: p => p && (p.role === 'admin' || p.movement_id === MER) },
  [ID(3)]: { id: ID(3), title: 'Trick', audience: 'movement', movement_id: MER, item_id: 'ITEM-BRD', see: p => p && p.movement_id === MER },
  [ID(4)]: { id: ID(4), title: 'Trick 2', audience: 'movement', movement_id: MER, item_id: 'ITEM-TUP', see: p => p && p.movement_id === MER },
};
const boardRows = { [ID(5)]: { id: ID(5), title: 'Packet', item_id: 'ITEM-BRD', see: p => p && (p.role === 'board' || p.is_super_admin) } };
const where = { 'ITEM-PUB': 'Public/2026', 'ITEM-MER': 'Movements/Lauderdale%20County%20(aaaaaaaa)', 'ITEM-TUP': 'Movements/Lee (bbbbbbbb)', 'ITEM-BRD': 'Board' };
let log = [], noPreview = false;
const J = (o, s = 200) => new Response(o === null ? null : JSON.stringify(o), { status: s });
global.fetch = async (url, o = {}) => {
  url = String(url); const m = o.method || 'GET', p = people[((o.headers || {}).Authorization || '').replace('Bearer ', '')];
  log.push(m + ' ' + url);
  if (url.includes('/auth/v1/user')) return p ? J({ id: p.id }) : J({}, 401);
  if (url.includes('lm_profiles')) return J(p ? [p] : []);
  if (url.includes('lm_movements')) return J([{ id: url.match(/id=eq\.([^&]+)/)[1], city: 'Meridian', county_name: 'Lauderdale County' }]);
  const t = url.includes('lm_board_documents') ? boardRows : url.includes('lm_files') ? rows : null;
  if (t) { const r = t[url.match(/id=eq\.([^&]+)/)[1]]; return J(r && r.see(p) ? [r] : []); }
  if (url.includes('oauth2')) return J({ access_token: 'ms', expires_in: 3600 });
  if (url.includes('/sites/')) return J({ id: 'DRV' });
  if (url.endsWith('/preview')) return noPreview ? J({}, 403) : J({ getUrl: 'https://preview' });
  if (url.includes('createUploadSession')) return J({ uploadUrl: 'https://up' });
  if (url.includes(':/children')) return m === 'GET' ? J({ value: [{ name: 'Old Name (aaaaaaaa)', folder: {} }] }) : J({}, 201);
  if (url.includes('/items/')) { const i = url.split('/items/')[1]; return m === 'DELETE' ? J(null, 204) : J({ id: i, name: i + '.pdf', parentReference: { path: '/drives/DRV/root:/' + where[i] }, '@microsoft.graph.downloadUrl': 'https://dl/' + i }); }
  if (url.includes('/root:/')) return J({ id: 'F' });
  throw new Error('unexpected ' + m + ' ' + url);
};
async function call(who, body, query) {
  log = []; const out = { h: {} };
  const res = { setHeader: (k, v) => { out.h[k] = v; }, status(s) { out.s = s; return res; }, json(j) { out.j = j; return res; }, end() { return res; } };
  await handler({ method: query ? 'GET' : 'POST', headers: who ? { authorization: 'Bearer ' + who } : {}, body, query }, res); return out;
}
const opn = (who, id, src, mode = 'download') => call(who, { action: 'open', src, id, mode });
const st = (who, audience, movement_id, name = 'Plan.pdf', size = 10) => call(who, { action: 'start', audience, movement_id, name, size });

test('opening files', async () => {
  assert.equal((await opn(null, ID(1))).j.url, 'https://dl/ITEM-PUB');
  assert.equal((await opn(null, ID(1), 'file', 'preview')).j.kind, 'preview');
  assert.equal((await opn(null, ID(2))).s, 404);
  assert.equal((await opn('board', ID(2))).s, 404);
  assert.equal((await opn('coord', ID(2))).s, 200);
  assert.equal((await opn('board', ID(5), 'board')).s, 200);
  assert.equal((await opn('admin', ID(5), 'board')).s, 404);
  assert.equal((await opn('coord', ID(5), 'board')).s, 404);
  assert.equal((await opn('coord', 'x&select=*')).s, 400);
});
test('a row cannot be pointed at a file in another folder', async () => {
  assert.equal((await opn('coord', ID(3))).s, 403);
  assert.equal((await opn('coord', ID(4))).s, 403);
});
test('plain public links work only for public files', async () => {
  const a = await call(null, null, { id: ID(1) }); assert.equal(a.s, 302); assert.equal(a.h.Location, 'https://dl/ITEM-PUB');
  assert.equal((await call('admin', null, { id: ID(2) })).s, 404);
});
test('who can upload', async () => {
  assert.equal((await st(null, 'public')).s, 401); assert.equal((await st('off', 'movement', MER)).s, 401);
  for (const a of ['public', 'coordinator', 'admin', 'board']) { assert.equal((await st('coord', a)).s, 403); assert.equal((await st('board', a)).s, 403); }
  assert.equal((await st('coord', 'movement', TUP)).s, 403); assert.equal((await st('board', 'movement', MER)).s, 403);
  assert.equal((await st('admin', 'board')).s, 403); assert.equal((await st('sup', 'board')).s, 200);
  assert.equal((await st('admin', 'public')).s, 200); assert.equal((await st('admin', 'nope')).s, 400);
  const ok = await st('coord', 'movement', MER); assert.equal(ok.s, 200); assert.equal(ok.j.uploadUrl, 'https://up');
  assert.ok(log.some(x => x.includes('Movements/Old%20Name%20(aaaaaaaa)/Plan.pdf:/createUploadSession')));
});
test('file names and sizes', async () => {
  assert.equal((await st('admin', 'public', null, 'a.exe')).s, 400); assert.equal((await st('admin', 'public', null, 'noext')).s, 400);
  assert.equal((await st('admin', 'public', null, 'a.pdf', 0)).s, 400); assert.equal((await st('admin', 'public', null, 'a.pdf', 2e8)).s, 400);
  assert.equal((await st('admin', 'public', null, '../../Board/x.pdf')).j.name, 'Board x.pdf');
});
test('deleting, and preview fallback', async () => {
  assert.equal((await call('board', { action: 'remove', id: ID(2) })).s, 404);
  assert.equal((await call('coord', { action: 'remove', id: ID(2) })).s, 200); assert.ok(log.some(x => x.startsWith('DELETE https://graph') && x.endsWith('ITEM-MER')));
  const t = await call('coord', { action: 'remove', id: ID(3) }); assert.equal(t.j.kept, true); assert.ok(!log.some(x => x.startsWith('DELETE https://graph')));
  noPreview = true; assert.equal((await opn(null, ID(1), 'file', 'preview')).j.kind, 'download'); noPreview = false;
});
