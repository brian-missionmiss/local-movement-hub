// Hub files: upload, preview, download and delete. Files are stored in SharePoint through /api/files.
// Used by the admin, coordinator and board pages. Each page calls HubFiles.init once after sign-in.
(function () {
  'use strict';
  var TYPES = ['pdf', 'doc', 'docx', 'xls', 'xlsx', 'ppt', 'pptx', 'txt', 'csv', 'png', 'jpg', 'jpeg', 'gif', 'webp', 'mp3', 'mp4'];
  var ACCEPT = TYPES.map(function (t) { return '.' + t; }).join(',');
  var MAX = 100 * 1024 * 1024, CHUNK = 30 * 320 * 1024;       // SharePoint wants pieces in multiples of 320 KB
  var CATS = ['Playbook', 'Startup Guide', 'Templates', 'Training', 'Logo', 'Flyer', 'Social Media', 'Brand Colors', 'Meeting Notes', 'Other'];
  var WHO = { public: 'Everyone (public)', coordinator: 'All coordinators', movement: 'One movement', admin: 'Admins only' };
  var BADGE = { public: 'badge-green', coordinator: 'badge-blue', movement: 'badge-navy', admin: 'badge-coral' };
  var o = null, rows = [], editing = null, filter = 'all', conn = null;

  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
  function size(b) { b = Number(b); if (!b) return ''; return b < 1048576 ? Math.max(1, Math.round(b / 1024)) + ' KB' : (b / 1048576).toFixed(1) + ' MB'; }
  function el(id) { return document.getElementById(id); }
  function ext(n) { return (String(n).split('.').pop() || '').toLowerCase(); }

  async function api(body) {
    var h = { 'Content-Type': 'application/json' }, t = o && o.token();
    if (t) h.Authorization = 'Bearer ' + t;
    var r = await fetch('/api/files', { method: 'POST', headers: h, body: JSON.stringify(body) });
    var j = await r.json().catch(function () { return {}; });
    if (!r.ok) throw new Error(j.error || 'File storage did not answer. Please try again.');
    return j;
  }
  async function db(method, path, body, prefer) {
    var h = { apikey: o.sbKey, Authorization: 'Bearer ' + o.token(), 'Content-Type': 'application/json' };
    if (prefer) h.Prefer = prefer;
    var r = await fetch(o.sbUrl + '/rest/v1/' + path, { method: method, headers: h, body: body ? JSON.stringify(body) : undefined });
    var t = await r.text(), j = null; try { j = t ? JSON.parse(t) : null; } catch (e) { /* not json */ }
    if (!r.ok) throw new Error((j && j.message) || 'The Hub could not save that. Please try again.');
    return j;
  }
  async function connected() {
    if (conn === null) { try { conn = (await api({ action: 'status' })).connected === true; } catch (e) { return false; } }
    return conn;
  }

  function check(file) {
    if (!file) return 'Choose a file.';
    if (TYPES.indexOf(ext(file.name)) < 0) return 'That kind of file is not allowed. Use a PDF, Office file, picture, text, audio or video file.';
    if (!file.size) return 'That file is empty.';
    if (file.size > MAX) return 'That file is ' + size(file.size) + '. The limit is 100 MB.';
    return '';
  }
  // Sends the file straight from the browser to SharePoint, in pieces. Returns what the Hub needs to remember.
  async function upload(file, audience, movementId, onProgress) {
    var bad = check(file); if (bad) throw new Error(bad);
    var s = await api({ action: 'start', audience: audience, movement_id: movementId || null, name: file.name, size: file.size });
    var at = 0, item = null;
    while (at < file.size) {
      var end = Math.min(at + CHUNK, file.size), r = null;
      for (var tries = 0; tries < 3 && !(r && r.ok); tries++) {
        if (tries) await new Promise(function (ok) { setTimeout(ok, 1500 * tries); });
        try { r = await fetch(s.uploadUrl, { method: 'PUT', headers: { 'Content-Range': 'bytes ' + at + '-' + (end - 1) + '/' + file.size }, body: file.slice(at, end) }); } catch (e) { r = null; }
        if (r && r.status >= 400 && r.status < 500 && r.status !== 429) break;
      }
      if (!r || !r.ok) { fetch(s.uploadUrl, { method: 'DELETE' }).catch(function () {}); throw new Error('The upload did not finish. Check your connection and try again.'); }
      at = end; if (onProgress) onProgress(Math.round(at / file.size * 100));
      if (at >= file.size) item = await r.json().catch(function () { return null; });
    }
    if (!item || !item.id) throw new Error('SharePoint did not confirm the upload. Please try again.');
    return { item_id: item.id, file_name: item.name || s.name, file_size: file.size };
  }

  // ── preview and download
  function viewer() {
    var m = el('hf-view'); if (m) return m;
    document.body.insertAdjacentHTML('beforeend',
      '<div class="modal-overlay" id="hf-view"><div class="modal hf-view" role="dialog" aria-modal="true" aria-labelledby="hf-view-t">' +
      '<div class="modal-header"><div class="modal-title" id="hf-view-t"></div><button class="modal-close" type="button" aria-label="Close" data-x>&times;</button></div>' +
      '<div class="hf-frame" id="hf-frame"></div>' +
      '<div class="modal-footer"><a class="btn btn-outline" id="hf-tab" target="_blank" rel="noopener">Open in a new tab</a><button class="btn btn-primary" type="button" id="hf-dl">Download</button></div></div></div>');
    m = el('hf-view');
    m.addEventListener('click', function (e) { if (e.target === m || e.target.hasAttribute('data-x')) shut(); });
    document.addEventListener('keydown', function (e) { if (e.key === 'Escape' && m.classList.contains('open')) shut(); });
    return m;
  }
  var back = null;
  function shut() { el('hf-view').classList.remove('open'); el('hf-frame').innerHTML = ''; if (back) { back.focus(); back = null; } }
  async function preview(src, id, title) {
    var m = viewer(); back = document.activeElement;
    el('hf-view-t').textContent = title || 'Preview'; el('hf-frame').innerHTML = '<p>Opening...</p>'; el('hf-tab').style.display = 'none';
    el('hf-dl').onclick = function () { download(src, id); };
    m.classList.add('open'); m.querySelector('[data-x]').focus();
    try {
      var j = await api({ action: 'open', src: src, id: id, mode: 'preview' });
      if (!m.classList.contains('open')) return;
      if (j.kind !== 'preview') { el('hf-frame').innerHTML = '<p>This file has no preview. Use Download to open it.</p>'; return; }
      var f = document.createElement('iframe'); f.src = j.url; f.title = title || 'File preview'; f.setAttribute('allowfullscreen', '');
      el('hf-frame').innerHTML = ''; el('hf-frame').appendChild(f);
      el('hf-tab').href = j.url; el('hf-tab').style.display = '';
    } catch (e) { el('hf-frame').innerHTML = '<p>' + esc(e.message) + '</p>'; }
  }
  async function download(src, id) {
    try {
      var j = await api({ action: 'open', src: src, id: id, mode: 'download' });
      var a = document.createElement('a'); a.href = j.url; a.rel = 'noopener'; a.download = j.name || ''; document.body.appendChild(a); a.click(); a.remove();
    } catch (e) { o.toast(e.message, 'error'); }
  }
  function remove(src, id) { return api({ action: 'remove', src: src, id: id }); }

  // ── the Files screen (admin and coordinator)
  function mine(r) { return o.admin || (r.audience === 'movement' && r.created_by === o.userId); }
  function mvName(id) { var m = o.movements().find(function (x) { return x.id === id; }); return m ? (m.county_name || m.city) : 'Movement'; }
  function rowHtml(r) {
    var who = r.audience === 'movement' ? mvName(r.movement_id) : WHO[r.audience];
    var meta = [r.category === 'Other' ? '' : r.category, ext(r.file_name).toUpperCase(), size(r.file_size), o.fmtDate(r.created_at)].filter(Boolean).map(esc).join(' &middot; ');
    return '<div class="hf-row"><div class="hf-main"><div class="hf-title">' + esc(r.title) + ' <span class="badge ' + BADGE[r.audience] + '">' + esc(who) + '</span></div><div class="hf-meta">' + meta + '</div></div><div class="hf-acts">' +
      '<button class="btn btn-sm btn-outline" type="button" data-a="preview" data-id="' + r.id + '">Preview</button>' +
      '<button class="btn btn-sm btn-outline" type="button" data-a="download" data-id="' + r.id + '">Download</button>' +
      (o.admin ? '<button class="btn btn-sm btn-outline" type="button" data-a="edit" data-id="' + r.id + '">Edit</button>' : '') +
      (mine(r) ? '<button class="btn btn-sm btn-danger" type="button" data-a="delete" data-id="' + r.id + '">Delete</button>' : '') + '</div></div>';
  }
  function visible() {
    var q = (el('hf-q') ? el('hf-q').value : '').trim().toLowerCase();
    return rows.filter(function (r) {
      if (!o.admin && r.audience === 'movement' && r.movement_id !== o.movementId()) return false;
      if (!o.admin && r.audience === 'admin') return false;
      if (filter !== 'all' && r.audience !== filter) return false;
      return !q || (r.title + ' ' + r.category + ' ' + r.file_name).toLowerCase().indexOf(q) >= 0;
    });
  }
  function draw() {
    var v = visible();
    el('hf-list').innerHTML = v.length ? v.map(rowHtml).join('') : '<div class="empty-state"><div class="empty-state-text">' + (rows.length ? 'No files match.' : 'No files yet.') + '</div></div>';
    [].forEach.call(document.querySelectorAll('#hf-filters .filter-btn'), function (b) { var on = b.dataset.f === filter; b.classList.toggle('active', on); b.setAttribute('aria-pressed', on); });
  }
  async function load() {
    var box = el(o.mount); if (!box) return;
    if (!el('hf-list')) {
      var fs = o.admin ? [['all', 'All'], ['public', 'Public'], ['coordinator', 'Coordinators'], ['movement', 'Movements'], ['admin', 'Admins only']] : [['all', 'All'], ['movement', 'My movement'], ['coordinator', 'For coordinators'], ['public', 'Public']];
      box.innerHTML = '<div id="hf-note"></div><div class="hf-bar"><div id="hf-filters" class="hf-filters">' + fs.map(function (f) { return '<button class="filter-btn" type="button" data-f="' + f[0] + '">' + f[1] + '</button>'; }).join('') +
        '</div><input class="form-input hf-q" id="hf-q" type="search" placeholder="Find a file" aria-label="Find a file"></div><div id="hf-list"><div class="empty-state"><div class="empty-state-text">Loading...</div></div></div>';
      el('hf-filters').addEventListener('click', function (e) { var b = e.target.closest('[data-f]'); if (b) { filter = b.dataset.f; draw(); } });
      el('hf-q').addEventListener('input', draw);
      el('hf-list').addEventListener('click', act);
    }
    connected().then(function (ok) {
      el('hf-note').innerHTML = ok ? '' : '<div class="hf-off" role="status">File storage is not connected to SharePoint yet. You can look around, but files cannot be added or opened.</div>';
      var b = el('hf-add'); if (b) b.disabled = !ok;
    });
    try { rows = await db('GET', 'lm_files?select=*&order=created_at.desc&limit=1000') || []; draw(); }
    catch (e) { el('hf-list').innerHTML = '<div class="empty-state"><div class="empty-state-text">Files could not be loaded. Please refresh the page.</div></div>'; }
  }
  async function act(e) {
    var b = e.target.closest('[data-a]'); if (!b) return;
    var r = rows.find(function (x) { return x.id === b.dataset.id; }); if (!r) return;
    if (b.dataset.a === 'preview') return preview('file', r.id, r.title);
    if (b.dataset.a === 'download') return download('file', r.id);
    if (b.dataset.a === 'edit') return form(r);
    if (!confirm('Delete "' + r.title + '"? It leaves the Hub for everyone, and the file goes to the SharePoint recycle bin.')) return;
    b.disabled = true;
    try { var x = await remove('file', r.id); o.toast(x.kept ? 'Removed from the Hub. The file is still in SharePoint.' : 'Deleted.'); load(); } catch (er) { b.disabled = false; o.toast(er.message, 'error'); }
  }

  // ── add and edit
  function form(r) {
    editing = r || null;
    if (!el('hf-form')) {
      document.body.insertAdjacentHTML('beforeend',
        '<div class="modal-overlay" id="hf-form"><div class="modal" role="dialog" aria-modal="true" aria-labelledby="hf-form-t"><div class="modal-header"><div class="modal-title" id="hf-form-t"></div><button class="modal-close" type="button" aria-label="Close" data-x>&times;</button></div>' +
        '<div class="modal-body"><div class="form-group" id="hf-file-row"><label class="form-label" for="hf-file">File</label><input class="form-input" id="hf-file" type="file" accept="' + ACCEPT + '"><div class="form-hint">PDF, Word, Excel, PowerPoint, pictures, text, audio or video, up to 100 MB.</div></div>' +
        '<div class="form-group"><label class="form-label" for="hf-title">Title</label><input class="form-input" id="hf-title" type="text" maxlength="200"></div>' +
        '<div class="form-group"><label class="form-label" for="hf-cat">Category</label><select class="form-select" id="hf-cat">' + CATS.map(function (c) { return '<option>' + c + '</option>'; }).join('') + '</select></div>' +
        '<div class="form-group" id="hf-who-row"><label class="form-label" for="hf-who">Who can see it</label><select class="form-select" id="hf-who"><option value="">Choose...</option>' + Object.keys(WHO).map(function (k) { return '<option value="' + k + '">' + WHO[k] + '</option>'; }).join('') + '</select><div class="form-hint" id="hf-who-hint"></div></div>' +
        '<div class="form-group" id="hf-mv-row"><label class="form-label" for="hf-mv">Movement</label><select class="form-select" id="hf-mv"></select></div>' +
        '<div class="hf-prog" id="hf-prog" role="status" aria-live="polite"></div><div class="form-error" id="hf-err" role="alert"></div></div>' +
        '<div class="modal-footer"><button class="btn btn-outline" type="button" data-x>Cancel</button><button class="btn btn-primary" type="button" id="hf-save"></button></div></div></div>');
      el('hf-form').addEventListener('click', function (e) { if (e.target.hasAttribute('data-x') && !el('hf-save').disabled) el('hf-form').classList.remove('open'); });
      el('hf-file').addEventListener('change', function () { var f = this.files[0]; if (f && !el('hf-title').value.trim()) el('hf-title').value = f.name.replace(/\.[^.]+$/, '').replace(/[_]+/g, ' ').slice(0, 200); });
      el('hf-who').addEventListener('change', who);
      el('hf-save').addEventListener('click', save);
    }
    el('hf-form-t').textContent = r ? 'Edit file details' : 'Upload a file';
    el('hf-save').textContent = r ? 'Save changes' : 'Upload'; el('hf-save').disabled = false;
    el('hf-file').value = ''; el('hf-prog').textContent = ''; err('');
    el('hf-title').value = r ? r.title : ''; el('hf-cat').value = r && CATS.indexOf(r.category) >= 0 ? r.category : 'Other';
    el('hf-file-row').style.display = r ? 'none' : '';
    el('hf-who-row').style.display = !r && o.admin ? '' : 'none'; el('hf-who').value = '';
    el('hf-mv').innerHTML = o.movements().map(function (m) { return '<option value="' + m.id + '">' + esc(m.county_name || m.city) + '</option>'; }).join('');
    who(); el('hf-form').classList.add('open'); el(r ? 'hf-title' : 'hf-file').focus();
  }
  function who() {
    var w = el('hf-who').value;
    el('hf-mv-row').style.display = !editing && o.admin && w === 'movement' ? '' : 'none';
    el('hf-who-hint').textContent = { public: 'Anyone on the internet can open it from the public Hub page.', coordinator: 'Every signed-in coordinator, plus admins.', movement: 'The coordinator of that movement, plus admins.', admin: 'Headquarters admins only.' }[w] || '';
  }
  function err(t) { el('hf-err').textContent = t || ''; el('hf-err').style.display = t ? 'block' : 'none'; }
  async function save() {
    var title = el('hf-title').value.trim(), cat = el('hf-cat').value, f = el('hf-file').files[0], btn = el('hf-save'); err('');
    if (!editing && check(f)) return err(check(f));
    if (!title) return err('Give the file a title.');
    var aud = o.admin ? el('hf-who').value : 'movement', mv = aud !== 'movement' ? null : (o.admin ? el('hf-mv').value : o.movementId());
    if (!editing && !aud) return err('Choose who can see this file.');
    if (!editing && aud === 'movement' && !mv) return err('Choose a movement.');
    btn.disabled = true;
    try {
      if (editing) await db('PATCH', 'lm_files?id=eq.' + editing.id, { title: title, category: cat }, 'return=minimal');
      else {
        el('hf-prog').textContent = 'Uploading...';
        var up = await upload(f, aud, mv, function (p) { el('hf-prog').textContent = 'Uploading... ' + p + '%'; });
        await db('POST', 'lm_files', Object.assign({ title: title, category: cat, audience: aud, movement_id: mv }, up), 'return=minimal');
      }
      el('hf-form').classList.remove('open'); o.toast(editing ? 'Changes saved.' : 'File uploaded.'); load();
    } catch (e) { err(e.message); } finally { btn.disabled = false; el('hf-prog').textContent = ''; }
  }

  // opts: token(), sbUrl, sbKey, toast, fmtDate, mount, admin, userId, movements(), movementId()
  window.HubFiles = { init: function (opts) { o = opts; }, load: load, add: function () { form(null); }, upload: upload, preview: preview, download: download, remove: remove, connected: connected, check: check, size: size };
})();
