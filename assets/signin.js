// Event sign-in sheet window, shared by admin.html and coordinator.html.
// Relies on the host page's helpers: session, dbGet, dbPatch, dbDelete, escHtml, fmtDate, toast, openModal, closeModal.
// QR codes are drawn in the browser from assets/qrcode.js (no outside service is contacted).
(function () {
  const BASE = (location.origin && location.origin.indexOf('http') === 0) ? location.origin : 'https://hub.missionmississippi.org';
  let ev = null, rows = [], opts = {}, qrOn = false;

  // Like dbGet, but throws on failure so callers can tell "no rows" from "could not read".
  async function quiet(table, params) {
    const r = await fetch(SB_URL + '/rest/v1/' + table + '?' + new URLSearchParams(params), { headers: sbHeaders(session.access_token) });
    if (!r.ok) throw new Error('HTTP ' + r.status);
    return r.json();
  }
  function link(id) { return BASE + '/signin.html?e=' + encodeURIComponent(id); }
  function el(id) { return document.getElementById(id); }
  function slug(s) { return String(s || 'event').toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '').slice(0, 40) || 'event'; }
  function day(d) { return String(d || '').slice(0, 10); }

  function ensureModal() {
    if (el('modal-signin')) return;
    const d = document.createElement('div');
    d.innerHTML = `<div class="modal-overlay" id="modal-signin"><div class="modal" style="max-width:720px;">
      <div class="modal-header"><div class="modal-title" id="si-title">Sign-in sheet</div><button class="modal-close" onclick="closeModal('modal-signin')">&times;</button></div>
      <div class="modal-body">
        <div id="si-unavailable" style="display:none;margin-bottom:0.75rem;padding:0.6rem 0.8rem;border-radius:6px;background:#fdf3e3;font-size:0.85rem;line-height:1.55;"></div>
        <div id="si-meta" style="font-size:0.85rem;color:var(--muted);margin-bottom:0.75rem;"></div>
        <div style="padding:0.75rem 0.9rem;border:1px solid var(--border,#cdd7e2);border-radius:8px;margin-bottom:0.9rem;">
          <label style="display:flex;gap:0.5rem;align-items:flex-start;cursor:pointer;line-height:1.45;"><input type="checkbox" id="si-open" onchange="SignIn.setOpen(this.checked)" style="margin-top:0.2rem;"><span><strong>Sign-in is open</strong><br><span style="font-size:0.82rem;color:var(--muted);">When this is off, the link and QR code show a "not open" message. It also closes by itself two days after the event date.</span></span></label>
        </div>
        <div style="margin-bottom:0.9rem;">
          <div style="font-weight:600;font-size:0.85rem;margin-bottom:0.3rem;">Sign-in link</div>
          <div style="display:flex;gap:0.4rem;flex-wrap:wrap;">
            <input class="form-input" id="si-link" readonly style="flex:1;min-width:220px;font-size:0.82rem;" onclick="this.select()">
            <button class="btn btn-sm btn-outline" onclick="SignIn.copyLink()">Copy link</button>
            <button class="btn btn-sm btn-primary" onclick="SignIn.openPage()">Open sign-in sheet</button>
          </div>
          <div id="si-msg" style="font-size:0.8rem;color:var(--muted);margin-top:0.3rem;min-height:1.1em;"></div>
        </div>
        <div style="margin-bottom:0.9rem;">
          <button class="btn btn-sm btn-outline" id="si-qr-btn" onclick="SignIn.toggleQr()">Show QR code</button>
          <div id="si-qr-box" style="display:none;margin-top:0.7rem;">
            <div id="si-qr" style="display:inline-block;padding:0.6rem;background:#fff;border:1px solid var(--border,#cdd7e2);border-radius:8px;"></div>
            <div style="margin-top:0.5rem;"><button class="btn btn-sm btn-outline" onclick="SignIn.downloadQr()">Download QR image</button> <button class="btn btn-sm btn-outline" onclick="SignIn.printQr()">Print QR code</button></div>
          </div>
        </div>
        <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:0.5rem;margin-bottom:0.4rem;">
          <div style="font-weight:600;" id="si-count">Attendees</div>
          <div><button class="btn btn-sm btn-outline" onclick="SignIn.reload()">Refresh</button> <button class="btn btn-sm btn-primary" onclick="SignIn.download('csv')">Download list (CSV)</button> <button class="btn btn-sm btn-primary" id="si-xlsx" onclick="SignIn.download('xlsx')">Download list (Excel)</button></div>
        </div>
        <div style="overflow-x:auto;"><table class="table" style="width:100%;font-size:0.85rem;"><thead><tr><th>Name</th><th>Email</th><th>Phone</th><th>Church / Organization</th><th>OK to email</th><th>Time</th><th></th></tr></thead><tbody id="si-rows"></tbody></table></div>
      </div>
      <div class="modal-footer"><button class="btn btn-outline" onclick="closeModal('modal-signin')">Close</button></div>
    </div></div>`;
    document.body.appendChild(d.firstElementChild);
  }

  async function open(event, o) {
    ensureModal(); ev = event; opts = o || {}; rows = []; qrOn = false;
    el('si-title').textContent = 'Sign-in sheet: ' + (ev.title || 'Event');
    el('si-meta').textContent = [fmtDate(ev.event_date), ev.location].filter(Boolean).join(' | ');
    el('si-open').checked = ev.signin_open === true;
    el('si-link').value = link(ev.id); el('si-msg').textContent = '';
    el('si-qr-box').style.display = 'none'; el('si-qr-btn').textContent = 'Show QR code'; el('si-qr').innerHTML = '';
    el('si-xlsx').style.display = (window.XLSX ? '' : 'none');
    el('si-unavailable').style.display = 'none';
    openModal('modal-signin');
    await reload();
  }

  async function reload() {
    if (!ev) return;
    try {
      rows = await quiet('lm_event_attendance', { event_id: 'eq.' + ev.id, select: '*', order: 'created_at.asc' });
      el('si-unavailable').style.display = 'none';
    } catch (e) {
      rows = [];
      const u = el('si-unavailable'); u.style.display = 'block';
      u.textContent = 'The sign-in sheet is not set up in the database yet, so nothing can be collected or listed. Ask Brian to finish the setup, then open this again.';
    }
    render();
  }

  function render() {
    el('si-count').textContent = rows.length + (rows.length === 1 ? ' person' : ' people') + ' signed in';
    el('si-rows').innerHTML = rows.length ? rows.map(r => `<tr>
      <td>${escHtml(r.full_name)}</td><td>${escHtml(r.email || '')}</td><td>${escHtml(r.phone || '')}</td><td>${escHtml(r.organization || '')}</td>
      <td>${r.email_ok ? 'Yes' : ''}</td><td style="white-space:nowrap;">${escHtml(new Date(r.created_at).toLocaleString('en-US', { month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' }))}</td>
      <td><button class="btn btn-sm btn-danger" onclick="SignIn.remove('${r.id}')">Remove</button></td></tr>`).join('')
      : '<tr><td colspan="7" style="text-align:center;color:var(--muted);padding:1rem;">No one has signed in yet.</td></tr>';
  }

  async function setOpen(on) {
    try {
      await dbPatch('lm_events', ev.id, { signin_open: on }, session.access_token);
      ev.signin_open = on; toast(on ? 'Sign-in is open.' : 'Sign-in is closed.');
      if (opts.onChange) opts.onChange(ev);
    } catch (e) {
      el('si-open').checked = !on; toast('Could not change that: ' + (e.message || e), 'error');
    }
  }

  async function remove(id) {
    const r = rows.find(x => String(x.id) === String(id));
    if (!confirm('Remove ' + (r ? r.full_name : 'this person') + ' from the attendee list?')) return;
    try { await dbDelete('lm_event_attendance', id, session.access_token); toast('Removed.'); await reload(); }
    catch (e) { toast('Could not remove: ' + (e.message || e), 'error'); }
  }

  async function copyLink() {
    const t = link(ev.id), m = el('si-msg');
    try { await navigator.clipboard.writeText(t); m.textContent = 'Link copied.'; }
    catch (e) { const i = el('si-link'); i.focus(); i.select(); try { document.execCommand('copy'); m.textContent = 'Link copied.'; } catch (e2) { m.textContent = 'Select the link and copy it.'; } }
  }
  function openPage() { window.open(link(ev.id), '_blank', 'noopener'); }

  // ── QR code (drawn from qrcode-generator's module matrix)
  function matrix() {
    if (typeof qrcode !== 'function') throw new Error('QR code library did not load.');
    const q = qrcode(0, 'M'); q.addData(link(ev.id)); q.make(); return q;
  }
  function qrSvg(q, px) {
    const n = q.getModuleCount(), quiet = 4, size = n + quiet * 2; let d = '';
    for (let r = 0; r < n; r++) for (let c = 0; c < n; c++) if (q.isDark(r, c)) d += 'M' + (c + quiet) + ' ' + (r + quiet) + 'h1v1h-1z';
    return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${size} ${size}" width="${px}" height="${px}" shape-rendering="crispEdges" role="img" aria-label="QR code to sign in"><rect width="${size}" height="${size}" fill="#fff"/><path d="${d}" fill="#002557"/></svg>`;
  }
  function toggleQr() {
    const box = el('si-qr-box'), btn = el('si-qr-btn');
    qrOn = !qrOn;
    if (!qrOn) { box.style.display = 'none'; btn.textContent = 'Show QR code'; return; }
    try { el('si-qr').innerHTML = qrSvg(matrix(), 220); box.style.display = 'block'; btn.textContent = 'Hide QR code'; }
    catch (e) { qrOn = false; toast(e.message || 'Could not draw the QR code.', 'error'); }
  }
  function downloadQr() {
    try {
      const q = matrix(), n = q.getModuleCount(), quiet = 4, scale = 12, size = (n + quiet * 2) * scale;
      const c = document.createElement('canvas'); c.width = c.height = size; const x = c.getContext('2d');
      x.fillStyle = '#fff'; x.fillRect(0, 0, size, size); x.fillStyle = '#002557';
      for (let r = 0; r < n; r++) for (let k = 0; k < n; k++) if (q.isDark(r, k)) x.fillRect((k + quiet) * scale, (r + quiet) * scale, scale, scale);
      c.toBlob(b => save(b, 'signin-qr-' + slug(ev.title) + '.png'), 'image/png');
    } catch (e) { toast(e.message || 'Could not make the image.', 'error'); }
  }
  function printQr() {
    try {
      const svg = qrSvg(matrix(), 420), w = window.open('', '_blank');
      if (!w) { toast('Allow pop-ups to print the QR code, or use Download QR image.', 'error'); return; }
      w.document.write(`<!DOCTYPE html><html><head><title>Sign-in QR</title><link href="https://fonts.googleapis.com/css2?family=Barlow+Condensed:wght@800&family=Montserrat:wght@500;700&display=swap" rel="stylesheet"><style>body{font-family:Montserrat,Arial,sans-serif;text-align:center;padding:40px;color:#002557}h1{font-family:'Barlow Condensed',Arial,sans-serif;text-transform:uppercase;line-height:1;font-size:44px;margin:0 0 6px}p{margin:4px 0;color:#444;font-size:18px}.big{font-size:26px;font-weight:700;margin:22px 0 16px}</style></head><body><h1>${escHtml(ev.title || 'Event')}</h1><p>${escHtml([fmtDate(ev.event_date), ev.location].filter(Boolean).join('  |  '))}</p><div class="big">Scan to sign in</div>${svg}<p style="margin-top:18px;font-size:14px;">Mission Mississippi</p><script>window.onload=function(){setTimeout(function(){window.print()},300)}<\/script></body></html>`);
      w.document.close();
    } catch (e) { toast(e.message || 'Could not print.', 'error'); }
  }

  // ── Attendee list download
  function cell(v) { let s = v == null ? '' : String(v); if (/^[=+\-@\t\r]/.test(s)) s = "'" + s; return s; }
  function table() {
    const head = ['Name', 'Email', 'Phone', 'Church / Organization', 'OK to email', 'Signed in'];
    const body = rows.map(r => [cell(r.full_name), cell(r.email), cell(r.phone), cell(r.organization), r.email_ok ? 'Yes' : 'No',
      new Date(r.created_at).toLocaleString('en-US', { year: 'numeric', month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' })]);
    return [head].concat(body);
  }
  function save(blob, name) {
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name;
    document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 2000);
  }
  function download(kind) {
    if (!rows.length) { toast('No one has signed in yet.', 'error'); return; }
    const name = 'attendees-' + slug(ev.title) + '-' + day(ev.event_date);
    const t = table();
    if (kind === 'xlsx' && window.XLSX) {
      const ws = XLSX.utils.aoa_to_sheet(t); ws['!cols'] = [{ wch: 26 }, { wch: 30 }, { wch: 16 }, { wch: 28 }, { wch: 11 }, { wch: 22 }];
      const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'Attendees'); XLSX.writeFile(wb, name + '.xlsx');
    } else {
      const csv = '﻿' + t.map(r => r.map(v => '"' + String(v).replace(/"/g, '""') + '"').join(',')).join('\r\n');
      save(new Blob([csv], { type: 'text/csv;charset=utf-8' }), name + '.csv');
    }
  }

  window.SignIn = { quiet, open, reload, setOpen, remove, copyLink, openPage, toggleQr, downloadQr, printQr, download };
})();
