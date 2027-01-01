/* Vehicle mileage log (admin portal, super admins only).
   Relies on page globals: session, dbGet, dbPost, dbPatch, dbDelete, fetchAllRows, escHtml, fmtDate, toast, XLSX (optional). */
(function () {
  const $ = id => document.getElementById(id);
  let trips = [], events = [], editId = null, ready = false;
  const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];

  const num = v => (v === null || v === undefined || v === '') ? null : Number(v);
  const r1 = n => Math.round(n * 10) / 10;
  const fmtMi = n => (n === null || n === undefined || isNaN(n)) ? '—' : r1(n).toLocaleString('en-US', { minimumFractionDigits: 0, maximumFractionDigits: 1 });
  const today = () => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); };
  const day = d => String(d).slice(0, 10);

  function showError(msg) { const e = $('vh-error'); e.textContent = msg || ''; e.style.display = msg ? 'block' : 'none'; }

  async function load() {
    const un = $('vh-unavailable'); un.style.display = 'none';
    const res = await fetchAllRows('lm_vehicle_trips', session.access_token);
    if (!res.ok) {
      trips = [];
      un.textContent = (res.status === 404 || res.status === 400)
        ? 'The vehicle log has not been set up in the database yet. Run phase10_setup.sql in Supabase, then reload this page.'
        : 'The vehicle log could not be loaded. Please refresh and try again.';
      un.style.display = 'block';
    } else trips = res.rows.map(r => ({ ...r, miles: num(r.miles), odo_start: num(r.odo_start), odo_end: num(r.odo_end) }));
    events = await dbGet('lm_events', { select: 'id,title,event_date,location', order: 'event_date.desc', limit: 300 }, session.access_token);
    $('vh-event').innerHTML = '<option value="">Not a Hub event</option>' + events.map(e =>
      `<option value="${escHtml(e.id)}">${escHtml(fmtDate(e.event_date))}: ${escHtml(e.title)}</option>`).join('');
    fillFilters();
    fillPlaces();
    if (!ready) { ready = true; reset(); }
    render();
  }

  function fillFilters() {
    const years = [...new Set(trips.map(t => day(t.trip_date).slice(0, 4)))].sort().reverse();
    const cur = String(new Date().getFullYear()); if (!years.includes(cur)) years.unshift(cur);
    const ySel = $('vh-f-year'), prev = ySel.value;
    ySel.innerHTML = '<option value="">All years</option>' + years.map(y => `<option>${y}</option>`).join('');
    ySel.value = !ready ? cur : (prev === '' || years.includes(prev) ? prev : cur);
    const mSel = $('vh-f-month');
    if (!mSel.options.length) mSel.innerHTML = '<option value="">All months</option>' + MONTHS.map((m, i) => `<option value="${String(i + 1).padStart(2, '0')}">${m}</option>`).join('');
  }
  function fillPlaces() {
    const places = [...new Set(trips.flatMap(t => [t.from_place, t.to_place]).filter(Boolean))].sort();
    $('vh-places').innerHTML = places.map(p => `<option value="${escHtml(p)}"></option>`).join('');
  }

  function reset() {
    editId = null;
    ['vh-purpose', 'vh-from', 'vh-to', 'vh-odo-start', 'vh-odo-end', 'vh-miles', 'vh-notes'].forEach(i => { $(i).value = ''; });
    $('vh-date').value = today(); $('vh-event').value = '';
    $('vh-round').checked = false; $('vh-outside').checked = false; $('vh-use').value = 'business';
    $('vh-form-title').textContent = 'Log a trip'; $('vh-save').textContent = 'Save trip'; $('vh-cancel').style.display = 'none';
    $('vh-hint').textContent = ''; $('vh-odo-note').textContent = ''; showError('');
  }

  function eventPicked() {
    const ev = events.find(e => e.id === $('vh-event').value); if (!ev) return;
    $('vh-date').value = day(ev.event_date);
    if (!$('vh-purpose').value.trim()) $('vh-purpose').value = ev.title;
    if (!$('vh-to').value.trim() && ev.location) $('vh-to').value = ev.location;
    lastTimeHint();
  }

  // "Last time you drove this route it was N miles."
  function lastTimeHint() {
    const f = $('vh-from').value.trim().toLowerCase(), t = $('vh-to').value.trim().toLowerCase(), h = $('vh-hint');
    let html = '';
    const prior = (f && t) ? trips.filter(x => x.id !== editId && x.from_place.toLowerCase() === f && x.to_place.toLowerCase() === t)
      .sort((a, b) => day(b.trip_date).localeCompare(day(a.trip_date)))[0] : null;
    if (prior) html = 'Last time on this route: ' + fmtMi(prior.miles) + ' miles' + (prior.round_trip ? ' (round trip)' : '') + '. <a href="#" onclick="Vehicle.useHint(' + prior.miles + ',' + (prior.round_trip ? 'true' : 'false') + ');return false;">Use this</a>';
    // Only touch the DOM when the text changes, so a click on the link is not lost to a re-render.
    if (h.innerHTML !== html) h.innerHTML = html;
  }
  function useHint(m, rt) { $('vh-miles').value = m; $('vh-round').checked = !!rt; }

  function odoChanged() {
    const s = num($('vh-odo-start').value), e = num($('vh-odo-end').value), note = $('vh-odo-note');
    note.textContent = '';
    if (s !== null && e !== null && e >= s) $('vh-miles').value = r1(e - s);
    if (s !== null) {
      const d = $('vh-date').value || today();
      const prev = trips.filter(x => x.id !== editId && x.odo_end !== null && day(x.trip_date) <= d)
        .sort((a, b) => day(b.trip_date).localeCompare(day(a.trip_date)) || String(b.created_at).localeCompare(String(a.created_at)))[0];
      if (prev) {
        const gap = r1(s - prev.odo_end);
        if (gap > 0.5) note.textContent = 'The previous entry ended at ' + fmtMi(prev.odo_end) + '. That leaves ' + fmtMi(gap) + ' miles between entries that are not logged.';
        else if (gap < -0.5) note.textContent = 'This starts below where the previous entry ended (' + fmtMi(prev.odo_end) + '). Please double check the reading.';
      }
    }
  }

  async function save() {
    showError('');
    const date = $('vh-date').value, from = $('vh-from').value.trim(), to = $('vh-to').value.trim();
    const os = num($('vh-odo-start').value), oe = num($('vh-odo-end').value), miles = num($('vh-miles').value);
    const msg = !date ? 'Please enter the date.' : !from ? 'Please enter where the trip started.' : !to ? 'Please enter where it ended.'
      : (miles === null || isNaN(miles) || miles <= 0 || miles > 3000) ? 'Please enter the miles driven (more than 0, up to 3,000).'
      : ((os === null) !== (oe === null)) ? 'Enter both odometer readings, or leave both empty.'
      : (os !== null && (isNaN(os) || isNaN(oe) || os < 0 || oe < os)) ? 'The ending odometer reading cannot be lower than the starting reading.' : '';
    if (msg) { showError(msg); return; }
    if (os !== null && Math.abs(r1(oe - os) - miles) > 0.1 &&
      !confirm('The miles you entered (' + fmtMi(miles) + ') do not match the odometer readings (' + fmtMi(r1(oe - os)) + ').\n\nSave anyway?')) return;
    const evId = $('vh-event').value || null, ev = events.find(e => e.id === evId);
    const row = {
      trip_date: date, event_id: evId, event_label: ev ? ev.title : null, from_place: from, to_place: to,
      round_trip: $('vh-round').checked, odo_start: os, odo_end: oe, miles: miles, use_type: $('vh-use').value,
      outside_duty_station: $('vh-outside').checked, purpose: $('vh-purpose').value.trim() || null, notes: $('vh-notes').value.trim() || null
    };
    $('vh-save').disabled = true;
    try {
      if (editId) await dbPatch('lm_vehicle_trips', editId, row, session.access_token); else await dbPost('lm_vehicle_trips', row, session.access_token);
      toast(editId ? 'Trip updated.' : 'Trip saved.'); reset(); await load();
    } catch (e) { showError(e.message || 'Could not save the trip.'); }
    $('vh-save').disabled = false;
  }

  function edit(id) {
    const t = trips.find(x => String(x.id) === String(id)); if (!t) return;
    editId = t.id;
    $('vh-date').value = day(t.trip_date); $('vh-event').value = t.event_id || '';
    if (t.event_id && !events.some(e => e.id === t.event_id)) $('vh-event').value = '';
    $('vh-purpose').value = t.purpose || ''; $('vh-from').value = t.from_place; $('vh-to').value = t.to_place;
    $('vh-round').checked = !!t.round_trip; $('vh-outside').checked = !!t.outside_duty_station; $('vh-use').value = t.use_type;
    $('vh-odo-start').value = t.odo_start ?? ''; $('vh-odo-end').value = t.odo_end ?? ''; $('vh-miles').value = t.miles; $('vh-notes').value = t.notes || '';
    $('vh-form-title').textContent = 'Edit trip'; $('vh-save').textContent = 'Save changes'; $('vh-cancel').style.display = '';
    $('vh-hint').textContent = ''; $('vh-odo-note').textContent = ''; showError('');
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }
  async function remove(id) {
    const t = trips.find(x => String(x.id) === String(id)); if (!t) return;
    if (!confirm('Delete this trip?\n\n' + fmtDate(t.trip_date) + ': ' + t.from_place + ' to ' + t.to_place + ' (' + fmtMi(t.miles) + ' miles)')) return;
    try { await dbDelete('lm_vehicle_trips', id, session.access_token); toast('Trip deleted.'); if (editId === t.id) reset(); await load(); }
    catch (e) { toast(e.message || 'Could not delete.', 'error'); }
  }

  function filtered() {
    const y = $('vh-f-year').value, m = $('vh-f-month').value, u = $('vh-f-use').value;
    return trips.filter(t => { const d = day(t.trip_date); return (!y || d.startsWith(y)) && (!m || d.slice(5, 7) === m) && (!u || t.use_type === u); })
      .sort((a, b) => day(b.trip_date).localeCompare(day(a.trip_date)) || String(b.created_at).localeCompare(String(a.created_at)));
  }
  function totals(rows) {
    const biz = rows.filter(t => t.use_type === 'business').reduce((s, t) => s + t.miles, 0);
    const per = rows.filter(t => t.use_type === 'personal').reduce((s, t) => s + t.miles, 0);
    return { biz: r1(biz), per: r1(per), all: r1(biz + per), pct: (biz + per) > 0 ? Math.round(biz / (biz + per) * 100) : null };
  }

  function render() {
    const rows = filtered(), t = totals(rows);
    $('vh-s-all').textContent = fmtMi(t.all); $('vh-s-biz').textContent = fmtMi(t.biz); $('vh-s-per').textContent = fmtMi(t.per);
    $('vh-s-pct').textContent = t.pct === null ? '—' : t.pct + '%';
    const latest = trips.filter(x => x.odo_end !== null).sort((a, b) => day(b.trip_date).localeCompare(day(a.trip_date)) || String(b.created_at).localeCompare(String(a.created_at)))[0];
    $('vh-latest-odo').textContent = latest ? 'Latest odometer reading on file: ' + fmtMi(latest.odo_end) + ' (' + fmtDate(latest.trip_date) + ')' : '';
    const tb = $('vh-table');
    if (!rows.length) { tb.innerHTML = '<tr><td colspan="6" style="text-align:center;color:var(--muted);padding:1.5rem;">No trips found for this selection.</td></tr>'; return; }
    tb.innerHTML = rows.map(r => {
      const sub = [r.event_label, r.purpose].filter(Boolean).filter((v, i, a) => a.indexOf(v) === i).join(' | ');
      return `<tr>
        <td style="white-space:nowrap;">${escHtml(fmtDate(r.trip_date))}</td>
        <td><strong>${escHtml(r.from_place)}</strong> &rarr; <strong>${escHtml(r.to_place)}</strong>${r.round_trip ? ' <span style="font-size:0.8rem;color:var(--muted);">(round trip)</span>' : ''}
          ${sub ? '<div style="font-size:0.8rem;color:var(--muted);">' + escHtml(sub) + '</div>' : ''}
          ${r.outside_duty_station ? '<div style="font-size:0.8rem;color:var(--muted);">Outside the duty station</div>' : ''}</td>
        <td>${r.use_type === 'business' ? 'Business' : 'Personal'}</td>
        <td style="white-space:nowrap;text-align:right;">${fmtMi(r.miles)}</td>
        <td style="white-space:nowrap;font-size:0.8rem;color:var(--muted);">${r.odo_start !== null ? fmtMi(r.odo_start) + ' to ' + fmtMi(r.odo_end) : '—'}</td>
        <td style="white-space:nowrap;"><button class="btn btn-sm btn-outline" onclick="Vehicle.edit('${escHtml(r.id)}')">Edit</button> <button class="btn btn-sm btn-outline" onclick="Vehicle.remove('${escHtml(r.id)}')">Delete</button></td></tr>`;
    }).join('') + `<tr style="font-weight:700;"><td colspan="3" style="text-align:right;">Total for this view (${rows.length} trip${rows.length === 1 ? '' : 's'})</td><td style="text-align:right;">${fmtMi(t.all)}</td><td colspan="2"></td></tr>`;
  }

  // ── Export and print
  function cell(v) { let s = v == null ? '' : String(v); if (/^[=+\-@\t\r]/.test(s)) s = "'" + s; return s; }
  function tripTable(rows) {
    const head = ['Date', 'Event', 'Purpose', 'From', 'To', 'Round trip', 'Odometer start', 'Odometer end', 'Miles', 'Use', 'Outside duty station', 'Notes'];
    const body = rows.slice().sort((a, b) => day(a.trip_date).localeCompare(day(b.trip_date)) || String(a.created_at).localeCompare(String(b.created_at))).map(r => [
      day(r.trip_date), cell(r.event_label), cell(r.purpose), cell(r.from_place), cell(r.to_place), r.round_trip ? 'Yes' : 'No',
      r.odo_start === null ? '' : r.odo_start, r.odo_end === null ? '' : r.odo_end, r.miles, r.use_type === 'business' ? 'Business' : 'Personal',
      r.outside_duty_station ? 'Yes' : 'No', cell(r.notes)]);
    return [head].concat(body);
  }
  function monthlyTable(rows) {
    const by = {};
    rows.forEach(r => { const k = day(r.trip_date).slice(0, 7); (by[k] = by[k] || []).push(r); });
    const out = [['Month', 'Trips', 'Business miles', 'Personal miles', 'Total miles', 'Business share']];
    Object.keys(by).sort().forEach(k => {
      const t = totals(by[k]); out.push([MONTHS[Number(k.slice(5)) - 1] + ' ' + k.slice(0, 4), by[k].length, t.biz, t.per, t.all, t.pct === null ? '' : t.pct + '%']);
    });
    const t = totals(rows); out.push(['Total', rows.length, t.biz, t.per, t.all, t.pct === null ? '' : t.pct + '%']);
    return out;
  }
  function scopeName() {
    const y = $('vh-f-year').value, m = $('vh-f-month').value;
    return (y || 'all-years') + (m ? '-' + m : '');
  }
  function save2(blob, name) {
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name;
    document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 2000);
  }
  function download(kind) {
    const rows = filtered(); if (!rows.length) { toast('There are no trips to download for this selection.', 'error'); return; }
    const name = 'MM_VehicleLog_' + scopeName(), t = tripTable(rows);
    if (kind === 'xlsx' && window.XLSX) {
      const ws = XLSX.utils.aoa_to_sheet(t); ws['!cols'] = [{ wch: 11 }, { wch: 30 }, { wch: 30 }, { wch: 22 }, { wch: 22 }, { wch: 10 }, { wch: 14 }, { wch: 14 }, { wch: 8 }, { wch: 10 }, { wch: 12 }, { wch: 34 }];
      const ws2 = XLSX.utils.aoa_to_sheet(monthlyTable(rows)); ws2['!cols'] = [{ wch: 18 }, { wch: 8 }, { wch: 15 }, { wch: 15 }, { wch: 12 }, { wch: 14 }];
      const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'Trips'); XLSX.utils.book_append_sheet(wb, ws2, 'Monthly summary'); XLSX.writeFile(wb, name + '.xlsx');
    } else {
      const csv = '﻿' + t.map(r => r.map(v => '"' + String(v).replace(/"/g, '""') + '"').join(',')).join('\r\n');
      save2(new Blob([csv], { type: 'text/csv;charset=utf-8' }), name + '.csv');
    }
  }
  function print() {
    const rows = filtered(); if (!rows.length) { toast('There are no trips to print for this selection.', 'error'); return; }
    const y = $('vh-f-year').value, m = $('vh-f-month').value, u = $('vh-f-use').value;
    const period = (m ? MONTHS[Number(m) - 1] + ' ' : '') + (y || 'All years') + (u ? ' (' + (u === 'business' ? 'business' : 'personal') + ' trips only)' : '');
    const t = totals(rows), asc = rows.slice().reverse();
    const body = asc.map(r => `<tr><td>${escHtml(fmtDate(r.trip_date))}</td><td>${escHtml(r.from_place)} to ${escHtml(r.to_place)}${r.round_trip ? ' (round trip)' : ''}</td>
      <td>${escHtml([r.event_label, r.purpose].filter(Boolean).filter((v, i, a) => a.indexOf(v) === i).join(' | '))}</td>
      <td>${r.use_type === 'business' ? 'Business' : 'Personal'}</td><td style="text-align:right">${fmtMi(r.miles)}</td>
      <td>${r.odo_start !== null ? fmtMi(r.odo_start) + ' to ' + fmtMi(r.odo_end) : ''}</td></tr>`).join('');
    const w = window.open('', '_blank');
    if (!w) { toast('Your browser blocked the print window. Allow pop-ups for this site and try again.', 'error'); return; }
    w.document.write(`<!doctype html><html><head><meta charset="utf-8"><title>Mission Mississippi vehicle log, ${escHtml(period)}</title>
      <style>body{font-family:Montserrat,Arial,sans-serif;font-size:12px;color:#111;margin:24px}h1{font-size:18px;margin:0 0 4px}p{margin:2px 0 10px}
      table{border-collapse:collapse;width:100%}th,td{border:1px solid #999;padding:5px 7px;text-align:left;vertical-align:top}th{background:#eee}tfoot td{font-weight:bold}
      .sig{margin-top:28px}</style></head><body>
      <h1>Mission Mississippi: President's vehicle mileage log</h1><p>${escHtml(period)}. Business ${fmtMi(t.biz)} miles, personal ${fmtMi(t.per)} miles, total ${fmtMi(t.all)} miles${t.pct === null ? '' : ' (' + t.pct + '% business)'}.</p>
      <table><thead><tr><th>Date</th><th>Trip</th><th>Event or purpose</th><th>Use</th><th>Miles</th><th>Odometer</th></tr></thead><tbody>${body}</tbody>
      <tfoot><tr><td colspan="4" style="text-align:right">Total (${rows.length} trips)</td><td style="text-align:right">${fmtMi(t.all)}</td><td></td></tr></tfoot></table>
      <p class="sig">Reviewed by: ______________________________ &nbsp;&nbsp; Date: ______________</p></body></html>`);
    w.document.close(); w.focus(); setTimeout(() => w.print(), 300);
  }

  window.Vehicle = { load, reset, save, edit, remove, render, eventPicked, odoChanged, lastTimeHint, useHint, download, print };
})();
