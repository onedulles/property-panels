/* Property Work Orders - Excel side panel.
   Reads and writes the open workbook only (WO Master, WO Assignments, WO Updates,
   Vendor Directory, Tenant Names). Holds no property data of its own, so the same
   files work for each property's own workbook and the properties never mix. */
'use strict';

/* ---------- fixed lists (same as the workbook dropdowns) ---------- */
const PHASES = ['Receive', 'Approve', 'Work', 'Bill & close'];
const STAGES = PHASES.concat(['Closed']);
const PHASE_DATE = {'Receive': 'Received date', 'Approve': 'Approved date', 'Work': 'Work done date', 'Bill & close': 'Billed date'};
const PHASE_COLOR = {'Receive': '#0093AD', 'Approve': '#F1B434', 'Work': '#007C58', 'Bill & close': '#8E1000'};
const PHASE_ICON = {'Receive': '📥', 'Approve': '✍️', 'Work': '🛠️', 'Bill & close': '💲'};
const STATUSES = ['Active', 'Pending Approval', 'Waiting on Vendor', 'On Hold', 'Completed', 'Cancelled'];
const STATUS_COLOR = {'Active': '#007C58', 'Pending Approval': '#F1B434', 'Waiting on Vendor': '#0093AD', 'On Hold': '#8E1000', 'Completed': '#40AEC2', 'Cancelled': '#AA4C40'};
const REASONS = ['Need proposal', 'Need contract', 'Need amendment', 'Waiting for signature – vendor', 'Waiting for signature – management', 'Needs review / sign-off', 'Vendor to respond', 'Proposal received', 'Quote received', 'COI missing or expired', 'Rejected - correct and resubmit', 'Disputed', 'Waiting on tenant', 'Scheduled', 'Done - file the report', 'Other'];
const NEXT_STEPS = ['Get proposal / quote', 'Log the proposal amount', 'Review and approve', 'Draft amendment / contract', 'Send for signature', 'Schedule the work', 'Confirm work is done', 'File the service report', 'Code GL and upload to Nexus', 'Confirm paid', 'Close out', 'Other'];
const LOCATIONS = ['Exterior / property', 'Common area', 'Tenant space'];
const WO_TYPES = ['REP - Repair', 'SVC - Service call', 'JOB - One-time job', 'PM - Recurring PM', 'PRJ - Project', 'INS - Inspection / required testing', 'TRQ - Tenant request / notice', 'EVT - Tenant event', 'SGN - Tenant signage', 'COR - Correspondence / email request', 'ADM - Vendor contract / renewal', 'COI - Vendor COI / W-9', 'INV - Vendor invoice', 'UTL - Utility / submeter billback', 'CAM - CAM reconciliation', 'LSE - Lease admin (TBAF, deposit, sales report)', 'RNT - Rent / receivable', 'ACC - Month-end close'];
const WO_PREFIX = {REP: 'RP-REP', SVC: 'RP-SVC', JOB: 'RP-JOB', PM: 'RP-PM', PRJ: 'RP-PRJ', INS: 'IC-INS', TRQ: 'TR-TRQ', EVT: 'TR-EVT', SGN: 'TR-SGN', COR: 'TR-COR', ADM: 'VC-ADM-CON', COI: 'VC-COI', INV: 'VI-INV', UTL: 'TB-UTL', CAM: 'TB-CAM', LSE: 'TL-LSE', RNT: 'TL-RNT', ACC: 'ME-ACC'};
const FROM_KINDS = ['Tenant', 'Vendor', 'Shelley', 'Tyiis', 'Owner / asset manager', 'Other'];
const FOLLOW = [['0', 'Same day (Priority)'], ['1', 'Tomorrow'], ['2', 'In 2 days'], ['3', 'In 3 days (max)']];
const DEFAULT_PEOPLE = ['Yvette', 'Shelley', 'Tyiis', 'Vendor', 'Tenant'];
const NEW_DAYS = 2; /* a work order counts as NEW when its Received date is today or yesterday */

/* ---------- sheet layout ---------- */
const MASTER = {sheet: 'WO Master', range: 'C9:AO130', first: 'C', last: 'AO', headRow: 9};
const ASSIGN = {sheet: 'WO Assignments', range: 'C6:M592', first: 'C', last: 'M', headRow: 6};
const UPDATES = {sheet: 'WO Updates', range: 'C6:H297', first: 'C', last: 'H', headRow: 6};

/* ---------- state ---------- */
const S = {page: 'home', prop: '', people: DEFAULT_PEOPLE.slice(), me: '', master: null, asg: [], upd: [], vendors: [], buildings: [], tenants: [],
  sel: '', form: null, queueWho: '', showLater: false, hubStatus: 'Open', hubQuick: '', hubFind: '', openCard: ''};

/* ---------- helpers ---------- */
const $ = id => document.getElementById(id);
const esc = s => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const colN = L => L.split('').reduce((n, c) => n * 26 + (c.charCodeAt(0) - 64), 0);
const colL = n => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
const today = () => { const d = new Date(); return Math.floor(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) / 86400000) + 25569; };
const isoToSerial = iso => { if (!iso) { return ''; } const p = iso.split('-').map(Number); return Math.floor(Date.UTC(p[0], p[1] - 1, p[2]) / 86400000) + 25569; };
const serialToIso = s => { if (typeof s !== 'number' || !s) { return ''; } return new Date(Math.round((s - 25569) * 86400000)).toISOString().slice(0, 10); };
const fmt = s => { if (typeof s !== 'number' || !s) { return ''; } const d = new Date(Math.round((s - 25569) * 86400000)); return String(d.getUTCMonth() + 1).padStart(2, '0') + '/' + String(d.getUTCDate()).padStart(2, '0') + '/' + String(d.getUTCFullYear()).slice(2); };
const isClosed = st => st === 'Completed' || st === 'Cancelled';
const opts = (list, cur, blank) => (blank ? '<option value="">—</option>' : '') + list.map(o => `<option value="${esc(o)}"${o === cur ? ' selected' : ''}>${esc(o)}</option>`).join('');
const chip = st => st ? `<span class="chip" style="background:${STATUS_COLOR[st] || '#80C9D6'}">${esc(st)}</span>` : '';
const dot = c => `<span class="dot" style="background:${c}"></span>`;

function toast(msg, err) {
  const t = $('toast');
  t.textContent = msg; t.className = err ? 'err' : ''; t.style.display = 'block';
  clearTimeout(toast.h); toast.h = setTimeout(() => { t.style.display = 'none'; }, err ? 7000 : 3500);
}

/* ---------- master row accessors ---------- */
const H = name => S.master.head.indexOf(name);
const mv = (w, name) => { const k = H(name); return k < 0 ? '' : w.v[k]; };
const mt = (w, name) => { const k = H(name); return k < 0 ? '' : String(w.t[k] ?? ''); };
const mcol = name => colL(colN(MASTER.first) + H(name));
const isNew = w => { const r = mv(w, 'Received date'); return typeof r === 'number' && r >= today() - (NEW_DAYS - 1); };
const isLate = w => { const d = mv(w, 'Due'); return !isClosed(mt(w, 'Status')) && typeof d === 'number' && d > 0 && d < today(); };
const isFollow = w => { const f = mt(w, 'Follow-up'); return !isClosed(mt(w, 'Status')) && (f.includes('Overdue') || f.includes('Due today')); };
const isStale = w => { const d = mv(w, 'Days since update'); return typeof d === 'number' && d > 30; };
const findWo = id => S.master.rows.find(w => mt(w, 'WO No.') === id);
const openRows = () => S.master.rows.filter(w => !isClosed(mt(w, 'Status')));
const newRows = () => S.master.rows.filter(isNew).sort((a, b) => (mv(b, 'Received date') - mv(a, 'Received date')) || (b.row - a.row));

function nextWoNo(type) {
  const p = WO_PREFIX[(type || '').split(' - ')[0]];
  if (!p) { return ''; }
  const ids = S.master.rows.map(w => mt(w, 'WO No.'));
  let n = ids.filter(x => x.startsWith(p + '-')).length + 1;
  let id = p + '-' + String(n).padStart(3, '0');
  while (ids.includes(id)) { n += 1; id = p + '-' + String(n).padStart(3, '0'); }
  return id;
}

/* ---------- read the workbook ---------- */
async function load() {
  await Excel.run(async ctx => {
    const ws = ctx.workbook.worksheets;
    ws.load('items/name');
    await ctx.sync();
    const names = ws.items.map(s => s.name);
    const need = [MASTER.sheet, ASSIGN.sheet, UPDATES.sheet].filter(n => !names.includes(n));
    if (need.length > 0) { throw new Error('This workbook is missing the tab(s): ' + need.join(', ') + '. Open a property workbook.'); }
    S.prop = names.includes('One Dulles Corridor') ? 'One Dulles Corridor' : (names.some(n => /mclean/i.test(n)) ? 'McLean Square' : 'Property');
    const m = ws.getItem(MASTER.sheet).getRange(MASTER.range); m.load('values,text');
    const a = ws.getItem(ASSIGN.sheet).getRange(ASSIGN.range); a.load('values,text');
    const u = ws.getItem(UPDATES.sheet).getRange(UPDATES.range); u.load('values,text');
    let vd = null;
    if (names.includes('Vendor Directory')) { vd = ws.getItem('Vendor Directory').getRange('D9:D60'); vd.load('values'); }
    let tn = null;
    if (names.includes('Tenant Names')) { tn = ws.getItem('Tenant Names').getRange('C5:F40'); tn.load('values'); }
    await ctx.sync();

    S.master = {head: m.values[0].map(String), rows: [], blank: 0};
    m.values.forEach((r, i) => {
      if (i === 0) { return; }
      if (String(r[0]) === '') { if (!S.master.blank) { S.master.blank = MASTER.headRow + i; } return; }
      S.master.rows.push({row: MASTER.headRow + i, v: r, t: m.text[i]});
    });
    S.asg = []; S.asgBlank = 0;
    a.values.forEach((r, i) => {
      if (i === 0) { return; }
      if (String(r[0]) === '') { if (!S.asgBlank) { S.asgBlank = ASSIGN.headRow + i; } return; }
      const t = a.text[i];
      S.asg.push({row: ASSIGN.headRow + i, wo: String(r[0]), desc: String(r[1]), status: String(r[2]), stage: String(r[3]), due: r[4], dueT: t[4], phase: String(r[5]), person: String(r[6]), role: String(r[7]), action: String(r[8]), done: String(r[9]), doneT: t[10]});
    });
    S.upd = []; S.updBlank = 0;
    u.values.forEach((r, i) => {
      if (i === 0) { return; }
      if (String(r[0]) === '' && String(r[1]) === '') { if (!S.updBlank) { S.updBlank = UPDATES.headRow + i; } return; }
      S.upd.push({row: UPDATES.headRow + i, date: r[0], dateT: u.text[i][0], wo: String(r[1]), phase: String(r[3]), by: String(r[4]), text: String(r[5])});
    });
    const fromMaster = k => Array.from(new Set(S.master.rows.map(w => mt(w, k)).filter(x => x !== '')));
    S.vendors = Array.from(new Set((vd ? vd.values.map(r => String(r[0])).filter(x => x !== '') : []).concat(fromMaster('Vendor')))).sort();
    S.buildings = fromMaster('Building / suite').sort();
    S.tenants = tn ? tn.values.filter(r => String(r[0]) !== '').map(r => ({name: String(r[0]), suite: String(r[2]), contacts: String(r[3]).split(' | ').map(x => x.trim()).filter(x => x !== '')})) : [];

    try {
      const dv = ws.getItem(ASSIGN.sheet).getRange('I7').dataValidation; dv.load('rule');
      await ctx.sync();
      const src = dv.rule && dv.rule.list ? String(dv.rule.list.source || '') : '';
      if (src !== '' && !src.startsWith('=')) { S.people = src.split(',').map(x => x.trim()).filter(x => x !== ''); }
    } catch (e) { /* keep default people */ }
  });
}

/* copy row formulas down from the row above when a new row is used */
async function fillFormulas(ctx, sh, c1, c2, r) {
  const prev = sh.getRange(`${c1}${r - 1}:${c2}${r - 1}`); prev.load('formulas');
  const cur = sh.getRange(`${c1}${r}:${c2}${r}`); cur.load('formulas');
  await ctx.sync();
  const n1 = colN(c1);
  prev.formulas[0].forEach((f, k) => {
    const c = cur.formulas[0][k];
    const has = typeof c === 'string' && c.startsWith('=');
    if (typeof f === 'string' && f.startsWith('=') && !has) {
      const L = colL(n1 + k);
      sh.getRange(L + r).copyFrom(L + (r - 1), Excel.RangeCopyType.formulas);
    }
  });
}
function put(sh, addr, val, isDate) {
  const r = sh.getRange(addr);
  r.values = [[val]];
  if (isDate) { r.numberFormat = [['mm/dd/yyyy']]; }
}

/* ---------- write actions ---------- */
async function saveNewWo(f) {
  await load();
  const id = nextWoNo(f.type);
  if (!id) { throw new Error('Pick a Type first.'); }
  if (!S.master.blank) { throw new Error('WO Master is full (rows 10–130). Add rows to the table first.'); }
  if (!S.asgBlank) { throw new Error('WO Assignments is full.'); }
  await Excel.run(async ctx => {
    const ws = ctx.workbook.worksheets;
    const sh = ws.getItem(MASTER.sheet); const r = S.master.blank;
    await fillFormulas(ctx, sh, MASTER.first, MASTER.last, r);
    const set = (name, val, isDate) => { if (H(name) >= 0 && val !== '' && val !== undefined) { put(sh, mcol(name) + r, val, isDate); } };
    set('WO No.', id); set('Status', f.status || 'Active'); set('Status reason', f.reason); set('Description', f.desc); set('Type', f.type);
    set('Building / suite', f.bldg); set('Vendor', f.vendor); set('Stage', 'Receive'); set('Next step', f.next);
    set('Due', f.due, true); set('Received date', today(), true); set('Notes', f.notes); set('Source', f.source || 'Work order panel');
    set('Priority', f.priority || 'Normal'); set('Location', f.location);
    const as = ws.getItem(ASSIGN.sheet); const r2 = S.asgBlank;
    await fillFormulas(ctx, as, ASSIGN.first, ASSIGN.last, r2);
    put(as, 'C' + r2, id); put(as, 'H' + r2, 'Receive'); put(as, 'I' + r2, f.owner || S.me); put(as, 'J' + r2, f.role || 'Review and start'); put(as, 'L' + r2, 'No');
    if (S.updBlank) {
      const up = ws.getItem(UPDATES.sheet); const r3 = S.updBlank;
      await fillFormulas(ctx, up, UPDATES.first, UPDATES.last, r3);
      put(up, 'C' + r3, today(), true); put(up, 'D' + r3, id); put(up, 'F' + r3, 'Receive'); put(up, 'G' + r3, S.me); put(up, 'H' + r3, 'New work order entered: ' + f.desc);
    }
    await ctx.sync();
  });
  return id;
}

async function saveUpdateWo(id, f) {
  await load();
  const w = findWo(id);
  if (!w) { throw new Error(id + ' was not found on WO Master.'); }
  const oldStage = mt(w, 'Stage');
  const moved = f.stage !== '' && f.stage !== oldStage;
  await Excel.run(async ctx => {
    const ws = ctx.workbook.worksheets;
    const sh = ws.getItem(MASTER.sheet); const r = w.row;
    const set = (name, val, isDate) => { if (H(name) >= 0 && val !== '' && val !== undefined) { put(sh, mcol(name) + r, val, isDate); } };
    let status = f.status;
    if (f.stage === 'Closed' && status === '') { status = 'Completed'; }
    set('Status', status); set('Status reason', f.reason); set('Stage', f.stage); set('Next step', f.next);
    set('Due', f.due, true); set('Approved $', f.amount === '' ? '' : Number(f.amount)); set('GL account', f.gl);
    if (f.notes !== mt(w, 'Notes')) { put(sh, mcol('Notes') + r, f.notes); }
    if (moved) {
      const dName = PHASE_DATE[oldStage];
      if (dName && !(typeof mv(w, dName) === 'number' && mv(w, dName) > 0)) { set(dName, today(), true); }
      if (f.stage === 'Closed') { set('Closed', today(), true); }
      if (S.updBlank) {
        const up = ws.getItem(UPDATES.sheet); const r3 = S.updBlank;
        await fillFormulas(ctx, up, UPDATES.first, UPDATES.last, r3);
        put(up, 'C' + r3, today(), true); put(up, 'D' + r3, id); put(up, 'F' + r3, PHASES.includes(oldStage) ? oldStage : 'Receive'); put(up, 'G' + r3, S.me);
        put(up, 'H' + r3, 'Stage moved from ' + (oldStage || '—') + ' to ' + f.stage + (status ? ' · status ' + status : ''));
      }
    }
    await ctx.sync();
  });
}

async function saveLog(id, f) {
  await load();
  const w = findWo(id);
  if (!w) { throw new Error(id + ' was not found on WO Master.'); }
  if (!S.updBlank) { throw new Error('WO Updates is full.'); }
  await Excel.run(async ctx => {
    const ws = ctx.workbook.worksheets;
    const up = ws.getItem(UPDATES.sheet); const r3 = S.updBlank;
    await fillFormulas(ctx, up, UPDATES.first, UPDATES.last, r3);
    const d = f.date ? isoToSerial(f.date) : today();
    put(up, 'C' + r3, d, true); put(up, 'D' + r3, id); put(up, 'F' + r3, f.phase); put(up, 'G' + r3, f.by || S.me); put(up, 'H' + r3, f.text);
    if (H('Latest update') >= 0) { put(ws.getItem(MASTER.sheet), mcol('Latest update') + w.row, fmt(d) + ' ' + f.text); }
    await ctx.sync();
  });
}

async function saveAssign(id, f) {
  await load();
  const hit = S.asg.find(a => a.wo === id && a.phase === f.phase && a.person === f.person);
  if (!hit && !S.asgBlank) { throw new Error('WO Assignments is full.'); }
  await Excel.run(async ctx => {
    const as = ctx.workbook.worksheets.getItem(ASSIGN.sheet);
    let r = hit ? hit.row : S.asgBlank;
    if (!hit) {
      await fillFormulas(ctx, as, ASSIGN.first, ASSIGN.last, r);
      put(as, 'C' + r, id); put(as, 'H' + r, f.phase); put(as, 'I' + r, f.person);
    }
    if (f.role !== '') { put(as, 'J' + r, f.role); }
    put(as, 'L' + r, f.done);
    if (f.done === 'Yes') { put(as, 'M' + r, f.doneDate ? isoToSerial(f.doneDate) : today(), true); }
    await ctx.sync();
  });
}

/* ---------- banner (every page) ---------- */
function renderBanner() {
  const n = newRows();
  if (n.length === 0) { $('banner').innerHTML = ''; return; }
  $('banner').innerHTML = `<div class="banner"><strong>🆕 ${n.length} new work order${n.length === 1 ? '' : 's'} in the last ${NEW_DAYS} days</strong>` +
    n.slice(0, 5).map(w => `<button class="item" data-open="${esc(mt(w, 'WO No.'))}"><span class="tag-new">NEW</span><b>${esc(mt(w, 'WO No.'))}</b> · ${esc(mt(w, 'Description'))} · ${esc(mt(w, 'Current owner'))} · ${esc(mt(w, 'Received date'))} ›</button>`).join('') +
    (n.length > 5 ? `<div class="more">+ ${n.length - 5} more in the Hub</div>` : '') + '</div>';
}

/* ---------- pages ---------- */
function listCard(title, rows, colorOf, rightOf, goFilter) {
  const body = rows.length === 0 ? '<div class="empty">Nothing here ✔</div>' :
    rows.slice(0, 5).map(w => `<div class="row" data-open="${esc(mt(w, 'WO No.'))}">${dot(colorOf(w))}<span class="t">${isNew(w) ? '<span class="tag-new">NEW</span>' : ''}<b>${esc(mt(w, 'WO No.'))}</b> · ${esc(mt(w, 'Description'))}</span><small>${esc(rightOf(w))}</small></div>`).join('') +
    (rows.length > 5 ? `<div class="more">+ ${rows.length - 5} more</div>` : '');
  return `<div class="card"><h2>${title}</h2>${body}${goFilter ? `<div style="text-align:right"><button class="btn line" data-hub="${goFilter}">Open in Hub ›</button></div>` : ''}</div>`;
}
const dueColor = w => { const d = mv(w, 'Due'); return typeof d !== 'number' || !d ? '#80C9D6' : d < today() ? '#E4002B' : d === today() ? '#F1B434' : '#007C58'; };

function pageHome() {
  const o = openRows();
  const tiles = [
    ['Open', o.length, '#1D1740', 'Open'], ['Past due', o.filter(isLate).length, '#E4002B', 'late'],
    ['Follow up now', o.filter(isFollow).length, '#F1B434', 'follow'], ['New', newRows().length, '#E4002B', 'new'],
    ['Pending approval', o.filter(w => mt(w, 'Status') === 'Pending Approval').length, '#F1B434', 'Pending Approval'],
    ['Waiting on vendor', o.filter(w => mt(w, 'Status') === 'Waiting on Vendor').length, '#0093AD', 'Waiting on Vendor']
  ];
  const follow = o.filter(isFollow).sort((a, b) => (mv(a, 'Follow up by') || 0) - (mv(b, 'Follow up by') || 0));
  const emails = o.filter(w => mt(w, 'Type').startsWith('COR')).sort((a, b) => (mv(a, 'Due') || 99999) - (mv(b, 'Due') || 99999));
  const late = o.filter(isLate).sort((a, b) => mv(a, 'Due') - mv(b, 'Due'));
  return `<h1>Operations Home</h1>
    <div class="tiles">${tiles.map(t => `<button class="tile" style="border-left-color:${t[2]}" data-hub="${t[3]}"><b>${t[1]}</b><small>${t[0]}</small></button>`).join('')}</div>
    <div class="btns"><button class="btn green" data-go="new">＋ New work order</button><button class="btn red" data-go="email">📧 Email request</button><button class="btn line" data-go="queue">📋 My Queue</button></div>
    ${listCard('🆕 Newest work orders', newRows(), () => '#E4002B', w => mt(w, 'Received date'), 'new')}
    ${listCard('🔔 Follow up now', follow, w => mt(w, 'Follow-up').includes('Overdue') ? '#E4002B' : '#F1B434', w => mt(w, 'Follow-up action'), 'follow')}
    ${listCard('📧 Email requests to answer', emails, dueColor, w => mt(w, 'Due'), '')}
    ${listCard('⏰ Past due', late, () => '#E4002B', w => mt(w, 'Due'), 'late')}`;
}

function pageQueue() {
  const who = S.queueWho || S.me;
  const mine = S.asg.filter(a => a.person === who && !isClosed(a.status));
  const nowL = mine.filter(a => a.action.includes('Now'));
  const later = mine.filter(a => a.action === 'Later');
  const newIds = newRows().map(w => mt(w, 'WO No.'));
  const t = today();
  const card = (a, faded) => {
    const key = a.row + '';
    const late = !faded && typeof a.due === 'number' && a.due > 0 && a.due < t;
    const fresh = newIds.includes(a.wo);
    const open = S.openCard === key;
    return `<div class="wo${fresh ? ' new' : ''}" style="border-left-color:${fresh ? '#E4002B' : PHASE_COLOR[a.phase]};${faded ? 'opacity:.75' : ''}" data-card="${key}">
      ${a.dueT ? `<span class="due${late ? ' late' : ''}">${late ? '⏰ ' : ''}${esc(a.dueT)}</span>` : ''}
      <div class="id">${fresh ? '<span class="tag-new">NEW</span>' : ''}${esc(a.wo)}</div>
      <div class="d">${esc(a.desc)}</div>
      ${a.role ? `<div class="role" style="color:${a.phase === 'Approve' ? '#8a6200' : PHASE_COLOR[a.phase]}">▶ ${esc(a.role)}</div>` : ''}
      ${open && !faded ? `<div class="btns"><button class="btn green" data-form="assign" data-wo="${esc(a.wo)}" data-phase="${esc(a.phase)}" data-person="${esc(a.person)}" data-role="${esc(a.role)}" data-done="Yes">✔ Mark my step done</button>
        <button class="btn gold" data-form="log" data-wo="${esc(a.wo)}">✎ Log update</button><button class="btn" data-form="update" data-wo="${esc(a.wo)}">➜ Update / move stage</button>
        <button class="btn line" data-open="${esc(a.wo)}">Details</button></div>` : ''}
    </div>`;
  };
  const board = (list, faded) => PHASES.map(p => {
    const l = list.filter(a => a.phase === p).sort((x, y) => (newIds.includes(y.wo) ? 1 : 0) - (newIds.includes(x.wo) ? 1 : 0) || ((x.due || 99999) - (y.due || 99999)));
    return `<div class="phase"><div class="phase-head" style="border-top-color:${PHASE_COLOR[p]};background:${p === 'Approve' ? '#FDF6E7' : '#F3FAFC'}">${PHASE_ICON[p]} ${p}<span class="n" style="background:${PHASE_COLOR[p]};${p === 'Approve' ? 'color:#1D1740' : ''}">${l.length}</span></div>
      ${l.length === 0 ? '<div class="empty">✔ Nothing here</div>' : l.map(a => card(a, faded)).join('')}</div>`;
  }).join('');
  return `<h1>${esc(who)}’s queue</h1>
    <div class="people">${S.people.filter(p => p !== 'Vendor' && p !== 'Tenant').map(p => `<button class="pill${p === who ? ' on' : ''}" data-who="${esc(p)}">${esc(p)}</button>`).join('')}</div>
    <div class="tiles"><div class="tile" style="border-left-color:#1D1740"><b>${nowL.length}</b><small>▶ My turn now</small></div>
      <div class="tile" style="border-left-color:#E4002B"><b>${nowL.filter(a => typeof a.due === 'number' && a.due > 0 && a.due < t).length}</b><small>⏰ Past due</small></div>
      <div class="tile" style="border-left-color:#40AEC2"><b>${later.length}</b><small>🕒 Coming up</small></div></div>
    <h2>▶ My turn now</h2>${board(nowL, false)}
    <h2>🕒 Coming up (later phases) <button class="btn line" data-later="1">${S.showLater ? 'Hide' : 'Show'}</button></h2>${S.showLater ? board(later, true) : ''}`;
}

function hubRows() {
  const q = S.hubFind.trim().toLowerCase();
  return S.master.rows.filter(w => {
    const st = mt(w, 'Status');
    const f = S.hubStatus;
    if (f === 'Open' && isClosed(st)) { return false; }
    if (f === 'Closed' && !isClosed(st)) { return false; }
    if (f === 'late' && !isLate(w)) { return false; }
    if (f === 'follow' && !isFollow(w)) { return false; }
    if (f === 'new' && !isNew(w)) { return false; }
    if (f === 'stale' && (!isStale(w) || isClosed(st))) { return false; }
    if (STATUSES.includes(f) && st !== f) { return false; }
    if (q !== '') {
      const hay = ['WO No.', 'Description', 'Vendor', 'Building / suite', 'Type', 'Current owner', 'Notes'].map(n => mt(w, n)).join(' ').toLowerCase();
      if (!hay.includes(q)) { return false; }
    }
    return true;
  }).sort((a, b) => ((isNew(b) ? 1 : 0) - (isNew(a) ? 1 : 0)) || ((mv(a, 'Due') || 99999) - (mv(b, 'Due') || 99999)));
}

function pageHub() {
  if (S.sel) { return pageDetail(S.sel); }
  const filters = [['Open', 'All open'], ['new', '🆕 New'], ['late', 'Past due'], ['follow', 'Follow up now'], ['stale', 'No update 30+ days']].concat(STATUSES.map(s => [s, s])).concat([['Closed', 'Closed']]);
  const rows = hubRows();
  return `<h1>Work Order Hub</h1>
    <div class="two search"><select id="hubStatus" aria-label="Filter">${filters.map(f => `<option value="${f[0]}"${f[0] === S.hubStatus ? ' selected' : ''}>${esc(f[1])}</option>`).join('')}</select>
    <input id="hubFind" placeholder="Search WO #, vendor, description…" value="${esc(S.hubFind)}"></div>
    <small>${rows.length} shown of ${S.master.rows.length}</small>
    <div>${rows.length === 0 ? '<div class="empty">No work orders match.</div>' : rows.map(w => `<div class="row" data-open="${esc(mt(w, 'WO No.'))}" style="${isNew(w) ? 'background:#FFF4E0;border-left:4px solid #E4002B' : ''}">
      ${dot(STATUS_COLOR[mt(w, 'Status')] || '#80C9D6')}
      <span class="t">${isNew(w) ? '<span class="tag-new">NEW</span>' : ''}<b>${esc(mt(w, 'Description'))}</b><br><small>${esc(mt(w, 'WO No.'))} · ${esc(mt(w, 'Stage'))} · ${esc(mt(w, 'Current owner'))}</small></span>
      <small style="${isLate(w) ? 'color:#E4002B;font-weight:700' : ''}">${esc(mt(w, 'Due') || '—')}</small></div>`).join('')}</div>`;
}

function pageDetail(id) {
  const w = findWo(id);
  if (!w) { return `<button class="btn line" data-back="1">‹ Back</button><div class="empty">${esc(id)} was not found.</div>`; }
  const stage = mt(w, 'Stage');
  const si = stage === 'Closed' ? 4 : PHASES.indexOf(stage);
  const asg = S.asg.filter(a => a.wo === id);
  const ups = S.upd.filter(u => u.wo === id).sort((a, b) => (b.date || 0) - (a.date || 0));
  const kv = [['Status', mt(w, 'Status') + (mt(w, 'Status reason') ? ' – ' + mt(w, 'Status reason') : '')], ['Whose turn', mt(w, 'Current owner')], ['Next', mt(w, 'Next owner')], ['Next step', mt(w, 'Next step')],
    ['Vendor', mt(w, 'Vendor')], ['Building', mt(w, 'Building / suite')], ['Where', mt(w, 'Location')], ['Type', mt(w, 'Type')], ['Priority', mt(w, 'Priority')], ['Due', mt(w, 'Due')],
    ['Received', mt(w, 'Received date')], ['Follow up by', mt(w, 'Follow up by')], ['Approved $', mt(w, 'Approved $')], ['GL account', mt(w, 'GL account')], ['Closed', mt(w, 'Closed')]].filter(x => x[1] !== '');
  return `<button class="btn line" data-back="1">‹ Back to list</button>
    <h1>${isNew(w) ? '<span class="tag-new">NEW</span>' : ''}${esc(mt(w, 'Description'))}</h1>
    <div><small>${esc(id)}</small> ${chip(mt(w, 'Status'))}</div>
    <div class="btns"><button class="btn" data-form="update" data-wo="${esc(id)}">✎ Update / move stage</button><button class="btn gold" data-form="log" data-wo="${esc(id)}">Log update</button><button class="btn brick" data-form="assign" data-wo="${esc(id)}">👥 Assign person</button></div>
    <div class="phases">${PHASES.map((p, i) => {
      const pp = asg.filter(a => a.phase === p);
      const dd = mt(w, PHASE_DATE[p]);
      return `<div class="ph${i === si ? ' now' : i < si ? ' done' : ''}"><b>${i + 1}. ${p}</b> ${i === si ? '▶' : i < si ? '✓' : ''}<br><small>${dd ? 'Done ' + esc(dd) : i === si ? 'In progress' : '—'}</small>
        <ul>${pp.length ? pp.map(a => `<li style="${a.done === 'Yes' ? 'color:#007C58' : ''}">${a.done === 'Yes' ? '✓ ' : ''}${esc(a.person)}${a.role ? ' – ' + esc(a.role) : ''}</li>`).join('') : '<li>Not assigned</li>'}</ul></div>`;
    }).join('')}</div>
    <dl class="kv">${kv.map(x => `<dt>${esc(x[0])}</dt><dd>${esc(x[1])}</dd>`).join('')}</dl>
    <h2>Notes</h2><div class="box">${esc(mt(w, 'Notes') || 'No notes yet.')}</div>
    <h2>Update log (${ups.length})</h2>${ups.length ? ups.map(u => `<div class="row" style="cursor:default;grid-template-columns:1fr"><span><b>${esc(u.dateT || 'Undated')}</b> · ${esc(u.phase)}${u.by ? ' · ' + esc(u.by) : ''}<br>${esc(u.text)}</span></div>`).join('') : '<div class="empty">No updates logged yet.</div>'}`;
}

/* ---------- forms ---------- */
function fieldsNew(email) {
  const dl = (id, list) => `<datalist id="${id}">${list.map(x => `<option value="${esc(x)}">`).join('')}</datalist>`;
  if (email) {
    return `<h1>📧 Log an email request</h1><div class="form" style="border-top-color:#E4002B">
      <div class="f"><label>Work order number</label><div class="auto" id="autoNo">${esc(nextWoNo('COR - Correspondence / email request'))} 🔒 automatic</div></div>
      <div class="two"><div class="f"><label>From</label><select id="e_kind">${opts(FROM_KINDS, 'Tenant')}</select></div>
      <div class="f"><label>Follow up</label><select id="e_fu">${FOLLOW.map(x => `<option value="${x[0]}"${x[0] === '3' ? ' selected' : ''}>${x[1]}</option>`).join('')}</select></div></div>
      ${S.tenants.length ? `<div class="two" id="tenantBox"><div class="f"><label>Tenant</label><select id="e_tenant"><option value="">— pick —</option>${S.tenants.map(t => `<option>${esc(t.name)}</option>`).join('')}</select></div>
      <div class="f"><label>Contact</label><select id="e_contact"><option value="">Pick a tenant first</option></select></div></div>` : ''}
      <div class="f"><label>Name *</label><input id="e_who"></div>
      <div class="f"><label>What they asked for *</label><textarea id="e_what" rows="3"></textarea></div>
      <div class="two"><div class="f"><label>Building</label><input id="e_bldg" list="bl">${dl('bl', S.buildings)}</div>
      <div class="f"><label>Where</label><select id="e_where">${opts(LOCATIONS, '', true)}</select></div></div>
      <div class="f"><label>Email subject or link (optional)</label><input id="e_link"></div>
      <div class="f"><label>Assign to</label><select id="e_owner">${opts(S.people, S.me)}</select></div>
      <div class="btns"><button class="btn red" id="saveEmail">Save</button><button class="btn line" data-go="home">Cancel</button></div></div>`;
  }
  return `<h1>＋ New work order</h1><div class="form" style="border-top-color:#007C58">
    <div class="f"><label>Type *</label><select id="n_type">${opts(WO_TYPES, '', true)}</select></div>
    <div class="f"><label>Work order number</label><div class="auto" id="autoNo">Pick a Type – the number fills in automatically</div></div>
    <div class="f"><label>Description *</label><textarea id="n_desc" rows="3"></textarea></div>
    <div class="two"><div class="f"><label>Building / suite</label><input id="n_bldg" list="bl">${dl('bl', S.buildings)}</div>
    <div class="f"><label>Where</label><select id="n_loc">${opts(LOCATIONS, '', true)}</select></div></div>
    <div class="f"><label>Vendor</label><input id="n_vendor" list="vl">${dl('vl', S.vendors)}</div>
    <div class="two"><div class="f"><label>Due</label><input id="n_due" type="date"></div>
    <div class="f"><label>Priority</label><select id="n_pri">${opts(['Normal', 'Priority'], 'Normal')}</select></div></div>
    <div class="two"><div class="f"><label>Status</label><select id="n_status">${opts(STATUSES, 'Active')}</select></div>
    <div class="f"><label>Next step</label><select id="n_next">${opts(NEXT_STEPS, '', true)}</select></div></div>
    <div class="two"><div class="f"><label>Assign to</label><select id="n_owner">${opts(S.people, S.me)}</select></div>
    <div class="f"><label>Their step</label><input id="n_role" placeholder="Review and start"></div></div>
    <div class="f"><label>Notes</label><textarea id="n_notes" rows="2"></textarea></div>
    <div class="btns"><button class="btn green" id="saveNew">Save</button><button class="btn line" data-go="home">Cancel</button></div></div>`;
}

function pageForm() {
  const f = S.form; const w = findWo(f.wo);
  if (!w) { return `<div class="empty">${esc(f.wo)} was not found.</div>`; }
  const head = `<button class="btn line" data-back="1">‹ Back</button><h1>${esc(f.wo)}</h1><small>${esc(mt(w, 'Description'))}</small>`;
  if (f.kind === 'update') {
    return `${head}<div class="form"><h2>Update / move stage</h2><small>Blank boxes keep what is there now.</small>
      <div class="two"><div class="f"><label>Status (now: ${esc(mt(w, 'Status'))})</label><select id="u_status">${opts(STATUSES, '', true)}</select></div>
      <div class="f"><label>Stage (now: ${esc(mt(w, 'Stage'))})</label><select id="u_stage">${opts(STAGES, '', true)}</select></div></div>
      <div class="f"><label>Status reason (now: ${esc(mt(w, 'Status reason') || '—')})</label><select id="u_reason">${opts(REASONS, '', true)}</select></div>
      <div class="f"><label>Next step (now: ${esc(mt(w, 'Next step') || '—')})</label><select id="u_next">${opts(NEXT_STEPS, '', true)}</select></div>
      <div class="two"><div class="f"><label>Due (now: ${esc(mt(w, 'Due') || '—')})</label><input id="u_due" type="date"></div>
      <div class="f"><label>Approved $</label><input id="u_amt" type="number" step="0.01" placeholder="${esc(mt(w, 'Approved $'))}"></div></div>
      <div class="f"><label>GL account</label><input id="u_gl" placeholder="${esc(mt(w, 'GL account'))}"></div>
      <div class="f"><label>Notes</label><textarea id="u_notes" rows="3">${esc(mt(w, 'Notes'))}</textarea></div>
      <div class="btns"><button class="btn" id="saveUpd">Save</button></div></div>`;
  }
  if (f.kind === 'log') {
    const st = mt(w, 'Stage');
    return `${head}<div class="form" style="border-top-color:#F1B434"><h2>Log an update</h2>
      <div class="two"><div class="f"><label>Phase</label><select id="l_phase">${opts(PHASES, PHASES.includes(st) ? st : 'Receive')}</select></div>
      <div class="f"><label>Date</label><input id="l_date" type="date" value="${serialToIso(today())}"></div></div>
      <div class="f"><label>Logged by</label><select id="l_by">${opts(S.people, S.me)}</select></div>
      <div class="f"><label>Update *</label><textarea id="l_text" rows="3"></textarea></div>
      <div class="btns"><button class="btn gold" id="saveLog">Save</button></div></div>`;
  }
  const st = mt(w, 'Stage');
  return `${head}<div class="form" style="border-top-color:#8E1000"><h2>${f.done === 'Yes' ? 'Mark a step done' : 'Assign a person to a phase'}</h2>
    <div class="two"><div class="f"><label>Phase</label><select id="a_phase">${opts(PHASES, f.phase || (PHASES.includes(st) ? st : 'Receive'))}</select></div>
    <div class="f"><label>Person</label><select id="a_person">${opts(S.people, f.person || S.me)}</select></div></div>
    <div class="f"><label>Role / their step</label><input id="a_role" value="${esc(f.role || '')}"></div>
    <div class="two"><div class="f"><label>Done?</label><select id="a_done">${opts(['No', 'Yes'], f.done || 'No')}</select></div>
    <div class="f"><label>Done date</label><input id="a_date" type="date" value="${serialToIso(today())}"></div></div>
    <div class="btns"><button class="btn brick" id="saveAsg">Save</button></div></div>`;
}

/* ---------- render + events ---------- */
function render() {
  if (!S.master) { return; }
  $('prop').textContent = S.prop + ' · Work Orders';
  const me = $('me');
  me.innerHTML = opts(S.people.filter(p => p !== 'Vendor' && p !== 'Tenant'), S.me);
  document.querySelectorAll('.nav[data-page]').forEach(b => b.classList.toggle('on', b.dataset.page === (S.page === 'form' ? 'hub' : S.page)));
  renderBanner();
  const pages = {home: pageHome, queue: pageQueue, hub: pageHub, new: () => fieldsNew(false), email: () => fieldsNew(true), form: pageForm};
  $('page').innerHTML = (pages[S.page] || pageHome)();
  wire();
}
const isTyping = () => S.page === 'new' || S.page === 'email' || S.page === 'form';
const go = p => { S.page = p; if (p !== 'hub') { S.sel = ''; } S.form = null; render(); window.scrollTo(0, 0); };
const openWo = id => { S.page = 'hub'; S.sel = id; S.form = null; render(); window.scrollTo(0, 0); };
const val = id => { const e = $(id); return e ? e.value.trim() : ''; };

async function run(task, okMsg) {
  try {
    const out = await task();
    await load();
    toast(typeof okMsg === 'function' ? okMsg(out) : okMsg);
    return out;
  } catch (e) {
    toast('Not saved: ' + (e && e.message ? e.message : e), true);
    return null;
  }
}

function wire() {
  const page = $('page');
  page.querySelectorAll('[data-open]').forEach(b => b.onclick = e => { e.stopPropagation(); openWo(b.dataset.open); });
  $('banner').querySelectorAll('[data-open]').forEach(b => b.onclick = () => openWo(b.dataset.open));
  page.querySelectorAll('[data-go]').forEach(b => b.onclick = () => go(b.dataset.go));
  page.querySelectorAll('[data-hub]').forEach(b => b.onclick = () => { S.hubStatus = b.dataset.hub || 'Open'; S.hubFind = ''; go('hub'); });
  page.querySelectorAll('[data-back]').forEach(b => b.onclick = () => { if (S.page === 'form') { S.page = 'hub'; S.sel = S.form.wo; S.form = null; } else { S.sel = ''; } render(); });
  page.querySelectorAll('[data-who]').forEach(b => b.onclick = () => { S.queueWho = b.dataset.who; S.openCard = ''; render(); });
  page.querySelectorAll('[data-later]').forEach(b => b.onclick = () => { S.showLater = !S.showLater; render(); });
  page.querySelectorAll('[data-card]').forEach(c => c.onclick = e => { if (e.target.closest('button')) { return; } S.openCard = S.openCard === c.dataset.card ? '' : c.dataset.card; render(); });
  page.querySelectorAll('[data-form]').forEach(b => b.onclick = e => {
    e.stopPropagation();
    S.form = {kind: b.dataset.form, wo: b.dataset.wo, phase: b.dataset.phase || '', person: b.dataset.person || '', role: b.dataset.role || '', done: b.dataset.done || ''};
    S.page = 'form'; render(); window.scrollTo(0, 0);
  });
  const hs = $('hubStatus'); if (hs) { hs.onchange = () => { S.hubStatus = hs.value; render(); }; }
  const hf = $('hubFind'); if (hf) { hf.oninput = () => { S.hubFind = hf.value; const pos = hf.selectionStart; render(); const n = $('hubFind'); n.focus(); n.setSelectionRange(pos, pos); }; }

  const nt = $('n_type'); if (nt) { nt.onchange = () => { const id = nextWoNo(nt.value); $('autoNo').textContent = id ? id + ' 🔒 automatic' : 'Pick a Type – the number fills in automatically'; }; }
  const sn = $('saveNew'); if (sn) {
    sn.onclick = async () => {
      const f = {type: val('n_type'), desc: val('n_desc'), bldg: val('n_bldg'), location: val('n_loc'), vendor: val('n_vendor'), due: isoToSerial(val('n_due')),
        priority: val('n_pri'), status: val('n_status'), next: val('n_next'), owner: val('n_owner'), role: val('n_role'), notes: val('n_notes')};
      if (!f.type || !f.desc) { toast('Type and Description are needed.', true); return; }
      sn.disabled = true;
      const id = await run(() => saveNewWo(f), x => 'Saved ' + x + ' to WO Master.');
      if (id) { openWo(id); } else { sn.disabled = false; }
    };
  }
  const et = $('e_tenant'); if (et) {
    et.onchange = () => {
      const t = S.tenants.find(x => x.name === et.value);
      $('e_contact').innerHTML = t ? '<option value="">— pick the contact —</option>' + t.contacts.map(c => `<option>${esc(c)}</option>`).join('') + '<option>Other (not listed)</option>' : '<option value="">Pick a tenant first</option>';
      if (t) { $('e_who').value = t.name; if (t.suite) { $('e_bldg').value = t.suite; } $('e_where').value = 'Tenant space'; }
    };
    $('e_contact').onchange = () => { const c = $('e_contact').value; if (c && c !== 'Other (not listed)') { const nm = (c.includes(': ') ? c.slice(c.indexOf(': ') + 2) : c).split(' – ')[0].split(';')[0].trim(); $('e_who').value = et.value + ' – ' + nm; } };
    $('e_kind').onchange = () => { $('tenantBox').style.display = $('e_kind').value === 'Tenant' ? '' : 'none'; };
  }
  const se = $('saveEmail'); if (se) {
    se.onclick = async () => {
      const kind = val('e_kind'); const who = val('e_who'); const what = val('e_what'); const fu = Number(val('e_fu') || 3);
      if (!who || !what) { toast('Name and what they asked for are needed.', true); return; }
      const t = today() + fu; const tenant = val('e_tenant'); const contact = val('e_contact'); const link = val('e_link');
      const f = {type: 'COR - Correspondence / email request', desc: (fu === 0 ? 'PRIORITY – ' : '') + 'Email from ' + who + ' (' + kind + '): ' + what, bldg: val('e_bldg'), location: val('e_where'),
        due: t, priority: fu === 0 ? 'Priority' : 'Normal', status: 'Active', owner: val('e_owner'), role: 'Answer the email request', source: 'Email request',
        notes: 'From: ' + who + ' (' + kind + ')' + (tenant ? ' | Tenant: ' + tenant + (contact ? ' | Contact: ' + contact : '') : '') + (link ? ' | Email: ' + link : '') + ' | Follow up by ' + fmt(t)};
      se.disabled = true;
      const id = await run(() => saveNewWo(f), x => 'Logged ' + x + ', follow up by ' + fmt(t) + '.');
      if (id) { openWo(id); } else { se.disabled = false; }
    };
  }
  const su = $('saveUpd'); if (su) {
    su.onclick = async () => {
      const f = {status: val('u_status'), stage: val('u_stage'), reason: val('u_reason'), next: val('u_next'), due: isoToSerial(val('u_due')), amount: val('u_amt'), gl: val('u_gl'), notes: $('u_notes').value};
      su.disabled = true; const id = S.form.wo;
      const ok = await run(() => saveUpdateWo(id, f).then(() => true), 'Saved the update to ' + id + '.');
      if (ok) { openWo(id); } else { su.disabled = false; }
    };
  }
  const sl = $('saveLog'); if (sl) {
    sl.onclick = async () => {
      const f = {phase: val('l_phase'), date: val('l_date'), by: val('l_by'), text: val('l_text')};
      if (!f.text) { toast('Type the update first.', true); return; }
      sl.disabled = true; const id = S.form.wo;
      const ok = await run(() => saveLog(id, f).then(() => true), 'Update logged on ' + id + '.');
      if (ok) { openWo(id); } else { sl.disabled = false; }
    };
  }
  const sa = $('saveAsg'); if (sa) {
    sa.onclick = async () => {
      const f = {phase: val('a_phase'), person: val('a_person'), role: val('a_role'), done: val('a_done'), doneDate: val('a_date')};
      sa.disabled = true; const id = S.form.wo; const back = S.form.done === 'Yes' ? 'queue' : '';
      const ok = await run(() => saveAssign(id, f).then(() => true), 'Saved on ' + id + '.');
      if (ok) { if (back) { S.openCard = ''; go('queue'); } else { openWo(id); } } else { sa.disabled = false; }
    };
  }
}

/* ---------- start ---------- */
async function refresh(quiet) {
  try { await load(); if (!(quiet && isTyping())) { render(); } else { renderBanner(); } } catch (e) { $('page').innerHTML = `<div class="card"><b>Could not read the workbook.</b><br>${esc(e.message || e)}</div>`; }
}

Office.onReady(info => {
  if (info.host !== Office.HostType.Excel) { $('page').innerHTML = '<div class="card">Open this panel from Excel.</div>'; return; }
  let saved = '';
  try { saved = localStorage.getItem('pwo_me') || ''; } catch (e) { saved = ''; }
  S.me = saved || 'Yvette';
  document.querySelectorAll('.nav[data-page]').forEach(b => b.onclick = () => go(b.dataset.page));
  $('refresh').onclick = () => refresh(false).then(() => toast('Refreshed from the workbook.'));
  $('me').onchange = () => { S.me = $('me').value; S.queueWho = ''; try { localStorage.setItem('pwo_me', S.me); } catch (e) { /* ignore */ } render(); };
  refresh(false);
  setInterval(() => { if (!document.hidden) { refresh(true); } }, 60000);
});
