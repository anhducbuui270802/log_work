'use strict';
/* ===== Giao diện dashboard (dùng chung cho file WO và file JIBANNET) ===== */

/* Mỗi loại file có bộ trạng thái riêng */
const PROFILES = {
  wo: {
    title: 'WO',
    statuses: [
      { key: 'done',    label: 'Hoàn thành', short: 'Xong',     icon: '✓', cls: 's-done' },
      { key: 'doing',   label: 'Đang làm',   short: 'Đang làm', icon: '●', cls: 's-doing' },
      { key: 'urgent',  label: 'Gấp',        short: 'Gấp',      icon: '▲', cls: 's-urgent' },
      { key: 'stopped', label: 'Dừng / hủy', short: 'Dừng/hủy', icon: '‖', cls: 's-stopped' },
    ],
    drawerOrder: ['urgent', 'doing', 'stopped', 'done'],
    pctKey: 'done', pctLabel: '% xong', pctSub: 'đã hoàn thành', finalKey: 'done',
    cbLabel: 'Vòng CB TB', cbHint: 'Số vòng CBW/CBO trung bình mỗi căn',
    tags: ['DDC3', 'Evoltz'],
  },
  jb: {
    title: 'JIBANNET',
    statuses: [
      { key: 'inspect', label: 'Đã tới 検査 CB', short: 'Tới 検査',  icon: '◆', cls: 's-o3' },
      { key: 'doing',   label: 'Đang làm',       short: 'Đang làm', icon: '●', cls: 's-o2' },
      { key: 'new',     label: 'Mới nhận',       short: 'Mới nhận', icon: '○', cls: 's-o1' },
      { key: 'stopped', label: 'Dừng / hủy',     short: 'Dừng/hủy', icon: '‖', cls: 's-stopped' },
    ],
    drawerOrder: ['doing', 'new', 'inspect', 'stopped'],
    pctKey: 'inspect', pctLabel: '% tới 検査', pctSub: 'đã tới 検査 CB', finalKey: null,
    cbLabel: 'Vòng CBK TB', cbHint: 'Số vòng CBK trung bình mỗi căn',
    tags: [],
  },
};
let PROF = PROFILES.wo, STATUS = {}, STACK_ORDER = [];
function setProfile(id) {
  PROF = PROFILES[id] || PROFILES.wo;
  STATUS = Object.fromEntries(PROF.statuses.map(s => [s.key, s]));
  STACK_ORDER = PROF.statuses.map(s => s.key);
}
setProfile('wo');

const ROLE_LABEL = { vn: 'VN phụ trách', checker: 'Checker' };
const UNASSIGNED = '(chưa gán)';

const $ = id => document.getElementById(id);
function el(tag, props, ...kids) {
  const e = document.createElement(tag);
  for (const [k, v] of Object.entries(props || {})) {
    if (v == null || v === false) continue;
    if (k === 'class') e.className = v;
    else if (k === 'text') e.textContent = v;
    else if (k === 'style') e.style.cssText = v;
    else if (k.startsWith('on')) e.addEventListener(k.slice(2), v);
    else e.setAttribute(k, v === true ? '' : v);
  }
  for (const kid of kids.flat()) {
    if (kid == null || kid === false) continue;
    e.append(kid.nodeType ? kid : document.createTextNode(String(kid)));
  }
  return e;
}
const nf = n => Number(n).toLocaleString('vi-VN');
const pct = (a, b) => (b ? Math.round((a / b) * 100) : 0);
function fmtDate(d) { return d ? d.d + ' thg ' + d.m + (d.y !== DATA.year ? '/' + String(d.y).slice(2) : '') : '—'; }

const CAL_TYPES = {
  wo: [{ k: 'new', l: 'Nhận căn', c: 'e-new' }, { k: 'send', l: 'CB gửi', c: 'e-send' }, { k: 'back', l: 'CB nhận', c: 'e-back' }, { k: 'result', l: '検討 kết quả', s: '検討 KQ', c: 'e-x4' }],
  jb: [{ k: 'new', l: 'Nhận căn', c: 'e-new' }, { k: 'send', l: 'Gửi (チェック図, 本UP, CBK)', s: 'Gửi', c: 'e-send' }, { k: 'back', l: 'CBK nhận', c: 'e-back' }, { k: 'insp', l: '検査 CB', c: 'e-x4' }],
};
const cal = { y: new Date().getFullYear(), m: new Date().getMonth(), sel: null, off: {} };
function evType(ev) {
  if (/^受理/.test(ev.label)) return 'new';
  if (/検査/.test(ev.label)) return 'insp';
  if (ev.kind === 'result') return 'result';
  return ev.kind === 'sent' ? 'send' : 'back';
}

let DATA = null;
const state = { role: 'vn', person: '', month: '', client: '', floors: '', status: '', q: '', sort: { key: 'total', dir: -1 }, selected: null };

/* ---------- Tải file ---------- */
function setBusy(on, msg) {
  $('busy').hidden = !on;
  const m = $('busy-msg');
  if (msg && m) m.textContent = msg;
}
function showError(msg) {
  const box = $('error');
  if (!box) { if (msg) alert(msg); return; }
  box.textContent = msg;
  box.hidden = !msg;
}

async function loadFile(file) {
  if (!file) return;
  showError('');
  if (!/\.xlsx$/i.test(file.name)) { showError('Chỉ đọc được file .xlsx (không đọc .xls hoặc .csv).'); return; }
  setBusy(true, 'Đang đọc ' + file.name + ' …');
  await new Promise(r => requestAnimationFrame(() => setTimeout(r, 40)));
  try {
    const buf = await file.arrayBuffer();
    const wb = await readWorkbook(ExcelJS, JSZip, buf);
    const res = parseWorkbook(wb, { fileName: file.name });
    if (!res.projects.length) throw new Error('Tìm thấy bảng nhưng không có dòng dữ liệu nào.');
    setProfile(res.profile);
    DATA = Object.assign(res, { fileName: file.name });
    Object.assign(state, { person: '', month: '', client: '', floors: '', status: '', q: '', selected: null, sort: { key: 'total', dir: -1 } });
    $('q').value = '';
    let last = null, any = null;
    const nowTs = Date.now();
    for (const p of DATA.projects) for (const e of p.events) if (e.date) {
      if (!any || e.date.ts > any.ts) any = e.date;
      if (e.date.ts <= nowTs && (!last || e.date.ts > last.ts)) last = e.date;
    }
    last = last || any;
    if (last) { cal.y = last.y; cal.m = last.m - 1; }
    cal.sel = null; cal.off = {};
    closeDrawer();
    buildFilterOptions();
    $('empty').hidden = true;
    $('dash').hidden = false;
    render();
  } catch (e) {
    console.error(e);
    showError('Không đọc được file: ' + (e && e.message ? e.message : e));
  } finally {
    setBusy(false);
  }
}

/* ---------- Bộ lọc ---------- */
function fillSelect(sel, items, firstLabel) {
  sel.replaceChildren(el('option', { value: '', text: firstLabel }));
  for (const [v, t] of items) sel.append(el('option', { value: v, text: t }));
}
function buildFilterOptions() {
  const P = DATA.projects;
  const uniq = f => [...new Set(P.map(f).filter(Boolean))].sort((a, b) => a.localeCompare(b));
  const months = [...new Set(P.map(p => p.received && p.received.m).filter(Boolean))].sort((a, b) => a - b);
  fillSelect($('f-month'), months.map(m => [m, 'Tháng ' + m]), 'Tất cả tháng nhận');
  fillSelect($('f-client'), uniq(p => p.client).map(c => [c, c]), 'Tất cả khách');
  fillSelect($('f-floors'), uniq(p => p.floors).map(c => [c, c]), 'Tất cả loại nhà');
  fillSelect($('f-status'), PROF.statuses.map(s => [s.key, s.label]), 'Tất cả trạng thái');
  for (const id of ['f-month', 'f-client', 'f-floors', 'f-status']) $(id).value = '';
  buildPersonOptions();
}

function buildPersonOptions() {
  const counts = new Map();
  for (const p of DATA.projects) { const k = p[state.role] || UNASSIGNED; counts.set(k, (counts.get(k) || 0) + 1); }
  const names = [...counts.keys()].sort((a, b) => (a === UNASSIGNED) - (b === UNASSIGNED) || a.localeCompare(b));
  fillSelect($('f-person'), names.map(n => [n, n + ' (' + counts.get(n) + ')']), 'Tất cả ' + ROLE_LABEL[state.role]);
  $('f-person').value = state.person;
}

function filtered() {
  const q = state.q.trim().toLowerCase();
  return DATA.projects.filter(p => {
    if (state.person && (p[state.role] || UNASSIGNED) !== state.person) return false;
    if (state.month && (!p.received || p.received.m !== +state.month)) return false;
    if (state.client && p.client !== state.client) return false;
    if (state.floors && p.floors !== state.floors) return false;
    if (state.status && p.status !== state.status) return false;
    if (q && !(p.name.toLowerCase().includes(q) || p.jp.toLowerCase().includes(q) ||
               (p.vn || '').toLowerCase().includes(q) || (p.checker || '').toLowerCase().includes(q))) return false;
    return true;
  });
}

/* ---------- Tổng hợp ---------- */
function aggregate(list, role) {
  const map = new Map();
  for (const p of list) {
    const key = p[role] || UNASSIGNED;
    let a = map.get(key);
    if (!a) {
      a = { name: key, total: 0, cb: 0, tagCounts: {}, months: new Array(13).fill(0), projects: [] };
      for (const k of STACK_ORDER) a[k] = 0;
      map.set(key, a);
    }
    a.total++; a[p.status]++; a.cb += p.cbRounds;
    for (const t of p.tags) a.tagCounts[t] = (a.tagCounts[t] || 0) + 1;
    if (p.received) a.months[p.received.m]++;
    a.projects.push(p);
  }
  return [...map.values()];
}
function byTotal(arr) {
  return arr.slice().sort((a, b) => (a.name === UNASSIGNED) - (b.name === UNASSIGNED) || b.total - a.total || a.name.localeCompare(b.name));
}

/* ---------- Tooltip ---------- */
const tip = () => $('tip');
function showTip(ev, title, rows) {
  const t = tip();
  t.replaceChildren(el('div', { class: 'tip-title', text: title }),
    ...rows.map(r => el('div', { class: 'tip-row' },
      r.cls ? el('span', { class: 'key ' + r.cls }) : null,
      el('strong', { text: r.value }), el('span', { class: 'tip-lab', text: r.label }))));
  t.hidden = false;
  moveTip(ev);
}
function moveTip(ev) {
  const t = tip();
  const pad = 14, w = t.offsetWidth, h = t.offsetHeight;
  let x = ev.clientX + pad, y = ev.clientY + pad;
  if (x + w > innerWidth - 8) x = ev.clientX - w - pad;
  if (y + h > innerHeight - 8) y = ev.clientY - h - pad;
  t.style.left = Math.max(8, x) + 'px';
  t.style.top = Math.max(8, y) + 'px';
}
function hideTip() { tip().hidden = true; }
function focusTip(node, title, rows) {
  node.addEventListener('focus', () => {
    const r = node.getBoundingClientRect();
    showTip({ clientX: r.left + r.width / 2, clientY: r.bottom - 10 }, title, rows);
  });
  node.addEventListener('blur', hideTip);
}

/* ---------- Render ---------- */
function render() {
  if (!DATA) return;
  const list = filtered();
  const people = aggregate(list, state.role);

  $('fileinfo').textContent = PROF.title + ' · ' + DATA.fileName + ' · sheet ' + DATA.sheetName + ' · ' + nf(list.length) + ' / ' + nf(DATA.projects.length) + ' căn đang xem';
  for (const b of document.querySelectorAll('#role button')) b.setAttribute('aria-pressed', String(b.dataset.role === state.role));
  const rl = ROLE_LABEL[state.role];
  $('bars-title').textContent = 'Số căn theo ' + rl;
  $('heat-title').textContent = 'Căn nhận theo tháng · ' + rl;
  $('table-title').textContent = 'Bảng tổng hợp theo ' + rl;

  renderKpis(list);
  renderBars(people);
  renderHeat(people);
  renderCalendar(list);
  renderTable(people);
  renderChecks();
  if (state.selected != null) renderDrawer(people);
}

function renderKpis(list) {
  const c = {};
  for (const k of STACK_ORDER) c[k] = 0;
  for (const p of list) c[p.status]++;
  $('kpis').replaceChildren(
    el('div', { class: 'tile hero' }, el('div', { class: 'tile-lab', text: 'Tổng số căn' }), el('div', { class: 'hero-val', text: nf(list.length) }),
      el('div', { class: 'tile-sub', text: list.length ? pct(c[PROF.pctKey], list.length) + '% ' + PROF.pctSub : '—' })),
    ...PROF.statuses.map(s => el('div', { class: 'tile' },
      el('div', { class: 'tile-lab' }, el('span', { class: 'chip-icon ' + s.cls, text: s.icon }), s.label),
      el('div', { class: 'tile-val', text: nf(c[s.key]) }),
      el('div', { class: 'tile-sub', text: list.length ? pct(c[s.key], list.length) + '% tổng số' : '—' }))));
}

function renderBars(people) {
  const box = $('bars');
  const arr = byTotal(people);
  if (!arr.length) { box.replaceChildren(el('p', { class: 'muted', text: 'Không có căn nào khớp bộ lọc.' })); return; }
  const max = Math.max(...arr.map(a => a.total));
  const rows = arr.map(a => {
    const frac = a.total / max;
    const segs = PROF.statuses.filter(s => a[s.key] > 0).map(s => {
      const seg = el('div', { class: 'seg ' + s.cls, style: 'flex:' + a[s.key] + ' 1 0' });
      seg.addEventListener('pointermove', ev => showTip(ev, a.name, [{ cls: s.cls, value: nf(a[s.key]), label: s.label + ' (' + pct(a[s.key], a.total) + '%)' }, { value: nf(a.total), label: 'tổng số căn' }]));
      seg.addEventListener('pointerleave', hideTip);
      return seg;
    });
    const row = el('div', { class: 'brow', tabindex: '0', role: 'button',
      'aria-label': a.name + ': ' + a.total + ' căn, ' + PROF.statuses.map(s => a[s.key] + ' ' + s.label).join(', ') + '. Mở danh sách căn.' },
      el('span', { class: 'bname', title: a.name, text: a.name }),
      el('div', { class: 'btrack' },
        el('div', { class: 'bar', style: 'width:calc((100% - 44px) * ' + frac.toFixed(4) + ')' }, segs),
        el('span', { class: 'bval', text: nf(a.total) })));
    row.addEventListener('click', () => openDrawer(a.name));
    row.addEventListener('keydown', ev => { if (ev.key === 'Enter' || ev.key === ' ') { ev.preventDefault(); openDrawer(a.name); } });
    focusTip(row, a.name, [{ value: nf(a.total), label: 'tổng số căn' }, ...PROF.statuses.map(s => ({ cls: s.cls, value: nf(a[s.key]), label: s.label }))]);
    return row;
  });
  const legend = el('div', { class: 'legend' }, PROF.statuses.map(s => el('span', { class: 'lg' }, el('span', { class: 'sw ' + s.cls }), s.label)));
  box.replaceChildren(legend, ...rows);
}

function renderHeat(people) {
  const box = $('heat');
  const arr = byTotal(people);
  if (!arr.length) { box.replaceChildren(el('p', { class: 'muted', text: 'Không có căn nào khớp bộ lọc.' })); return; }
  let max = 0;
  for (const a of arr) for (let m = 1; m <= 12; m++) max = Math.max(max, a.months[m]);
  const lvl = n => (n === 0 ? 0 : Math.min(6, Math.ceil((n / max) * 6)));
  const head = el('div', { class: 'hrow hhead' }, el('span', { class: 'bname' }),
    el('div', { class: 'hcells' }, Array.from({ length: 12 }, (_, i) => el('span', { class: 'hmon', text: 'T' + (i + 1) }))));
  const rows = arr.map(a => el('div', { class: 'hrow' },
    el('span', { class: 'bname', title: a.name, text: a.name }),
    el('div', { class: 'hcells' }, Array.from({ length: 12 }, (_, i) => {
      const m = i + 1, n = a.months[m];
      const c = el('span', { class: 'hc h' + lvl(n), 'aria-label': a.name + ', tháng ' + m + ': ' + n + ' căn' });
      c.addEventListener('pointermove', ev => showTip(ev, a.name + ' · tháng ' + m, [{ value: nf(n), label: 'căn nhận trong tháng' }]));
      c.addEventListener('pointerleave', hideTip);
      return c;
    }))));
  const scale = el('div', { class: 'hscale' }, el('span', { text: 'ít' }),
    el('span', { class: 'hramp' }, [1, 2, 3, 4, 5, 6].map(l => el('span', { class: 'hc h' + l }))),
    el('span', { text: 'nhiều (tối đa ' + nf(max) + ' căn/tháng)' }));
  box.replaceChildren(head, ...rows, scale);
}

/* ---------- Lịch theo tháng ---------- */
function renderCalendar(list) {
  const types = CAL_TYPES[DATA.profile] || CAL_TYPES.wo;
  const byDay = {};
  for (const p of list) for (const ev of p.events) {
    const d = ev.date;
    if (!d || d.y !== cal.y || d.m !== cal.m + 1) continue;
    const t = evType(ev);
    if (!types.some(x => x.k === t)) continue;
    const day = (byDay[d.d] = byDay[d.d] || {});
    (day[t] = day[t] || []).push({ p, ev });
  }
  const shift = n => { cal.m += n; if (cal.m < 0) { cal.m = 11; cal.y--; } if (cal.m > 11) { cal.m = 0; cal.y++; } cal.sel = null; renderCalendar(filtered()); };
  const now = new Date();
  $('cal-bar').replaceChildren(
    el('button', { class: 'btn ghost', 'aria-label': 'Tháng trước', onclick: () => shift(-1), text: '‹' }),
    el('span', { class: 'ct', text: 'Tháng ' + (cal.m + 1) + '/' + cal.y }),
    el('button', { class: 'btn ghost', 'aria-label': 'Tháng sau', onclick: () => shift(1), text: '›' }),
    el('button', { class: 'btn ghost', onclick: () => { cal.y = now.getFullYear(); cal.m = now.getMonth(); cal.sel = now.getDate(); renderCalendar(filtered()); }, text: 'Hôm nay' }));
  $('cal-legend').replaceChildren(...types.map(t => {
    const b = el('button', { class: 'tg ' + t.c, 'aria-pressed': String(!cal.off[t.k]) }, el('span', { class: 'sh' }), t.l);
    b.addEventListener('click', () => { cal.off[t.k] = !cal.off[t.k]; renderCalendar(filtered()); });
    return b;
  }));
  const grid = $('cal-grid');
  grid.replaceChildren(...['T2', 'T3', 'T4', 'T5', 'T6', 'T7', 'CN'].map(x => el('div', { class: 'cal-dh', text: x })));
  const first = (new Date(cal.y, cal.m, 1).getDay() + 6) % 7, n = new Date(cal.y, cal.m + 1, 0).getDate();
  for (let i = 0; i < first; i++) grid.append(el('div', { class: 'cal-d out' }));
  for (let d = 1; d <= n; d++) {
    const dow = new Date(cal.y, cal.m, d).getDay(), data = byDay[d] || {};
    let tot = 0;
    const evs = types.filter(t => !cal.off[t.k] && data[t.k]).map(t => {
      tot += data[t.k].length;
      return el('div', { class: 'cal-ev ' + t.c, title: t.l }, el('span', { class: 'sh' }), el('b', { text: data[t.k].length }), ' ' + (t.s || t.l));
    });
    const isToday = now.getFullYear() === cal.y && now.getMonth() === cal.m && now.getDate() === d;
    const cell = el('button', { class: 'cal-d' + (dow === 0 || dow === 6 ? ' we' : '') + (isToday ? ' today' : '') + (cal.sel === d ? ' sel' : ''),
      'aria-label': 'Ngày ' + d + ': ' + tot + ' mốc' },
      el('div', { class: 'top' }, el('span', { text: d }), tot ? el('span', { class: 'tot', text: tot }) : null), evs);
    cell.addEventListener('click', () => { cal.sel = d; renderCalendar(filtered()); });
    grid.append(cell);
  }
  const panel = $('cal-panel');
  if (!cal.sel) { panel.replaceChildren(el('div', { class: 'sub', text: 'Chọn một ngày để xem các căn có mốc trong ngày.' })); return; }
  const data = byDay[cal.sel] || {};
  const rows = [];
  for (const t of types) if (!cal.off[t.k]) for (const { p, ev } of (data[t.k] || [])) {
    rows.push(el('div', { class: 'cal-row' },
      el('div', {}, el('div', { text: p.name }), el('div', { class: 'sub', text: [p.floors, p.client].filter(Boolean).join(' · ') + ' · dòng ' + p.row })),
      el('div', { class: 'sub', text: 'VN: ' + (p.vn || '—') + ' · Checker: ' + (p.checker || '—') }),
      el('div', {}, el('span', { class: 'cal-pill ' + t.c }, el('span', { class: 'sh' }), ev.label + (ev.approx ? ' (dự kiến)' : '')), ' ', chip(p.status))));
  }
  panel.replaceChildren(el('h3', { text: 'Ngày ' + cal.sel + '/' + (cal.m + 1) + '/' + cal.y + ' · ' + rows.length + ' mốc' }),
    ...(rows.length ? rows : [el('div', { class: 'sub', text: 'Không có mốc nào trong ngày này.' })]));
}

function buildCols() {
  const cols = [
    { key: 'name', label: 'Người', get: a => a.name },
    { key: 'total', label: 'Tổng', get: a => a.total },
  ];
  for (const s of PROF.statuses) cols.push({ key: s.key, label: s.short, get: a => a[s.key] });
  cols.push({ key: 'pct', label: PROF.pctLabel, get: a => (a.total ? a[PROF.pctKey] / a.total : 0), fmt: v => Math.round(v * 100) + '%' });
  cols.push({ key: 'cb', label: PROF.cbLabel, title: PROF.cbHint, get: a => (a.total ? a.cb / a.total : 0), fmt: v => v.toFixed(1).replace('.', ',') });
  for (const t of PROF.tags) cols.push({ key: 'tag_' + t, label: t, get: a => a.tagCounts[t] || 0 });
  return cols;
}

function renderTable(people) {
  const COLS = buildCols();
  const { key, dir } = state.sort;
  const col = COLS.find(c => c.key === key) || COLS[1];
  const arr = people.slice().sort((a, b) => {
    const ua = a.name === UNASSIGNED, ub = b.name === UNASSIGNED;
    if (ua !== ub) return ua ? 1 : -1;
    const va = col.get(a), vb = col.get(b);
    const r = typeof va === 'string' ? va.localeCompare(vb) : va - vb;
    return (r || a.name.localeCompare(b.name)) * dir;
  });
  const head = el('tr', {}, COLS.map(c => el('th', { class: c.key === 'name' ? '' : 'num', scope: 'col', 'aria-sort': c.key === col.key ? (dir > 0 ? 'ascending' : 'descending') : 'none', title: c.title },
    el('button', { class: 'sortbtn', onclick: () => { state.sort = { key: c.key, dir: c.key === col.key ? -dir : (c.key === 'name' ? 1 : -1) }; renderTable(people); } },
      c.label, c.key === col.key ? el('span', { class: 'arrow', text: dir > 0 ? ' ▲' : ' ▼' }) : null))));
  const tot = { total: 0 };
  for (const k of STACK_ORDER) tot[k] = 0;
  const body = arr.map(a => {
    for (const k of Object.keys(tot)) tot[k] += a[k];
    const tr = el('tr', { class: 'clickable', tabindex: '0' },
      COLS.map(c => el('td', { class: c.key === 'name' ? 'pname' : 'num', text: c.fmt ? c.fmt(c.get(a)) : (c.key === 'name' ? a.name : nf(c.get(a))) })));
    tr.addEventListener('click', () => openDrawer(a.name));
    tr.addEventListener('keydown', ev => { if (ev.key === 'Enter') openDrawer(a.name); });
    return tr;
  });
  const foot = el('tr', { class: 'tfoot' },
    el('td', { text: 'Tổng (' + arr.length + ' người)' }),
    el('td', { class: 'num', text: nf(tot.total) }),
    PROF.statuses.map(s => el('td', { class: 'num', text: nf(tot[s.key]) })),
    el('td', { class: 'num', text: tot.total ? pct(tot[PROF.pctKey], tot.total) + '%' : '—' }),
    el('td', { colspan: String(1 + PROF.tags.length) }));
  $('table').replaceChildren(el('thead', {}, head), el('tbody', {}, body), el('tfoot', {}, foot));
}

/* ---------- Danh sách căn của 1 người ---------- */
function openDrawer(name) { state.selected = name; renderDrawer(aggregate(filtered(), state.role)); }
function closeDrawer() { state.selected = null; $('drawer').hidden = true; $('scrim').hidden = true; document.body.classList.remove('lock'); }

function chip(statusKey) {
  const s = STATUS[statusKey];
  return el('span', { class: 'chip ' + s.cls }, el('span', { class: 'chip-icon', 'aria-hidden': 'true', text: s.icon }), s.label);
}

function renderDrawer(people) {
  const a = people.find(x => x.name === state.selected);
  const d = $('drawer');
  if (!a) {
    d.replaceChildren(el('div', { class: 'dhead' }, el('h2', { text: state.selected }), el('button', { class: 'btn ghost', onclick: closeDrawer, text: 'Đóng' })),
      el('p', { class: 'muted pad', text: 'Không có căn nào của người này khớp bộ lọc hiện tại.' }));
    d.hidden = false; $('scrim').hidden = false; return;
  }
  const order = Object.fromEntries(PROF.drawerOrder.map((k, i) => [k, i]));
  const list = a.projects.slice().sort((x, y) => order[x.status] - order[y.status] || ((y.received && y.received.ts) || 0) - ((x.received && x.received.ts) || 0));
  const rows = list.map(p => {
    const notes = [...p.tags.map(t => el('span', { class: 'tag', text: t })),
      p.freeNote ? el('span', { class: 'note', text: p.freeNote }) : null,
      ...p.remarks.map(r => el('span', { class: 'note', text: r.label + ': ' + r.text }))];
    const isFinal = PROF.finalKey && p.status === PROF.finalKey;
    return el('tr', {},
      el('td', {}, el('div', { class: 'pn', text: p.name }), el('div', { class: 'sub', text: [p.floors, p.client, p.jp].filter(Boolean).join(' · ') + ' · dòng ' + p.row })),
      el('td', {}, chip(p.status)),
      el('td', { class: 'nowrap', text: fmtDate(p.received) }),
      el('td', {}, isFinal ? '—' : (p.last ? el('div', {}, el('div', { text: p.last.label }),
        el('div', { class: 'sub', text: fmtDate(p.last.date) + (p.last.approx ? ' (dự kiến)' : '') + (p.ball === 'client' ? ' · chờ khách' : ' · team xử lý') })) : 'Chưa có mốc')),
      el('td', {}, el('div', { class: 'sub', text: state.role === 'vn' ? 'Checker: ' + (p.checker || '—') : 'VN: ' + (p.vn || '—') })),
      el('td', {}, notes));
  });
  d.replaceChildren(
    el('div', { class: 'dhead' }, el('div', {}, el('h2', { text: a.name }), el('div', { class: 'sub', text: ROLE_LABEL[state.role] + ' · ' + nf(a.total) + ' căn (theo bộ lọc hiện tại)' })),
      el('button', { class: 'btn ghost', onclick: closeDrawer, text: 'Đóng (Esc)' })),
    el('div', { class: 'dsum' }, PROF.statuses.map(s => el('span', { class: 'lg' }, chip(s.key), el('strong', { text: nf(a[s.key]) })))),
    el('div', { class: 'dscroll' }, el('table', { class: 'dtable' },
      el('thead', {}, el('tr', {}, ['Căn', 'Trạng thái', 'Nhận', 'Bước hiện tại', state.role === 'vn' ? 'Checker' : 'VN', 'Tag / ghi chú'].map(h => el('th', { scope: 'col', text: h })))),
      el('tbody', {}, rows))));
  d.hidden = false; $('scrim').hidden = false; document.body.classList.add('lock');
}

/* ---------- Kiểm tra dữ liệu ---------- */
function renderChecks() {
  const I = DATA.issues;
  const isWO = DATA.profile === 'wo';
  const li = (...kids) => el('li', {}, kids);
  const topList = (map, n) => [...map.entries()].sort((a, b) => b[1] - a[1]).slice(0, n).map(([t, c]) => t + ' (' + c + ')').join(' · ');
  const items = [];
  items.push(li('Cột Checker để trống: ', el('strong', { text: nf(I.noChecker.length) }), ' căn → hiện ở nhóm "' + UNASSIGNED + '".'));
  if (I.noVN.length) items.push(li('Cột VN để trống: ', el('strong', { text: nf(I.noVN.length) }), ' căn → hiện ở nhóm "' + UNASSIGNED + '".'));
  const nRemarks = [...I.remarks.values()].reduce((s, v) => s + v, 0);
  if (nRemarks) items.push(li('Chữ nằm trong ô ngày (không đọc được thành ngày, đã tách ra làm ghi chú): ', el('strong', { text: nf(nRemarks) }), ' ô. Hay gặp: ', topList(I.remarks, 8) + '.'));
  if (I.approx) items.push(li('Ngày có dấu "?" (dự kiến): ', el('strong', { text: nf(I.approx) }), ' ô, vẫn tính là ngày đó và ghi "dự kiến" trong danh sách căn.'));
  if (I.mmdd) items.push(li('Ô ngày viết dạng "0610": ', el('strong', { text: nf(I.mmdd) }), ' ô, đã đọc là tháng 06 ngày 10.'));
  if (I.yearRolled) items.push(li('Ngày không ghi năm mà sớm hơn ngày nhận hơn 90 ngày: ', el('strong', { text: nf(I.yearRolled) }), ' ô, đã tính là năm sau.'));
  if (I.sentBeforeRecv.length) items.push(li('Ngày gửi trước ngày nhận trong cùng vòng: ', el('strong', { text: nf(I.sentBeforeRecv.length) }), ' căn – ', I.sentBeforeRecv.slice(0, 5).map(x => x.name + ' ' + x.round + ' (dòng ' + x.row + ')').join(', ') + (I.sentBeforeRecv.length > 5 ? ' …' : '')));
  if (I.nameVariants.size) items.push(li('Tên đã tự gộp vì chỉ khác dấu/khoảng trắng: ', [...I.nameVariants.entries()].map(([k, v]) => k + ' → ' + v).join('; ') + '.'));
  items.push(li('Tên khác nhau nhưng có thể là cùng một người (trang không tự gộp): hãy xem danh sách ở dropdown "Chọn người". Muốn gộp, sửa ALIASES ở đầu phần code của file.'));
  if (isWO && I.redDone.length) items.push(li('Căn đã xong (xanh) nhưng còn ô tô đỏ: ', el('strong', { text: nf(I.redDone.length) }), ' căn – tính là Hoàn thành.'));
  if (isWO && I.yellowRows.length) items.push(li('Căn có ô tô vàng (màu này không có trong chú thích, không dùng để tính trạng thái): ', el('strong', { text: nf(I.yellowRows.length) }), ' căn.'));
  if (isWO && I.unknownNotes.size) items.push(li('Ghi chú cột 注意 ngoài các tag đã nhận diện (vẫn hiện trong danh sách căn): ', el('strong', { text: nf(I.unknownNotes.size) }), ' loại.'));
  if (!isWO) {
    const n = DATA.projects.filter(p => p.note).length;
    items.push(li('Cột 備考 (ghi chú) có nội dung ở ', el('strong', { text: nf(n) }), ' căn, hiện trong danh sách căn của từng người.'));
  }
  for (const s of I.otherSheets) items.push(li('Sheet "' + s.name + '" cũng có bảng cùng dạng (' + nf(s.rows) + ' căn) nhưng chưa được đọc, trang chỉ đọc sheet "' + DATA.sheetName + '".'));
  items.push(li(isWO
    ? 'Cách tính trạng thái: ô tên căn tô xanh = Hoàn thành; chưa xanh và có ô đỏ = Gấp; có ô cam hoặc chữ "hủy / tạm dừng / STOP" = Dừng; còn lại = Đang làm.'
    : 'Cách tính trạng thái (không dùng màu ô): có chữ STOP / cancel / hủy / tạm dừng trong tên căn hoặc ghi chú = Dừng; có ngày ở vòng 検査 CB = Đã tới 検査 CB; đã có ít nhất một mốc sau 受理 (チェック図, 本UP, CBK…) = Đang làm; chỉ có ngày 受理 = Mới nhận.'));
  $('checks-body').replaceChildren(el('ul', { class: 'checks' }, items));
}

/* ---------- Khởi tạo ---------- */
function init() {
  $('file').addEventListener('change', e => { loadFile(e.target.files[0]); e.target.value = ''; });
  $('file2').addEventListener('change', e => { loadFile(e.target.files[0]); e.target.value = ''; });
  for (const b of document.querySelectorAll('#role button')) b.addEventListener('click', () => {
    state.role = b.dataset.role; state.person = ''; state.selected = null; closeDrawer();
    if (DATA) { buildPersonOptions(); render(); }
  });
  const bind = (id, key) => $(id).addEventListener('change', e => { state[key] = e.target.value; render(); });
  bind('f-person', 'person'); bind('f-month', 'month'); bind('f-client', 'client'); bind('f-floors', 'floors'); bind('f-status', 'status');
  let t;
  $('q').addEventListener('input', e => { clearTimeout(t); t = setTimeout(() => { state.q = e.target.value; render(); }, 150); });
  $('reset').addEventListener('click', () => {
    Object.assign(state, { person: '', month: '', client: '', floors: '', status: '', q: '' });
    for (const id of ['f-person', 'f-month', 'f-client', 'f-floors', 'f-status']) $(id).value = '';
    $('q').value = ''; render();
  });
  $('scrim').addEventListener('click', closeDrawer);
  document.addEventListener('keydown', e => { if (e.key === 'Escape') closeDrawer(); });
  addEventListener('dragover', e => { e.preventDefault(); document.body.classList.add('dragging'); });
  addEventListener('dragleave', e => { if (!e.relatedTarget) document.body.classList.remove('dragging'); });
  addEventListener('drop', e => { e.preventDefault(); document.body.classList.remove('dragging'); loadFile(e.dataTransfer.files[0]); });
  addEventListener('scroll', hideTip, { passive: true });
}
init();
