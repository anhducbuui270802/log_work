'use strict';
/* ===== Giao diện dashboard ===== */

const STATUS = {
  done:    { label: 'Hoàn thành', icon: '✓', cls: 's-done' },
  doing:   { label: 'Đang làm',   icon: '●', cls: 's-doing' },
  urgent:  { label: 'Gấp',        icon: '▲', cls: 's-urgent' },
  stopped: { label: 'Dừng / hủy', icon: '‖', cls: 's-stopped' },
};
const STACK_ORDER = ['done', 'doing', 'urgent', 'stopped'];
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
function fmtDate(d) { return d ? d.d + ' thg ' + d.m : '—'; }

let DATA = null;
const state = { role: 'vn', person: '', month: '', client: '', floors: '', status: '', q: '', sort: { key: 'total', dir: -1 }, selected: null };

/* ---------- Tải file ---------- */
function setBusy(on, msg) {
  $('busy').hidden = !on;
  if (msg) $('busy-msg').textContent = msg;
}
function showError(msg) {
  const box = $('error');
  box.textContent = msg;
  box.hidden = !msg;
}

async function loadFile(file) {
  if (!file) return;
  showError('');
  if (!/\.xlsx$/i.test(file.name)) { showError('Chỉ đọc được file .xlsx (không đọc .xls hoặc .csv).'); return; }
  setBusy(true, 'Đang đọc ' + file.name + ' … file lớn nên mất khoảng 5–15 giây.');
  await new Promise(r => requestAnimationFrame(() => setTimeout(r, 40)));
  try {
    const buf = await file.arrayBuffer();
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(buf, { ignoreNodes: ['dataValidations'] });
    const res = parseWorkbook(wb);
    if (!res.projects.length) throw new Error('Tìm thấy bảng nhưng không có dòng dữ liệu nào.');
    DATA = Object.assign(res, { fileName: file.name });
    Object.assign(state, { person: '', month: '', client: '', floors: '', status: '', q: '', selected: null });
    $('q').value = '';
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
  fillSelect($('f-status'), STACK_ORDER.map(k => [k, STATUS[k].label]), 'Tất cả trạng thái');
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
      a = { name: key, total: 0, done: 0, doing: 0, urgent: 0, stopped: 0, cb: 0, ddc3: 0, evoltz: 0, months: new Array(13).fill(0), projects: [] };
      map.set(key, a);
    }
    a.total++; a[p.status]++; a.cb += p.cbRounds;
    if (p.tags.includes('DDC3')) a.ddc3++;
    if (p.tags.includes('Evoltz')) a.evoltz++;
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

  $('fileinfo').textContent = DATA.fileName + ' · sheet ' + DATA.sheetName + ' · ' + nf(list.length) + ' / ' + nf(DATA.projects.length) + ' căn đang xem';
  for (const b of document.querySelectorAll('#role button')) b.setAttribute('aria-pressed', String(b.dataset.role === state.role));
  const rl = ROLE_LABEL[state.role];
  $('bars-title').textContent = 'Số căn theo ' + rl;
  $('heat-title').textContent = 'Căn nhận theo tháng · ' + rl;
  $('table-title').textContent = 'Bảng tổng hợp theo ' + rl;

  renderKpis(list);
  renderBars(people);
  renderHeat(people);
  renderTable(people);
  renderChecks();
  if (state.selected != null) renderDrawer(people);
}

function renderKpis(list) {
  const c = { done: 0, doing: 0, urgent: 0, stopped: 0 };
  for (const p of list) c[p.status]++;
  const box = $('kpis');
  box.replaceChildren(
    el('div', { class: 'tile hero' }, el('div', { class: 'tile-lab', text: 'Tổng số căn' }), el('div', { class: 'hero-val', text: nf(list.length) }),
      el('div', { class: 'tile-sub', text: list.length ? pct(c.done, list.length) + '% đã hoàn thành' : '—' })),
    ...STACK_ORDER.map(k => el('div', { class: 'tile' },
      el('div', { class: 'tile-lab' }, el('span', { class: 'chip-icon ' + STATUS[k].cls, text: STATUS[k].icon }), STATUS[k].label),
      el('div', { class: 'tile-val', text: nf(c[k]) }),
      el('div', { class: 'tile-sub', text: list.length ? pct(c[k], list.length) + '% tổng số' : '—' }))));
}

function renderBars(people) {
  const box = $('bars');
  const arr = byTotal(people);
  if (!arr.length) { box.replaceChildren(el('p', { class: 'muted', text: 'Không có căn nào khớp bộ lọc.' })); return; }
  const max = Math.max(...arr.map(a => a.total));
  const rows = arr.map(a => {
    const frac = a.total / max;
    const segs = STACK_ORDER.filter(k => a[k] > 0).map(k => {
      const s = el('div', { class: 'seg ' + STATUS[k].cls, style: 'flex:' + a[k] + ' 1 0' });
      s.addEventListener('pointermove', ev => showTip(ev, a.name, [{ cls: STATUS[k].cls, value: nf(a[k]), label: STATUS[k].label + ' (' + pct(a[k], a.total) + '%)' }, { value: nf(a.total), label: 'tổng số căn' }]));
      s.addEventListener('pointerleave', hideTip);
      return s;
    });
    const row = el('div', { class: 'brow', tabindex: '0', role: 'button',
      'aria-label': a.name + ': ' + a.total + ' căn, ' + a.done + ' xong, ' + a.doing + ' đang làm, ' + a.urgent + ' gấp, ' + a.stopped + ' dừng. Mở danh sách căn.' },
      el('span', { class: 'bname', title: a.name, text: a.name }),
      el('div', { class: 'btrack' },
        el('div', { class: 'bar', style: 'width:calc((100% - 44px) * ' + frac.toFixed(4) + ')' }, segs),
        el('span', { class: 'bval', text: nf(a.total) })));
    row.addEventListener('click', () => openDrawer(a.name));
    row.addEventListener('keydown', ev => { if (ev.key === 'Enter' || ev.key === ' ') { ev.preventDefault(); openDrawer(a.name); } });
    focusTip(row, a.name, [{ value: nf(a.total), label: 'tổng số căn' }, ...STACK_ORDER.map(k => ({ cls: STATUS[k].cls, value: nf(a[k]), label: STATUS[k].label }))]);
    return row;
  });
  const legend = el('div', { class: 'legend' }, STACK_ORDER.map(k => el('span', { class: 'lg' }, el('span', { class: 'sw ' + STATUS[k].cls }), STATUS[k].label)));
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

const COLS = [
  { key: 'name', label: 'Người', num: false, get: a => a.name },
  { key: 'total', label: 'Tổng', get: a => a.total },
  { key: 'done', label: 'Xong', get: a => a.done },
  { key: 'doing', label: 'Đang làm', get: a => a.doing },
  { key: 'urgent', label: 'Gấp', get: a => a.urgent },
  { key: 'stopped', label: 'Dừng/hủy', get: a => a.stopped },
  { key: 'pct', label: '% xong', get: a => (a.total ? a.done / a.total : 0), fmt: v => Math.round(v * 100) + '%' },
  { key: 'cb', label: 'Vòng CB TB', title: 'Số vòng CBW/CBO trung bình mỗi căn', get: a => (a.total ? a.cb / a.total : 0), fmt: v => v.toFixed(1).replace('.', ',') },
  { key: 'ddc3', label: 'DDC3', get: a => a.ddc3 },
  { key: 'evoltz', label: 'Evoltz', get: a => a.evoltz },
];

function renderTable(people) {
  const { key, dir } = state.sort;
  const col = COLS.find(c => c.key === key) || COLS[1];
  const arr = people.slice().sort((a, b) => {
    const ua = a.name === UNASSIGNED, ub = b.name === UNASSIGNED;
    if (ua !== ub) return ua ? 1 : -1;
    const va = col.get(a), vb = col.get(b);
    const r = typeof va === 'string' ? va.localeCompare(vb) : va - vb;
    return (r || a.name.localeCompare(b.name)) * (col.key === 'name' ? dir : dir);
  });
  const head = el('tr', {}, COLS.map(c => el('th', { class: c.key === 'name' ? '' : 'num', scope: 'col', 'aria-sort': c.key === key ? (dir > 0 ? 'ascending' : 'descending') : 'none', title: c.title },
    el('button', { class: 'sortbtn', onclick: () => { state.sort = { key: c.key, dir: c.key === key ? -dir : (c.key === 'name' ? 1 : -1) }; renderTable(people); } },
      c.label, c.key === key ? el('span', { class: 'arrow', text: dir > 0 ? ' ▲' : ' ▼' }) : null))));
  const tot = { total: 0, done: 0, doing: 0, urgent: 0, stopped: 0 };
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
    el('td', { class: 'num', text: nf(tot.total) }), el('td', { class: 'num', text: nf(tot.done) }), el('td', { class: 'num', text: nf(tot.doing) }),
    el('td', { class: 'num', text: nf(tot.urgent) }), el('td', { class: 'num', text: nf(tot.stopped) }),
    el('td', { class: 'num', text: tot.total ? pct(tot.done, tot.total) + '%' : '—' }), el('td', { colspan: '3' }));
  $('table').replaceChildren(el('thead', {}, head), el('tbody', {}, body), el('tfoot', {}, foot));
}

/* ---------- Danh sách căn của 1 người ---------- */
function openDrawer(name) { state.selected = name; renderDrawer(aggregate(filtered(), state.role)); }
function closeDrawer() { state.selected = null; $('drawer').hidden = true; $('scrim').hidden = true; document.body.classList.remove('lock'); }

function chip(status) {
  const s = STATUS[status];
  return el('span', { class: 'chip ' + s.cls }, el('span', { class: 'chip-icon', 'aria-hidden': 'true', text: s.icon }), s.label);
}

function renderDrawer(people) {
  const a = people.find(x => x.name === state.selected);
  const d = $('drawer');
  if (!a) { // người này không còn khớp bộ lọc
    d.replaceChildren(el('div', { class: 'dhead' }, el('h2', { text: state.selected }), el('button', { class: 'btn ghost', onclick: closeDrawer, text: 'Đóng' })),
      el('p', { class: 'muted pad', text: 'Không có căn nào của người này khớp bộ lọc hiện tại.' }));
    d.hidden = false; $('scrim').hidden = false; return;
  }
  const order = { urgent: 0, doing: 1, stopped: 2, done: 3 };
  const list = a.projects.slice().sort((x, y) => order[x.status] - order[y.status] || ((y.received && y.received.ts) || 0) - ((x.received && x.received.ts) || 0));
  const rows = list.map(p => {
    const notes = [...p.tags.map(t => el('span', { class: 'tag', text: t })),
      p.freeNote ? el('span', { class: 'note', text: p.freeNote }) : null,
      ...p.remarks.map(r => el('span', { class: 'note', text: r.label + ': ' + r.text }))];
    return el('tr', {},
      el('td', {}, el('div', { class: 'pn', text: p.name }), el('div', { class: 'sub', text: [p.floors, p.client, p.jp].filter(Boolean).join(' · ') + ' · dòng ' + p.row })),
      el('td', {}, chip(p.status)),
      el('td', { class: 'nowrap', text: fmtDate(p.received) }),
      el('td', {}, p.status === 'done' ? '—' : (p.last ? el('div', {}, el('div', { text: p.last.label }), el('div', { class: 'sub', text: fmtDate(p.last.date) + (p.ball === 'client' ? ' · chờ khách' : ' · team xử lý') })) : 'Chưa có mốc')),
      el('td', {}, el('div', { class: 'sub', text: state.role === 'vn' ? 'Checker: ' + (p.checker || '—') : 'VN: ' + (p.vn || '—') })),
      el('td', {}, notes));
  });
  d.replaceChildren(
    el('div', { class: 'dhead' }, el('div', {}, el('h2', { text: a.name }), el('div', { class: 'sub', text: ROLE_LABEL[state.role] + ' · ' + nf(a.total) + ' căn (theo bộ lọc hiện tại)' })),
      el('button', { class: 'btn ghost', onclick: closeDrawer, text: 'Đóng (Esc)' })),
    el('div', { class: 'dsum' }, STACK_ORDER.map(k => el('span', { class: 'lg' }, chip(k), el('strong', { text: nf(a[k]) })))),
    el('div', { class: 'dscroll' }, el('table', { class: 'dtable' },
      el('thead', {}, el('tr', {}, ['Căn', 'Trạng thái', 'Nhận', 'Bước hiện tại', state.role === 'vn' ? 'Checker' : 'VN', 'Tag / ghi chú'].map(h => el('th', { scope: 'col', text: h })))),
      el('tbody', {}, rows))));
  d.hidden = false; $('scrim').hidden = false; document.body.classList.add('lock');
}

/* ---------- Kiểm tra dữ liệu ---------- */
function renderChecks() {
  const I = DATA.issues;
  const li = (...kids) => el('li', {}, kids);
  const topList = (map, n) => [...map.entries()].sort((a, b) => b[1] - a[1]).slice(0, n).map(([t, c]) => t + ' (' + c + ')').join(' · ');
  const items = [];
  items.push(li('Cột Checker để trống: ', el('strong', { text: nf(I.noChecker.length) }), ' căn → hiện ở nhóm "' + UNASSIGNED + '".'));
  if (I.noVN.length) items.push(li('Cột VN để trống: ', el('strong', { text: nf(I.noVN.length) }), ' căn.'));
  items.push(li('Chữ nằm trong ô ngày (không đọc được thành ngày, đã tách ra làm ghi chú): ', el('strong', { text: nf([...I.remarks.values()].reduce((s, v) => s + v, 0)) }), ' ô. Hay gặp: ', topList(I.remarks, 8) + '.'));
  if (I.mmdd) items.push(li('Ô ngày viết dạng "0610": ', el('strong', { text: nf(I.mmdd) }), ' ô, đã đọc là tháng 06 ngày 10.'));
  if (I.sentBeforeRecv.length) items.push(li('Ngày gửi trước ngày nhận trong cùng vòng: ', el('strong', { text: nf(I.sentBeforeRecv.length) }), ' căn – ', I.sentBeforeRecv.slice(0, 5).map(x => x.name + ' ' + x.round + ' (dòng ' + x.row + ')').join(', ') + (I.sentBeforeRecv.length > 5 ? ' …' : '')));
  if (I.nameVariants.size) items.push(li('Tên đã tự gộp vì chỉ khác dấu/khoảng trắng: ', [...I.nameVariants.entries()].map(([k, v]) => k + ' → ' + v).join('; ') + '.'));
  items.push(li('Tên khác nhau nhưng có thể là cùng một người (script không tự gộp): hãy xem danh sách Checker/VN ở bảng trên, ví dụ N.Vũ và Nhat Vu. Muốn gộp, sửa ALIASES trong file.'));
  if (I.redDone.length) items.push(li('Căn đã xong (xanh) nhưng còn ô tô đỏ: ', el('strong', { text: nf(I.redDone.length) }), ' căn – tính là Hoàn thành.'));
  if (I.yellowRows.length) items.push(li('Căn có ô tô vàng (màu này không có trong chú thích, không dùng để tính trạng thái): ', el('strong', { text: nf(I.yellowRows.length) }), ' căn.'));
  if (I.unknownNotes.size) items.push(li('Ghi chú cột 注意 ngoài các tag đã nhận diện (vẫn hiện trong danh sách căn): ', el('strong', { text: nf(I.unknownNotes.size) }), ' loại.'));
  items.push(li('Cách tính trạng thái: ô tên căn tô xanh = Hoàn thành; chưa xanh và có ô đỏ = Gấp; có ô cam hoặc chữ "hủy / tạm dừng / STOP" = Dừng; còn lại = Đang làm.'));
  $('checks-body').replaceChildren(el('ul', { class: 'checks' }, items));
}

/* ---------- Khởi tạo ---------- */
function init() {
  $('file').addEventListener('change', e => { loadFile(e.target.files[0]); e.target.value = ''; });
  $('file2').addEventListener('change', e => { loadFile(e.target.files[0]); e.target.value = ''; });
  for (const b of document.querySelectorAll('#role button')) b.addEventListener('click', () => { state.role = b.dataset.role; state.person = ''; state.selected = null; closeDrawer(); buildPersonOptions(); render(); });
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
