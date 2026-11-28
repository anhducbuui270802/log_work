'use strict';
/* ===== Đọc & chuẩn hóa sheet 予定 từ workbook ExcelJS ===== */

/* Chỉnh tay ở đây nếu muốn gộp 2 cách viết tên thành một người.
   Ví dụ: { 'Nhat Vu': 'N.Vũ' }  (khóa = tên trong Excel, giá trị = tên hiển thị) */
const ALIASES = {};

const DONE_THEME = 9;            // màu nền xanh (theme 9) ở cột tên căn = đã xong (A1 trong chú thích)
const RED_ARGB = 'FFFF0000';     // đỏ = 急ぎ (gấp)
const ORANGE_ARGB = 'FFFFC000';  // cam = 停止 (dừng)
const YELLOW_ARGB = 'FFFFFF00';  // vàng: có trong dữ liệu nhưng không có trong chú thích

const ROUNDS = [
  ['CBW1', 12, 13, 'cb'], ['CBW2', 14, 15, 'cb'],
  ['CBO1', 16, 17, 'cb'], ['CBO2', 18, 19, 'cb'], ['CBO3', 20, 21, 'cb'], ['CBO4', 22, 23, 'cb'],
  ['検査 CB1', 24, 25, 'inspect'], ['検査 CB2', 26, 27, 'inspect'], ['検査 CB3', 28, 29, 'inspect'],
];

const EVENTS = [
  { col: 9, label: '受理 (nhận căn)', kind: 'recv', round: null },
  { col: 10, label: '検討 gửi', kind: 'sent', round: null },
  { col: 11, label: '検討 kết quả', kind: 'result', round: null },
];
ROUNDS.forEach((r, i) => {
  EVENTS.push({ col: r[1], label: r[0] + ' nhận', kind: 'recv', round: i });
  EVENTS.push({ col: r[2], label: r[0] + ' gửi', kind: 'sent', round: i });
});

function stripAccents(s) {
  return String(s).normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/đ/g, 'd').replace(/Đ/g, 'D');
}

function rawValue(cell) {
  const v = cell.value;
  if (v == null) return null;
  if (v instanceof Date) return v;
  if (typeof v === 'object') {
    if (Array.isArray(v.richText)) return v.richText.map(t => t.text).join('');
    if ('error' in v) return null;
    if ('result' in v) return v.result == null ? null : (v.result instanceof Date ? v.result : v.result);
    if (v.text != null) return String(v.text);
    if (v.hyperlink) return String(v.hyperlink);
    return null;
  }
  return v;
}

function textOf(cell) {
  const v = rawValue(cell);
  if (v == null) return '';
  if (v instanceof Date) return '';
  return String(v).replace(/[　\s]+/g, ' ').trim();
}

function validMD(m, d) { return m >= 1 && m <= 12 && d >= 1 && d <= 31; }

/* Trả về { date: {ts,y,m,d}|null, remark: string|'' , fromMMDD: bool } */
function parseDateCell(v, year) {
  if (v == null) return { date: null, remark: '' };
  if (v instanceof Date) {
    const y = v.getUTCFullYear(), m = v.getUTCMonth() + 1, d = v.getUTCDate();
    return { date: { ts: Date.UTC(y, m - 1, d), y, m, d }, remark: '' };
  }
  if (typeof v === 'number') {
    const s = String(Math.trunc(v)).padStart(4, '0');
    const m = +s.slice(0, 2), d = +s.slice(2);
    if (s.length === 4 && validMD(m, d)) return { date: { ts: Date.UTC(year, m - 1, d), y: year, m, d }, remark: '', fromMMDD: true };
    return { date: null, remark: String(v) };
  }
  const s = String(v).replace(/[　\s]+/g, ' ').trim();
  if (!s) return { date: null, remark: '' };
  let mt = s.match(/^(\d{1,2})\s*[\/\-.]\s*(\d{1,2})(?!\d)\s*(.*)$/);
  if (mt) {
    const m = +mt[1], d = +mt[2];
    if (validMD(m, d)) return { date: { ts: Date.UTC(year, m - 1, d), y: year, m, d }, remark: mt[3].trim() };
  }
  mt = s.match(/^(\d{2})(\d{2})$/);
  if (mt) {
    const m = +mt[1], d = +mt[2];
    if (validMD(m, d)) return { date: { ts: Date.UTC(year, m - 1, d), y: year, m, d }, remark: '', fromMMDD: true };
  }
  return { date: null, remark: s };
}

/* Gom các cách viết của tag 注意 về một tên chuẩn */
function extractTags(text) {
  const out = { tags: [], free: '' };
  if (!text) return out;
  let t = stripAccents(text).toLowerCase();
  const found = new Set();
  t = t.replace(/\b(?:ddc|dcap|ddcap)\s*([123])(?!\d)/g, (_, n) => { found.add('DDC' + n); return ' '; });
  t = t.replace(/evol\w*/g, () => { found.add('Evoltz'); return ' '; });
  t = t.replace(/nlmt/g, () => { found.add('NLMT'); return ' '; });
  t = t.replace(/\bk3\b/g, () => { found.add('K3'); return ' '; });
  t = t.replace(/gl\s*-?\s*300/g, () => { found.add('GL-300'); return ' '; });
  const left = t.replace(/\bco\b/g, ' ').replace(/[\s,;\/+&.]+/g, '');
  out.tags = [...found];
  if (left) out.free = text;
  return out;
}

function personKey(s) { return stripAccents(s).toLowerCase().replace(/[\s.\-_]/g, ''); }

function fillKind(cell) {
  const f = cell.fill;
  if (!f || f.type !== 'pattern' || !f.fgColor) return null;
  const c = f.fgColor;
  if (c.argb === RED_ARGB) return 'red';
  if (c.argb === ORANGE_ARGB) return 'orange';
  if (c.argb === YELLOW_ARGB) return 'yellow';
  if (c.theme === DONE_THEME) return 'done';
  return null;
}

function findSheet(wb) {
  for (const ws of wb.worksheets) {
    for (let r = 1; r <= 20; r++) {
      if (textOf(ws.getCell(r, 1)) === 'STT' && textOf(ws.getCell(r, 2)).includes('物件')) return { ws, hdr: r };
    }
  }
  throw new Error('Không tìm thấy bảng lịch (hàng tiêu đề có "STT" ở cột A và "物件名" ở cột B).');
}

function parseWorkbook(wb) {
  const { ws, hdr } = findSheet(wb);
  const title = textOf(ws.getCell(hdr - 1, 1));
  const ym = title.match(/20\d\d/);
  const year = ym ? +ym[0] : new Date().getFullYear();
  const start = hdr + 2;

  const issues = {
    remarks: new Map(),       // chữ nằm trong ô ngày -> số lần
    mmdd: 0,                  // ô ngày dạng "0610" được đọc là 10/6
    sentBeforeRecv: [],       // gửi trước nhận trong cùng vòng
    noVN: [], noChecker: [],
    unknownNotes: new Map(),  // ghi chú 注意 không nhận ra là tag
    yellowRows: [], redDone: [],
    otherYears: 0,
    nameVariants: new Map(),
  };
  const projects = [];

  ws.eachRow({ includeEmpty: false }, (row, r) => {
    if (r < start) return;
    const name = textOf(row.getCell(2));
    if (!name) return;

    const getName = c => {
      const raw = textOf(row.getCell(c));
      return ALIASES[raw] || raw;
    };
    const p = {
      row: r,
      stt: rawValue(row.getCell(1)),
      name,
      floors: textOf(row.getCell(3)),
      client: textOf(row.getCell(4)),
      jp: textOf(row.getCell(5)),
      vn: getName(6),
      mail: getName(7),
      checker: getName(8),
      events: [],
      remarks: [],
      tags: [],
      note: '',
      cbRounds: 0,
      received: null,
    };

    // ngày + ghi chú trong ô ngày
    const roundSeen = new Set();
    const roundDates = {};
    for (const ev of EVENTS) {
      const cell = row.getCell(ev.col);
      const pd = parseDateCell(rawValue(cell), year);
      if (pd.fromMMDD) issues.mmdd++;
      if (pd.remark) {
        p.remarks.push({ label: ev.label, text: pd.remark });
        issues.remarks.set(pd.remark, (issues.remarks.get(pd.remark) || 0) + 1);
      }
      if (pd.date) {
        if (pd.date.y !== year) issues.otherYears++;
        p.events.push({ label: ev.label, kind: ev.kind, round: ev.round, col: ev.col, date: pd.date });
        if (ev.round != null) {
          roundSeen.add(ev.round);
          (roundDates[ev.round] = roundDates[ev.round] || {})[ev.kind] = pd.date;
        }
        if (ev.col === 9) p.received = pd.date;
      } else if (ev.round != null && pd.remark) {
        roundSeen.add(ev.round);
      }
    }
    for (const k of Object.keys(roundDates)) {
      const rd = roundDates[k];
      if (rd.recv && rd.sent && rd.sent.ts < rd.recv.ts) {
        issues.sentBeforeRecv.push({ row: r, name, round: ROUNDS[k][0] });
      }
    }
    p.cbRounds = [...roundSeen].filter(i => ROUNDS[i][3] === 'cb').length;

    // tag / ghi chú
    const noteText = textOf(row.getCell(30));
    p.note = noteText;
    const ex = extractTags(noteText);
    p.tags = ex.tags;
    if (ex.free) {
      p.freeNote = ex.free;
      issues.unknownNotes.set(ex.free, (issues.unknownNotes.get(ex.free) || 0) + 1);
    }

    // màu ô
    let hasRed = false, hasOrange = false, hasYellow = false;
    for (let c = 1; c <= 30; c++) {
      const k = fillKind(row.getCell(c));
      if (k === 'red') hasRed = true;
      else if (k === 'orange') hasOrange = true;
      else if (k === 'yellow') hasYellow = true;
    }
    const done = fillKind(row.getCell(2)) === 'done';
    p.flags = { red: hasRed, orange: hasOrange, yellow: hasYellow };

    // trạng thái
    const allText = stripAccents([noteText, ...p.remarks.map(x => x.text)].join(' ')).toLowerCase();
    const stoppedText = /\bhuy\b|tam dung|\bstop\b/.test(allText);
    if (stoppedText || hasOrange) p.status = 'stopped';
    else if (done) p.status = 'done';
    else if (hasRed) p.status = 'urgent';
    else p.status = 'doing';
    if (done && hasRed) issues.redDone.push({ row: r, name });
    if (hasYellow) issues.yellowRows.push({ row: r, name });

    // bước hiện tại: mốc có ngày ở cột xa nhất
    let last = null;
    for (const e of p.events) if (!last || e.col > last.col) last = e;
    p.last = last;
    p.ball = !last ? null : (last.kind === 'sent' ? 'client' : 'team');

    if (!p.vn) issues.noVN.push({ row: r, name });
    if (!p.checker) issues.noChecker.push({ row: r, name });
    projects.push(p);
  });

  // Gộp tên chỉ khác dấu / khoảng trắng / dấu chấm (VD "N.Vũ" và "N. Vu")
  for (const role of ['vn', 'mail', 'checker']) {
    const groups = new Map();
    for (const p of projects) {
      const raw = p[role];
      if (!raw) continue;
      const k = personKey(raw);
      if (!groups.has(k)) groups.set(k, new Map());
      const g = groups.get(k);
      g.set(raw, (g.get(raw) || 0) + 1);
    }
    const canon = new Map();
    for (const [k, g] of groups) {
      const best = [...g.entries()].sort((a, b) => b[1] - a[1])[0][0];
      canon.set(k, best);
      if (g.size > 1) issues.nameVariants.set(role + ': ' + [...g.keys()].join(' | '), best);
    }
    for (const p of projects) if (p[role]) p[role] = canon.get(personKey(p[role]));
  }

  return { projects, year, sheetName: ws.name, issues };
}

if (typeof module !== 'undefined') module.exports = { parseWorkbook, parseDateCell, extractTags, EVENTS, ROUNDS };
