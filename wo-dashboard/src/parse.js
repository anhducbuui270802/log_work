'use strict';
/* ===== Đọc & chuẩn hóa bảng lịch từ workbook ExcelJS =====
   Hỗ trợ 2 loại file, tự nhận theo hàng tiêu đề:
   - "wo": file WO (có CBW / CBO) — trạng thái lấy theo màu ô tên căn
   - "jb": file JIBANNET (có CBK / 本UP) — KHÔNG dùng màu, trạng thái theo mốc đã có ngày */

/* Chỉnh tay ở đây nếu muốn gộp 2 cách viết tên thành một người.
   Ví dụ: { 'Nhat Vu': 'N.Vũ' }  (khóa = tên trong Excel, giá trị = tên hiển thị) */
const ALIASES = {};

const DONE_THEME = 9;            // (WO) nền xanh theme 9 ở cột tên căn = đã xong
const RED_ARGB = 'FFFF0000';     // (WO) đỏ = gấp
const ORANGE_ARGB = 'FFFFC000';  // (WO) cam = dừng
const YELLOW_ARGB = 'FFFFFF00';  // (WO) vàng: không có trong chú thích
const DAY = 86400000;

function stripAccents(s) {
  return String(s).normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/đ/g, 'd').replace(/Đ/g, 'D');
}
const norm = s => String(s == null ? '' : s).replace(/[\s　]+/g, '');

function rawValue(cell) {
  const v = cell.value;
  if (v == null) return null;
  if (v instanceof Date) return v;
  if (typeof v === 'object') {
    if (Array.isArray(v.richText)) return v.richText.map(t => t.text).join('');
    if ('error' in v) return null;
    if ('result' in v) return v.result == null ? null : v.result;
    if (v.text != null) return String(v.text);
    if (v.hyperlink) return String(v.hyperlink);
    return null;
  }
  return v;
}

function textOf(cell) {
  const v = rawValue(cell);
  if (v == null || v instanceof Date) return '';
  return String(v).replace(/[　\s]+/g, ' ').trim();
}

function validMD(m, d) { return m >= 1 && m <= 12 && d >= 1 && d <= 31; }

/* Trả về { date: {ts,y,m,d}|null, remark, fromMMDD, fromText } */
function parseDateCell(v, year) {
  if (v == null) return { date: null, remark: '' };
  if (v instanceof Date) {
    const y = v.getUTCFullYear(), m = v.getUTCMonth() + 1, d = v.getUTCDate();
    return { date: { ts: Date.UTC(y, m - 1, d), y, m, d }, remark: '' };
  }
  const mk = (m, d, extra) => Object.assign({ date: { ts: Date.UTC(year, m - 1, d), y: year, m, d }, remark: '', fromText: true }, extra);
  if (typeof v === 'number') {
    const s = String(Math.trunc(v)).padStart(4, '0');
    const m = +s.slice(0, 2), d = +s.slice(2);
    if (s.length === 4 && validMD(m, d)) return mk(m, d, { fromMMDD: true });
    return { date: null, remark: String(v) };
  }
  const s = String(v).replace(/[　\s]+/g, ' ').trim();
  if (!s) return { date: null, remark: '' };
  let mt = s.match(/^(\d{1,2})\s*[\/\-.]\s*(\d{1,2})(?!\d)\s*(.*)$/);
  if (mt) {
    const m = +mt[1], d = +mt[2];
    if (validMD(m, d)) return mk(m, d, { remark: mt[3].trim() });
  }
  mt = s.match(/^(\d{2})(\d{2})$/);
  if (mt) {
    const m = +mt[1], d = +mt[2];
    if (validMD(m, d)) return mk(m, d, { fromMMDD: true });
  }
  return { date: null, remark: s };
}

/* Gom các cách viết của tag về một tên chuẩn */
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

/* Tìm các sheet có hàng tiêu đề "STT | 物件名" trong 20 hàng đầu */
function findSheets(wb) {
  const found = [];
  for (const ws of wb.worksheets) {
    for (let r = 1; r <= 20; r++) {
      if (textOf(ws.getCell(r, 1)) === 'STT' && norm(textOf(ws.getCell(r, 2))).includes('物件')) { found.push({ ws, hdr: r }); break; }
    }
  }
  if (!found.length) throw new Error('Không tìm thấy bảng lịch (hàng tiêu đề có "STT" ở cột A và "物件名" ở cột B).');
  return found;
}

/* Xác định loại file và vị trí các cột theo TÊN tiêu đề (2 hàng tiêu đề) */
function buildLayout(ws, hdr) {
  const maxC = 60;
  const T1 = [''], T2 = [''];
  for (let c = 1; c <= maxC; c++) { T1[c] = norm(textOf(ws.getCell(hdr, c))); T2[c] = norm(textOf(ws.getCell(hdr + 1, c))); }
  const all = T1.join('|') + '|' + T2.join('|');
  let profile;
  if (/CB[WO]\d/.test(all)) profile = 'wo';
  else if (/CBK\d|本UP|チェッカー/.test(all)) profile = 'jb';
  else throw new Error('Chưa nhận ra loại file này (không thấy cột CBW/CBO của file WO, cũng không thấy CBK/本UP của file JIBANNET).');

  const find = re => { for (let c = 1; c <= maxC; c++) if (re.test(T1[c]) || re.test(T2[c])) return c; return 0; };
  const L = {
    name: find(/物.*件/) || 2,
    floors: (profile === 'jb' ? find(/仕様/) : 0) || 3,
    client: find(/元請/) || (profile === 'jb' ? 5 : 4),
    jp: profile === 'wo' ? (find(/JP/) || 5) : 0,
    vn: find(/VN担当/) || 6,
    mail: find(/Mail/i) || 7,
    checker: find(/チェッカー|checker/i) || 8,
    recv: find(/^受理$/) || 9,
    note: profile === 'wo' ? (find(/注意/) || 30) : (find(/備考/) || 12),
  };

  // các vòng (CBW1, CBO2, CBK1, 検査 CB1…): mỗi vòng = 2 cột (nhận, gửi); ô tiêu đề gộp nên bỏ cột lặp
  const rounds = [];
  for (let c = 1; c <= maxC; c++) {
    const t = T1[c];
    if (!t || T1[c - 1] === t) continue;
    let m = t.match(/^(CB[WOK]\d)/);
    if (m) rounds.push({ name: m[1], c, group: 'cb' });
    else if ((m = t.match(/^検査CB(\d)/))) rounds.push({ name: '検査 CB' + m[1], c, group: 'inspect' });
  }
  if (!rounds.length) throw new Error('Không tìm thấy cột vòng CB nào trong tiêu đề.');

  // các mốc đơn nằm giữa cột "受理" và vòng đầu tiên (VD: 検討 / 結果, hoặc チェック図 / 本UP)
  const events = [{ col: L.recv, label: '受理 (nhận căn)', kind: 'recv', round: null }];
  const firstRound = rounds[0].c;
  for (let c = L.recv + 1; c < firstRound; c++) {
    if (c === L.note) continue;
    const sub = T2[c] || T1[c];
    if (!sub) continue;
    if (profile === 'wo') {
      if (sub === '検討') events.push({ col: c, label: '検討 gửi', kind: 'sent', round: null });
      else if (sub === '結果') events.push({ col: c, label: '検討 kết quả', kind: 'result', round: null });
      else events.push({ col: c, label: sub, kind: 'sent', round: null });
    } else {
      events.push({ col: c, label: sub, kind: 'sent', round: null });
    }
  }
  rounds.forEach((r, i) => {
    events.push({ col: r.c, label: r.name + ' nhận', kind: 'recv', round: i });
    events.push({ col: r.c + 1, label: r.name + ' gửi', kind: 'sent', round: i });
  });
  events.sort((a, b) => a.col - b.col);
  return { profile, L, events, rounds };
}

const STOP_RE = { wo: /\bhuy\b|tam dung|\bstop\b/, jb: /stop|cancel|cancle|\bhuy\b|tam dung/ };

function parseWorkbook(wb, opts) {
  opts = opts || {};
  const sheets = findSheets(wb);
  const { ws, hdr } = sheets[0];
  const lay = buildLayout(ws, hdr);
  const { profile, L, events: EVENTS, rounds: ROUNDS } = lay;

  // năm: lấy ở dòng tiêu đề phía trên, hoặc trong tên file, hoặc năm hiện tại
  const title = hdr > 1 ? textOf(ws.getCell(hdr - 1, 1)) : '';
  const ym = title.match(/20\d\d/) || String(opts.fileName || '').match(/20\d\d/);
  const year = ym ? +ym[0] : new Date().getFullYear();
  const start = hdr + 2;

  const issues = {
    remarks: new Map(),
    mmdd: 0,
    approx: 0,                // ngày có dấu "?" (dự kiến)
    yearRolled: 0,            // ngày tháng 1,2.. của căn nhận cuối năm → năm sau
    sentBeforeRecv: [],
    noVN: [], noChecker: [],
    unknownNotes: new Map(),
    yellowRows: [], redDone: [],
    nameVariants: new Map(),
    otherSheets: sheets.slice(1).map(s => {
      let n = 0;
      s.ws.eachRow({ includeEmpty: false }, (row, r) => { if (r >= s.hdr + 2 && textOf(row.getCell(2))) n++; });
      return { name: s.ws.name, rows: n };
    }),
  };
  const projects = [];

  ws.eachRow({ includeEmpty: false }, (row, r) => {
    if (r < start) return;
    const name = textOf(row.getCell(L.name));
    if (!name) return;

    const getName = c => { const raw = c ? textOf(row.getCell(c)) : ''; return ALIASES[raw] || raw; };
    const p = {
      row: r, stt: rawValue(row.getCell(1)), name,
      floors: textOf(row.getCell(L.floors)).replace(/^_/, ''),
      client: textOf(row.getCell(L.client)),
      jp: L.jp ? textOf(row.getCell(L.jp)) : '',
      vn: getName(L.vn), mail: getName(L.mail), checker: getName(L.checker),
      events: [], remarks: [], tags: [], note: '', cbRounds: 0, received: null,
    };

    const roundSeen = new Set();
    const roundDates = {};
    for (const ev of EVENTS) {
      const cell = row.getCell(ev.col);
      const pd = parseDateCell(rawValue(cell), year);
      if (pd.fromMMDD) issues.mmdd++;
      // ngày không ghi năm mà sớm hơn ngày nhận > 90 ngày → thuộc năm sau (căn nhận cuối năm)
      if (pd.date && pd.fromText && p.received && pd.date.ts < p.received.ts - 90 * DAY) {
        const d = pd.date;
        pd.date = { ts: Date.UTC(d.y + 1, d.m - 1, d.d), y: d.y + 1, m: d.m, d: d.d };
        issues.yearRolled++;
      }
      let approx = false;
      if (pd.remark === '?') { approx = true; pd.remark = ''; issues.approx++; }
      if (pd.remark) {
        p.remarks.push({ label: ev.label, text: pd.remark });
        issues.remarks.set(pd.remark, (issues.remarks.get(pd.remark) || 0) + 1);
      }
      if (pd.date) {
        p.events.push({ label: ev.label, kind: ev.kind, round: ev.round, col: ev.col, date: pd.date, approx });
        if (ev.round != null) {
          roundSeen.add(ev.round);
          (roundDates[ev.round] = roundDates[ev.round] || {})[ev.kind] = pd.date;
        }
        if (ev.col === L.recv) p.received = pd.date;
      } else if (ev.round != null && pd.remark) {
        roundSeen.add(ev.round);
      }
    }
    for (const k of Object.keys(roundDates)) {
      const rd = roundDates[k];
      if (rd.recv && rd.sent && rd.sent.ts < rd.recv.ts) issues.sentBeforeRecv.push({ row: r, name, round: ROUNDS[k].name });
    }
    p.cbRounds = [...roundSeen].filter(i => ROUNDS[i].group === 'cb').length;

    const noteText = textOf(row.getCell(L.note));
    p.note = noteText;
    const ex = extractTags(noteText);
    p.tags = ex.tags;
    if (ex.free) {
      p.freeNote = ex.free;
      issues.unknownNotes.set(ex.free, (issues.unknownNotes.get(ex.free) || 0) + 1);
    }

    // trạng thái
    const stopText = stripAccents([noteText, ...p.remarks.map(x => x.text), profile === 'jb' ? name : ''].join(' ')).toLowerCase();
    const stopped = STOP_RE[profile].test(stopText);
    p.flags = { red: false, orange: false, yellow: false };
    if (profile === 'wo') {
      // WO: dùng màu ô như đã thống nhất
      for (let c = 1; c <= 30; c++) {
        const k = fillKind(row.getCell(c));
        if (k === 'red') p.flags.red = true; else if (k === 'orange') p.flags.orange = true; else if (k === 'yellow') p.flags.yellow = true;
      }
      const done = fillKind(row.getCell(L.name)) === 'done';
      if (stopped || p.flags.orange) p.status = 'stopped';
      else if (done) p.status = 'done';
      else if (p.flags.red) p.status = 'urgent';
      else p.status = 'doing';
      if (done && p.flags.red) issues.redDone.push({ row: r, name });
      if (p.flags.yellow) issues.yellowRows.push({ row: r, name });
    } else {
      // JIBANNET: không dùng màu — theo mốc đã có ngày
      const hasInspect = p.events.some(e => e.round != null && ROUNDS[e.round].group === 'inspect');
      const beyondRecv = p.events.some(e => e.col !== L.recv);
      if (stopped) p.status = 'stopped';
      else if (hasInspect) p.status = 'inspect';
      else if (beyondRecv) p.status = 'doing';
      else p.status = 'new';
    }

    let last = null;
    for (const e of p.events) if (!last || e.col > last.col) last = e;
    p.last = last;
    p.ball = !last ? null : (last.kind === 'sent' ? 'client' : 'team');

    if (!p.vn) issues.noVN.push({ row: r, name });
    if (!p.checker) issues.noChecker.push({ row: r, name });
    projects.push(p);
  });

  // Gộp tên chỉ khác dấu / khoảng trắng / dấu chấm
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

  return { profile, projects, year, sheetName: ws.name, issues };
}

/* Mở file xlsx: bỏ phần <definedNames> (tên vùng ẩn, có file có hàng nghìn mục)
   vì thư viện đọc Excel sẽ tràn bộ nhớ khi mở rộng chúng. Không ảnh hưởng dữ liệu cần đọc. */
async function readWorkbook(ExcelJSLib, JSZipLib, data) {
  const zip = await JSZipLib.loadAsync(data);
  const f = zip.file('xl/workbook.xml');
  if (f) {
    const xml = await f.async('string');
    const cleaned = xml.replace(/<definedNames>[\s\S]*?<\/definedNames>/, '');
    if (cleaned !== xml) zip.file('xl/workbook.xml', cleaned);
  }
  const buf = await zip.generateAsync({ type: 'arraybuffer', compression: 'STORE' });
  const wb = new ExcelJSLib.Workbook();
  await wb.xlsx.load(buf, { ignoreNodes: ['dataValidations'] });
  return wb;
}

if (typeof module !== 'undefined') module.exports = { readWorkbook, parseWorkbook, parseDateCell, extractTags };
