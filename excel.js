// 讀取分隊的換休 Excel，以及匯出成同樣版面。
(function (root) {
  'use strict';
  const E = typeof module !== 'undefined' && module.exports ? require('./engine.js') : root.Engine;
  const MARK = '換休登記系統匯出';
  const FIRST_YEAR = 113; // 112 年的剩餘是人工改過的數字，且早已超過兩年，不匯入

  const isFormula = (c) => !!(c.value && typeof c.value === 'object' && ('formula' in c.value || 'sharedFormula' in c.value));
  function text(c) {
    let v = c.value;
    if (v && typeof v === 'object') {
      if (v.richText) v = v.richText.map((r) => r.text).join('');
      else if ('result' in v) v = v.result;
      else return '';
    }
    return v === null || v === undefined || typeof v === 'object' ? '' : String(v).trim();
  }

  // (11401)0511-08-12，也容忍舊檔的 (11303)03/20、(11201)622、(11201))0211
  function parsePiece(t, year) {
    const x = /^\((\d{3})(\d\d)\)+(\d{1,2}\/\d{1,2}|\d{2,4})(?:-(\d{1,2})-(\d{1,2}))?$/.exec(t);
    if (!x) return null;
    const src = E.ym(+x[1], +x[2]);
    if (+x[2] < 1 || +x[2] > 12) return null;
    let m, d; const s = x[3];
    if (s.includes('/')) [m, d] = s.split('/').map(Number);
    else if (s.length === 4) { m = +s.slice(0, 2); d = +s.slice(2); }
    else if (s.length === 3 && s[0] === '1') { m = +s.slice(0, 2); d = +s[2]; }
    else { m = +s[0]; d = +s.slice(1); }
    const hours = x[4] !== undefined ? +x[5] - +x[4] : E.FULL;
    if (!E.validDate(year, m, d) || hours < 1) return null;
    return { src, date: `${year}-${E.pad(m)}-${E.pad(d)}`, hours };
  }

  // 說明一格為什麼看不懂
  function whyBad(t, year) {
    const s = /^\((\d*)\)/.exec(t);
    if (!s) return (E.parseInput(t, year).error || '格式不對').replace(/^「.*?」/, '');
    if (s[1].length === 3) return '括號裡只有年份，少了月份';
    if (s[1].length !== 5 || +s[1].slice(3) < 1 || +s[1].slice(3) > 12) return '括號裡的年月不對';
    const x = parsePiece(t, year);
    if (x && x.hours > E.FULL) return '超過 12 小時';
    return '日期或時間不對';
  }

  function importWorkbook(wb) {
    const ws = wb.getWorksheet('換休管制表');
    if (!ws) throw new Error('找不到「換休管制表」工作表');
    if (text(ws.getCell('A1')).startsWith(MARK)) throw new Error('這是本系統匯出的檔案，只供查看和列印。要還原資料請用「還原備份」。');
    const warnings = [], people = [], leaves = [], issues = [];
    let nid = 1;
    for (let c = 2; c <= ws.columnCount; c++) {
      const name = text(ws.getCell(2, c));
      if (!name) continue;
      const st = text(ws.getCell(1, c));
      people.push({ id: 'p' + c, col: c, name, status: st && isNaN(+st) ? st : '', grants: {} });
    }
    if (!people.length) throw new Error('「換休管制表」第 2 列找不到姓名');

    let header = 0;
    for (let r = 3; r <= ws.rowCount; r++) {
      const a = text(ws.getCell(r, 1));
      const g = /^(\d{3})年(\d{1,2})月(剩餘)?時數$/.exec(a);
      if (g && +g[1] >= FIRST_YEAR) for (const p of people) {
        const t = text(ws.getCell(r, p.col));
        if (t === '') continue;
        if (isNaN(+t)) warnings.push(`${p.name}：${a}「${t}」不是數字，沒有匯入`);
        else p.grants[E.ym(+g[1], +g[2])] = +t;
      }
      if (a === '範例') header = r;
    }
    if (!header) throw new Error('找不到登記區（A 欄的「範例」）');

    const add = (p, o) => leaves.push(Object.assign({ id: 'l' + nid++, pid: p.id }, o));
    const issue = (p, cell, sheet, raw, y, near) => {
      const src = (near.find((n) => n[0] === '(') || '').slice(0, 7);
      // 只缺月份、而前後筆的年份相同時，拿前後筆的月份當建議，由使用者確認
      const m = /^\((\d{3})\)(.+)$/.exec(raw);
      const guess = m && src.slice(1, 4) === m[1] && parsePiece(src + m[2], y) ? src + m[2] : '';
      issues.push({ id: 'i' + nid++, pid: p.id, cell, sheet, raw, year: y, why: whyBad(raw, y), prev: near[0], next: near[1], guess });
    };
    let year = 0;
    for (let r = header + 1; r <= ws.rowCount; r++) {
      const a = /^(\d{3})年/.exec(text(ws.getCell(r, 1)));
      // 舊檔 112、113 年的標籤寫在區塊中間，依固定位置判斷
      if (a && +a[1] >= 114) year = +a[1];
      else if (year < 114) year = r - header <= 16 ? 112 : 113;
      for (const p of people) {
        const cell = ws.getCell(r, p.col);
        if (isFormula(cell)) continue;
        const t = text(cell);
        if (!t || t === p.name) continue;
        const bad = () => issue(p, cell.address, ws.name, t, year, [text(ws.getCell(r - 1, p.col)), text(ws.getCell(r + 1, p.col))]);
        if (t[0] === '(') {
          const x = parsePiece(t, year);
          if (!x || x.hours > E.FULL) bad(); else add(p, x);
        } else {
          const x = E.parseInput(t, year);
          if (x.error) bad(); else add(p, x);
        }
      }
    }
    for (const s of wb.worksheets) {
      const m = /^(\d{3})登記$/.exec(s.name);
      if (!m) continue;
      for (const p of people) for (let r = 6; r <= s.rowCount; r++) {
        const t = text(s.getCell(r, p.col));
        if (!t) continue;
        const x = E.parseInput(t, +m[1]);
        if (x.error) issue(p, s.getCell(r, p.col).address, s.name, t, +m[1], [text(s.getCell(r - 1, p.col)), text(s.getCell(r + 1, p.col))]); else add(p, x);
      }
    }
    people.forEach((p) => delete p.col);
    return { data: { version: 1, people, leaves, issues }, warnings };
  }

  function exportWorkbook(ExcelJS, data) {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('換休管制表', { views: [{ state: 'frozen', xSplit: 1, ySplit: 2 }] });
    const ps = data.people, last = ps.length + 1;
    const calc = ps.map((p) => E.allocate(p.grants, data.leaves.filter((l) => l.pid === p.id)));
    const years = new Set();
    ps.forEach((p) => Object.keys(p.grants).forEach((k) => years.add(E.yOf(+k))));
    data.leaves.forEach((l) => years.add(+l.date.slice(0, 3)));
    const ys = [...years].sort();
    const thin = { style: 'thin', color: { argb: 'FF999999' } };
    const row = (vals, fill, bold) => {
      const r = ws.addRow(vals);
      for (let c = 1; c <= last; c++) {
        const x = r.getCell(c);
        x.font = { name: '微軟正黑體', size: 12, bold: !!bold };
        x.alignment = { horizontal: 'center' };
        x.border = { left: thin, right: thin, top: thin, bottom: thin };
        if (fill) x.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: fill } };
        if (typeof x.value === 'number' && x.value < 0) x.font = Object.assign({}, x.font, { color: { argb: 'FFFF0000' } });
      }
    };
    const names = ps.map((p) => p.name + (p.status ? `(${p.status})` : ''));
    row([`${MARK}（只供查看）`]);
    row(['姓名', ...names], 'FFF6F7D7', true);
    const months = (suffix, get) => ys.forEach((y) => {
      for (let m = 1; m <= 12; m++) row([`${y}年${m}月${suffix}`, ...ps.map((p, i) => get(p, i, E.ym(y, m)) ?? '')]);
      row([`${y}年合計`, ...ps.map((p, i) => { let s = 0; for (let m = 1; m <= 12; m++) s += get(p, i, E.ym(y, m)) || 0; return s; })], 'FFF2F2F2', true);
    });
    months('剩餘時數', (p, i, k) => p.grants[k]);
    row([]);
    row(['姓名', ...names], 'FFF6F7D7', true);
    months('剩餘換休時數', (p, i, k) => calc[i].bal[k]);
    const colors = ['FFC6E0B4', 'FFBDD7EE', 'FFFFE699', 'FFF8CBAD'];
    ys.forEach((y, n) => {
      const cols = ps.map((p, i) => data.leaves.filter((l) => l.pid === p.id && l.date.startsWith(y + '-'))
        .sort((a, b) => a.date < b.date ? -1 : a.date > b.date ? 1 : 0)
        .flatMap((l) => {
          const x = calc[i].result[l.id], out = x.pieces.map((q) => E.pieceText(q.src, l.date, q.hours));
          if (x.short) out.push(`時數不足${l.date.slice(-5).replace('-', '')}差${x.short}`);
          return out;
        }));
      const h = Math.max(0, ...cols.map((c) => c.length));
      if (!h) return;
      row([]);
      row([`${y}年度`, ...names], 'FFF6F7D7', true);
      for (let r = 0; r < h; r++) row(['', ...cols.map((c) => c[r] || '')], colors[n % colors.length]);
    });
    ws.getColumn(1).width = 26;
    for (let c = 2; c <= last; c++) ws.getColumn(c).width = 19;
    ws.pageSetup = { paperSize: 8, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };
    return wb;
  }

  const api = { importWorkbook, exportWorkbook, parsePiece };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.Excel = api;
})(typeof self !== 'undefined' ? self : this);
