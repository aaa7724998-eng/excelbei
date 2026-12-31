// 讀取分隊的換休 Excel，以及匯出成同樣版面。
(function (root) {
  'use strict';
  const E = typeof module !== 'undefined' && module.exports ? require('./engine.js') : root.Engine;
  const MARK = '換休登記網頁匯出', OLD_MARK = '換休登記系統匯出（只供查看）';
  const AUTO = '（自動產生）';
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
    if (text(ws.getCell('A1')) === OLD_MARK) throw new Error('這是舊版網頁匯出的檔案，只供查看。要還原資料請用「還原備份」。');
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
    let year = 0, auto = false, legacy = false;
    for (let r = header + 1; r <= ws.rowCount; r++) {
      const lab = text(ws.getCell(r, 1)), a = /^(\d{3})年/.exec(lab);
      if (a) auto = lab.includes('自動產生'); // 內容來自「NNN登記」分頁，不重複讀
      // 舊檔 112、113 年的標籤寫在區塊中間，依固定位置判斷
      if (a && (+a[1] >= 114 || lab.startsWith(a[1] + '年度'))) { year = +a[1]; legacy = false; }
      else if (!year || legacy) { year = r - header <= 16 ? 112 : 113; legacy = true; }
      if (auto) continue;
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
        // 指定月份的舊紀錄在登記分頁裡寫成 (11309)0118，照原樣讀回
        const x = t[0] === '(' ? parsePiece(t, +m[1]) : E.parseInput(t, +m[1]);
        if (!x || x.error || x.hours > E.FULL) issue(p, s.getCell(r, p.col).address, s.name, t, +m[1], [text(s.getCell(r - 1, p.col)), text(s.getCell(r + 1, p.col))]); else add(p, x);
      }
    }
    people.forEach((p) => delete p.col);
    return { data: { version: 1, people, leaves, issues }, warnings };
  }

  const yearOf = (l) => +l.date.slice(0, 3);
  // 可以選的登記分頁：有紀錄的每一年，加上 thisYear 和下一年（可留空白頁）
  // auto = 那年有交給網頁自動扣的登記，預設保留
  function regYears(data, thisYear) {
    const n = new Map();
    const at = (y) => n.get(y) || n.set(y, { year: y, count: 0, auto: false }).get(y);
    if (thisYear) { at(thisYear); at(thisYear + 1); }
    data.leaves.forEach((l) => { const x = at(yearOf(l)); x.count++; if (l.src === undefined) x.auto = true; });
    return [...n.values()].sort((a, b) => a.year - b.year);
  }
  const colName = (n) => { let s = ''; for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };
  const mmdd = (l) => l.date.slice(4).replace('-', '');

  /* 版面和公式比照原本的檔案：
     換休管制表 = 姓名／每月時數／剩餘換休時數（公式）／範例（登記區）
     換休       = 從登記區拆出月份和時數，再按月加總（公式）
     keepYears  = 要保留哪幾年的「NNN登記」分頁 */
  function exportWorkbook(ExcelJS, data, keepYears) {
    const wb = new ExcelJS.Workbook();
    wb.calcProperties.fullCalcOnLoad = true;
    const ws = wb.addWorksheet('換休管制表', { views: [{ state: 'frozen', xSplit: 1, ySplit: 2 }] });
    const cs = wb.addWorksheet('換休');
    const ps = data.people, last = ps.length + 1, keep = new Set(keepYears || regYears(data).filter((x) => x.auto).map((x) => x.year));
    const own = ps.map((p) => data.leaves.filter((l) => l.pid === p.id).sort((a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : 0)));
    const calc = ps.map((p, i) => E.allocate(p.grants, own[i]));
    const thin = { style: 'thin', color: { argb: 'FF999999' } };
    const paint = (r, n, fill, bold) => {
      for (let c = 1; c <= n; c++) {
        const x = r.getCell(c);
        x.font = { name: '微軟正黑體', size: 12, bold: !!bold };
        x.alignment = { horizontal: 'center' };
        x.border = { left: thin, right: thin, top: thin, bottom: thin };
        if (fill) x.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: fill } };
      }
    };
    const row = (vals, fill, bold) => { const r = ws.addRow(vals); paint(r, last, fill, bold); return r.number; };
    const names = ps.map((p) => p.name), HEAD = 'FFF6F7D7', SUM = 'FFF2F2F2';
    row([MARK, ...ps.map((p, i) => p.status || i + 1)]);
    row(['姓名', ...names], HEAD, true);

    const gy = new Set(); ps.forEach((p) => Object.keys(p.grants).forEach((k) => gy.add(E.yOf(+k))));
    const months = [...gy].sort().flatMap((y) => Array.from({ length: 12 }, (_, m) => E.ym(y, m + 1)));
    const N = Math.max(35, ps.length), LAB = 2 * N + 1; // 原檔固定 35 人的欄位配置，超過才加寬
    const gRow = {}, table = (suffix, cell) => {
      for (let i = 0; i < months.length; i += 12) {
        const y = E.yOf(months[i]), from = ws.rowCount + 1;
        for (let j = i; j < i + 12; j++) cell(months[j], j, row([`${y}年${E.mOf(months[j])}月${suffix}`]));
        const s = row([`${y}年合計`], SUM, true);
        ps.forEach((p, c) => { const L = colName(c + 2); ws.getCell(s, c + 2).value = { formula: `SUM(${L}${from}:${L}${from + 11})`, result: months.slice(i, i + 12).reduce((a, k) => a + ((suffix === '剩餘時數' ? p.grants[k] : calc[c].bal[k]) || 0), 0) }; });
      }
    };
    table('剩餘時數', (k, j, r) => { gRow[k] = r; ps.forEach((p, c) => { if (p.grants[k] !== undefined) ws.getCell(r, c + 2).value = p.grants[k]; }); });
    row([]);
    row(['姓名', ...names], HEAD, true);
    table('剩餘換休時數', (k, j, r) => ps.forEach((p, c) => {
      if (p.grants[k] !== undefined) ws.getCell(r, c + 2).value = { formula: `${colName(c + 2)}${gRow[k]}-換休!${colName(LAB + 1 + c)}${j + 3}`, result: calc[c].bal[k] };
    }));
    if (months.length) ws.addConditionalFormatting({ ref: `B3:${colName(last)}${ws.rowCount}`, rules: [{ type: 'cellIs', operator: 'lessThan', formulae: ['0'], priority: 1, style: { font: { color: { argb: 'FFFF0000' } } } }] });

    row([]);
    const first = row(['範例', ...names], HEAD, true) + 1;
    const colors = ['FFC6E0B4', 'FFBDD7EE', 'FFFFE699', 'FFF8CBAD'], dataRows = [];
    const block = (label, cols, fill) => {
      const h = Math.max(0, ...cols.map((c) => c.length)); if (!h) return;
      row([label, ...names], HEAD, true);
      for (let i = 0; i < h; i++) { const r = row(['', ...cols.map((c) => c[i] || '')], fill); dataRows.push([r, cols.map((c) => c[i] || '')]); }
    };
    const issues = data.issues || [];
    const ys = [...new Set([...data.leaves.map((l) => +l.date.slice(0, 3)), ...issues.map((i) => i.year)])].sort();
    ys.forEach((y, n) => {
      const cols = ps.map((p, i) => own[i].filter((l) => yearOf(l) === y).flatMap((l) => {
        const x = calc[i].result[l.id], out = x.pieces.map((q) => E.pieceText(q.src, l.date, q.hours));
        if (x.short) out.push(`時數不足${mmdd(l)}差${x.short}`);
        return out;
      }).concat(issues.filter((q) => q.pid === p.id && q.year === y).map((q) => q.raw)));
      block(`${y}年度${keep.has(y) ? AUTO : ''}`, cols, colors[n % colors.length]);
    });
    ws.getColumn(1).width = 26;
    for (let c = 2; c <= last; c++) ws.getColumn(c).width = 19;
    ws.pageSetup = { paperSize: 8, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };

    // ---- 換休（計算用）
    for (let c = 1; c <= N; c++) {
      cs.getCell(1, c).value = c; cs.getCell(1, N + c).value = c; cs.getCell(1, LAB + c).value = c;
      cs.getCell(2, c).value = '月'; cs.getCell(2, N + c).value = '時'; cs.getCell(2, LAB + c).value = '計';
    }
    cs.getCell(2, LAB).value = '年月份';
    const off = first - 3, end = Math.max(450, ws.rowCount - off + 1);
    dataRows.forEach(([r, vals]) => ps.forEach((p, c) => {
      const a = `換休管制表!${colName(c + 2)}${r}`, v = vals[c], m = /^\((.*?)\)/.exec(v), h = /-(\d+)-(\d+)$/.exec(v);
      cs.getCell(r - off, c + 1).value = { formula: `IFERROR(MID(${a},SEARCH("(",${a})+1,SEARCH(")",${a})-SEARCH("(",${a})-1),"")`, result: m ? m[1] : '' };
      const f = `FIND("-",SUBSTITUTE(${a},"-","",1))`;
      cs.getCell(r - off, N + c + 1).value = { formula: `IF(${a}="","",IFERROR(IF(COUNTIF(${a},"*-*")=1,MID(${a},${f}+2,2)-MID(${a},${f}-1,2),12),""))`, result: v === '' ? '' : h ? +h[2] - +h[1] : 12 };
    }));
    months.forEach((k, j) => {
      cs.getCell(j + 3, LAB).value = +E.label(k);
      ps.forEach((p, c) => {
        const M = colName(c + 1), H = colName(N + c + 1);
        cs.getCell(j + 3, LAB + 1 + c).value = { formula: `SUMIF($${M}$3:$${M}$${end},$${colName(LAB)}${j + 3},$${H}$3:$${H}$${end})`, result: (p.grants[k] || 0) - (calc[c].bal[k] || 0) };
      });
    });

    // ---- NNN登記
    [...keep].sort().forEach((y) => {
      const g = wb.addWorksheet(`${y}登記`, { views: [{ state: 'frozen', xSplit: 1, ySplit: 5 }] });
      g.getCell('A1').value = `${y}年登記：整天打 0511，只扣2小時打 0511-02。在這裡修改後，要匯入網頁才會重新計算扣哪個月。有括號的是以前就指定好月份的紀錄。`;
      g.getCell('A1').font = { name: '微軟正黑體', size: 12, bold: true };
      const cols = ps.map((p, i) => own[i].filter((l) => yearOf(l) === y)
        .map((l) => (l.src !== undefined ? E.pieceText(l.src, l.date, l.hours) : mmdd(l) + (l.hours === E.FULL ? '' : `-${E.pad(l.hours)}`)))
        .concat(issues.filter((q) => q.pid === p.id && q.year === y).map((q) => q.raw)));
      g.getRow(3).values = ['姓名', ...names]; paint(g.getRow(3), last, HEAD, true);
      const h = Math.max(20, ...cols.map((c) => c.length + 5));
      for (let i = 0; i < h; i++) {
        const q = g.getRow(6 + i); q.values = [i + 1, ...cols.map((c) => c[i] || null)]; paint(q, last, 'FFFFF2CC');
        for (let c = 2; c <= last; c++) q.getCell(c).numFmt = '@';
      }
      g.getColumn(1).width = 10; for (let c = 2; c <= last; c++) g.getColumn(c).width = 19;
    });
    return wb;
  }

  const api = { importWorkbook, exportWorkbook, parsePiece, regYears };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.Excel = api;
})(typeof self !== 'undefined' ? self : this);
