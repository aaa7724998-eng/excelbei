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
     keepYears  = 要保留哪幾年的「NNN登記」分頁
     live       = 登記分頁放公式，在 Excel 裡打日期就會自動扣（以前已指定月份的年份不需要） */
  function exportWorkbook(ExcelJS, data, keepYears, live) {
    const wb = new ExcelJS.Workbook();
    wb.calcProperties.fullCalcOnLoad = true;
    const ws = wb.addWorksheet('換休管制表', { views: [{ state: 'frozen', xSplit: 1, ySplit: 2 }] });
    const cs = wb.addWorksheet('換休');
    const ps = data.people, last = ps.length + 1, keep = new Set(keepYears || regYears(data).filter((x) => x.auto).map((x) => x.year));
    const own = ps.map((p) => data.leaves.filter((l) => l.pid === p.id).sort((a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : 0)));
    const calc = ps.map((p, i) => E.allocate(p.grants, own[i]));
    const isLive = (y) => !!live && keep.has(y) && (!data.leaves.some((l) => yearOf(l) === y) || data.leaves.some((l) => yearOf(l) === y && l.src === undefined));
    const liveYears = [...keep].filter(isLive).sort(), engines = [];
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
    liveYears.forEach((y) => { gy.add(y - 2); gy.add(y - 1); gy.add(y); });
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
    const gEnd = row([]);
    row(['姓名', ...names], HEAD, true);
    table('剩餘換休時數', (k, j, r) => ps.forEach((p, c) => {
      // 用整欄範圍加 INDEX：把別格剪下貼到時數格上，也不會變成 #REF!
      const L = colName(c + 2), g = `INDEX(${L}$1:${L}$${gEnd},ROW($A${gRow[k]}))`;
      ws.getCell(r, c + 2).value = { formula: `IF(${g}="","",${g}-換休!${colName(LAB + 1 + c)}${j + 3})`, result: calc[c].bal[k] ?? '' };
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
      const cols = ps.map((p, i) => own[i].filter((l) => yearOf(l) === y && !(isLive(y) && l.src === undefined)).flatMap((l) => {
        const x = calc[i].result[l.id], out = x.pieces.map((q) => E.pieceText(q.src, l.date, q.hours));
        if (x.short) out.push(`時數不足${mmdd(l)}差${x.short}`);
        return out;
      }).concat(issues.filter((q) => q.pid === p.id && q.year === y).map((q) => q.raw)));
      block(`${y}年度${keep.has(y) && !isLive(y) ? AUTO : ''}`, cols, colors[n % colors.length]);
    });
    // 有公式的年份一律排在後面，前面所有登記都先扣完才輪到它
    liveYears.forEach((y, n) => {
      const ent = own.map((ls) => ls.filter((l) => yearOf(l) === y && l.src === undefined));
      const res = ent.map((ls, i) => ls.flatMap((l) => {
        const x = calc[i].result[l.id], out = x.pieces.map((q) => E.pieceText(q.src, l.date, q.hours));
        if (x.short) out.push(`時數不足${mmdd(l)}差${x.short}`);
        return out;
      }));
      const IN = Math.max(100, ...ent.map((q) => q.length + 40)), OUT = Math.max(120, ...res.map((q) => q.length + 50));
      row([`${y}年度${AUTO}`, ...names], HEAD, true);
      const top = ws.rowCount + 1;
      for (let i = 0; i < OUT; i++) dataRows.push([row([''], colors[(ys.length + n) % colors.length]), res.map((q) => q[i] || '')]);
      engines.push({ y, ent, res, IN, OUT, top });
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
    [...keep].filter((y) => !isLive(y)).sort().forEach((y) => {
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
    engines.forEach((x) => liveSheets(wb, x, { later: new Set(liveYears.filter((v) => v > x.y)), ws, ps, own, calc, last, names, first, gEnd, gRow, N, off, paint, HEAD, SUM }));
    return wb;
  }

  // 「NNN登記」＋隱藏的「扣NNN(勿動)」：在 Excel 裡重現 engine.js 的扣法（依填寫順序，從最舊的月份先扣）
  function liveSheets(wb, { y, ent, res, IN, OUT, top }, { later, ws, ps, own, calc, last, names, first, gEnd, gRow, N, off, paint, HEAD, SUM }) {
    const g = wb.addWorksheet(`${y}登記`, { views: [{ state: 'frozen', xSplit: 1, ySplit: 5 }] });
    const h = wb.addWorksheet(`扣${y}(勿動)`, { state: 'hidden' });
    const M = '換休管制表!', G = `'${y}登記'!`, H = `'扣${y}(勿動)'!`, I0 = 6, B0 = 4, H0 = 42;
    const RED = { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFF7C80' } };
    const blk = Array.from({ length: 7 }, (_, j) => H0 + IN + 3 + j * (OUT + 3)), [I, R, S, B, D, P, F] = blk;
    const f = (cell, formula, result) => { cell.value = result === undefined ? { formula } : { formula, result }; };
    g.getCell('A1').value = `${y}年登記：只填黃色格子。整天打 0511，只扣2小時打 0511-02。結果自動出現在「換休管制表」第 ${top} 列起。`;
    g.getCell('A2').value = '由上往下、照日期先後填。變紅＝格式不對、重複或時數不足。每月時數填在「換休管制表」上方。新增人員請在網頁上做。';
    g.getCell('A1').font = { name: '微軟正黑體', size: 12, bold: true }; g.getCell('A2').font = { name: '微軟正黑體', size: 12 };
    [[3, '姓名', HEAD], [4, '需要檢查', SUM], [5, `${y - 2}年1月起尚餘`, SUM]].forEach(([q, s, c]) => { g.getCell(q, 1).value = s; paint(g.getRow(q), last, c, true); });
    for (let i = 0; i < IN; i++) {
      const q = g.getRow(I0 + i); q.values = [i + 1, ...ent.map((ls) => (ls[i] ? mmdd(ls[i]) + (ls[i].hours === E.FULL ? '' : `-${E.pad(ls[i].hours)}`) : null))];
      paint(q, last, 'FFFFF2CC'); for (let c = 2; c <= last; c++) q.getCell(c).numFmt = '@';
    }
    h.getCell('A1').value = '此表由公式計算，請勿修改'; h.getCell('A3').value = '各月期初餘額'; h.getCell(H0 - 1, 1).value = '每筆登記時數(格式不對=0)';
    ['處理到第幾筆', '這筆還要扣幾小時', '扣的月份序號', '該月扣前餘額', '本次扣', '指標', '指標月剩餘'].forEach((s, j) => { h.getCell(blk[j] - 2, 1).value = s; });
    const mons = Array.from({ length: 36 }, (_, i) => E.ym(y - 2, 1) + i);
    mons.forEach((k, i) => { h.getCell(B0 + i, 1).value = E.label(k); });
    const X0 = last + 5;
    ps.forEach((p, i) => {
      const c = i + 2, C = colName(c), X = colName(X0 + i), Hc = colName(N + i + 1), rng = `${C}$5:${C}$${I0 + IN}`;
      f(g.getCell(3, c), `${M}${C}$2&IF(ISTEXT(${M}${C}$1),"("&${M}${C}$1&")","")`, names[i] + (p.status ? `(${p.status})` : ''));
      for (let q = 0; q < IN; q++) {
        const x = `INDEX(${G}${rng},${q + 2})`, z = `INDEX(${rng},${q + 2})`;
        const n = `IF(LEN(${x})=4,12,IF(MID(${x},5,1)<>"-",0,IF(LEN(${x})<=7,VALUE(MID(${x},6,2)),IF(AND(LEN(${x})=10,MID(${x},8,1)="-"),VALUE(MID(${x},9,2))-VALUE(MID(${x},6,2)),0))))`;
        f(h.getCell(H0 + q, c), `IF(${x}="",0,IFERROR(IF(AND(LEN(${x})>=4,VALUE(MID(${x},1,2))>=1,VALUE(MID(${x},1,2))<=12,DAY(DATE(${y + 1911},MID(${x},1,2),MID(${x},3,2)))=VALUE(MID(${x},3,2)),${n}>=1,${n}<=12),${n},0),0))`);
        f(g.getCell(I0 + q, X0 + i), `IF(${z}="",0,IF(OR(${H}${C}${H0 + q}=0,SUMPRODUCT(--(${rng}=${z}))>1,COUNTIF(${M}${C}$${top}:${C}$${top + OUT - 1},"時數不足"&LEFT(${z},4)&"*")>0),1,0))`);
      }
      h.getCell(H0 + IN, c).value = 0;
      mons.forEach((k, m) => f(h.getCell(B0 + m, c), `N(INDEX(${M}${C}$1:${C}$${gEnd},ROW(${M}$A${gRow[k]})))-SUMPRODUCT(--(MID(${M}${C}$${first}:${C}$${top - 1},2,5)=$A${B0 + m}),換休!${Hc}$${first - off}:${Hc}$${top - 1 - off})`));
      const bal = `${C}$${B0}:${C}$${B0 + 35}`, hrs = `${C}$${H0}:${C}$${H0 + IN}`;
      blk.forEach((b) => { h.getCell(b - 1, c).value = 0; });
      for (let q = 0; q < OUT; q++) {
        const a = (b) => `${C}${b + q - 1}`, u = (b) => `${C}${b + q}`, set = (b, s) => f(h.getCell(b + q, c), s);
        const ent1 = `INDEX(${G}${rng},${u(I)}+1)`, mon = `VALUE(LEFT(${ent1},2))`, st = `MAX(${mon},${a(P)}+IF(${a(F)}>0,0,1))`;
        set(I, `IF(${a(I)}="","",IF(AND(${a(S)}>0,${a(R)}>${a(D)}),${a(I)},IFERROR(${a(I)}+MATCH(TRUE,INDEX(INDEX(${hrs},${a(I)}+1):${C}$${H0 + IN}>0,0),0),"")))`);
        set(R, `IF(${u(I)}="",0,IF(${u(I)}=${a(I)},${a(R)}-${a(D)},INDEX(${hrs},${u(I)})))`);
        set(S, `IF(${u(I)}="",0,IF(${st}>24+${mon},0,IFERROR(${st}-1+MATCH(TRUE,INDEX(INDEX(${bal},${st}):INDEX(${bal},24+${mon})>0,0),0),0)))`);
        set(B, `IF(${u(S)}=0,0,IF(${u(S)}=${a(P)},${a(F)},INDEX(${bal},${u(S)})))`);
        set(D, `MIN(${u(R)},${u(B)})`);
        set(P, `IF(${u(S)}=0,${a(P)},${u(S)})`);
        set(F, `IF(${u(S)}=0,${a(F)},${u(B)}-${u(D)})`);
        const e = `LEFT(INDEX(${G}${rng},${H}${u(I)}+1),4)`, hh = H + u(D);
        f(ws.getCell(top + q, c), `IF(${H}${u(I)}="","",IF(${H}${u(S)}=0,"時數不足"&${e}&"差"&${H}${u(R)},"("&INDEX(${H}$A$${B0}:$A$${B0 + 35},${H}${u(S)})&")"&${e}&IF(${hh}=12,"","-08-"&TEXT(8+${hh},"00"))))`, res[i][q] || '');
      }
      f(g.getCell(4, c), `IF(COUNTA(${C}${I0 + IN}:${C}${I0 + IN + 300})>0,"超出格數",IF(OR(COUNTA(${C}${I0}:${C}${I0 + IN - 1})>=${IN - 10},COUNTIF(${M}${C}$${top}:${C}$${top + OUT - 1},"?*")>=${OUT - 10}),"快滿了",SUM(${X}${I0}:${X}${I0 + IN - 1})))`,
        ent[i].filter((l, q) => calc[i].result[l.id].short || ent[i].some((o, w) => w !== q && o.date === l.date && o.hours === l.hours)).length);
      // 尚餘 = 這三年的時數 − 排在這一區之前（含這一區）扣掉的
      const spent = own[i].filter((l) => l.src !== undefined || !later.has(yearOf(l)))
        .flatMap((l) => calc[i].result[l.id].pieces).filter((q) => q.src >= mons[0] && q.src <= mons[35]).reduce((s, q) => s + q.hours, 0);
      f(g.getCell(5, c), `SUM(${H}${C}${B0}:${C}${B0 + 35})-SUM(${H}${C}${D}:${C}${D + OUT - 1})`, mons.reduce((s, k) => s + (p.grants[k] || 0), 0) - spent);
      g.getColumn(X0 + i).hidden = true;
    });
    const L = colName(last), area = `B${I0}:${L}${I0 + IN - 1}`, rule = (ref, formula) => g.addConditionalFormatting({ ref, rules: [{ type: 'expression', priority: 1, formulae: [formula], style: { fill: RED } }] });
    rule(area, `${colName(X0)}${I0}=1`); rule(`B4:${L}4`, 'B4>0');
    ws.addConditionalFormatting({ ref: `B${top}:${L}${top + OUT - 1}`, rules: [{ type: 'expression', priority: 2, formulae: [`LEFT(B${top},4)="時數不足"`], style: { fill: RED } }] });
    g.dataValidations.add(area, { type: 'custom', allowBlank: true, showErrorMessage: true, errorTitle: '格式不對或人員已不在隊上', error: '整天打4碼日期(0511)；只扣幾小時就加時數(0511-02＝扣2小時，最多12)', formulae: [`AND(LEN(B${I0})>=4,LEN(B${I0})<=10,ISERROR(FIND("(",B$3)))`] });
    g.getColumn(1).width = 20; for (let c = 2; c <= last; c++) g.getColumn(c).width = 14;
  }

  const api = { importWorkbook, exportWorkbook, parsePiece, regYears };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.Excel = api;
})(typeof self !== 'undefined' ? self : this);
