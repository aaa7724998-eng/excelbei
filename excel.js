// 讀取分隊的換休 Excel，以及匯出成同樣版面。
(function (root) {
  'use strict';
  const E = typeof module !== 'undefined' && module.exports ? require('./engine.js') : root.Engine;
  const MARK = '換休登記網頁匯出', OLD_MARK = '換休登記系統匯出（只供查看）';
  const AUTO = '（自動產生）', VIEW = '（只供查看）';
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

  /* 勤務預定表：標題有「116年1月」，一列一天、一欄一人，只取「換休」。
     「換休3」的數字是當天休假順位，不是時數，所以一律先當整天。 */
  function parseRoster(wb) {
    const list = [], months = [], duty = {}; let org = null;
    for (const s of wb.worksheets) {
      let ym = null, head = 0, dc = 0, nc = 0;
      for (let r = 1; r <= Math.min(s.rowCount, 15) && !head; r++) for (let c = 1; c <= s.columnCount; c++) {
        const t = text(s.getCell(r, c)).replace(/\s/g, ''), m = /(\d{3})年(\d{1,2})月/.exec(t);
        if (m && !ym && +m[2] >= 1 && +m[2] <= 12) { ym = [+m[1], +m[2]]; const o = /^(.+?局)第(.+?)大隊(.+?)分隊/.exec(t); if (o) org = { bureau: o[1], brigade: o[2], team: o[3] }; }
        if (t === '日期') dc = c;
        if (t === '姓名') { head = r; nc = c; break; }
      }
      if (!ym || !head || !dc) continue;
      months.push(ym); const on = duty[E.ym(ym[0], ym[1])] = {};
      for (let r = head + 1; r <= s.rowCount; r++) {
        const d = +text(s.getCell(r, dc));
        if (!Number.isInteger(d) || !E.validDate(ym[0], ym[1], d)) continue;
        for (let c = nc + 1; c <= s.columnCount; c++) {
          const name = text(s.getCell(head, c)).replace(/\s/g, ''), v = text(s.getCell(r, c)).replace(/\s/g, '');
          if (name && !v) (on[name] = on[name] || []).push(d); // 空白是上班
          if (name && v.startsWith('換休')) list.push({ name, date: `${ym[0]}-${E.pad(ym[1])}-${E.pad(d)}`, raw: v });
        }
      }
    }
    if (!months.length) throw new Error('看不出是勤務預定表（要有「116年1月」這樣的標題，以及「日期」「姓名」）');
    return { months, list, duty, org };
  }

  /* 超勤津貼報表（加班費印領清冊）：只讀姓名、補休、超勤未請領時數。
     「超勤未請領時數」就是當月可換休時數；「補休」第一列是日期、下一列是總時數。
     姓名格裡還有身分證字號，只取第一行的姓名，其餘不讀也不存。 */
  function parseOvertime(wb) {
    const flat = (c) => text(c).replace(/\s/g, '');
    for (const s of wb.worksheets) {
      let ym = null, head = 0, cn = 0, cr = 0, cl = 0, ct = 0, cw = 0;
      for (let r = 1; r <= Math.min(s.rowCount, 30) && !head; r++) for (let c = 1; c <= s.columnCount; c++) {
        const t = flat(s.getCell(r, c)), m = /(\d{3})年(\d{1,2})月.*(加班|超勤)/.exec(t);
        if (m && +m[2] >= 1 && +m[2] <= 12) ym = [+m[1], +m[2]];
        if (t === '職稱') ct = c; if (t.startsWith('執勤時數')) cw = c;
        if (t.startsWith('姓名')) cn = c;
        if (t.startsWith('補休')) cr = c;
        if (t.includes('未請領')) { cl = c; head = r; }
      }
      if (!ym || !head || !cn || !cr) continue;
      const rows = [];
      for (let r = head + 1; r <= s.rowCount; r++) {
        const c = s.getCell(r, cn); if (c.isMerged && c.master.address !== c.address) continue;
        const name = text(c).split(/\n/)[0].replace(/[A-Za-z]\d{6,}.*$/, '').replace(/\s/g, ''), left = text(s.getCell(r, cl));
        if (!name || !/^\d*(\.0+)?$/.test(left) || !/^\d*$/.test(flat(s.getCell(r + 1, cr)))) continue;
        const list = (c) => (c ? (text(s.getCell(r, c)).match(/\d{1,2}/g) || []).map(Number).filter((d) => E.validDate(ym[0], ym[1], d)) : []);
        const days = list(cr);
        rows.push({ title: ct ? flat(s.getCell(r, ct)) : '', duty: list(cw), name, left: +left || 0, days, hours: +flat(s.getCell(r + 1, cr)) || 0 });
      }
      if (rows.length) return { ym, rows };
    }
    throw new Error('看不出是超勤津貼報表');
  }

  // 換休月報：左半 1～15 日、右半 16 日起，每天最多 4 格，上面姓名、下面扣哪個月
  function exportMonth(ExcelJS, data, y, m) {
    const wb = new ExcelJS.Workbook(), s = wb.addWorksheet('換休', { views: [{ zoomScale: 60 }] });
    const line = { style: 'thin', color: { indexed: 64 } }, box = { left: line, right: line, top: line, bottom: line }, mid = { horizontal: 'center', vertical: 'middle' };
    const RED = { argb: 'FFFF0000' }, GREEN = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFC6E0B4' } }, YEL = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };
    const put = (r, c, v, font, o) => { const x = s.getCell(r, c); x.value = v; x.style = Object.assign({ font: Object.assign({ name: '新細明體', size: 16, charset: 136 }, font), alignment: mid, border: box }, o); return x; };
    const last = new Date(y + 1911, m, 0).getDate(), pre = `${y}-${E.pad(m)}-`;
    [9.14, 15.71, 20.71, 20.71, 20.71, 20.71, 20.71, 20.71, 20.71, 20.71, 20.71, 9.14, 20.71, 20.71, 20.71, 9.14, 9.14, 20.71].forEach((w, i) => { s.getColumn(i + 1).width = w; });
    s.getRow(1).height = 39.95;
    for (let r = 2; r <= 34; r++) s.getRow(r).height = 35.1;
    for (let c = 2; c <= 11; c++) { put(1, c, c === 2 ? `${y}年${m}月 換休` : null, { name: '標楷體', size: 20 }); put(2, c, { 2: '換休日期', 3: '換休人員', 7: '換休日期', 8: '換休人員' }[c] || null, c === 2 || c === 7 ? { name: '細明體', size: 14, bold: true } : { size: 18 }); }
    ['B1:K1', 'C2:F2', 'H2:K2'].forEach((a) => s.mergeCells(a));
    const per = data.people.map((p) => ({ p, res: E.allocate(p.grants, data.leaves.filter((l) => l.pid === p.id)).result, n: 0 }));
    const counts = [];
    for (let d = 1; d <= 31; d++) {
      const left = d <= 15, r = 3 + (left ? d - 1 : d - 16) * 2, dc = left ? 2 : 7, nc = left ? 1 : 12;
      if (d > last) continue;
      const who = per.map((x) => {
        const ls = data.leaves.filter((l) => l.pid === x.p.id && l.date === pre + E.pad(d)); if (!ls.length) return null;
        x.n++;
        return [x.p.name, ls.flatMap((l) => x.res[l.id].pieces.map((q) => E.pieceText(q.src, l.date, q.hours)).concat(x.res[l.id].short ? [`時數不足差${x.res[l.id].short}`] : [])).join('、')];
      }).filter(Boolean);
      counts.push(who.length);
      put(r, dc, new Date(Date.UTC(y + 1911, m - 1, d)), { name: '細明體', size: 14, bold: true }, { numFmt: 'm"月"d"日"' }); put(r + 1, dc, null);
      put(r, nc, who.length, { size: 20 }); put(r + 1, nc, null);
      s.mergeCells(r, dc, r + 1, dc); s.mergeCells(r, nc, r + 1, nc);
      for (let i = 0; i < 4; i++) {
        const w = i === 3 && who.length > 4 ? [who.slice(3).map((q) => q[0]).join('、'), who.slice(3).map((q) => q[1]).join('、')] : who[i]; // 超過 4 人併在最後一格
        put(r, dc + 1 + i, w ? w[0] : null, { color: RED }, { alignment: Object.assign({ shrinkToFit: true }, mid) });
        put(r + 1, dc + 1 + i, w ? w[1] : null, w ? { name: '微軟正黑體', size: 12 } : {}, w ? { fill: GREEN, alignment: Object.assign({ wrapText: true }, mid) } : {});
        // 拆成多筆時換行並加高，才看得清楚
        if (w) s.getRow(r + 1).height = Math.max(s.getRow(r + 1).height, [35.1, 35.1, 50.1][w[1].split('、').length] || 16.7 * w[1].split('、').length);
      }
    }
    const plain = { border: {} }, total = counts.reduce((a, b) => a + b, 0);
    put(2, 13, '共', { size: 20 }, plain); put(3, 13, { formula: 'SUM(L3:L34)+SUM(A2:A34)', result: total }, { size: 20 }, plain);
    const list = per.filter((x) => !x.p.status || x.n), half = Math.max(14, Math.ceil(list.length / 2));
    list.forEach((x, i) => { const k = i < half ? 0 : 1, r = 2 + (i % half); put(r, 14 + k, x.p.name, { size: 20, color: RED }, { fill: YEL }); put(r, 16 + k, x.n, { size: 20 }); });
    put(1, 18, '共', { name: '標楷體', size: 20 }, plain); put(2, 18, { formula: `SUM(P2:Q${half + 1})`, result: total }, { size: 20 }, plain);
    s.pageSetup = { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 1, printArea: `B$1:K$${last === 31 ? 34 : 32}`, margins: { left: 0.25, right: 0.25, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 } };
    return wb;
  }

  // 個人申請書：版面照空白申請表，一人一個分頁。只寫單字「勤」「准」「駁」，姓名、簽章留白，右下角小字註明是誰的
  function exportForms(ExcelJS, rows, y, m, org) {
    const wb = new ExcelJS.Workbook(), F = '新細明體', M = { style: 'medium' }, src = E.ym(y, m) - E.WINDOW, last = new Date(y + 1911, m, 0).getDate(), names = new Set();
    rows.forEach((x) => {
      let tab = x.name.replace(/[\\/?*[\]:]/g, '').slice(0, 28) || '申請書'; for (let i = 2; names.has(tab); i++) tab = `${x.name.slice(0, 25)}(${i})`; names.add(tab);
      const s = wb.addWorksheet(tab, { properties: { defaultRowHeight: 15.75 } }), a = (o) => Object.assign({ horizontal: 'center', vertical: 'middle' }, o);
      s.getColumn(1).width = 12.57; for (let c = 2; c <= 8; c++) s.getColumn(c).width = 10.57;
      for (let r = 1; r <= 36; r++) s.getRow(r).height = r < 4 ? 15 : r < 9 ? 19.5 : r === 9 ? 19.9 : r < 30 ? ((r - 10) % 4 ? 28.15 : 16.5) : 16.9;
      const u = (t) => ({ font: { name: F, size: 14, underline: true }, text: ` ${t} ` }), n = (t) => ({ font: { name: F, size: 14 }, text: t }), big = (t, underline) => ({ font: { name: F, size: 18, underline }, text: ` ${t} ` }); // 職稱、時數用大字
      ['A1:H3', 'A4:H8', 'A9:H9', 'A30:H33', 'A34:H35'].forEach((q) => s.mergeCells(q));
      Object.assign(s.getCell('A1'), { value: `${org.bureau}未報超勤時數換補休申請書`, font: { name: F, size: 18 }, alignment: a({ vertical: 'top' }) });
      Object.assign(s.getCell('A4'), { alignment: { horizontal: 'left', vertical: 'middle', wrapText: true }, font: { name: F, size: 14 }, value: { richText: [n('     本人係第'), u(org.brigade), n('大隊'), u(org.team), n('分隊  職稱'), big(x.title || '      ', true), n(' 姓名 ______________________ ，因'), n(`${E.yOf(src)}年`), u(E.mOf(src)), n('月尚餘未報超勤時數共'), big(x.before, true), n('小時，因補休期限將屆，擬申請於本'), n(`(${y})年`), u(m), n('月申請換休共'), big(x.before, true), n('時 (如附日曆表)，懇請鈞長核准。')] } });
      Object.assign(s.getCell('A9'), { value: `${y} 年 ${E.pad(m)} 月`, font: { name: F, size: 11 }, alignment: a() });
      for (let w = 0; w < 5; w++) for (let k = 0; k < 4; k++) for (let c = 1; c <= 8; c++) {
        const d = w * 7 + c - 1, o = x.ok.find((q) => q.day === d), z = x.no.find((q) => q.day === d), t = s.getCell(10 + w * 4 + k, c);
        t.value = c === 1 ? ['日期', '排班(勤/休)', '申請換休', '換休(准/駁)'][k] : d > last ? null : k === 0 ? d : !o && !z ? null : k === 1 ? '勤' : k === 2 ? (o || z).hours : o ? '准' : '駁';
        t.font = { name: F, size: c > 1 && k ? 12 : 10, bold: k === 0 || (c === 1 && k === 3), color: c > 1 && k && o ? { argb: 'FFC00000' } : undefined };
        t.alignment = a({ wrapText: true }); t.border = { left: M, right: M, top: M, bottom: M };
      }
      const sm = (q) => ({ font: { name: F, size: 12 }, text: q });
      Object.assign(s.getCell('A30'), { value: { richText: [sm('              因考量（本隊）需維持必要人力，申請換休日期准/駁於該日曆表所示，准予換休共(計'), big(x.used, true), sm('小時)；如確因業務需求調度人力支援，再依實際出勤紀錄覈實認定修正。')] }, font: { name: F, size: 12 }, alignment: { horizontal: 'left', vertical: 'top', wrapText: true } });
      Object.assign(s.getCell('A34'), { value: '承辦人:____________________ 分隊主管:____________________ 大隊主管:____________________', font: { name: F, size: 12 }, alignment: { horizontal: 'left', vertical: 'middle' } });
      Object.assign(s.getCell('H36'), { value: x.name, font: { name: F, size: 7, color: { argb: 'FF7F7F7F' } }, alignment: { horizontal: 'right', vertical: 'bottom' } });
      s.pageSetup = { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 1, horizontalCentered: true, printArea: 'A$1:H$36', margins: { left: 0.7, right: 0.7, top: 1, bottom: 0.7, header: 0.3, footer: 0.3 } };
    });
    return wb;
  }

  // 分隊彙整表：左邊是要交的（列印範圍 B:H），右邊是對照用的天數
  function exportSummary(ExcelJS, rows, y, m, org) {
    const wb = new ExcelJS.Workbook(), s = wb.addWorksheet('各單位未報超勤時數換補休統計--分隊彙整'), src = E.ym(y, m) - E.WINDOW;
    const t = { style: 'thin' }, box = { left: t, right: t, top: t, bottom: t }, fill = (c) => ({ type: 'pattern', pattern: 'solid', fgColor: { argb: c } }), K = '標楷體';
    const put = (r, c, v, font, f, border = box) => { const x = s.getCell(r, c); x.value = v; x.font = Object.assign({ name: K, size: 12 }, font); x.alignment = { horizontal: 'center', vertical: 'middle' }; x.border = border; if (f) x.fill = fill(f); };
    [8.43, 11, 9, 11, 21.74, 17.12, 9.99, 9.99, 9.99, 5.62, 10.62, 6.5, 6.5, 8.43, 9.5, 11].forEach((w, i) => { s.getColumn(i + 1).width = w; });
    for (let c = 2; c <= 8; c++) put(1, c, c === 2 ? `${org.bureau}第${org.brigade}大隊${org.team}分隊${E.yOf(src)}年 ${E.mOf(src)}月未報超勤時數換補休統計` : null, { size: 13 });
    s.mergeCells('B1:H1'); s.getRow(1).height = 26.25; s.getRow(2).height = 18;
    ['單位', '職稱', '姓名', '將屆未報時數(小時)', '申請換休(小時)', '准(小時)', '駁(小時)'].forEach((v, i) => put(2, i + 2, v));
    ['份數', '', '時數', '換休'].forEach((v, i) => put(2, i + 10, v)); put(2, 14, '准天數', { bold: true, color: { argb: 'FF993300' } }); put(2, 15, '駁天數', { bold: true, color: { argb: 'FF333399' } }); put(2, 16, '駁剩餘時數', { bold: true, size: 9, color: { argb: 'FF333399' } });
    rows.forEach((x, i) => {
      const r = i + 3, f = (q, v) => ({ formula: q, result: v }), G = 'FFD9D9D9', big = (c) => ({ name: '新細明體', size: 16, bold: true, color: { argb: c } });
      s.getRow(r).height = 21; put(r, 1, i + 1, { name: '新細明體' }, null, {});
      [`${org.team}分隊`, x.title, x.name, x.before, x.before, x.used].forEach((v, k) => put(r, k + 2, v)); put(r, 8, f(`F${r}-G${r}`, x.rest), {}, 'FFFFFF00');
      put(r, 10, i + 1, {}, G); put(r, 11, x.name, {}, G); put(r, 12, f(`E${r}`, x.before), {}, G); put(r, 13, f(`G${r}`, x.used), {}, G);
      put(r, 14, f(`QUOTIENT(G${r},12)`, Math.floor(x.used / 12)), big('FF993300')); put(r, 15, f(`QUOTIENT(H${r},12)`, Math.floor(x.rest / 12)), big('FF333399')); put(r, 16, f(`MOD(H${r},12)`, x.rest % 12), big('FF333399'));
    });
    s.pageSetup = { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0, printArea: `B$1:H$${rows.length + 2}`, margins: { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 } };
    return wb;
  }

  function importWorkbook(wb) {
    const ws = wb.getWorksheet('換休管制表');
    if (!ws) {
      const is = (f) => { try { f(wb); return true; } catch (e) { return false; } };
      throw new Error(is(parseRoster) || is(parseOvertime) ? '這是預定表或超勤報表。請先匯入換休的 Excel，再按「匯入預定表／超勤」。' : '找不到「換休管制表」工作表');
    }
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
      if (!m || text(s.getCell('A1')).includes(VIEW)) continue;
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
  const short = (l) => mmdd(l) + (l.hours === E.FULL ? '' : `-${E.pad(l.hours)}`);
  const mmdd = (l) => l.date.slice(4).replace('-', '');

  const isMade = (wb) => { const s = wb.getWorksheet('換休管制表'); return !!s && [MARK, OLD_MARK].includes(text(s.getCell('A1'))); };
  // 能不能當匯出的底稿：要有原本的兩張工作表和登記區
  const usable = (wb) => !!wb.getWorksheet('換休管制表') && !!wb.getWorksheet('換休') && !isMade(wb);

  /* 以原檔為底稿匯出：沒有變動的格子、顏色、隱藏列、公式都保持原樣，只改有變動的內容並往下補新年度。
     tpl        = { buffer, nameRows? }  nameRows 只有內建空白版面才需要
     keepYears  = 要保留哪幾年的「NNN登記」分頁
     live       = 登記分頁放公式，在 Excel 裡打日期就會自動扣 */
  async function exportWorkbook(ExcelJS, tpl, data, keepYears, live) {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(tpl.buffer);
    if (!usable(wb)) throw new Error('底稿不是原本的換休 Excel');
    // 原檔裡有指向別的勤務表的名稱，這兩張表沒有用到，留著開檔會出現更新連結的警告
    wb.definedNames.model = wb.definedNames.model.filter((n) => !n.ranges.some((x) => x.includes('[')));
    wb.calcProperties = Object.assign({}, wb.calcProperties, { fullCalcOnLoad: true });
    wb.worksheets.filter((s) => /^(\d{3}登記|扣\d{3}\(勿動\))$/.test(s.name)).forEach((s) => wb.removeWorksheet(s.id));
    const ws = wb.getWorksheet('換休管制表'), cs = wb.getWorksheet('換休'), N = 35, LAB = 2 * N + 1;
    // 共用公式先攤開，之後才能搬動
    for (const s of [ws, cs]) s.eachRow((r) => r.eachCell((c) => { if (isFormula(c)) c.value = { formula: c.formula, result: c.result }; }));
    const val = (r, c) => text(ws.getCell(r, c));
    const put = (r, c, v) => { if (val(r, c) !== String(v ?? '')) ws.getCell(r, c).value = v === '' || v === undefined ? null : v; };
    const cp = (a, b, over) => { b.style = over ? Object.assign({}, a.style, over) : a.style; };
    let W = Math.max(ws.columnCount, 27);

    let header = 0; for (let r = 3; r <= ws.rowCount; r++) if (val(r, 1) === '範例') header = r;
    if (!header) throw new Error('底稿找不到登記區（A 欄的「範例」）');
    let off = 0; cs.getRow(3).eachCell((c) => { const m = !off && isFormula(c) && /換休管制表!\$?[A-Z]+\$?(\d+)/.exec(c.formula); if (m) off = +m[1] - 3; });
    if (off !== header - 2) throw new Error('底稿的「換休」分頁和登記區對不起來');

    const wipe = (s, from, to, c1, c2) => { for (let r = from; r <= to; r++) for (let c = c1; c <= c2; c++) { const x = s.getCell(r, c); x.value = null; x.style = {}; } };
    // 上次自動產生的區塊拿掉重做（一定在最後面）
    for (let r = header + 1; r <= ws.rowCount; r++) if (/自動產生|只要打4碼/.test(val(r, 1))) {
      wipe(cs, r - off, cs.rowCount, 1, 2 * N);
      for (let q = r; q <= ws.rowCount; q++) { const x = ws.getRow(q); x.hidden = false; x.outlineLevel = 0; }
      wipe(ws, r, ws.rowCount, 1, W); break;
    }

    // 上次自動產生區塊的變紅規則也拿掉，否則每匯出一次就多一份
    ws.conditionalFormattings = ws.conditionalFormattings.filter((f) => !f.rules.some((x) => (x.formulae || []).some((q) => String(q).includes('時數不足'))));
    // 在 at 之前插入 n 列，兩張表的公式、隱藏列、條件格式一起往下移
    function insert(at, n) {
      const SH = (r) => (r >= at ? r + n : r);
      const move = (s, from, c2, rows) => {
        for (let r = s.rowCount; r >= from; r--) {
          for (let c = 1; c <= c2; c++) { const a = s.getCell(r, c), b = s.getCell(r + n, c); b.value = isFormula(a) ? { formula: a.formula, result: a.result } : a.value; b.style = a.style; a.value = null; a.style = {}; }
          if (rows) { const a = s.getRow(r), b = s.getRow(r + n); b.hidden = a.hidden; b.height = a.height; b.outlineLevel = a.outlineLevel; a.hidden = false; a.height = undefined; a.outlineLevel = 0; }
        }
      };
      if (at > header) move(cs, at - off, 2 * N, false);
      move(ws, at, W, true);
      ws.eachRow((r) => r.eachCell((c) => { if (isFormula(c)) c.value = { formula: c.formula.replace(/(換休!)?(\$?[A-Z]{1,3}\$?)(\d+)/g, (m, s, a, b) => (s ? m : a + SH(+b))), result: c.result }; }));
      cs.eachRow((r) => r.eachCell((c) => { if (isFormula(c)) c.value = { formula: c.formula.replace(/(換休管制表!\$?[A-Z]{1,3}\$?)(\d+)/g, (m, a, b) => a + SH(+b)), result: c.result }; }));
      ws.conditionalFormattings.forEach((f) => { f.ref = f.ref.replace(/([A-Z]+)(\d+)/g, (m, a, b) => a + SH(+b)); });
      if (at <= header) { header += n; off += n; }
    }

    // ---- 人員：先對姓名，再對原本的欄位（改名），其他是新人
    const ps = data.people, names = ps.map((p) => p.name), cols = ps.map(() => 0), taken = new Set();
    const tname = {}; for (let c = 2; c <= W; c++) if (val(2, c)) tname[c] = val(2, c);
    ps.forEach((p, i) => { const c = Object.keys(tname).find((q) => tname[q] === p.name && !taken.has(+q)); if (c) { cols[i] = +c; taken.add(+c); } });
    ps.forEach((p, i) => { const c = +(/^p(\d+)$/.exec(p.id) || [])[1]; if (!cols[i] && tname[c] && !taken.has(c)) { cols[i] = c; taken.add(c); } });
    ps.forEach((p, i) => { if (cols[i]) return; let c = 2; while (tname[c] || taken.has(c)) c++; cols[i] = c; taken.add(c); });
    const last = Math.max(W, ...cols);
    if (last > N + 1) throw new Error(`原格式最多放 ${N} 人，請先清掉不需要的人員`);
    for (let c = W + 1; c <= last; c++) { for (let r = 1; r <= ws.rowCount; r++) cp(ws.getCell(r, 26), ws.getCell(r, c)); ws.getColumn(c).width = ws.getColumn(26).width; }
    W = last;
    const nameRows = tpl.nameRows || Array.from({ length: header - 1 }, (_, i) => i + 2).filter((r) => Object.keys(tname).some((c) => val(r, +c) === tname[c]));
    ps.forEach((p, i) => {
      const c = cols[i];
      nameRows.forEach((r) => { const x = ws.getCell(r, c); if (isFormula(x)) x.value = { formula: x.formula, result: p.name }; else put(r, c, p.name); });
      if (p.status) put(1, c, p.status); else if (isNaN(+val(1, c)) || !val(1, c)) ws.getCell(1, c).value = c - 1;
      if (ws.getColumn(c).hidden) ws.getColumn(c).hidden = false;
    });
    Object.keys(tname).map(Number).filter((c) => !taken.has(c)).forEach((c) => { // 清掉的人：內容拿掉、欄位隱藏
      for (let r = 2; r <= ws.rowCount; r++) if (!isFormula(ws.getCell(r, c))) ws.getCell(r, c).value = null;
      for (let r = 3; r <= ws.rowCount; r++) { const x = ws.getCell(r, c); if (isFormula(x)) x.value = { formula: x.formula, result: 0 }; }
      for (let r = 3; r <= cs.rowCount; r++) [[c - 1, ''], [N + c - 1, ''], [LAB + c - 1, 0]].forEach(([q, v]) => { const x = cs.getCell(r, q); if (isFormula(x)) x.value = { formula: x.formula, result: v }; });
      ws.getColumn(c).hidden = true;
    });

    const own = ps.map((p) => data.leaves.filter((l) => l.pid === p.id).sort((a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : 0)));
    const calc = ps.map((p, i) => E.allocate(p.grants, own[i])), issues = data.issues || [];
    const info = new Map(regYears(data).map((x) => [x.year, x]));
    const keep = [...new Set(keepYears || [...info.values()].filter((x) => x.auto).map((x) => x.year))].sort();
    const isReg = (y) => keep.includes(y) && (!info.get(y) || info.get(y).auto); // 以登記分頁為準、管制表自動產生的年份
    const regs = keep.filter(isReg);

    // ---- 每月時數、剩餘換休時數：缺的年度照最後一年的樣子往下補
    const scan = (re) => { const o = {}; for (let r = 3; r < header; r++) { const m = re.exec(val(r, 1)); if (m) o[E.ym(+m[1], +m[2])] = r; } return o; };
    const G = /^(\d{3})年(\d{1,2})月(?:剩餘)?時數$/, Q = /^(\d{3})年(\d{1,2})月剩餘換休時數$/;
    const top = (o) => Math.max(...Object.keys(o).map(Number));
    const need = Math.max(...ps.flatMap((p) => Object.keys(p.grants).map((k) => E.yOf(+k))), ...regs, E.yOf(top(scan(G))));
    const labRow = {}; let labEnd = 2;
    for (let r = 3; r <= cs.rowCount; r++) { const v = text(cs.getCell(r, LAB)); if (/^\d{5}$/.test(v)) { labRow[E.ym(+v.slice(0, 3), +v.slice(3))] = r; labEnd = r; } }
    for (let y = E.yOf(top(scan(G))) + 1; y <= need; y++) {
      const g = scan(G)[E.ym(y - 1, 12)]; insert(g + 1, 13);
      for (let i = 0; i < 13; i++) for (let c = 1; c <= W; c++) cp(ws.getCell(g - 12 + i, c), ws.getCell(g + 1 + i, c));
      for (let m = 1; m <= 12; m++) ws.getCell(g + 1 + m, 1).value = `${y}年${m}月剩餘時數`;
      const q = scan(Q)[E.ym(y - 1, 12)]; insert(q + 2, 13);
      for (let i = 0; i < 13; i++) for (let c = 1; c <= W; c++) cp(ws.getCell(q - 11 + i, c), ws.getCell(q + 2 + i, c));
      for (let m = 1; m <= 12; m++) ws.getCell(q + 1 + m, 1).value = `${y}年${m}月剩餘換休時數`;
      for (let c = 2; c <= W; c++) { const a = ws.getCell(q + 1, c); if (isFormula(a)) ws.getCell(q + 14, c).value = { formula: `SUM(${colName(c)}${q + 2}:${colName(c)}${q + 13})`, result: 0 }; }
      for (let m = 1; m <= 12; m++) {
        const r = labEnd + 1;
        for (let c = LAB; c <= LAB + N; c++) {
          const a = cs.getCell(labEnd, c), b = cs.getCell(r, c); cp(a, b);
          b.value = c === LAB ? +E.label(E.ym(y, m)) : { formula: a.formula.replace(new RegExp(`(\\$?${colName(LAB)}\\$?)${labEnd}\\b`), `$1${r}`), result: 0 };
        }
        labRow[E.ym(y, m)] = r; labEnd = r;
      }
    }
    const gRow = scan(G), rRow = scan(Q), gEnd = gRow[top(gRow)] + 1;
    const used = calc.map((x) => { const u = {}; Object.values(x.result).forEach((q) => q.pieces.forEach((z) => { u[z.src] = (u[z.src] || 0) + z.hours; })); return u; });
    ps.forEach((p, i) => {
      const c = cols[i], C = colName(c), T = colName(LAB + c - 1);
      for (const k in gRow) if (+k >= E.ym(FIRST_YEAR, 1)) put(gRow[k], c, p.grants[k]);
      for (const k in rRow) {
        if (+k < E.ym(tpl.nameRows ? FIRST_YEAR : 114, 1) || !labRow[k]) continue;
        const x = ws.getCell(rRow[k], c), ref = `換休!${T}${labRow[k]}`;
        // 原檔 114 年有幾格對錯月份，一併對正
        const ok = isFormula(x) && new RegExp(ref + '(?!\\d)').test(x.formula);
        x.value = { formula: ok ? x.formula : `${C}${gRow[k]}-${ref}`, result: (p.grants[k] || 0) - (used[i][k] || 0) };
        const z = cs.getCell(labRow[k], LAB + c - 1); if (isFormula(z)) z.value = { formula: z.formula, result: used[i][k] || 0 };
      }
      if (tpl.nameRows) for (const k in labRow) { const z = cs.getCell(labRow[k], LAB + c - 1); if (isFormula(z)) z.value = { formula: z.formula, result: used[i][k] || 0 }; }
      for (const k in rRow) if (E.mOf(+k) === 12 && +k > E.ym(tpl.nameRows ? FIRST_YEAR : 114, 1)) {
        const r = rRow[k], x = ws.getCell(r + 1, c); let s = 0; for (let q = r - 11; q <= r; q++) s += +val(q, c) || 0;
        x.value = { formula: `SUM(${C}${r - 11}:${C}${r})`, result: s };
      }
    });

    // ---- 登記區
    const link = (r, c) => { // 換休分頁：從登記格拆出月份和時數，公式同原檔
      const a = `換休管制表!${colName(c)}${r}`, v = val(r, c), m = /^\((.*?)\)/.exec(v), t = /-(\d+)-(\d+)$/.exec(v), f = `FIND("-",SUBSTITUTE(${a},"-","",1))`;
      const x = cs.getCell(r - off, c - 1), z = cs.getCell(r - off, N + c - 1);
      cp(cs.getCell(3, c - 1), x); cp(cs.getCell(3, N + c - 1), z);
      x.value = { formula: `IFERROR(MID(${a},SEARCH("(",${a})+1,SEARCH(")",${a})-SEARCH("(",${a})-1),"")`, result: m ? m[1] : '' };
      z.value = { formula: `IF(${a}="","",IF(COUNTIF(${a},"*-*")=1,MID(${a},${f}+2,2)-MID(${a},${f}-1,2),12))`, result: v === '' ? '' : t ? +t[2] - +t[1] : 12 };
    };
    const secs = []; let year = 0, legacy = false, prev;
    for (let r = header + 1; r <= ws.rowCount; r++) {
      const lab = val(r, 1), a = /^(\d{3})年/.exec(lab);
      if (a && (+a[1] >= 114 || lab.startsWith(a[1] + '年度'))) { year = +a[1]; legacy = false; } else if (!year || legacy) { year = r - header <= 16 ? 112 : 113; legacy = true; }
      if (!prev || prev.year !== year) secs.push(prev = { year, start: r, end: r }); else prev.end = r;
    }
    const tail = secs[secs.length - 1], mark = (r) => JSON.stringify(ws.getCell(r, 3).fill || null) + !!(ws.getCell(r, 3).border || {}).left;
    { let e = tail.start; while (e < tail.end && mark(e + 1) === mark(tail.start)) e++; tail.end = e; }
    const base = tail.end; // 樣式樣本
    const at = (y) => secs.find((x) => x.year === y);
    const paint = (r, y) => {
      const th = [8, 5, 7, 9][(((y - 116) % 4) + 4) % 4], fill = { type: 'pattern', pattern: 'solid', fgColor: { theme: th, tint: 0.5999938962981048 } };
      for (let c = 1; c <= W; c++) { const x = ws.getCell(r, c); x.value = null; cp(ws.getCell(base, c === 1 ? 1 : c === 2 || !(ws.getCell(base, c).border || {}).left ? 3 : c), x, c === 1 ? {} : { fill }); }
      cp(ws.getCell(at(tail.year).start, 1), ws.getCell(r, 1)); ws.getRow(r).hidden = false;
    };
    const canon = (t, y) => { const x = parsePiece(t, y); return x ? E.pieceText(x.src, x.date, x.hours) : t; };
    const pieces = (i, ls) => ls.flatMap((l) => {
      const x = calc[i].result[l.id], out = x.pieces.map((q) => E.pieceText(q.src, l.date, q.hours));
      if (x.short) out.push(`時數不足${mmdd(l)}差${x.short}`);
      return out;
    });
    const years = [...new Set([...info.keys(), ...issues.map((x) => x.year)])].sort();
    for (const y of years) {
      const want = ps.map((p, i) => pieces(i, own[i].filter((l) => yearOf(l) === y && !(isReg(y) && l.src === undefined)))
        .concat(issues.filter((q) => q.pid === p.id && q.year === y && !(isReg(y) && q.raw[0] !== '(')).map((q) => q.raw)));
      let s = at(y); const most = Math.max(0, ...want.map((x) => x.length));
      if (!s) {
        if (!most) continue;
        const e = secs[secs.length - 1].end; s = { year: y, start: e + 1, end: e + Math.max(47, most + 5) };
        for (let r = s.start; r <= s.end; r++) { paint(r, y); for (let c = 2; c <= N + 1; c++) link(r, c); }
        secs.push(s); ws.getCell(s.start, 1).value = `${y}年度`;
      }
      ps.forEach((p, i) => {
        const c = cols[i], have = []; for (let r = s.start; r <= s.end; r++) if (val(r, c)) have.push(canon(val(r, c), y));
        if (JSON.stringify([...have].sort()) === JSON.stringify([...want[i]].sort())) return; // 沒變動就不碰
        const cap = s.end - s.start + 1;
        if (want[i].length > cap) {
          if (y < 114) throw new Error(`${y} 年 ${p.name} 的登記超過原本的格數`);
          const n = want[i].length - cap + 5, e = s.end; insert(e + 1, n);
          for (let r = e + 1; r <= e + n; r++) { for (let q = 1; q <= W; q++) cp(ws.getCell(e, q), ws.getCell(r, q)); ws.getRow(r).hidden = ws.getRow(e).hidden; }
          s.end = e + n; secs.forEach((x) => { if (x.start > e) { x.start += n; x.end += n; } });
          for (let r = e + 1; r <= s.end; r++) for (let q = 2; q <= N + 1; q++) link(r, q);
        }
        for (let r = s.start; r <= s.end; r++) { put(r, c, want[i][r - s.start]); link(r, c); }
      });
    }
    const first = header + 1, engines = []; let bottom = secs[secs.length - 1].end;
    // 以登記分頁為準的年份排在最後，前面所有登記都先扣完才輪到它
    regs.forEach((y) => {
      const ent = own.map((ls) => ls.filter((l) => yearOf(l) === y && l.src === undefined)), res = ent.map((ls, i) => pieces(i, ls));
      const IN = Math.max(100, ...ent.map((q) => q.length + 40)), OUT = Math.max(live ? 100 : 47, ...res.map((q) => q.length + (live ? 50 : 5))), t = bottom + 1;
      for (let r = t; r < t + OUT; r++) { paint(r, y); ps.forEach((p, i) => { if (res[i][r - t]) ws.getCell(r, cols[i]).value = res[i][r - t]; }); for (let c = 2; c <= N + 1; c++) link(r, c); }
      ws.getCell(t, 1).value = `${y}年度${AUTO}`; bottom = t + OUT - 1;
      engines.push({ y, ent, res, IN, OUT, top: t });
    });
    if (bottom - off > 450) cs.eachRow((r) => r.eachCell((c) => { if (isFormula(c) && c.formula.startsWith('SUMIF')) c.value = { formula: c.formula.replace(/([A-Z]\$?)450\b/g, `$1${bottom - off + 50}`), result: c.result }; }));

    // ---- NNN登記
    const thin = { style: 'thin', color: { argb: 'FF999999' } }, HEAD = 'FFF6F7D7', SUM = 'FFF2F2F2';
    const dye = (r, n, fill, bold) => { for (let c = 1; c <= n; c++) r.getCell(c).style = { font: { name: '微軟正黑體', size: 12, bold: !!bold }, alignment: { horizontal: 'center' }, border: { left: thin, right: thin, top: thin, bottom: thin }, fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: fill } } }; };
    const max = Math.max(...cols);
    const list = (y, note, lists) => {
      const g = wb.addWorksheet(`${y}登記`, { views: [{ state: 'frozen', xSplit: 1, ySplit: 5 }] });
      g.getCell('A1').value = note; g.getCell('A1').font = { name: '微軟正黑體', size: 12, bold: true };
      dye(g.getRow(3), max, HEAD, true); g.getCell(3, 1).value = '姓名'; ps.forEach((p, i) => { g.getCell(3, cols[i]).value = p.name + (p.status ? `(${p.status})` : ''); });
      const h = Math.max(20, ...lists.map((c) => c.length + 5));
      for (let i = 0; i < h; i++) { const q = g.getRow(6 + i); dye(q, max, 'FFFFF2CC'); q.getCell(1).value = i + 1; ps.forEach((p, n) => { const x = q.getCell(cols[n]); x.numFmt = '@'; if (lists[n][i]) x.value = lists[n][i]; }); }
      g.getColumn(1).width = 10; for (let c = 2; c <= max; c++) g.getColumn(c).width = 19;
    };
    keep.forEach((y) => {
      const x = engines.find((e) => e.y === y), extra = ps.map((p) => issues.filter((q) => q.pid === p.id && q.year === y && q.raw[0] !== '(').map((q) => q.raw));
      if (!x) list(y, `${y}年登記${VIEW}：紀錄以「換休管制表」為準，要改請改那邊。`, ps.map((p, i) => own[i].filter((l) => yearOf(l) === y).map((l) => E.pieceText(l.src, l.date, l.hours))));
      else if (live) liveSheets(wb, x, { later: new Set(regs.filter((v) => v > y)), ws, ps, own, calc, cols, last: max, names, first, gEnd, gRow, N, off, paint: dye, HEAD, SUM, extra });
      else list(y, `${y}年登記：整天打 0511，只扣2小時打 0511-02。在這裡修改後，要匯入網頁才會重新計算扣哪個月。`, x.ent.map((ls, i) => ls.map(short).concat(extra[i])));
    });
    wb.worksheets.forEach((s) => { let n = 1; s.conditionalFormattings.forEach((f) => f.rules.forEach((x) => { x.priority = n++; })); });
    return wb;
  }

  // 「NNN登記」＋隱藏的「扣NNN(勿動)」：在 Excel 裡重現 engine.js 的扣法（依填寫順序，從最舊的月份先扣）
  function liveSheets(wb, { y, ent, res, IN, OUT, top }, { later, ws, ps, own, calc, last, names, first, gEnd, gRow, N, off, paint, HEAD, SUM, cols, extra }) {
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
      const q = g.getRow(I0 + i); paint(q, last, 'FFFFF2CC'); q.getCell(1).value = i + 1;
      ps.forEach((p, n) => { const x = q.getCell(cols[n]), v = ent[n][i] ? short(ent[n][i]) : extra[n][i - ent[n].length]; x.numFmt = '@'; if (v) x.value = v; });
    }
    h.getCell('A1').value = '此表由公式計算，請勿修改'; h.getCell('A3').value = '各月期初餘額'; h.getCell(H0 - 1, 1).value = '每筆登記時數(格式不對=0)';
    ['處理到第幾筆', '這筆還要扣幾小時', '扣的月份序號', '該月扣前餘額', '本次扣', '指標', '指標月剩餘'].forEach((s, j) => { h.getCell(blk[j] - 2, 1).value = s; });
    const mons = Array.from({ length: 36 }, (_, i) => E.ym(y - 2, 1) + i);
    mons.forEach((k, i) => { h.getCell(B0 + i, 1).value = E.label(k); });
    const X0 = last + 5; // 隱藏的檢查欄
    ps.forEach((p, i) => {
      const c = cols[i], C = colName(c), X = colName(X0 + c - 2), Hc = colName(N + c - 1), rng = `${C}$5:${C}$${I0 + IN}`;
      f(g.getCell(3, c), `${M}${C}$2&IF(ISTEXT(${M}${C}$1),"("&${M}${C}$1&")","")`, names[i] + (p.status ? `(${p.status})` : ''));
      for (let q = 0; q < IN; q++) {
        const x = `INDEX(${G}${rng},${q + 2})`, z = `INDEX(${rng},${q + 2})`;
        const n = `IF(LEN(${x})=4,12,IF(MID(${x},5,1)<>"-",0,IF(LEN(${x})<=7,VALUE(MID(${x},6,2)),IF(AND(LEN(${x})=10,MID(${x},8,1)="-"),VALUE(MID(${x},9,2))-VALUE(MID(${x},6,2)),0))))`;
        f(h.getCell(H0 + q, c), `IF(${x}="",0,IFERROR(IF(AND(LEN(${x})>=4,VALUE(MID(${x},1,2))>=1,VALUE(MID(${x},1,2))<=12,DAY(DATE(${y + 1911},MID(${x},1,2),MID(${x},3,2)))=VALUE(MID(${x},3,2)),${n}>=1,${n}<=12),${n},0),0))`);
        f(g.getCell(I0 + q, X0 + c - 2), `IF(${z}="",0,IF(OR(${H}${C}${H0 + q}=0,SUMPRODUCT(--(${rng}=${z}))>1,COUNTIF(${M}${C}$${top}:${C}$${top + OUT - 1},"時數不足"&LEFT(${z},4)&"*")>0),1,0))`);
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
      g.getColumn(X0 + c - 2).hidden = true;
    });
    const L = colName(last), area = `B${I0}:${L}${I0 + IN - 1}`, rule = (ref, formula) => g.addConditionalFormatting({ ref, rules: [{ type: 'expression', priority: 1, formulae: [formula], style: { fill: RED } }] });
    rule(area, `${colName(X0)}${I0}=1`); rule(`B4:${L}4`, 'B4>0');
    ws.addConditionalFormatting({ ref: `B${top}:${L}${top + OUT - 1}`, rules: [{ type: 'expression', priority: 2, formulae: [`LEFT(B${top},4)="時數不足"`], style: { fill: RED } }] });
    g.dataValidations.add(area, { type: 'custom', allowBlank: true, showErrorMessage: true, errorTitle: '格式不對或人員已不在隊上', error: '整天打4碼日期(0511)；只扣幾小時就加時數(0511-02＝扣2小時，最多12)', formulae: [`AND(LEN(B${I0})>=4,LEN(B${I0})<=10,ISERROR(FIND("(",B$3)))`] });
    g.getColumn(1).width = 20; for (let c = 2; c <= last; c++) g.getColumn(c).width = 14;
  }

  const api = { importWorkbook, exportWorkbook, parsePiece, parseRoster, parseOvertime, exportMonth, exportForms, exportSummary, regYears, usable };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.Excel = api;
})(typeof self !== 'undefined' ? self : this);
