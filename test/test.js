// node test/test.js   （全部使用虛構資料）
require('child_process').execFileSync(process.execPath, [require('path').join(__dirname, '../version.js'), '--check'], { stdio: 'inherit' });
const assert = require('assert');
const E = require('../engine.js'), X = require('../excel.js'), ExcelJS = require('../vendor/exceljs.min.js');
const L = (id, date, hours = 12, src) => ({ id, pid: 'a', date, hours, ...(src === undefined ? {} : { src }) });
const p = E.parseInput;

assert.deepStrictEqual(p('0511', 116), { date: '116-05-11', hours: 12 });
assert.strictEqual(p('0511-02', 116).hours, 2);
assert.strictEqual(p('0511-2', 116).hours, 2);
assert.strictEqual(p('0511-19-22', 116).hours, 3);
for (const bad of ['511', '0230', '0229', '1301', '0101-13', '0101-00', '0101/02', '', '0101-08-22']) assert(p(bad, 116).error, bad);
assert(!p('0229', 117).error, '117 年是閏年');

// 從最舊的先扣，跨月拆筆
let r = E.allocate({ [E.ym(114, 1)]: 4, [E.ym(114, 2)]: 5, [E.ym(114, 3)]: 30 }, [L('x', '116-01-05')]);
assert.deepStrictEqual(r.result.x.pieces.map((q) => q.hours), [4, 5, 3]);
assert.strictEqual(r.bal[E.ym(114, 3)], 27);
assert.deepStrictEqual(r.result.x.pieces.map((q) => q.before), [4, 5, 30]);
assert.strictEqual(E.pieceText(E.ym(114, 1), '116-01-05', 4), '(11401)0105-08-12');
assert.strictEqual(E.pieceText(E.ym(114, 1), '116-01-05', 12), '(11401)0105');
// 滿 24 個月的當月還能扣，下個月就不行；也不能預支之後的月份
r = E.allocate({ [E.ym(114, 1)]: 24, [E.ym(116, 5)]: 24 }, [L('a', '116-01-31'), L('b', '116-02-01')]);
assert.strictEqual(r.result.a.short, 0); assert.strictEqual(r.result.b.short, 12);
// 依日期而不是輸入順序；舊檔指定月份的照原樣扣
r = E.allocate({ [E.ym(115, 1)]: 12, [E.ym(115, 2)]: 24 }, [L('late', '116-03-01'), L('early', '116-02-01'), L('old', '115-12-01', 12, E.ym(115, 2))]);
assert.strictEqual(r.result.early.pieces[0].src, E.ym(115, 1)); assert.strictEqual(r.result.late.pieces[0].src, E.ym(115, 2));
assert.deepStrictEqual(E.summary({ [E.ym(113, 12)]: 3, [E.ym(114, 1)]: 5, [E.ym(115, 1)]: 7, [E.ym(116, 2)]: 9 }, E.ym(116, 1)), { usable: 12, expiring: 5, archived: 3 });
// 封存申請：准是當月扣到滿兩年那個月的，駁排在上班日、避開換休日、零頭放最後
const sl = E.seal({ [E.ym(114, 1)]: 50, [E.ym(114, 2)]: 9 }, [L('a', '115-12-01'), L('b', '116-01-05')], E.ym(116, 1), [20, 5, 3, 9, 10]);
assert.deepStrictEqual([sl.before, sl.used, sl.rest, sl.lack], [38, 12, 26, 0]);
assert.deepStrictEqual(sl.ok, [{ day: 5, hours: 12 }]); assert.deepStrictEqual(sl.no, [{ day: 3, hours: 12 }, { day: 9, hours: 12 }, { day: 10, hours: 2 }]);
assert.strictEqual(E.seal({ [E.ym(114, 1)]: 30 }, [], E.ym(116, 1), [1]).lack, 18);
assert.strictEqual(X.parsePiece('(11303)03/20', 115).date, '115-03-20');
assert.strictEqual(X.parsePiece('(11201)622', 112).date, '112-06-22');

(async () => {
  const wb = new ExcelJS.Workbook(), s = wb.addWorksheet('換休管制表');
  s.getRow(1).values = ['', 1, '調走']; s.getRow(2).values = ['姓名', '甲', '乙'];
  s.getRow(3).values = ['114年1月剩餘時數', 20, 12]; s.getRow(4).values = ['114年1月剩餘換休時數', 99, 99];
  s.getCell('A5').value = '範例';
  s.getCell('A30').value = '115年度'; s.getCell('B30').value = '(11401)0105'; s.getCell('B31').value = '壞資料';
  s.getCell('C31').value = '(114)0203'; s.getCell('C32').value = '(11401)0301-08-10';
  s.getCell('B32').value = { formula: '"(11401)0101"', result: '(11401)0101' };
  const g = wb.addWorksheet('116登記'); g.getCell('B6').value = '0110-02';
  const { data, warnings } = X.importWorkbook(wb);
  assert.strictEqual(data.people[1].status, '調走'); assert.strictEqual(data.leaves.length, 3); assert.strictEqual(warnings.length, 0);
  assert.strictEqual(data.issues.length, 2);
  assert.strictEqual(data.issues[0].raw, '壞資料');
  assert.strictEqual(data.issues[1].why, '括號裡只有年份，少了月份'); assert.strictEqual(data.issues[1].guess, '(11401)0203');
  const a = data.people[0];
  assert.strictEqual(E.allocate(a.grants, data.leaves.filter((l) => l.pid === a.id)).bal[E.ym(114, 1)], 6);
  // 匯出再匯入：餘額、登記、狀態、待確認都要一樣，不管留不留登記分頁
  const b0 = data.people.map((q) => E.allocate(q.grants, data.leaves.filter((l) => l.pid === q.id)).bal);
  assert.deepStrictEqual(X.regYears(data, 116).map((x) => [x.year, x.count, x.auto]), [[115, 2, false], [116, 1, true], [117, 0, false]]);
  // 勤務預定表：只取換休，後面的數字是順位不是時數
  const rw = new ExcelJS.Workbook(), rs = rw.addWorksheet('Table 1');
  rs.getCell('C1').value = '某分隊116年2月預定表'; rs.getRow(2).values = ['日期', '姓名', '甲', '乙 ', '丙'];
  rs.getRow(3).values = ['1', '一', '換休3', 'V1']; rs.getRow(4).values = [28, '日', '休假', '換休']; rs.getRow(5).values = ['30', '二', '換休'];
  assert.deepStrictEqual(X.parseRoster(rw), { months: [[116, 2]], duty: { [E.ym(116, 2)]: { '丙': [1, 28] } }, org: null, list: [{ name: '甲', date: '116-02-01', raw: '換休3' }, { name: '乙', date: '116-02-28', raw: '換休' }] });
  assert.throws(() => X.importWorkbook(rw), /匯入預定表/);
  // 超勤報表：只取姓名第一行，不帶出身分證字號
  const ow = new ExcelJS.Workbook(), os = ow.addWorksheet('W'); os.getCell('A1').value = '某分隊116年1月加班費印領清冊';
  os.getRow(2).values = ['職稱', '姓名及\n身分證字號', '補休\nF', '超勤未請領\n時數 I-J'];
  os.getRow(3).values = ['隊員', '甲\nA000000000', '10,20', '35']; os.getRow(4).values = ['', '', 24]; os.mergeCells('B3:B4'); os.mergeCells('D3:D4');
  os.getRow(5).values = ['隊員', '乙\nB000000000', '', '']; os.mergeCells('B5:B6'); os.getRow(9).values = ['製表', '', '分隊長'];
  assert.deepStrictEqual(X.parseOvertime(ow), { ym: [116, 1], rows: [{ title: '隊員', duty: [], name: '甲', left: 35, days: [10, 20], hours: 24 }, { title: '隊員', duty: [], name: '乙', left: 0, days: [], hours: 0 }] });
  const mo = X.exportMonth(ExcelJS, data, 116, 1).worksheets[0];
  assert.strictEqual(mo.getCell('B1').value, '116年1月 換休'); assert.strictEqual(mo.getCell('C21').value, '甲'); assert.strictEqual(mo.getCell('C22').value, '(11401)0110-08-10'); assert.strictEqual(mo.getCell('A21').value, 1); assert.throws(() => X.parseRoster(wb), /看不出/);
  global.window = {}; require('../layout.js');
  const tpl = { buffer: Buffer.from(window.HX_LAYOUT.data, 'base64'), nameRows: window.HX_LAYOUT.nameRows };
  for (const [keep, live] of [[[116]], [[]], [[115]], [[115, 116, 117]], [[116], 1], [[115, 116, 117], 1]]) {
    const out = new ExcelJS.Workbook(); await out.xlsx.load(await (await X.exportWorkbook(ExcelJS, tpl, data, keep, live)).xlsx.writeBuffer());
    assert(X.usable(out)); assert.strictEqual(out.getWorksheet('換休管制表').getRow(3).hidden, true, '隱藏列要保留');
    assert.deepStrictEqual(out.worksheets.filter((q) => q.state !== 'hidden').map((q) => q.name), ['換休管制表', '換休', ...keep.map((y) => y + '登記')]);
    const back = X.importWorkbook(out);
    assert.deepStrictEqual(back.data.people.map((q) => E.allocate(q.grants, back.data.leaves.filter((l) => l.pid === q.id)).bal), b0);
    assert.strictEqual(back.data.leaves.length, 3); assert.strictEqual(back.data.issues.length, 2);
    assert.strictEqual(back.data.leaves.filter((l) => l.src === undefined).length, keep.includes(116) ? 1 : 0, String(keep));
    assert.strictEqual(back.data.people[1].status, '調走');
  }
  // Excel 對元素順序很嚴格：outlinePr 要在 pageSetUpPr 前面，否則開檔會跳修復
  const lib = require('fs').readFileSync(require.resolve('../vendor/exceljs.min.js'), 'utf8');
  assert(lib.indexOf('outlinePr.render(') < lib.indexOf('pageSetUpPr.render('));
  // Word 申請書：是合法的 zip，內容有轉義，沒列姓名在簽名處
  const dx = Buffer.from(require('../word.js').exportForms([{ name: '甲<&', title: '隊員', ...sl }], 116, 1, { bureau: '某局', brigade: '三', team: '某' })).toString('utf8');
  assert(dx.startsWith('PK') && dx.includes('甲&lt;&amp;') && dx.includes('核准') && dx.split('甲&lt;').length === 2);
  console.log('全部通過');
})().catch((e) => { console.error(e); process.exit(1); });
