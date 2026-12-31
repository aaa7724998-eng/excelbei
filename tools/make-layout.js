// 從原檔做出不含任何個人資料的空白版面 layout.js：node tools/make-layout.js 原檔.xlsx
const fs = require('fs'), path = require('path'), ExcelJS = require('../vendor/exceljs.min.js');
(async () => {
  const wb = new ExcelJS.Workbook(); await wb.xlsx.load(fs.readFileSync(process.argv[2]));
  const ws = wb.getWorksheet('換休管制表'), cs = wb.getWorksheet('換休');
  const nameRows = [2, 57, 70, 114], label = /^\d{3}年(\d{1,2}月剩餘(換休)?時數|度|換休)?$|^(姓名|範例)$/;
  [...wb.worksheets].filter((s) => s !== ws && s !== cs).forEach((s) => wb.removeWorksheet(s.id));
  for (const s of [ws, cs]) s.eachRow((r) => r.eachCell((c) => { if (c.formula) c.value = { formula: c.formula, result: /^(SUM|SUMIF)\(|^[A-Z]+\d+-/.test(c.formula) ? 0 : '' }; }));
  ws.eachRow((row, r) => row.eachCell((c) => {
    const v = c.value; if (r === 1 || (c.col === 1 && label.test(String(v)))) return;
    if (v && v.formula && r >= 70) return; // 112 年的剩餘已過期，不留公式
    c.value = null;
  }));
  for (let c = 2; c <= 27; c++) for (let r = 71; r <= 109; r++) if (r !== 83 && r !== 96 && r !== 109 && !ws.getCell(r, c).formula) ws.getCell(r, c).value = null;
  wb.definedNames.model = []; wb.creator = ''; wb.lastModifiedBy = ''; wb.title = ''; wb.company = ''; wb.lastPrinted = undefined; wb.created = wb.modified = new Date(0);
  const b = Buffer.from(await wb.xlsx.writeBuffer());
  fs.writeFileSync(path.join(__dirname, '../layout.js'), `// 空白版面，由 tools/make-layout.js 產生，不含個人資料\nwindow.HX_LAYOUT={nameRows:${JSON.stringify(nameRows)},data:"${b.toString('base64')}"};\n`);
  console.log(b.length);
})();
