// 個人申請書（Word）。docx 是一包 XML 的 zip，內容單純，所以直接產生，不另外引用套件。
(function (root) {
  'use strict';
  const E = typeof module !== 'undefined' && module.exports ? require('./engine.js') : root.Engine;

  const CRC = Array.from({ length: 256 }, (_, n) => { for (let k = 0; k < 8; k++) n = n & 1 ? 0xEDB88320 ^ (n >>> 1) : n >>> 1; return n >>> 0; });
  const crc32 = (b) => { let c = 0xFFFFFFFF; for (const x of b) c = CRC[(c ^ x) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };
  // 不壓縮的 zip
  function zip(files) {
    const enc = new TextEncoder(), parts = [], dir = []; let at = 0;
    const rec = (n, list) => { const v = new DataView(new ArrayBuffer(n)); let p = 0; for (const [size, x] of list) { if (size === 2) v.setUint16(p, x, true); else v.setUint32(p, x, true); p += size; } return new Uint8Array(v.buffer); };
    for (const [name, text] of files) {
      const n = enc.encode(name), d = enc.encode(text), c = crc32(d);
      const same = [[2, 20], [2, 0x0800], [2, 0], [2, 0], [2, 0x21], [4, c], [4, d.length], [4, d.length], [2, n.length], [2, 0]]; // 0x21 = 1980-01-01
      const h = rec(30, [[4, 0x04034b50], ...same]);
      parts.push(h, n, d);
      dir.push(rec(46, [[4, 0x02014b50], [2, 20], ...same, [2, 0], [2, 0], [2, 0], [4, 0], [4, at]]), n);
      at += h.length + n.length + d.length;
    }
    const size = dir.reduce((s, x) => s + x.length, 0);
    const all = [...parts, ...dir, rec(22, [[4, 0x06054b50], [2, 0], [2, 0], [2, files.length], [2, files.length], [4, size], [4, at], [2, 0]])];
    const out = new Uint8Array(all.reduce((s, x) => s + x.length, 0)); let p = 0; for (const x of all) { out.set(x, p); p += x.length; }
    return out;
  }

  const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  // o: size 點數、b 粗體、u 底線、color
  const run = (t, o = {}) => `<w:r><w:rPr>${o.b ? '<w:b/>' : ''}${o.color ? `<w:color w:val="${o.color}"/>` : ''}<w:sz w:val="${(o.size || 14) * 2}"/><w:szCs w:val="${(o.size || 14) * 2}"/>${o.u ? '<w:u w:val="single"/>' : ''}</w:rPr><w:t xml:space="preserve">${esc(t)}</w:t></w:r>`;
  const para = (runs, o = {}) => `<w:p><w:pPr>${o.page ? '<w:pageBreakBefore/>' : ''}<w:spacing w:before="${(o.before || 0) * 20}" w:after="${(o.after || 0) * 20}"${o.line ? ` w:line="${o.line * 20}" w:lineRule="exact"` : ''}/>${o.indent ? `<w:ind w:firstLine="${o.indent * 20}"/>` : ''}<w:jc w:val="${o.align || 'left'}"/></w:pPr>${runs}</w:p>`;

  /* 一人一頁。只寫單字「勤」「准」「駁」，姓名、簽章留白，右下角小字註明是誰的 */
  function exportForms(rows, y, m, org) {
    const src = E.ym(y, m) - E.WINDOW, last = new Date(y + 1911, m, 0).getDate(), W = [1400, ...Array(7).fill(1214)];
    const cell = (c, t, o) => `<w:tc><w:tcPr><w:tcW w:w="${W[c]}" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr>${para(t === '' ? '' : run(t, o), { align: 'center' })}</w:tc>`;
    const page = (x, i) => {
      const big = (t) => run(` ${t} `, { size: 18, u: true }), u = (t) => run(` ${t} `, { u: true });
      let grid = '';
      for (let w = 0; w < 5; w++) for (let k = 0; k < 4; k++) {
        grid += `<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="${k ? 480 : 330}" w:hRule="exact"/></w:trPr>` + cell(0, ['日期', '排班(勤/休)', '申請換休', '換休(准/駁)'][k], { size: 10, b: k === 0 || k === 3 });
        for (let c = 1; c <= 7; c++) {
          const d = w * 7 + c, o = x.ok.find((q) => q.day === d), z = x.no.find((q) => q.day === d);
          const t = d > last ? '' : k === 0 ? d : !o && !z ? '' : k === 1 ? '勤' : k === 2 ? (o || z).hours : o ? '准' : '駁';
          grid += cell(c, t, { size: k ? 12 : 10, b: !k, color: k && o ? 'C00000' : '' });
        }
        grid += '</w:tr>';
      }
      return para(run(`${org.bureau}未報超勤時數換補休申請書`, { size: 20 }), { align: 'center', page: i > 0, after: 10 })
        + para(run('本人係第') + u(org.brigade) + run('大隊') + u(org.team) + run('分隊　職稱') + big(x.title || '　　　') + run('　姓名' + '_'.repeat(20)) + run(`，因${E.yOf(src)}年`) + u(E.mOf(src)) + run('月尚餘未報超勤時數共') + big(x.before)
          + run(`小時，因補休期限將屆，擬申請於本(${y})年`) + u(m) + run('月申請換休共') + big(x.before) + run('時 (如附日曆表)，懇請鈞長核准。'), { line: 28, indent: 28 })
        + para(run(`${y} 年 ${E.pad(m)} 月`, { size: 12 }), { align: 'center', before: 4, after: 2 })
        + `<w:tbl><w:tblPr><w:tblW w:w="${W.reduce((a, b) => a + b)}" w:type="dxa"/><w:jc w:val="center"/><w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((b) => `<w:${b} w:val="single" w:sz="8" w:space="0" w:color="000000"/>`).join('')}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${W.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>${grid}</w:tbl>`
        + para(run('因考量（本隊）需維持必要人力，申請換休日期准/駁於該日曆表所示，准予換休共(計') + big(x.used) + run('小時)；如確因業務需求調度人力支援，再依實際出勤紀錄覈實認定修正。'), { line: 24, indent: 28, before: 4 })
        + para(['承辦人:', '分隊主管:', '大隊主管:'].map((t) => run(t + '_'.repeat(18), { size: 12 })).join(run('　', { size: 12 })), { before: 28 })
        + para(run(x.name, { size: 7, color: '7F7F7F' }), { align: 'right', before: 6 });
    };
    const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"', X = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n', F = '新細明體';
    return zip([
      ['[Content_Types].xml', `${X}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`],
      ['_rels/.rels', `${X}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`],
      ['word/_rels/document.xml.rels', `${X}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`],
      ['word/styles.xml', `${X}<w:styles ${NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="${F}" w:eastAsia="${F}" w:hAnsi="${F}" w:cs="${F}"/><w:sz w:val="28"/><w:lang w:val="en-US" w:eastAsia="zh-TW"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="a"><w:name w:val="Normal"/></w:style></w:styles>`],
      ['word/document.xml', `${X}<w:document ${NS}><w:body>${rows.map(page).join('')}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1000" w:right="980" w:bottom="700" w:left="980" w:header="400" w:footer="400" w:gutter="0"/></w:sectPr></w:body></w:document>`],
    ]);
  }

  const api = { exportForms };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.Word = api;
})(typeof self !== 'undefined' ? self : this);
