// 把 index.html 引用的檔案加上內容版本碼，避免瀏覽器混用新舊檔案。node version.js [--check]
const fs = require('fs'), path = require('path'), crypto = require('crypto');
const file = path.join(__dirname, 'index.html'), old = fs.readFileSync(file, 'utf8');
const html = old.replace(/"([\w.]+\.(?:js|css))\?v=\w+"/g, (_, f) =>
  `"${f}?v=${crypto.createHash('sha256').update(fs.readFileSync(path.join(__dirname, f))).digest('hex').slice(0, 10)}"`);
if (process.argv[2] === '--check') { if (html !== old) { console.error('版本碼過期，請執行 node version.js'); process.exit(1); } }
else fs.writeFileSync(file, html);
