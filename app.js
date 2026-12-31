(function () {
  'use strict';
  const E = window.Engine, KEY = 'huanxiu-v1';
  const $ = (id) => document.getElementById(id);
  const TABS = [['reg', '登記'], ['table', '扣時數表'], ['bal', '剩餘時數'], ['grant', '每月時數'], ['people', '人員'], ['seal', '封存申請']];
  const t0 = new Date(), today = { y: t0.getFullYear() - 1911, m: t0.getMonth() + 1 }, NOW = E.ym(today.y, today.m);
  let db = { version: 1, people: [], leaves: [], issues: [] }, dirty = 0, lastBackup = '';
  let tab = 'reg', year = today.y, who = '', notice = [], storageOk = true;

  // ---- 儲存：只在這台電腦的瀏覽器
  function checkDb(d) {
    if (!d || !Array.isArray(d.people) || !Array.isArray(d.leaves)) throw new Error('不是換休備份檔');
    const ids = new Set();
    d.people.forEach((p) => {
      if (typeof p.id !== 'string' || typeof p.name !== 'string' || !p.grants || typeof p.grants !== 'object') throw new Error('備份檔的人員資料有問題');
      ids.add(p.id);
    });
    d.leaves.forEach((l) => {
      if (!ids.has(l.pid) || !/^\d{3}-\d\d-\d\d$/.test(l.date) || !(l.hours >= 1 && l.hours <= 12)) throw new Error('備份檔的登記資料有問題');
    });
    return { version: 1, people: d.people, leaves: d.leaves, issues: (Array.isArray(d.issues) ? d.issues : []).filter((i) => ids.has(i.pid)),
      duty: d.duty && typeof d.duty === 'object' ? d.duty : {}, org: d.org && typeof d.org === 'object' ? d.org : null,
keepYears: d.keepYears && typeof d.keepYears === 'object' ? d.keepYears : {} };
  }
  function load() {
    try {
      const s = JSON.parse(localStorage.getItem(KEY) || 'null');
      if (!s) { db = { version: 1, people: [], leaves: [], issues: [] }; dirty = 0; lastBackup = ''; }
      else { db = checkDb(s.db); dirty = s.dirty || 0; lastBackup = s.lastBackup || ''; }
    } catch (e) { storageOk = false; notice = ['讀不到之前存的資料：' + e.message + '。請用「還原備份」。']; }
  }
  function store() {
    try { localStorage.setItem(KEY, JSON.stringify({ db, dirty, lastBackup })); storageOk = true; }
    catch (e) { storageOk = false; }
  }
  // 復原：每次變動前的資料留一份（只在這次開啟期間有效，換檔後清空）
  const undoStack = []; let snap = '';
  const pack = () => JSON.stringify({ people: db.people, leaves: db.leaves, issues: db.issues });
  const resetUndo = () => { undoStack.length = 0; snap = pack(); };
  function track(what) {
    const now = pack(); if (now === snap) return;
    undoStack.push({ data: snap, what }); if (undoStack.length > 50) undoStack.shift();
    snap = now;
  }
  function change(what) { track(what || '上一次修改'); dirty++; store(); render(); }
  function undo() {
    const u = undoStack.pop(); if (!u) return;
    Object.assign(db, JSON.parse(u.data)); snap = u.data; dirty++; store();
    regMsg = []; refresh(); notice = [`已復原：${u.what}`]; render();
  }

  // ---- 匯出用的底稿（匯入的原檔），檔案較大所以放 IndexedDB
  const idb = (mode, fn) => new Promise((ok, no) => {
    const q = indexedDB.open('huanxiu', 1);
    q.onupgradeneeded = () => q.result.createObjectStore('kv');
    q.onerror = () => no(q.error);
    q.onsuccess = () => {
      const d = q.result, t = d.transaction('kv', mode), r = fn(t.objectStore('kv'));
      t.oncomplete = () => { d.close(); ok(r.result); }; t.onerror = t.onabort = () => { d.close(); no(t.error); };
    };
  });
  const getTpl = () => idb('readonly', (s) => s.get('tpl')).catch(() => undefined);
  const setTpl = (v) => idb('readwrite', (s) => (v ? s.put(v, 'tpl') : s.delete('tpl')))
    .catch(() => { if (v) notice.push('瀏覽器存不下原檔，匯出時要重新選一次原檔當版面。'); });
  const toB64 = (buf) => new Promise((ok) => { const r = new FileReader(); r.onload = () => ok(r.result.split(',')[1]); r.readAsDataURL(new Blob([buf])); });
  const fromB64 = (s) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0)).buffer;

  // ---- 小工具
  function h(tag, props, ...kids) {
    const e = document.createElement(tag);
    for (const k in props || {}) {
      if (k.startsWith('on')) e.addEventListener(k.slice(2), props[k]);
      else if (k in e && k !== 'list') e[k] = props[k]; else e.setAttribute(k, props[k]);
    }
    kids.flat().forEach((c) => c !== null && c !== undefined && e.append(c));
    return e;
  }
  // 回傳 true（確定）、false（取消）或 'alt'（第三個按鈕）
  function ask(textMsg, yes, alt) {
    return new Promise((ok) => {
      const d = $('dlg'); $('dlgText').textContent = textMsg; $('dlgYes').textContent = yes || '確定';
      const done = (v) => { d.onclose = null; d.close(); ok(v); };
      $('dlgYes').onclick = () => done(true); $('dlgNo').onclick = () => done(false); $('dlgAlt').onclick = () => done('alt');
      $('dlgAlt').hidden = !alt; $('dlgAlt').textContent = alt || '';
      d.onclose = () => ok(false);
      d.showModal();
    });
  }
  function download(blob, name) {
    const a = h('a', { href: URL.createObjectURL(blob), download: name });
    document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 5000);
  }
  const uid = (p) => p + Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
  const stamp = () => `${today.y}${E.pad(t0.getMonth() + 1)}${E.pad(t0.getDate())}`;
  const mine = (p) => db.leaves.filter((l) => l.pid === p.id);
  const calc = (p) => E.allocate(p.grants, mine(p));
  const title = (p) => p.name + (p.status ? `(${p.status})` : '');
  const byDate = (a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : 0);
  // 看的年份是今年就以本月為準，看過去年份以該年 12 月、未來年份以 1 月為準
  const refMonth = () => (year === today.y ? NOW : year < today.y ? E.ym(year, 12) : E.ym(year, 1));
  const head = (first, extra) => h('thead', {}, h('tr', {}, h('th', {}, first), shown().map((p) => h('th', { className: p.status ? 'gone' : '' }, title(p))), extra));
  // 手機一次看一個人（可切回全部）；電腦永遠顯示全部
  const phone = window.matchMedia('(max-width:760px)');
  let showAll = false;
  const current = () => db.people.find((x) => x.id === who) || db.people.find((x) => !x.status) || db.people[0];
  const shown = () => (phone.matches && !showAll ? [current()] : db.people);
  function picker(withAll) {
    if (!phone.matches) return null;
    const p = current(), ref = refMonth();
    return h('div', { className: 'picker' }, h('select', { 'aria-label': '選擇人員', onchange: (e) => {
      if (e.target.value === '*') showAll = true; else { showAll = false; who = e.target.value; }
      draft = ''; regMsg = []; notice = []; render();
    } }, withAll ? h('option', { value: '*', selected: showAll }, '全部人員') : null,
    db.people.map((q) => h('option', { value: q.id, selected: !(withAll && showAll) && q === p }, `${title(q)}　可用 ${E.summary(calc(q).bal, ref).usable}`))));
  }
  const scroll = (...t) => h('div', { className: 'scroll' }, h('table', {}, ...t));

  // 扣哪個月、還沒扣、扣完剩：拆成幾筆就對齊成幾行
  const lines = (a) => a.map((x) => h('div', {}, x));
  const srcText = (r, date) => lines(r.pieces.map((q) => E.pieceText(q.src, date, q.hours)).concat(r.short ? [`時數不足，還差 ${r.short} 小時`] : []));
  const before = (r) => lines(r.pieces.map((q) => (q.before === undefined ? '—' : String(q.before))));
  const after = (r) => lines(r.pieces.map((q) => (q.before === undefined ? '—' : String(q.before - q.hours))));
  const cards = (...t) => { const x = scroll(...t); x.classList.add('cards'); return x; };

  // ---- 登記
  let draft = '', regMsg = [], hrs = '';
  function viewReg() {
    const p = current(); who = p.id;
    const ref = refMonth();
    const list = h('ul', { className: 'people' }, db.people.map((q) => h('li', {}, h('button', {
      className: q.status ? 'gone' : '', 'aria-current': String(q.id === who),
      onclick: () => { who = q.id; draft = ''; regMsg = []; render(); focusEntry(); },
    }, h('span', {}, title(q)), h('span', {}, String(E.summary(calc(q).bal, ref).usable))))));

    const c = calc(p), s = E.summary(c.bal, ref);
    const stat = (n, t, hot) => h('div', { className: hot ? 'hot' : '' }, h('b', {}, String(n)), h('span', {}, t));
    const inp = h('input', { id: 'entry', value: draft, autocomplete: 'off', inputMode: phone.matches ? 'numeric' : 'text', placeholder: phone.matches ? '日期 0511' : '0511 或 0511-02', 'aria-label': '休假日期', disabled: !!p.status, oninput: (e) => { draft = e.target.value; } });
    const submit = (e) => {
      e.preventDefault();
      const items = draft.split(/[\s,，、]+/).filter(Boolean); if (!items.length) return;
      const bad = [], rest = [], added = []; regMsg = [];
      items.forEach((t) => {
        const x = E.parseInput(hrs && /^\d{4}$/.test(t) ? `${t}-${hrs}` : t, year);
        if (x.error) { bad.push(x.error); rest.push(t); return; }
        const day = mine(p).filter((l) => l.date === x.date).reduce((a, l) => a + l.hours, 0);
        if (day + x.hours > 12) { bad.push(`${t.slice(0, 4)} 已登記 ${day} 小時，再加 ${x.hours} 小時會超過 12 小時`); rest.push(t); return; }
        const l = { id: uid('l'), pid: p.id, date: x.date, hours: x.hours }; db.leaves.push(l); added.push(l);
      });
      regMsg = bad; draft = rest.join(' '); if (!bad.length) hrs = '';
      notice = []; if (added.length) change(`登記 ${p.name} ${added.length} 筆`); else render();
      focusEntry();
    };
    const rows = mine(p).filter((l) => +l.date.slice(0, 3) === year).sort(byDate);
    const shortN = rows.filter((l) => c.result[l.id].short).length;
    const body = rows.map((l) => {
      const r = c.result[l.id];
      return h('tr', {}, h('td', {}, l.date.slice(4).replace('-', '/')), h('td', {}, String(l.hours)),
        h('td', { className: 'src' + (r.short ? ' short' : '') }, phone.matches
          ? r.pieces.map((q) => h('div', {}, E.pieceText(q.src, l.date, q.hours), q.before === undefined ? null : h('div', { className: 'hint tight' }, `還沒扣 ${q.before} → 剩 ${q.before - q.hours}`))).concat(r.short ? [h('div', {}, `時數不足，還差 ${r.short} 小時`)] : [])
          : srcText(r, l.date)),
        phone.matches ? null : [h('td', {}, before(r)), h('td', { className: 'left' }, after(r))],
        h('td', {}, h('button', { className: 'small del', onclick: () => {
          const what = `刪除 ${p.name} ${l.date.slice(4).replace('-', '/')} 的換休`;
          db.leaves = db.leaves.filter((x) => x.id !== l.id); regMsg = []; notice = [`已${what}。按錯了可以按「復原」。`]; change(what);
        } }, '刪除')));
    });
    // 手機數字鍵盤沒有「-」，時數改用選的
    const hoursSel = phone.matches ? h('select', { 'aria-label': '時數', disabled: !!p.status, onchange: (e) => { hrs = e.target.value; } },
      h('option', { value: '' }, '整天'), Array.from({ length: 11 }, (_, i) => h('option', { value: String(i + 1), selected: hrs === String(i + 1) }, `${i + 1} 小時`))) : null;
    return h('div', { className: 'reg' }, phone.matches ? picker(false) : list, h('section', { className: 'card list' },
      h('h2', {}, `${title(p)}　${year} 年`),
      h('div', { className: 'stats' }, stat(s.usable, `可用時數（${E.yOf(ref)}年${E.mOf(ref)}月）`), stat(s.expiring, '這個月底到期', s.expiring > 0), stat(rows.reduce((a, l) => a + l.hours, 0), '本年已休時數'), stat(s.archived, '已封存')),
      h('form', { className: 'entry', onsubmit: submit }, inp, hoursSel, h('button', { className: 'main', disabled: !!p.status }, '登記')),
      h('p', { className: 'hint' }, p.status ? `已標示「${p.status}」，不能再登記。要恢復請到「人員」。` : (phone.matches ? '打 4 碼日期，再選時數。扣哪個月會自動算。' : '整天打 0511，只扣 2 小時打 0511-02。可一次打好幾天，用空格隔開。扣哪個月會自動算。')),
      regMsg.length ? h('div', { className: 'msg', role: 'alert' }, regMsg.join('\n')) : null,
      shortN ? h('div', { className: 'msg' }, `有 ${shortN} 筆時數不足`) : null,
      rows.length ? h('table', {}, h('thead', {}, h('tr', {}, (phone.matches ? ['日期', '時數', '扣哪個月', ''] : ['日期', '時數', '扣哪個月', '還沒扣', '扣完剩', '']).map((x) => h('th', {}, x)))), h('tbody', {}, body))
        : h('p', {}, `${year} 年還沒有登記。`)));
  }
  function focusEntry() { const e = $('entry'); if (e && !phone.matches) e.focus(); } // 手機不自動跳鍵盤

  // ---- 扣時數表（跟原本 Excel 一樣一人一欄）
  function viewTable() {
    const cols = shown().map((p) => {
      const c = calc(p);
      return mine(p).filter((l) => +l.date.slice(0, 3) === year).sort(byDate).flatMap((l) => {
        const r = c.result[l.id], o = r.pieces.map((q) => [E.pieceText(q.src, l.date, q.hours), 0]);
        if (r.short) o.push([`時數不足${l.date.slice(4).replace('-', '')}差${r.short}`, 1]);
        return o;
      });
    });
    const n = Math.max(1, ...cols.map((c) => c.length));
    return h('div', {}, h('div', { className: 'bar' }, h('h2', {}, `${year} 年度扣時數`), picker(true)),
      scroll(head('筆'), h('tbody', {}, Array.from({ length: n }, (_, i) => h('tr', {}, h('th', {}, String(i + 1)), cols.map((c) => h('td', { className: c[i] ? (c[i][1] ? 'short' : 'auto') : '' }, c[i] ? c[i][0] : '')))))));
  }

  // ---- 剩餘時數
  function viewBal() {
    const cs = shown().map(calc), ref = refMonth(), rows = [];
    for (let y = year - 2; y <= year; y++) {
      for (let m = 1; m <= 12; m++) {
        const k = E.ym(y, m), old = k < ref - E.WINDOW;
        rows.push(h('tr', {}, h('th', {}, `${y}年${m}月${old ? '（封存）' : k === ref - E.WINDOW ? '（本月到期）' : ''}`), cs.map((c) => {
          const v = c.bal[k]; return h('td', { className: v < 0 ? 'short' : old ? 'old' : !v ? 'zero' : '' }, v === undefined ? '' : String(v));
        })));
      }
      rows.push(h('tr', {}, h('th', {}, `${y}年合計`), cs.map((c) => { let s = 0; for (let m = 1; m <= 12; m++) s += c.bal[E.ym(y, m)] || 0; return h('td', { className: 'sum' }, String(s)); })));
    }
    const sum = (t, f) => h('tr', {}, h('th', {}, t), cs.map((c) => h('td', { className: 'sum' }, String(f(E.summary(c.bal, ref))))));
    return h('div', {}, h('div', { className: 'bar' }, h('h2', {}, '剩餘換休時數'), h('p', { className: 'hint' }, `以 ${E.yOf(ref)} 年 ${E.mOf(ref)} 月為準，滿兩年的當月月底到期。`), picker(true)),
      scroll(head('月份'), h('tbody', {}, sum('可用時數', (s) => s.usable), sum('這個月底到期', (s) => s.expiring), rows)));
  }

  // ---- 每月時數
  function viewGrant() {
    const ps = shown();
    const set = (p, k, t) => {
      t = String(t).trim();
      if (t === '') { delete p.grants[k]; return true; }
      if (!/^\d{1,3}$/.test(t)) return false;
      p.grants[k] = +t; return true;
    };
    const rows = Array.from({ length: 12 }, (_, m) => h('tr', {}, h('th', {}, `${year}年${m + 1}月`), ps.map((p, c) => {
      const k = E.ym(year, m + 1);
      return h('td', { className: 'in' }, h('input', {
        value: p.grants[k] === undefined ? '' : String(p.grants[k]), inputMode: 'numeric', id: `g${m}_${c}`, 'aria-label': `${p.name} ${year}年${m + 1}月`,
        onchange: (e) => { const ok = set(p, k, e.target.value); e.target.classList.toggle('bad', !ok); if (ok) { track(`修改 ${p.name} ${year}年${m + 1}月時數`); dirty++; store(); status(); } },
        onkeydown: (e) => {
          const d = { Enter: [1, 0], ArrowDown: [1, 0], ArrowUp: [-1, 0] }[e.key]; if (!d) return;
          e.preventDefault(); const x = $(`g${m + d[0]}_${c}`); if (x) { x.focus(); x.select(); }
        },
        onpaste: (e) => {
          const g = e.clipboardData.getData('text').replace(/\r?\n$/, '').split(/\r?\n/).map((r) => r.split('\t'));
          if (g.length === 1 && g[0].length === 1) return;
          e.preventDefault(); let bad = 0;
          g.forEach((r, i) => r.forEach((t, j) => { const q = ps[c + j]; if (q && m + i < 12 && !set(q, E.ym(year, m + 1 + i), t)) bad++; }));
          notice = bad ? [`有 ${bad} 格不是 0～999 的整數，沒有貼上`] : []; change('貼上每月時數');
        },
      }));
    })));
    return h('div', {}, h('div', { className: 'bar' }, h('h2', {}, `${year} 年每月可換休時數`), h('p', { className: 'hint' }, phone.matches ? '填好會自動存。' : '填法跟 Excel 上方那張表一樣，可以直接從 Excel 複製整塊貼上。'), picker(true)), scroll(head('月份'), h('tbody', {}, rows)));
  }

  // ---- 人員
  function viewPeople() {
    const name = h('input', { className: 'txt', id: 'newName', 'aria-label': '新人員姓名', placeholder: '姓名' });
    const add = (e) => {
      e.preventDefault(); const n = name.value.trim(); if (!n) return;
      if (db.people.some((p) => p.name === n)) { notice = [`已經有「${n}」了`]; render(); return; }
      db.people.push({ id: uid('p'), name: n, status: '', grants: {} }); notice = []; change(`新增 ${n}`); $('newName').focus();
    };
    const move = (i, d) => { const a = db.people; [a[i], a[i + d]] = [a[i + d], a[i]]; change('調整順序'); };
    const rows = db.people.map((p, i) => h('tr', { className: p.status ? 'gone' : '' }, h('td', {}, String(i + 1)),
      h('td', { 'data-label': '姓名' }, h('input', { className: 'txt', value: p.name, 'aria-label': '姓名', onchange: (e) => { const v = e.target.value.trim(); if (v) p.name = v; change('修改姓名'); } })),
      h('td', { 'data-label': '職稱' }, h('input', { className: 'txt', value: p.title || '', placeholder: '隊員', 'aria-label': `${p.name} 職稱`, onchange: (e) => { p.title = e.target.value.trim(); change(`修改 ${p.name} 的職稱`); } })),
      h('td', { 'data-label': '狀態' }, h('input', { className: 'txt', value: p.status, placeholder: '例如：調走', 'aria-label': `${p.name} 狀態`, onchange: (e) => { p.status = e.target.value.trim(); change(`修改 ${p.name} 的狀態`); } })),
      h('td', { 'data-label': '可用時數' }, String(E.summary(calc(p).bal, refMonth()).usable)),
      h('td', {}, h('button', { className: 'small', disabled: i === 0, 'aria-label': `${p.name} 往前`, onclick: () => move(i, -1) }, '↑'), ' ', h('button', { className: 'small', disabled: i === db.people.length - 1, 'aria-label': `${p.name} 往後`, onclick: () => move(i, 1) }, '↓')),
      h('td', {}, h('button', { className: 'small del', onclick: async () => {
        if (await ask(`把「${p.name}」整個清掉？\n${mine(p).length} 筆登記和所有時數都會刪除，按錯了要馬上按「復原」，關掉網頁就救不回來。`, '清掉')) {
          db.people = db.people.filter((x) => x !== p); db.leaves = db.leaves.filter((l) => l.pid !== p.id); db.issues = db.issues.filter((l) => l.pid !== p.id); change(`清掉 ${p.name}`);
        }
      } }, '清掉'))));
    return h('div', {}, h('form', { className: 'bar', onsubmit: add }, h('h2', {}, '人員'), name, h('button', { className: 'main' }, '新增')),
      h('p', { className: 'hint' }, '有人調走時在「狀態」打字就好，紀錄會保留、不能再登記。確定不需要紀錄了才按「清掉」。匯出的 Excel 最多放 35 人。'),
      cards(h('thead', {}, h('tr', {}, ['', '姓名', '職稱', '狀態', '可用時數', '順序', ''].map((x) => h('th', {}, x)))), h('tbody', {}, rows)));
  }

  // ---- 待確認：匯入時看不懂的格子
  const fixes = {}, fixErr = {};
  function viewIssues() {
    const rows = db.issues.map((i) => {
      const p = db.people.find((x) => x.id === i.pid), val = fixes[i.id] ?? (i.guess || i.raw);
      const close = () => { db.issues = db.issues.filter((x) => x !== i); if (!db.issues.length) tab = 'reg'; };
      const save = () => {
        const t = (fixes[i.id] ?? val).trim(), isPiece = t[0] === '(';
        const x = isPiece ? window.Excel.parsePiece(t, i.year) : E.parseInput(t, i.year);
        if (!x || x.error || x.hours > E.FULL) { fixErr[i.id] = '還是看不懂，請打成 (11211)1027 或 1027'; render(); return; }
        db.leaves.push({ id: uid('l'), pid: p.id, date: x.date, hours: x.hours, ...(isPiece ? { src: x.src } : {}) });
        close();
        notice = [`已加入 ${p.name} ${x.date.replace(/-/g, '/')} 的 ${x.hours} 小時${isPiece ? `，扣 ${E.yOf(x.src)} 年 ${E.mOf(x.src)} 月` : ''}。`
          + (isPiece && x.src < NOW - E.WINDOW ? '那個月已超過兩年，不影響現在的可用時數。' : '')];
        change();
      };
      return h('tr', {}, h('td', {}, title(p)), h('td', { 'data-label': '位置' }, `${i.sheet} ${i.cell}`), h('td', { 'data-label': '休假年度' }, `${i.year} 年`), h('td', { className: 'short', 'data-label': '原本內容' }, i.raw), h('td', { 'data-label': '問題' }, i.why),
        h('td', { 'data-label': '前／後一筆' }, `${i.prev || '（空白）'}`, h('br'), `${i.next || '（空白）'}`),
        h('td', { 'data-label': '修正成' }, h('input', { className: 'txt wide', value: val, 'aria-label': `${p.name} 修正成`, oninput: (e) => { fixes[i.id] = e.target.value; }, onkeydown: (e) => { if (e.key === 'Enter') save(); } }),
          i.guess ? h('div', { className: 'hint tight' }, '依前後筆推測，請確認') : null, fixErr[i.id] ? h('div', { className: 'short' }, fixErr[i.id]) : null),
        h('td', {}, h('button', { className: 'small main', onclick: save }, '加入'), ' ', h('button', { className: 'small', onclick: async () => {
          if (await ask(`略過 ${p.name} 的「${i.raw}」？這筆不會算進時數。`, '略過')) { close(); notice = []; change('略過待確認'); }
        } }, '略過')));
    });
    return h('div', {}, h('div', { className: 'bar' }, h('h2', {}, '待確認'), h('p', { className: 'hint' }, '這些格子匯入時看不懂，還沒有算進時數。改好按「加入」；不需要的按「略過」。')),
      cards(h('thead', {}, h('tr', {}, ['姓名', '位置', '休假年度', '原本內容', '問題', '前一筆／後一筆', '修正成', ''].map((x) => h('th', {}, x)))), h('tbody', {}, rows)));
  }

  // ---- 匯入預定表：列出換休，確認後才登記
  // 資料變動後重新核對，並保留已經勾選、改過的內容
  function refresh() {
    if (plan) {
      const old = new Map(plan.rows.map((r) => [r.name + r.date, r]));
      openPlan(plan.source); plan.rows.forEach((r) => { const o = old.get(r.name + r.date); if (o && !r.why && !o.why) { r.on = o.on; r.hours = o.hours; } });
    }
    if (ot) {
      const a = new Map(ot.miss.map((x) => [x.p.id + x.date, x.on])), b = new Map(ot.grants.map((x) => [x.p.id, x]));
      openOt(ot.source); ot.miss.forEach((x) => { x.on = a.get(x.p.id + x.date) ?? x.on; });
      ot.grants.forEach((x) => { const o = b.get(x.p.id); if (o && o.cur === x.cur) x.on = o.on; });
    }
  }
  // 網頁有登記、匯入的表上沒有：紅底列出，可以一鍵刪除
  function extraBox(list, where) {
    if (!list.length) return null;
    const md = (d) => d.slice(4).replace('-', '/');
    const del = (ls, what) => { const ids = new Set(ls.map((x) => x.l.id)); db.leaves = db.leaves.filter((l) => !ids.has(l.id)); track(what); refresh(); notice = [`已${what}。按錯了可以按「復原」。`]; dirty++; store(); render(); };
    return h('div', { className: 'msg' }, h('div', { className: 'row between' }, h('b', {}, `網頁有登記，但${where}沒有（${list.length} 筆）`),
      list.length > 1 ? h('button', { className: 'small del', onclick: () => del(list, `刪除 ${list.length} 筆換休`) }, `全部刪除 ${list.length} 筆`) : null),
    list.map((x) => h('div', { className: 'row between line' }, h('span', {}, `${title(x.p)}　${md(x.l.date)}　${x.l.hours} 小時`),
      h('button', { className: 'small del', 'aria-label': `刪除 ${x.p.name} ${md(x.l.date)}`, onclick: () => del([x], `刪除 ${x.p.name} ${md(x.l.date)} 的換休`) }, '刪除'))));
  }
  let plan = null;
  const onDay = (pid, date) => db.leaves.filter((l) => l.pid === pid && l.date === date);
  // 記住每個人哪幾天上班，封存申請要用（預定表優先，沒有才用超勤報表的執勤日）
  function keepDuty(key, from, names) {
    db.duty = db.duty || {}; if (db.duty[key] && db.duty[key].from === '預定表' && from !== '預定表') return;
    const by = {}; db.people.forEach((p) => { const d = names[p.name.replace(/\s/g, '')]; if (d) by[p.id] = d; });
    db.duty[key] = { from, by }; store();
  }
  function openPlan(source) {
    const { months, list } = source;
    for (const k in source.duty) keepDuty(k, '預定表', source.duty[k]);
    if (source.org) { db.org = source.org; store(); }
    const find = (n) => db.people.find((p) => p.name.replace(/\s/g, '') === n);
    plan = { source, months, rows: list.map((x) => {
      const p = find(x.name), had = p ? onDay(p.id, x.date).reduce((a, l) => a + l.hours, 0) : 0;
      const why = !p ? '換休檔沒有這個人' : had ? `已登記 ${had} 小時` : p.status ? `已標示「${p.status}」` : '';
      return { ...x, p, why, hours: 12, on: !why };
    }).sort((a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : 0)) };
    // 網頁已登記、但預定表上沒有的，提醒可能是預定表改過
    plan.extra = db.people.flatMap((p) => db.leaves.filter((l) => l.pid === p.id
      && months.some(([y, m]) => l.date.startsWith(`${y}-${E.pad(m)}-`)) && !plan.rows.some((r) => r.p === p && r.date === l.date))
      .map((l) => ({ p, l })));
    tab = 'plan'; notice = [];
  }
  function viewPlan() {
    const pick = plan.rows.filter((r) => r.on), md = (d) => d.slice(4).replace('-', '/');
    // 先試算，讓人確認前就看得到扣哪個月
    const sim = new Map();
    [...new Set(pick.map((r) => r.p))].forEach((p) => {
      const add = pick.filter((r) => r.p === p).map((r) => ({ id: 'plan' + plan.rows.indexOf(r), date: r.date, hours: r.hours }));
      sim.set(p, E.allocate(p.grants, mine(p).concat(add)).result);
    });
    const rows = plan.rows.map((r, i) => {
      const x = r.on && sim.get(r.p)['plan' + i];
      return h('tr', { className: r.on ? '' : 'off' }, h('td', {}, r.name),
        h('td', { className: 'pick' }, h('input', { type: 'checkbox', checked: r.on, disabled: !!r.why, 'aria-label': `登記 ${r.name} ${md(r.date)}`, onchange: (e) => { r.on = e.target.checked; render(); } })),
        h('td', { 'data-label': '日期' }, md(r.date)), h('td', { 'data-label': '預定表' }, r.raw),
        h('td', { 'data-label': '時數' }, r.why ? '' : h('select', { 'aria-label': `${r.name} ${md(r.date)} 時數`, onchange: (e) => { r.hours = +e.target.value; render(); } },
          Array.from({ length: 12 }, (_, k) => 12 - k).map((n) => h('option', { value: String(n), selected: n === r.hours }, n === 12 ? '整天' : `${n} 小時`)))),
        h('td', { className: x && x.short ? 'short' : '', 'data-label': '扣哪個月' }, r.why || (x ? h('div', {}, srcText(x, r.date)) : '不登記')),
        h('td', { 'data-label': '還沒扣' }, x ? h('div', {}, before(x)) : ''), h('td', { className: 'left', 'data-label': '扣完剩' }, x ? h('div', {}, after(x)) : ''));
    });
    const back = () => { plan = null; tab = 'reg'; };
    const go = () => {
      pick.forEach((r) => db.leaves.push({ id: uid('l'), pid: r.p.id, date: r.date, hours: r.hours }));
      year = plan.months[0][0]; back(); tab = 'table'; notice = [`已登記 ${pick.length} 筆換休。`]; change(`從預定表登記 ${pick.length} 筆`); window.scrollTo(0, 0);
    };
    return h('div', {}, h('div', { className: 'bar' }, h('h2', {}, `${plan.months.map(([y, m]) => `${y} 年 ${m} 月`).join('、')}預定表的換休`),
      h('button', { className: 'main', disabled: !pick.length, onclick: go }, `登記勾選的 ${pick.length} 筆`), h('button', { onclick: () => { back(); render(); } }, '取消')),
    h('p', { className: 'hint' }, '預定表沒有寫時數，先都當整天 12 小時，不是整天的請改。已經登記過的會自動跳過。「還沒扣」是扣這一筆之前，那個月剩下的時數。'),
    extraBox(plan.extra, '預定表上'),
    rows.length ? cards(h('thead', {}, h('tr', {}, ['姓名', '登記', '日期', '預定表', '時數', '扣哪個月', '還沒扣', '扣完剩'].map((t) => h('th', {}, t)))), h('tbody', {}, rows)) : h('p', {}, '這份預定表沒有換休。'));
  }

  // ---- 匯入超勤報表：帶入當月時數，並核對補休
  let ot = null;
  function openOt(source) {
    const { ym: [y, m], rows } = source;
    const key = E.ym(y, m), pre = `${y}-${E.pad(m)}-`, find = (n) => db.people.find((p) => p.name.replace(/\s/g, '') === n);
    ot = { source, extra: [], y, m, key, unknown: rows.filter((r) => !find(r.name)).map((r) => r.name), grants: [], miss: [], notes: [] };
    keepDuty(key, '超勤報表', Object.fromEntries(rows.filter((r) => r.duty.length).map((r) => [r.name, r.duty])));
    let titled = 0; rows.forEach((r) => { const p = find(r.name); if (p && r.title && p.title !== r.title) { p.title = r.title; titled++; } });
    if (titled) { snap = pack(); dirty++; store(); } // 只補職稱，不佔一步復原
    rows.forEach((r) => {
      const p = find(r.name); if (!p) return;
      const cur = p.grants[key]; ot.grants.push({ p, cur, left: r.left, on: (cur || 0) !== r.left || cur === undefined });
      const ls = db.leaves.filter((l) => l.pid === p.id && l.date.startsWith(pre)), mineDays = new Set(ls.map((l) => +l.date.slice(-2)));
      const each = r.days.length && r.hours / r.days.length <= 12 && Number.isInteger(r.hours / r.days.length) ? r.hours / r.days.length : 12;
      const miss = r.days.filter((d) => !mineDays.has(d)), extra = [...mineDays].filter((d) => !r.days.includes(d));
      miss.forEach((d) => ot.miss.push({ p, date: pre + E.pad(d), hours: each, on: false }));
      ls.filter((l) => extra.includes(+l.date.slice(-2))).forEach((l) => ot.extra.push({ p, l }));
      const sum = ls.reduce((a, l) => a + l.hours, 0);
      if (!miss.length && !extra.length && sum !== r.hours) ot.notes.push(`${p.name}：日期相同，但時數不同（網頁 ${sum}、報表 ${r.hours}），請到「登記」修改`);
    });
    tab = 'ot'; notice = [];
  }
  function viewOt() {
    const g = ot.grants.filter((x) => x.on), q = ot.miss.filter((x) => x.on), diff = ot.grants.filter((x) => (x.cur || 0) !== x.left || x.cur === undefined);
    const box = (x, label) => h('td', { className: 'pick' }, h('input', { type: 'checkbox', checked: x.on, 'aria-label': label, onchange: (e) => { x.on = e.target.checked; render(); } }));
    const back = () => { ot = null; tab = 'reg'; };
    const go = () => {
      g.forEach((x) => { x.p.grants[ot.key] = x.left; });
      q.forEach((x) => db.leaves.push({ id: uid('l'), pid: x.p.id, date: x.date, hours: x.hours }));
      notice = [`已帶入 ${g.length} 人的 ${ot.y} 年 ${ot.m} 月時數${q.length ? `，並補登 ${q.length} 筆換休` : ''}。`]; year = ot.y; back(); tab = q.length ? 'table' : 'grant'; change('帶入超勤報表'); window.scrollTo(0, 0);
    };
    const ok = !ot.miss.length && !ot.notes.length && !ot.extra.length;
    return h('div', {}, h('div', { className: 'bar' }, h('h2', {}, `${ot.y} 年 ${ot.m} 月超勤報表`),
      h('button', { className: 'main', disabled: !g.length && !q.length, onclick: go }, !g.length && !q.length ? '沒有要帶入的' : q.length ? `帶入 ${g.length} 人時數、補登 ${q.length} 筆` : `帶入 ${g.length} 人的時數`), h('button', { onclick: () => { back(); render(); } }, '取消')),
    ot.unknown.length ? h('div', { className: 'msg warn' }, `換休檔沒有這些人，略過：${ot.unknown.join('、')}`) : null,
    h('h3', {}, '補休核對'),
    ok ? h('p', {}, '報表的補休和網頁登記的換休完全一致。') : null,
    extraBox(ot.extra, '報表的補休'),
    ot.notes.length ? h('div', { className: 'msg' }, ot.notes.join('\n')) : null,
    ot.miss.length ? [h('div', { className: 'msg' }, h('b', {}, `報表有補休，但網頁沒登記（${ot.miss.length} 筆）`), h('div', {}, '確認是漏登的就打勾，會一起補登。')),
      cards(h('thead', {}, h('tr', {}, ['姓名', '補登', '日期', '時數'].map((t) => h('th', {}, t)))), h('tbody', {}, ot.miss.map((x) => h('tr', { className: 'wrong' }, h('td', {}, title(x.p)), box(x, `補登 ${x.p.name} ${x.date}`), h('td', { 'data-label': '日期' }, x.date.slice(4).replace('-', '/')), h('td', { 'data-label': '時數' }, String(x.hours))))))] : null,
    h('h3', {}, '當月可換休時數'),
    h('p', { className: 'hint' }, diff.length ? `報表的「超勤未請領時數」就是當月可換休時數。有 ${diff.length} 人和網頁不同，打勾的會帶入。` : `${ot.grants.length} 人都和網頁一樣，不用帶入。`),
    diff.length ? cards(h('thead', {}, h('tr', {}, ['姓名', '帶入', '網頁原本', '報表'].map((t) => h('th', {}, t)))), h('tbody', {}, diff.map((x) => h('tr', { className: x.on ? '' : 'off' }, h('td', {}, title(x.p)), box(x, `帶入 ${x.p.name}`),
      h('td', { 'data-label': '網頁原本' }, x.cur === undefined ? '（空白）' : String(x.cur)), h('td', { className: 'left', 'data-label': '報表' }, String(x.left)))))) : null);
  }

  // ---- 封存申請
  let sealAt = NOW; const sealOff = new Set();
  function viewSeal() {
    const y = E.yOf(sealAt), m = E.mOf(sealAt), src = sealAt - E.WINDOW, duty = (db.duty || {})[sealAt], sm = `${E.yOf(src)} 年 ${E.mOf(src)} 月`;
    const org = db.org || { bureau: '', brigade: '', team: '' }, orgOk = org.bureau && org.brigade && org.team;
    const all = db.people.map((p) => ({ p, name: p.name, title: p.title || '隊員', noDuty: !(duty && duty.by[p.id]), ...E.seal(p.grants, mine(p), sealAt, duty && duty.by[p.id]) }));
    const rows = all.filter((x) => x.rest > 0), key = (x) => sealAt + x.p.id, pick = rows.filter((x) => !sealOff.has(key(x))), short = pick.filter((x) => x.lack);
    const ks = [...new Set([NOW + 1, NOW, NOW - 1, NOW - 2, sealAt, ...Object.keys(db.duty || {}).map(Number)])].sort((a, b) => b - a);
    const forms = () => { try { download(new Blob([window.Word.exportForms(pick, y, m, org)], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }), `${tag}申請書.docx`); } catch (e) { fail(e); } };
    const summary = async () => { try { download(new Blob([await window.Excel.exportSummary(await excelJS(), pick, y, m, org).xlsx.writeBuffer()], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), `${tag}彙整表.xlsx`); } catch (e) { fail(e); } };
    const tag = `${E.yOf(src)}年${E.mOf(src)}月封存`, days = (a) => a.map((q) => `${m}/${q.day}${q.hours < 12 ? `(${q.hours})` : ''}`).join('、');
    const orgIn = (k, t) => h('label', {}, `${t} `, h('input', { className: 'txt', value: org[k] || '', onchange: (e) => { db.org = { ...org, [k]: e.target.value.trim() }; store(); render(); } }));
    return h('div', {}, h('div', { className: 'bar' }, h('h2', {}, '封存申請'),
      h('label', {}, '辦理月份 ', h('select', { onchange: (e) => { sealAt = +e.target.value; render(); } }, ks.map((k) => h('option', { value: String(k), selected: k === sealAt }, `${E.yOf(k)}年${E.mOf(k)}月`)))),
      h('button', { className: 'main', disabled: !pick.length || !orgOk || short.length > 0, onclick: forms }, `匯出申請書（${pick.length} 人）`),
      h('button', { className: 'main', disabled: !pick.length || !orgOk, onclick: summary }, '匯出彙整表')),
    h('p', { className: 'hint' }, `${sm}的時數到 ${y} 年 ${m} 月底滿兩年。准＝這個月換休扣掉的；駁＝沒休完、要封存的，自動排在上班日，不會排到有換休的日子。全部休完的 ${all.filter((x) => x.before > 0 && !x.rest).length} 人不用填。`),
    !duty ? h('div', { className: 'msg' }, h('b', {}, `還沒有 ${y} 年 ${m} 月的上班日`), h('div', {}, '請先匯入那個月的勤務預定表，並登記上面的換休，才能排駁的日期。'), h('button', { className: 'small', onclick: () => $('fRoster').click() }, '匯入預定表')) : h('p', { className: 'hint' }, `上班日來自${duty.from}。`),
    duty && short.length ? h('div', { className: 'msg' }, `${short.map((x) => `${x.name}${x.noDuty ? '沒有上班日資料' : `上班日不夠，還差 ${x.lack} 小時沒地方排`}`).join('\n')}\n請取消勾選，或確認預定表後再匯出申請書。`) : null,
    !orgOk ? h('div', { className: 'msg warn bar' }, '單位名稱（匯入預定表會自動帶入）：', orgIn('bureau', '局'), orgIn('brigade', '第幾大隊'), orgIn('team', '分隊')) : null,
    rows.length ? cards(h('thead', {}, h('tr', {}, ['姓名', '要填', '職稱', '將屆時數', '准', '准的日期', '駁', '駁的日期'].map((t) => h('th', {}, t)))), h('tbody', {}, rows.map((x) => h('tr', { className: sealOff.has(key(x)) ? 'off' : '' }, h('td', {}, title(x.p)),
      h('td', { className: 'pick' }, h('input', { type: 'checkbox', checked: !sealOff.has(key(x)), 'aria-label': `${x.name} 要填`, onchange: (e) => { if (e.target.checked) sealOff.delete(key(x)); else sealOff.add(key(x)); render(); } })),
      h('td', { 'data-label': '職稱' }, x.title), h('td', { 'data-label': '將屆時數' }, String(x.before)), h('td', { 'data-label': '准' }, String(x.used)), h('td', { 'data-label': '准的日期' }, days(x.ok)),
      h('td', { className: 'left', 'data-label': '駁' }, String(x.rest)), h('td', { className: x.lack && duty ? 'short' : '', 'data-label': '駁的日期' }, days(x.no) + (x.lack && duty ? ` 還差 ${x.lack}` : '')))))) : h('p', {}, `${sm}的時數沒有要封存的。`));
  }

  function viewEmpty() {
    return h('section', { className: 'card empty' }, h('h2', {}, '開始使用'), h('ul', {},
      h('li', {}, h('button', { className: 'main', onclick: () => $('fExcel').click() }, '匯入 Excel'), '　把現在用的換休 Excel 讀進來'),
      h('li', {}, h('button', { onclick: () => $('fJson').click() }, '還原備份'), '　已經用過，換電腦或換瀏覽器時'),
      h('li', {}, h('button', { onclick: () => { db.people.push({ id: uid('p'), name: '新人員', status: '', grants: {} }); tab = 'people'; change(); } }, '從空白開始'))),
    h('p', { className: 'hint' }, '姓名和時數只存在這台裝置的這個瀏覽器，不會上傳。清除瀏覽器資料就會不見，請記得下載備份。請不要用無痕視窗，關掉視窗資料就會消失。'));
  }

  function status() {
    $('bUndo').disabled = !undoStack.length; $('bUndo').hidden = !db.people.length;
    $('bUndo').title = undoStack.length ? `復原：${undoStack[undoStack.length - 1].what}（Ctrl+Z）` : '沒有可以復原的';
    const s = $('saved'); s.className = '';
    if (!storageOk) { s.textContent = '無法存到瀏覽器，請馬上下載備份'; s.className = 'due'; }
    else if (!db.people.length) s.textContent = '';
    else if (dirty) { s.textContent = `有 ${dirty} 次修改還沒備份`; s.className = 'due'; }
    else s.textContent = lastBackup ? `已備份（${lastBackup}）` : '';
  }
  function render() {
    document.body.classList.toggle('blank', !db.people.length);
    ['bMenu', 'bRoster', 'bExport', 'bMonth', 'bBackup', 'bClose'].forEach((b) => { $(b).hidden = !db.people.length; });
    $('year').textContent = `${year} 年`;
    if ((tab === 'issues' && !db.issues.length) || (tab === 'plan' && !plan) || (tab === 'ot' && !ot)) tab = 'reg';
    $('tabs').replaceChildren(...TABS.concat(db.issues.length ? [['issues', `待確認 (${db.issues.length})`]] : []).map(([k, t]) => h('button', { role: 'tab', 'aria-selected': String(k === tab), onclick: () => { tab = k; plan = ot = null; notice = []; regMsg = []; render(); window.scrollTo(0, 0); }, 'aria-label': t },
      phone.matches ? { table: '扣時數', bal: '剩餘', grant: '每月', seal: '封存' }[k] || t : t)));
    const old = document.querySelector('.scroll,.people'), pos = old && [old.scrollLeft, old.scrollTop];
    const v = db.people.length ? { reg: viewReg, table: viewTable, bal: viewBal, grant: viewGrant, people: viewPeople, issues: viewIssues, plan: viewPlan, ot: viewOt, seal: viewSeal }[tab]() : viewEmpty();
    $('view').replaceChildren(...(notice.length ? [h('div', { className: 'msg warn', role: 'status' }, notice.join('\n'))] : []), v);
    const now = document.querySelector('.scroll,.people');
    if (pos && now && $('view').dataset.tab === tab) { now.scrollLeft = pos[0]; now.scrollTop = pos[1]; }
    $('view').dataset.tab = tab;
    status();
  }

  const script = (src) => new Promise((ok, no) => { document.head.append(h('script', { src, onload: ok, onerror: () => no(new Error('元件載入失敗，請重新整理')) })); });
  let excelReady;
  const excelJS = () => excelReady || (excelReady = new Promise((ok, no) => {
    document.head.append(h('script', { src: 'vendor/exceljs.min.js?v=2', onload: () => ok(window.ExcelJS), onerror: () => { excelReady = null; no(new Error('Excel 元件載入失敗，請重新整理')); } }));
  }));
  const fail = (e) => { notice = [e.message]; render(); };
  const replaceOk = () => (db.people.length ? ask('會取代目前網頁裡的全部資料。\n如果還需要，請先按取消並下載備份。', '取代') : Promise.resolve(true));

  const menu = (open) => { $('files').classList.toggle('open', open); $('bMenu').setAttribute('aria-expanded', String(open)); };
  $('bMenu').onclick = () => menu(!$('files').classList.contains('open'));
  $('files').addEventListener('click', (e) => { if (e.target.tagName === 'BUTTON') menu(false); });
  phone.addEventListener('change', () => { menu(false); render(); });
  $('yPrev').onclick = () => { year--; regMsg = []; render(); };
  $('yNext').onclick = () => { year++; regMsg = []; render(); };
  $('bClose').onclick = async () => {
    const a = dirty
      ? await ask(`有 ${dirty} 次修改還沒備份。\n關閉後，這個瀏覽器裡的資料會清掉，沒有備份就找不回來。`, '先下載備份', '不備份，直接關閉')
      : await ask('關閉目前的檔案？\n這個瀏覽器裡的資料會清掉，之後可以用備份檔還原。', '關閉');
    if (!a) return;
    if (dirty && a !== 'alt') { await backup(); notice = ['備份已下載。確認檔案有存好，再按一次「關閉檔案」。']; render(); return; }
    try { localStorage.removeItem(KEY); } catch (e) { /* 無法存取時本來就沒有存檔 */ }
    setTpl(null);     plan = ot = null; load(); resetUndo(); tab = 'reg'; year = today.y; who = ''; draft = ''; regMsg = []; notice = ['已關閉。可以匯入新的檔案了。']; render();
  };
  $('bBackup').onclick = () => backup();
  async function backup() {
    if (!db.people.length) return fail(new Error('還沒有資料可以備份'));
    const t = await getTpl();
    download(new Blob([JSON.stringify(t ? { ...db, template: { name: t.name, data: await toB64(t.buffer) } } : db)], { type: 'application/json' }), `換休備份${stamp()}.json`);
    dirty = 0; lastBackup = `${today.m}/${t0.getDate()}`; store(); status();
  }
  let tpl;
  function showTpl() {
    $('xTpl').replaceChildren(tpl ? `版面：照「${tpl.name}」` : '沒有原檔可以參照，會用內建的空白版面（格式相同，舊的手寫內容和 112 年剩餘時數不會有）。', ' ',
      h('button', { className: 'small', onclick: () => $('fTpl').click() }, tpl ? '換一份' : '選擇原本的 Excel 當版面'));
  }
  $('fTpl').onchange = async (ev) => {
    const f = ev.target.files[0]; ev.target.value = ''; if (!f) return;
    try {
      const J = await excelJS(), wb = new J.Workbook(), buffer = await f.arrayBuffer(); await wb.xlsx.load(buffer);
      if (!window.Excel.usable(wb)) throw new Error('這份不是原本格式的換休 Excel');
      tpl = { name: f.name, buffer }; await setTpl(tpl); showTpl();
    } catch (e) { $('xTpl').prepend(h('span', { className: 'short' }, `${e.message}。`)); }
  };
  $('bExport').onclick = async () => {
    tpl = await getTpl(); showTpl();
    const d = $('dlgX'), ys = window.Excel.regYears(db, today.y), memo = db.keepYears || (db.keepYears = {});
    const on = (x) => memo[x.year] ?? x.auto;
    $('xYears').replaceChildren(...ys.map((x) => h('label', {}, h('input', { type: 'checkbox', checked: on(x), onchange: (e) => { memo[x.year] = e.target.checked; store(); } }),
      ` ${x.year}登記 `, h('span', { className: 'hint' }, x.count ? `${x.count} 筆` : '空白頁'))));
    $('xLive').checked = memo.live ?? true;
    $('xLive').onchange = (e) => { memo.live = e.target.checked; store(); };
    $('xNo').onclick = () => d.close();
    $('xYes').onclick = async () => {
      d.close();
      try {
        const J = await excelJS();
        if (!tpl && !window.HX_LAYOUT) await script('layout.js');
        const wb = await window.Excel.exportWorkbook(J, tpl || { buffer: fromB64(window.HX_LAYOUT.data), nameRows: window.HX_LAYOUT.nameRows }, db, ys.filter(on).map((x) => x.year), $('xLive').checked);
        download(new Blob([await wb.xlsx.writeBuffer()], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), `換休管制表${stamp()}.xlsx`);
      } catch (e) { fail(e); }
    };
    d.showModal();
  };
  $('fExcel').onchange = async (ev) => {
    const f = ev.target.files[0]; ev.target.value = ''; if (!f) return;
    notice = ['讀取中，檔案大的話要等幾秒…']; render();
    try {
      const J = await excelJS(), wb = new J.Workbook(); const buffer = await f.arrayBuffer(); await wb.xlsx.load(buffer);
      const r = window.Excel.importWorkbook(wb); notice = [];
      if (!(await replaceOk())) return render();
      db = checkDb({ ...r.data, keepYears: db.keepYears, duty: db.duty, org: db.org }); who = '';
      notice = [`匯入完成：${db.people.length} 人、${db.leaves.length} 筆登記。`, ...(db.issues.length ? [`有 ${db.issues.length} 筆看不懂，列在下面，請確認。`] : []), ...r.warnings];
      await setTpl(window.Excel.usable(wb) ? { name: f.name, buffer } : null);
      tab = db.issues.length ? 'issues' : 'reg'; resetUndo(); change();
    } catch (e) { fail(new Error('匯入失敗：' + e.message)); }
  };
  $('bMonth').onclick = () => {
    const n = {}; db.leaves.forEach((l) => { const k = E.dateIdx(l.date); n[k] = (n[k] || new Set()).add(l.pid + l.date); });
    const ks = [...new Set([NOW, NOW + 1, ...Object.keys(n).map(Number)])].sort((a, b) => b - a), def = E.yOf(NOW) === year ? NOW : Math.max(...ks.filter((k) => E.yOf(k) === year), -1);
    $('mSel').replaceChildren(...ks.map((k) => h('option', { value: String(k), selected: k === def }, `${E.yOf(k)}年${E.mOf(k)}月（${n[k] ? n[k].size : 0} 人次）`)));
    $('mNo').onclick = () => $('dlgM').close();
    $('mYes').onclick = async () => {
      const k = +$('mSel').value; $('dlgM').close();
      try {
        const wb = window.Excel.exportMonth(await excelJS(), db, E.yOf(k), E.mOf(k));
        download(new Blob([await wb.xlsx.writeBuffer()], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), `${E.yOf(k)}年${E.mOf(k)}月換休.xlsx`);
      } catch (e) { fail(e); }
    };
    $('dlgM').showModal();
  };
  $('bRoster').onclick = () => $('fRoster').click();
  $('fRoster').onchange = async (ev) => {
    const f = ev.target.files[0]; ev.target.value = ''; if (!f) return;
    try {
      const J = await excelJS(), wb = new J.Workbook(); await wb.xlsx.load(await f.arrayBuffer());
      const X = window.Excel; let roster, over; plan = ot = null;
      try { roster = X.parseRoster(wb); } catch (e) { /* 不是預定表，再看是不是超勤報表 */ }
      if (!roster) try { over = X.parseOvertime(wb); } catch (e) { throw new Error('看不出是勤務預定表或超勤津貼報表'); }
      if (roster) openPlan(roster); else openOt(over);
      render(); window.scrollTo(0, 0);
    } catch (e) { fail(new Error('匯入失敗：' + e.message)); }
  };
  $('fJson').onchange = async (ev) => {
    const f = ev.target.files[0]; ev.target.value = ''; if (!f) return;
    try {
      const raw = JSON.parse(await f.text()), d = checkDb(raw);
      if (!(await replaceOk())) return;
      db = d; who = ''; dirty = 0; lastBackup = ''; notice = [`還原完成：${db.people.length} 人、${db.leaves.length} 筆登記。`];
      await setTpl(raw.template ? { name: String(raw.template.name), buffer: fromB64(raw.template.data) } : null); resetUndo(); store(); render();
    } catch (e) { fail(new Error('還原失敗：' + e.message)); }
  };
  // 同一瀏覽器開兩個分頁時，以最後存的為準
  window.addEventListener('storage', (e) => { if (e.key === KEY) { plan = ot = null; load(); resetUndo(); render(); } });

  $('bUndo').onclick = undo;
  document.addEventListener('keydown', (e) => { // 正在打字時讓輸入框自己復原
    if ((e.ctrlKey || e.metaKey) && !e.shiftKey && e.key.toLowerCase() === 'z' && !/^(INPUT|SELECT)$/.test(document.activeElement.tagName) && !document.querySelector('dialog[open]')) { e.preventDefault(); undo(); }
  });
  load(); resetUndo(); render();
})();
