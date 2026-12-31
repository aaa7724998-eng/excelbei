// 換休時數計算。月份以「民國年*12+月-1」的整數表示。
(function (root) {
  'use strict';
  const FULL = 12, WINDOW = 24;
  const ym = (y, m) => y * 12 + m - 1;
  const yOf = (i) => Math.floor(i / 12);
  const mOf = (i) => (i % 12) + 1;
  const pad = (n) => String(n).padStart(2, '0');
  const label = (i) => `${yOf(i)}${pad(mOf(i))}`;
  const validDate = (y, m, d) => m >= 1 && m <= 12 && d >= 1 && d <= new Date(y + 1911, m, 0).getDate();

  // 0511、0511-02、0511-2、0511-08-12
  function parseInput(text, year) {
    const t = String(text).trim();
    const x = /^(\d\d)(\d\d)(?:-(\d{1,2})(?:-(\d\d))?)?$/.exec(t);
    if (!x) return { error: `「${t}」格式不對，請打 0511 或 0511-02` };
    const m = +x[1], d = +x[2];
    if (!validDate(year, m, d)) return { error: `「${t}」沒有這一天` };
    const h = x[4] !== undefined ? +x[4] - +x[3] : x[3] !== undefined ? +x[3] : FULL;
    if (h < 1 || h > FULL) return { error: `「${t}」時數要在 1～12 之間` };
    return { date: `${year}-${pad(m)}-${pad(d)}`, hours: h };
  }

  const dateIdx = (date) => { const [y, m] = date.split('-'); return ym(+y, +m); };
  const pieceText = (src, date, h) =>
    `(${label(src)})${date.slice(-5).replace('-', '')}${h === FULL ? '' : `-08-${pad(8 + h)}`}`;

  /* grants: {月份索引: 時數}
     leaves: [{id, date:'116-05-11', hours, src?}]  有 src 的是舊檔已指定月份的紀錄，照原樣扣。
     其他依日期先後，從休假當月往前 24 個月內最舊的月份先扣。 */
  function allocate(grants, leaves) {
    const bal = {}, result = {};
    for (const k in grants) bal[k] = +grants[k] || 0;
    const order = leaves.map((l, i) => [l, i])
      .sort((a, b) => a[0].date < b[0].date ? -1 : a[0].date > b[0].date ? 1 : a[1] - b[1]).map(([l]) => l);
    // before = 扣這一筆之前，那個月還剩多少（沒有那個月的時數資料時是 undefined）
    for (const l of order) if (l.src !== undefined) {
      const before = bal[l.src];
      if (before !== undefined) bal[l.src] -= l.hours;
      result[l.id] = { pieces: [{ src: l.src, hours: l.hours, before }], short: 0 };
    }
    order.filter((l) => l.src === undefined).forEach((l) => {
        const end = dateIdx(l.date), pieces = [];
        let need = l.hours;
        for (let s = end - WINDOW; s <= end && need > 0; s++) {
          if (!(bal[s] > 0)) continue;
          const h = Math.min(need, bal[s]);
          pieces.push({ src: s, hours: h, before: bal[s] });
          bal[s] -= h; need -= h;
        }
        result[l.id] = { pieces, short: need };
      });
    return { bal, result };
  }

  // 某月當下：可用、當月底到期、已封存
  function summary(bal, now) {
    let usable = 0, expiring = 0, archived = 0;
    for (const k in bal) {
      const i = +k, v = bal[k];
      if (i > now) continue;
      if (i < now - WINDOW) archived += Math.max(0, v);
      else { usable += v; if (i === now - WINDOW) expiring += Math.max(0, v); }
    }
    return { usable, expiring, archived };
  }

  /* 封存申請：滿兩年那個月（now-24）的時數，在 now 這個月辦理。
     准 = 這個月實際換休、扣到那個月的時數；駁 = 沒休完的，依序排到上班日，一天最多 12 小時、零頭放最後。
     duty 是上班的日（陣列），有換休的日子不會拿來駁。 */
  function seal(grants, leaves, now, duty) {
    const src = now - WINDOW, a = allocate(grants, leaves), ok = [], busy = new Set();
    for (const l of leaves) if (dateIdx(l.date) === now) {
      const d = +l.date.slice(-2); busy.add(d);
      for (const q of a.result[l.id].pieces) if (q.src === src) { const x = ok.find((o) => o.day === d); if (x) x.hours += q.hours; else ok.push({ day: d, hours: q.hours }); }
    }
    ok.sort((x, y) => x.day - y.day);
    const rest = Math.max(0, a.bal[src] || 0), no = []; let left = rest;
    for (const d of [...new Set(duty || [])].sort((x, y) => x - y)) {
      if (left <= 0) break; if (busy.has(d)) continue;
      const h = Math.min(FULL, left); no.push({ day: d, hours: h }); left -= h;
    }
    const used = ok.reduce((s, x) => s + x.hours, 0);
    return { src, before: rest + used, used, rest, ok, no, lack: left };
  }

  const api = { seal, FULL, WINDOW, ym, yOf, mOf, pad, label, parseInput, dateIdx, pieceText, allocate, summary, validDate };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.Engine = api;
})(typeof self !== 'undefined' ? self : this);
