// HLO 工作台：畫面。全部只讀；資料來自 data.js 的世界資料 W。
(function (WB) {
  'use strict';
  const C = WB.calc;
  const COLORS = ['#7c8cf8', '#34d399', '#fbbf24', '#f472b6', '#38bdf8', '#fb923c', '#a78bfa', '#f87171', '#4ade80', '#facc15'];
  const STAT_COLOR = { accent: '#7c8cf8', good: '#5ec27a', warn: '#f5b84a', bad: '#f06b6b', blue: '#38bdf8' };
  let W = null, fsNow = null, rawNow = null, session = null, page = 'home', mapArea = null;
  const state = { dropAdd: { item: '', p: '', lo: '', hi: '' }, sel: null, addFor: null, msg: null, dropTab: 'monster', dropMonster: null, dropQuery: '', forgeId: null, forgeQuery: '', cardId: null, skillId: null, skillQuery: '', hidden: new Set(), layers: { spawn: true, npc: true, portal: true, zone: true, names: false } };

  // ── 小工具 ──
  function h(tag, attrs, ...kids) {
    const e = document.createElement(tag);
    for (const [k, v] of Object.entries(attrs || {})) {
      if (v === null || v === undefined || v === false) continue;
      if (k === 'class') e.className = v; else if (k === 'style') e.style.cssText = v;
      else if (k.startsWith('on')) e.addEventListener(k.slice(2), v); else e.setAttribute(k, v === true ? '' : v);
    }
    for (const kid of kids.flat(Infinity)) if (kid !== null && kid !== undefined && kid !== false) e.append(kid.nodeType ? kid : document.createTextNode(String(kid)));
    return e;
  }
  const svgEl = (tag, attrs, ...kids) => { const e = document.createElementNS('http://www.w3.org/2000/svg', tag); for (const [k, v] of Object.entries(attrs || {})) if (v !== null && v !== undefined) e.setAttribute(k, v); for (const kid of kids.flat(Infinity)) if (kid) e.append(kid.nodeType ? kid : document.createTextNode(String(kid))); return e; };
  const fmt = (n) => (n === null || n === undefined ? '—' : Number(n).toLocaleString('en-US', { maximumFractionDigits: 2 }));
  const pct = (n) => fmt(n) + '%';
  const monColor = (i) => `hsl(${Math.round((i * 137.5) % 360)} 70% 68%)`;
  function big(n) { if (n >= 1e8) return fmt(n / 1e8) + ' 億'; if (n >= 1e4) return fmt(n / 1e4) + ' 萬'; return fmt(n); }

  /** 折線圖。series=[{name,color,points:[[x,y]…]}]；log=true 用對數刻度（y≤0 的點略過） */
  function lineChart(series, opt = {}) {
    const Wd = opt.width || 480, Hd = opt.height || 240, L = 52, R = 14, T = 10, B = 26;
    const pts = series.flatMap((s) => s.points.filter((p) => !opt.log || p[1] > 0));
    const svg = svgEl('svg', { viewBox: `0 0 ${Wd} ${Hd}`, width: '100%', preserveAspectRatio: 'xMidYMid meet' });
    if (pts.length === 0) { svg.append(svgEl('text', { x: Wd / 2, y: Hd / 2, fill: '#8a8e99', 'text-anchor': 'middle', 'font-size': 12 }, '沒有資料')); return svg; }
    const xs = pts.map((p) => p[0]), ys = pts.map((p) => p[1]);
    const x0 = Math.min(...xs), x1 = Math.max(...xs);
    const ty = (v) => (opt.log ? Math.log10(v) : v);
    let y0 = opt.log ? Math.floor(ty(Math.min(...ys))) : Math.min(0, ...ys), y1 = opt.log ? Math.ceil(ty(Math.max(...ys))) : Math.max(...ys);
    if (opt.yMax !== undefined) y1 = opt.yMax;
    if (y1 === y0) y1 = y0 + 1;
    const X = (x) => L + (x1 === x0 ? 0.5 : (x - x0) / (x1 - x0)) * (Wd - L - R), Y = (y) => T + (1 - (ty(y) - y0) / (y1 - y0)) * (Hd - T - B);
    const ticks = opt.log ? Array.from({ length: y1 - y0 + 1 }, (_, i) => 10 ** (y0 + i)) : Array.from({ length: 5 }, (_, i) => y0 + (y1 - y0) * i / 4);
    for (const t of ticks) {
      const yy = Y(opt.log ? t : t);
      svg.append(svgEl('line', { x1: L, x2: Wd - R, y1: yy, y2: yy, stroke: '#2a2c35' }), svgEl('text', { x: L - 8, y: yy + 4, fill: '#6f7380', 'font-size': 11, 'text-anchor': 'end' }, (opt.yFmt || big)(t)));
    }
    const xt = opt.xTicks || (() => { const n = Math.min(8, Math.max(1, Math.round(x1 - x0))); return Array.from({ length: n + 1 }, (_, i) => Math.round(x0 + (x1 - x0) * i / n)); })();
    for (const t of [...new Set(xt)]) svg.append(svgEl('text', { x: X(t), y: Hd - 8, fill: '#6f7380', 'font-size': 11, 'text-anchor': 'middle' }, (opt.xFmt || String)(t)));
    for (const s of series) {
      const p = s.points.filter((q) => !opt.log || q[1] > 0);
      if (p.length === 0) continue;
      svg.append(svgEl('polyline', { points: p.map((q) => `${X(q[0]).toFixed(1)},${Y(q[1]).toFixed(1)}`).join(' '), fill: 'none', stroke: s.color, 'stroke-width': 2, 'stroke-linejoin': 'round' }));
      if (p.length <= 40) for (const q of p) svg.append(svgEl('circle', { cx: X(q[0]), cy: Y(q[1]), r: 3, fill: s.color }, svgEl('title', {}, `${s.name}　${(opt.xFmt || String)(q[0])}：${(opt.yFmt || fmt)(q[1])}`)));
    }
    return svg;
  }
  const legend = (series) => h('div', { class: 'legend' }, series.map((s) => h('span', {}, h('i', { style: `background:${s.color}` }), s.name)));
  function table(heads, rows, opt = {}) {
    return h('table', {}, h('thead', {}, h('tr', {}, heads.map((t) => h('th', { class: /^>/.test(t) ? 'right' : null }, t.replace(/^>/, ''))))),
      h('tbody', {}, rows.map((r, i) => h('tr', { class: opt.onPick ? 'pick' : null, onclick: opt.onPick ? () => opt.onPick(i) : null }, r.map((c, j) => h('td', { class: /^>/.test(heads[j]) ? 'right' : (opt.wrap === j ? 'wrap' : null) }, c))))));
  }
  function searchList(items, query, current, onPick, onQuery, placeholder) {
    const q = query.trim().toLowerCase();
    const shown = items.filter((it) => !q || it.label.toLowerCase().includes(q)).slice(0, 400);
    const input = h('input', { placeholder, value: query, style: 'width:100%;margin-bottom:8px', oninput: (e) => onQuery(e.target.value) });
    return [input, h('div', { class: 'list grow' }, shown.map((it) => h('button', { class: it.id === current ? 'on' : null, title: it.label, onclick: () => onPick(it.id) }, it.label)), shown.length === 0 ? h('div', { class: 'mut sm', style: 'padding:8px' }, '找不到') : null)];
  }

  // ── 可以改的格子 ──
  let keepScroll = false, focusNext = null;
  /**
   * 表格裡一格可以改的數字。steps／key／cls 見 edit.js 的 setValue。
   * 不能改的情況（來源只能看、檔案被鎖、這一筆沒有這個欄位）就顯示成一般文字。
   */
  function cell(file, steps, key, cls, value, opt = {}) {
    if (typeof value !== 'number' || !writable(file)) return opt.show !== undefined ? opt.show : (typeof value === 'number' ? fmt(value) + (opt.unit || '') : '—');
    const k = file + '|' + JSON.stringify(steps) + '|' + key;
    const input = h('input', { class: 'cell', type: 'text', inputmode: 'decimal', value: String(value), 'data-k': k, style: opt.width ? `width:${opt.width}px` : null,
      onclick: (e) => e.stopPropagation(),
      onchange: (e) => {
        const t = e.target.value.trim(), v = Number(t);
        if (t === '' || !Number.isFinite(v)) { state.msg = { text: `「${t}」不是數字，沒有改。`, bad: true }; keepScroll = true; focusNext = k; render(); return; }
        commit(() => session.setValue(file, steps, key, v, cls), k);
      },
      onkeydown: (e) => {
        if (e.key === 'Escape') { e.target.value = String(value); e.target.blur(); return; }
        if (e.key !== 'Enter' && e.key !== 'Tab') return;
        e.preventDefault();                                   // 自己管跳格：改完會重畫整頁，瀏覽器原本的下一格已經不在了
        const all = [...document.querySelectorAll('[data-k]')], next = all[all.indexOf(e.target) + (e.shiftKey ? -1 : 1)];
        focusNext = next ? next.dataset.k : null;
        e.target.blur();                                      // 值有變 → 觸發 onchange → 重畫時跳到下一格
        if (focusNext) { focusNext = null; if (next && next.isConnected) { next.focus(); next.select(); } }
      } });
    return opt.unit ? h('span', { style: 'white-space:nowrap' }, input, h('span', { class: 'mut' }, opt.unit)) : input;
  }
  const rowAt = (list, key, value) => (list || []).findIndex((r) => r && C.num(r[key], NaN) === value);

  // ── 外框 ──
  const PAGES = [['home', '總覽'], ['graph', '世界連接'], ['map', '地圖俯視'], [null, '數值'], ['growth', '成長曲線'], ['drop', '掉落總覽'], ['forge', '強化曲線'], ['card', '抽卡機率'], ['shape', '技能範圍']];
  const app = () => document.getElementById('app');
  function go(p, arg) { page = p; if (p === 'map' && arg) mapArea = arg; render(); }

  function render() {
    const root = app();
    const scrolls = keepScroll ? [...root.querySelectorAll('.scroll, .list')].map((e) => e.scrollTop) : [];
    keepScroll = false;
    root.replaceChildren();
    if (!W) { root.append(welcome()); return; }
    const warns = W.issues.filter((i) => i.warn).length, dirty = session.dirtyFiles();
    root.append(
      h('div', { class: 'nav' },
        h('div', { class: 'brand' }, h('div', { class: 'logo' }, 'H'), 'HLO 工作台'),
        PAGES.map(([id, name]) => (id === null ? h('div', { class: 'grp' }, name) : h('button', { class: page === id ? 'on' : null, onclick: () => go(id) }, name, id === 'home' && warns ? h('span', { class: 'badge' }, warns) : null))),
        h('div', { class: 'foot' }, fsNow && fsNow.writeText ? '地圖和數值表可以改，按存檔才寫入' : '這個來源只能看', h('br'), fsNow ? fsNow.name : '')),
      h('div', { class: 'main' },
        h('div', { class: 'top' }, h('h1', {}, PAGES.find((p) => p[0] === page)[1]), h('div', { class: 'sp' }),
          state.msg ? h('span', { class: state.msg.bad ? 'bad' : 'good', style: 'max-width:46%;font-size:12px' }, state.msg.text) : null,
          dirty.length ? [h('span', { class: 'warn', style: 'font-size:12px' }, '還沒存：' + dirty.map((f) => f + '.json').join('、')),
            h('button', { class: 'gb', disabled: !session.canUndo(), onclick: undo }, '復原'), h('button', { class: 'gb', onclick: revertAll }, '全部還原'), h('button', { class: 'pb', onclick: save }, '存檔')] : null,
          h('button', { class: 'gb', onclick: () => { if (okToDrop()) load(fsNow); } }, '重新讀取'), h('button', { class: 'gb', onclick: () => { if (okToDrop()) { W = null; session = null; render(); } } }, '換專案')),
        ({ home, graph, map, growth, drop, forge, card, shape })[page]()));
    if (page === 'map') mapMount();
    for (const on of root.querySelectorAll('.list button.on')) on.scrollIntoView({ block: 'nearest' });
    root.querySelectorAll('.scroll, .list').forEach((e, i) => { if (scrolls[i]) e.scrollTop = scrolls[i]; });
    if (focusNext) { const el = [...root.querySelectorAll('[data-k]')].find((e) => e.dataset.k === focusNext); focusNext = null; if (el) { el.focus(); el.select(); } }
  }

  const okToDrop = () => !session || session.dirtyFiles().length === 0 || window.confirm('有還沒存的改動，確定要丟掉嗎？');
  function undo() { keepScroll = true; if (session.undo()) { W = WB.data.rebuild(rawNow, session.text); if (!selected()) state.sel = null; state.msg = null; render(); } }
  function revertAll() { if (!window.confirm('把還沒存的改動全部丟掉，回到上次存檔的樣子？')) return; session.revert(); W = WB.data.rebuild(rawNow, session.text); state.sel = null; state.msg = null; render(); }
  let saving = false;
  async function save() {
    if (saving || !session || session.dirtyFiles().length === 0) return;
    saving = true;
    try { const done = await session.save(fsNow, WB.edit.stampNow()); state.msg = { text: `已存檔：${done.map((f) => f + '.json').join('、')}（原檔備份在專案的 ${WB.edit.BACKUP_DIR}）` }; }
    catch (e) { state.msg = { text: e.message, bad: true }; }
    saving = false; render();
  }
  function onKey(e) {
    if (!W) return;
    const typing = /^(INPUT|SELECT|TEXTAREA)$/.test((e.target && e.target.tagName) || '');
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') { e.preventDefault(); if (document.activeElement && typing) document.activeElement.blur(); save(); return; }
    if (typing || page !== 'map') return;
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z') { e.preventDefault(); undo(); }
    else if (e.key === 'Delete') { e.preventDefault(); removeSelected(); }
    else if (e.key === 'Escape' && (state.sel || state.addFor)) { state.sel = null; state.addFor = null; render(); }
  }
  let status = '';
  function welcome() {
    const params = new URLSearchParams(location.search);
    const box = h('div', { class: 'welcome' }, h('div', { class: 'logo', style: 'width:56px;height:56px;font-size:26px;border-radius:14px;margin:0 auto' }, 'H'),
      h('h1', {}, 'HLO 工作台'),
      h('p', {}, '一個地方看完地圖怎麼連、怪生在哪、升級要打幾隻、掉落、強化、抽卡、技能範圍。'),
      h('p', {}, '資料直接讀你電腦上的專案資料夾，不會上傳到任何地方。地圖上的點和數值表可以直接改，按存檔才會寫回專案。'),
      WB.fs.canPick ? h('button', { class: 'pb', onclick: pick }, '選專案資料夾') : h('p', { class: 'warn', style: 'margin-top:16px' }, '這個瀏覽器不能選資料夾，請改用 Chrome 或 Edge。'),
      h('p', { class: 'sm', style: 'margin-top:14px' }, '請選 Unity 專案的根目錄（裡面有 Assets 的那一層）。'),
      status ? h('p', { class: status.startsWith('!') ? 'bad' : 'mut', style: 'margin-top:14px' }, status.replace(/^!/, '')) : null);
    if (WB.fs.canPick && !status) WB.fs.recall().then((handle) => { if (handle && !W) box.insertBefore(h('button', { class: 'pb', onclick: () => resume(handle) }, '繼續用「' + handle.name + '」'), box.querySelector('.sm')); });
    if (params.get('src') && !status) setTimeout(() => load(WB.fs.httpFS(params.get('src'))), 0);
    // 練習用：?sandbox=名稱 → 讀瀏覽器自己的私有空間裡的那個資料夾（不是真的專案，隨便改都沒關係）
    if (params.get('sandbox') && !status) setTimeout(async () => { try { load(WB.fs.handleFS(await (await navigator.storage.getDirectory()).getDirectoryHandle(params.get('sandbox')))); } catch (e) { status = '!找不到練習用的資料夾：' + e.message; render(); } }, 0);
    return box;
  }
  async function pick() { try { const handle = await window.showDirectoryPicker({ mode: 'read' }); await WB.fs.remember(handle); load(WB.fs.handleFS(handle)); } catch (e) { if (e.name !== 'AbortError') { status = '!' + e.message; render(); } } }
  async function resume(handle) { try { if ((await handle.requestPermission({ mode: 'read' })) === 'granted') load(WB.fs.handleFS(handle)); } catch (e) { status = '!' + e.message; render(); } }
  async function load(fs) {
    fsNow = fs; W = null; session = null; state.sel = null; state.msg = null; status = '讀取中…'; render();
    try {
      const raw = await WB.data.loadRaw(fs, (s) => { status = s + '…'; const p = app().querySelector('.welcome p:last-child'); if (p) p.textContent = status; });
      rawNow = raw; session = WB.edit.createSession(raw.source, raw.model); W = WB.data.buildWorld(raw); status = '';
      if (!mapArea || !W.area(mapArea)) mapArea = (W.areas.find((a) => a.image) || W.areas[0] || {}).id || null;
      const want = new URLSearchParams(location.search);
      if (want.get('page') && PAGES.some((p) => p[0] === want.get('page'))) page = want.get('page');
      if (want.get('area') && W.area(want.get('area'))) mapArea = want.get('area');
      for (const k of ['dropTab', 'forgeId', 'skillId', 'cardId', 'dropMonster']) if (want.get(k)) state[k] = want.get(k);
    } catch (e) { W = null; status = '!' + e.message; }
    render();
  }

  // ── 總覽 ──
  function home() {
    const T = (n) => W.table(n).length;
    const tiles = [['地圖', W.areas.length], ['傳送門', W.areas.reduce((a, x) => a + x.portals.length, 0)], ['怪物', W.monsters.length], ['生怪點', W.monsters.reduce((a, m) => a + m.points.length, 0)], ['NPC', W.npcs.length], ['技能', T('SkillData')], ['道具', T('Item')], ['武器', T('Weapon')], ['防具', T('Armor')], ['卡片', T('CardDraw')], ['任務', T('Quest')]];
    const row = (i) => { const a = i.areaID ? W.area(i.areaID) : null; return h('div', { class: 'issue' + (i.warn ? ' w' : '') + (a ? ' link' : ''), onclick: a ? () => go('map', a.id) : null }, h('div', { class: 'mut sm' }, a ? a.name : (i.areaID || '資料')), i.text); };
    const warn = W.issues.filter((i) => i.warn), info = W.issues.filter((i) => !i.warn);
    return h('div', { class: 'page col' }, h('div', { class: 'tiles' }, tiles.map(([n, v]) => h('div', { class: 'tile' }, h('span', { class: 'mut sm' }, n), h('b', {}, fmt(v))))),
      h('div', { class: 'grow', style: 'display:flex;gap:12px' },
        h('div', { class: 'panel scroll grow' }, h('h2', {}, warn.length ? `要注意的 ${warn.length} 件` : '沒有查到要注意的事'), warn.map(row)),
        h('div', { class: 'panel scroll', style: 'width:38%' }, h('h2', {}, '提醒'), info.length ? info.map(row) : h('div', { class: 'mut' }, '沒有'), !W.scenesKnown ? h('div', { class: 'note', style: 'margin-top:8px' }, '這次沒讀到場景檔，傳送門相關的檢查都沒做。') : null)));
  }

  // ── 世界連接 ──
  function graphLayout() {
    let saved = {}; try { saved = JSON.parse(localStorage.getItem('hlo-wb-nodes') || '{}'); } catch (e) { /* 壞掉就重排 */ }
    const pos = {}, depth = {}; let band = 0;
    const linked = (a, b) => a.portals.some((p) => p.targetMap === b.id) || b.portals.some((p) => p.targetMap === a.id);
    for (const start of W.areas) {
      if (start.id in depth) continue;
      const queue = [start]; depth[start.id] = 0; const rows = {}; let maxRow = 0;
      while (queue.length) {
        const a = queue.shift(), d = depth[a.id], r = rows[d] || 0; rows[d] = r + 1; maxRow = Math.max(maxRow, r);
        pos[a.id] = saved[a.id] || [36 + d * 310, 40 + (band + r) * 150];
        for (const o of W.areas) if (!(o.id in depth) && linked(a, o)) { depth[o.id] = d + 1; queue.push(o); }
      }
      band += maxRow + 1;
    }
    return pos;
  }
  function graph() {
    const NW = 200, NH = 86, pos = graphLayout();
    const svg = svgEl('svg', { width: '100%', height: '100%' });
    const defs = svgEl('defs', {});
    for (const [id, col] of [['a', STAT_COLOR.accent], ['w', STAT_COLOR.warn], ['m', '#8a8e99']]) defs.append(svgEl('marker', { id: 'arr-' + id, viewBox: '0 0 10 10', refX: 9, refY: 5, markerUnits: 'userSpaceOnUse', markerWidth: 11, markerHeight: 11, orient: 'auto-start-reverse' }, svgEl('path', { d: 'M0,0 L10,5 L0,10 z', fill: col })));
    svg.append(defs);
    const edgeLayer = svgEl('g', {}), nodeLayer = svgEl('g', {}); svg.append(edgeLayer, nodeLayer);
    function border(c, to) { const dx = to[0] - c[0], dy = to[1] - c[1]; if (!dx && !dy) return c; const t = Math.min(1, Math.min(dx ? (NW / 2) / Math.abs(dx) : 1e9, dy ? (NH / 2) / Math.abs(dy) : 1e9)); return [c[0] + dx * t, c[1] + dy * t]; }
    function drawEdges() {
      edgeLayer.replaceChildren(); const labels = [];
      const centre = (id, off) => [pos[id][0] + NW / 2, pos[id][1] + NH / 2 + off];
      const line = (from, to, off, col, marker, both, dash, label) => {
        const a = centre(from, off), b = centre(to, off), p0 = border(a, b), p1 = border(b, a);
        edgeLayer.append(svgEl('line', { x1: p0[0], y1: p0[1], x2: p1[0], y2: p1[1], stroke: col, 'stroke-width': dash ? 1.5 : 2, 'stroke-dasharray': dash ? '5 5' : null, 'marker-end': `url(#arr-${marker})`, 'marker-start': both ? `url(#arr-${marker})` : null }));
        if (label) { const mx = (p0[0] + p1[0]) / 2, my = (p0[1] + p1[1]) / 2; labels.push(svgEl('rect', { x: mx - 30, y: my - 9, width: 60, height: 18, rx: 4, fill: '#1d1e24' }), svgEl('text', { x: mx, y: my + 4, fill: col, 'font-size': 11, 'text-anchor': 'middle' }, label)); }
      };
      for (const a of W.areas) if (a.recordTarget && a.recordTarget !== a.id && W.area(a.recordTarget)) line(a.id, a.recordTarget, 26, '#8a8e99', 'm', false, true, '死亡回城');
      const done = new Set();
      for (const a of W.areas) for (const p of a.portals) {
        const t = W.area(p.targetMap); if (!t) continue;
        const back = t.portals.some((q) => q.targetMap === a.id), key = [a.id, t.id].sort().join('|');
        if (back && done.has(key)) continue; done.add(key);
        line(a.id, t.id, -14, back ? STAT_COLOR.accent : STAT_COLOR.warn, back ? 'a' : 'w', back, false, back ? null : '單向');
      }
      edgeLayer.append(...labels);
    }
    for (const a of W.areas) {
      const warn = W.issues.some((i) => i.areaID === a.id && i.warn), here = W.monsters.filter((m) => m.areaID === a.id);
      const extra = a.isDungeon && a.dailyLimit > 0 ? `每日 ${a.dailyLimit} 次` : !a.hasScene && W.scenesKnown ? '沒有場景檔' : a.safeZones.length ? '有安全區' : '';
      const g = svgEl('g', { transform: `translate(${pos[a.id][0]},${pos[a.id][1]})`, style: 'cursor:grab' },
        svgEl('rect', { width: NW, height: NH, rx: 10, fill: '#24262d' }), svgEl('rect', { width: 4, height: NH, rx: 2, fill: a.isDungeon ? STAT_COLOR.bad : warn ? STAT_COLOR.warn : STAT_COLOR.accent }),
        svgEl('text', { x: 16, y: 24, fill: '#e4e5e9', 'font-size': 14, 'font-weight': 700 }, a.name + (a.isDungeon ? '　副本' : '')),
        svgEl('text', { x: 16, y: 42, fill: '#8a8e99', 'font-size': 11 }, a.id),
        svgEl('text', { x: 16, y: 59, fill: '#8a8e99', 'font-size': 11 }, `怪 ${here.length} 種・生怪點 ${here.reduce((s, m) => s + m.points.length, 0)}・NPC ${W.npcs.filter((n) => n.areaID === a.id).length}`),
        svgEl('text', { x: 16, y: 76, fill: '#8a8e99', 'font-size': 11 }, extra));
      let drag = null;
      g.addEventListener('pointerdown', (e) => { drag = [e.clientX - pos[a.id][0], e.clientY - pos[a.id][1]]; g.setPointerCapture(e.pointerId); });
      g.addEventListener('pointermove', (e) => { if (!drag) return; pos[a.id] = [e.clientX - drag[0], e.clientY - drag[1]]; g.setAttribute('transform', `translate(${pos[a.id][0]},${pos[a.id][1]})`); drawEdges(); });
      g.addEventListener('pointerup', () => { drag = null; try { localStorage.setItem('hlo-wb-nodes', JSON.stringify(pos)); } catch (e) { /* 存不了就算了 */ } });
      g.addEventListener('dblclick', () => go('map', a.id));
      nodeLayer.append(g);
    }
    drawEdges();
    const mapIssues = W.issues.filter((i) => i.areaID && i.warn);
    return h('div', { class: 'page' }, h('div', { class: 'stage grow' }, svg, h('div', { class: 'hint' }, '拖曳方塊可以自己排位置・按兩下看那張地圖的俯視圖')),
      h('div', { class: 'panel scroll', style: 'width:300px' }, h('h2', {}, mapIssues.length ? `查到 ${mapIssues.length} 個問題` : '沒有查到問題'),
        mapIssues.map((i) => h('div', { class: 'issue w link', onclick: () => go('map', i.areaID) }, h('div', { class: 'mut sm' }, (W.area(i.areaID) || {}).name || i.areaID), i.text)),
        h('div', { class: 'legend', style: 'margin-top:14px;flex-direction:column;gap:6px' }, h('span', {}, h('i', { style: `background:${STAT_COLOR.accent}` }), '雙向傳送門'), h('span', {}, h('i', { style: `background:${STAT_COLOR.warn}` }), '單向傳送門'), h('span', {}, h('i', { style: 'background:#8a8e99' }), '死亡回城（虛線）'))));
  }

  // ── 地圖俯視（可以改：搬／加／刪生怪點、搬 NPC、改安全區） ──
  let mapView = null;
  const writable = (file) => !!(fsNow && fsNow.writeText && session && session.canEdit(file));
  /** 做一個改動；成功就用新文字重組世界。失敗把原因顯示在上面，不動資料 */
  function commit(fn, cellKey) {
    keepScroll = true;
    try { if (fn()) W = WB.data.rebuild(rawNow, session.text); state.msg = null; }
    catch (e) { state.msg = { text: e.message, bad: true }; if (cellKey) focusNext = cellKey; }      // 被擋下來的那一格留著游標，免得沒注意到
    render();
  }
  function selected() {
    const s = state.sel; if (!s) return null;
    if (s.kind === 'spawn') { const m = W.monsters.find((x) => x.id === s.id && x.areaID === mapArea), p = m && m.points[s.i]; return p ? { kind: 'spawn', m, i: s.i, obj: p } : null; }
    const n = W.npcs.find((x) => x.id === s.id && x.areaID === mapArea); return n ? { kind: 'npc', n, obj: n } : null;
  }
  const moveTo = (sel, x, y, z) => (sel.kind === 'spawn' ? session.moveSpawn(sel.m.index, sel.m.id, sel.i, x, y, z) : session.moveNpc(sel.n.index, sel.n.id, x, y, z));
  /** 新生怪點的高度：網頁量不到地面，抄最近的點（先找同一種怪，再找這張地圖任何一點） */
  function guessY(m, x, z) {
    const near = (pts) => pts.reduce((best, p) => { const d = (p.x - x) ** 2 + (p.z - z) ** 2; return !best || d < best[0] ? [d, p.y] : best; }, null);
    const a = W.area(mapArea), hit = near(m.points) || near(W.monsters.filter((o) => o.areaID === mapArea).flatMap((o) => o.points)) || near(W.npcs.filter((n) => n.areaID === mapArea));
    return hit ? hit[1] : a.recordPos[1];
  }
  function addSpawnAt(x, z) {
    const sel = selected(), m = W.monsters.find((o) => o.id === state.addFor && o.areaID === mapArea) || (sel && sel.kind === 'spawn' ? sel.m : null);
    if (!m) { state.msg = { text: '先在右邊的怪物清單按一下「＋」，選好要加哪一種怪，再 Shift＋點空地。', bad: true }; render(); return; }
    commit(() => { const ok = session.addSpawn(m.index, m.id, x, guessY(m, x, z), z); if (ok) state.sel = { kind: 'spawn', id: m.id, i: m.points.length }; return ok; });
  }
  function removeSelected() { const sel = selected(); if (!sel || sel.kind !== 'spawn' || !writable('Monster')) return; commit(() => { state.sel = null; return session.removeSpawn(sel.m.index, sel.m.id, sel.i); }); }
  function numInput(value, onValue, enabled) {
    return h('input', { type: 'number', step: '0.1', value: String(value), disabled: !enabled, style: 'width:86px;padding:5px 8px', onchange: (e) => { const v = Number(e.target.value); if (e.target.value.trim() !== '' && Number.isFinite(v)) onValue(v); else render(); } });
  }
  const field3 = (label, input) => h('label', { style: 'display:flex;flex-direction:column;gap:3px' }, h('span', { class: 'mut sm' }, label), input);

  function map() {
    const a = W.area(mapArea);
    const here = W.monsters.filter((m) => m.areaID === a.id), L = state.layers, sel = selected();
    const layer = (key, name) => h('button', { class: L[key] ? 'on' : null, onclick: () => { L[key] = !L[key]; render(); } }, name);
    const rt = W.area(a.recordTarget), canWrite = !!(fsNow && fsNow.writeText);
    let selBox = null;
    if (sel) {
      const file = sel.kind === 'spawn' ? 'Monster' : 'NpcData', ok = writable(file), o = sel.obj;
      selBox = h('div', { style: 'background:var(--card);border-radius:10px;padding:12px;margin-bottom:14px' },
        h('div', { style: 'font-weight:700;margin-bottom:8px' }, sel.kind === 'spawn' ? `${sel.m.name}　第 ${sel.i + 1} 個生怪點` : `NPC　${sel.n.name}`),
        h('div', { style: 'display:flex;gap:6px' }, field3('X', numInput(o.x, (v) => commit(() => moveTo(sel, v, o.y, o.z)), ok)), field3('Y（高度）', numInput(o.y, (v) => commit(() => moveTo(sel, o.x, v, o.z)), ok)), field3('Z', numInput(o.z, (v) => commit(() => moveTo(sel, o.x, o.y, v)), ok))),
        ok ? h('div', { class: 'mut sm', style: 'margin-top:8px' }, '網頁量不到地面：拖曳時高度不變，新增時抄最近的點。地形有起伏的地方請自己填 Y。') : h('div', { class: 'warn sm', style: 'margin-top:8px' }, canWrite ? session.locked[file] : '這個資料來源只能看，不能改。'),
        sel.kind === 'spawn' && ok ? h('button', { class: 'gb', style: 'margin-top:10px', onclick: removeSelected }, '刪掉這個點') : null);
    }
    return h('div', { class: 'page' },
      h('div', { class: 'col grow' },
        h('div', { style: 'display:flex;gap:10px;align-items:center;flex:none;flex-wrap:wrap' },
          h('div', { class: 'seg' }, W.areas.map((x) => h('button', { class: x.id === a.id ? 'on' : null, title: x.id, onclick: () => { mapArea = x.id; mapView = null; state.sel = null; state.addFor = null; render(); } }, x.name))),
          h('div', { class: 'seg' }, layer('spawn', '生怪點'), layer('npc', 'NPC'), layer('portal', '傳送門'), layer('zone', '安全區'), layer('names', '顯示名稱')),
          h('button', { class: 'gb', onclick: () => { mapView = null; render(); } }, '看全圖')),
        h('div', { class: 'stage grow', id: 'mapStage' }, h('canvas', { id: 'mapCanvas' }), h('div', { class: 'tip', id: 'mapTip', style: 'display:none' }), h('div', { class: 'hint', id: 'mapHint' }, mapHintText()))),
      h('div', { class: 'panel scroll', style: 'width:300px' },
        h('h2', {}, a.name + (a.isDungeon ? '　副本' : '')), h('div', { class: 'mut sm', style: 'margin:-8px 0 12px' }, a.id + (a.image ? '' : '　還沒有地圖圖片')),
        selBox,
        h('h2', {}, '這張地圖的怪'),
        here.length ? here.map((m) => h('div', { class: 'chk', style: state.addFor === m.id ? 'background:var(--hover)' : null },
          h('input', { type: 'checkbox', title: '顯示／隱藏', checked: !state.hidden.has(m.id), onchange: (e) => { if (e.target.checked) state.hidden.delete(m.id); else state.hidden.add(m.id); mapDraw(); } }), h('i', { style: `background:${monColor(m.index)}` }),
          h('span', { style: 'flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap', title: m.id }, `${m.name}　Lv ${m.lv}`), h('span', { class: 'mut sm' }, m.points.length + ' 點'),
          writable('Monster') ? h('button', { class: 'gb', title: '選這種怪，之後 Shift＋點空地就加一個牠的生怪點', style: 'padding:0 8px;' + (state.addFor === m.id ? 'background:var(--accent);color:#14151a;border-color:var(--accent)' : ''), onclick: () => { state.addFor = state.addFor === m.id ? null : m.id; render(); } }, '＋') : null)) : h('div', { class: 'mut' }, '（沒有怪）'),
        state.addFor && here.some((m) => m.id === state.addFor) ? h('div', { class: 'note', style: 'margin-top:8px' }, `Shift＋點地圖空地：加一個「${W.name(state.addFor)}」的生怪點`) : null,
        a.safeZones.length ? [h('h2', { style: 'margin-top:16px' }, '安全區'), a.safeZones.map((z, zi) => h('div', { style: 'display:flex;gap:6px;margin-bottom:8px' },
          field3('中心 X', numInput(z.x, (v) => commit(() => session.setSafeZone(a.index, a.id, zi, v, z.z, z.radius)), writable('Area'))), field3('中心 Z', numInput(z.z, (v) => commit(() => session.setSafeZone(a.index, a.id, zi, z.x, v, z.radius)), writable('Area'))), field3('半徑', numInput(z.radius, (v) => commit(() => session.setSafeZone(a.index, a.id, zi, z.x, z.z, Math.max(0, v))), writable('Area')))))] : null,
        h('h2', { style: 'margin-top:16px' }, '傳送門'),
        a.portals.length ? a.portals.map((p) => { const t = W.area(p.targetMap); return h('div', { style: 'margin-bottom:6px' }, h('div', { class: t ? null : 'bad' }, `往 ${t ? t.name : p.targetMap + '（不存在）'}　X ${fmt(Math.round(p.x))}　Z ${fmt(Math.round(p.z))}`), h('div', { class: 'mut sm' }, p.hasArrival ? `從那邊過來的落點：X ${fmt(Math.round(p.arrivalX))}　Z ${fmt(Math.round(p.arrivalZ))}` : '沒設落點（從那邊過來會出現在出生點）')); }) : h('div', { class: 'mut' }, W.scenesKnown ? '（沒有傳送門）' : '（這次沒讀到場景檔）'),
        a.portals.length ? h('div', { class: 'mut sm' }, '傳送門放在場景裡，要搬請開 Unity。') : null,
        h('h2', { style: 'margin-top:16px' }, '死亡回城'), h('div', {}, a.recordTarget ? `回到 ${rt ? rt.name : a.recordTarget + '（不存在）'}${a.recordAtPortal ? '　落在傳送門旁' : ''}` : '（沒設，回這張地圖的出生點）'),
        W.issues.some((i) => i.areaID === a.id) ? [h('h2', { style: 'margin-top:16px' }, '這張地圖查到的'), W.issues.filter((i) => i.areaID === a.id).map((i) => h('div', { class: i.warn ? 'warn' : 'mut', style: 'margin-bottom:4px' }, '・' + i.text))] : null));
  }
  const mapHintText = () => (writable('Monster') || writable('NpcData') ? '拖點＝搬動・Shift＋點空地＝加生怪點・Delete＝刪・Ctrl+Z＝復原・Ctrl+S＝存檔　｜　滾輪縮放・拖空地平移・北朝上' : '滾輪縮放・拖曳平移・北朝上');
  let mapImg = null, mapImgFor = null;
  function mapMount() {
    const stage = document.getElementById('mapStage'), cv = document.getElementById('mapCanvas'), a = W.area(mapArea);
    const dpr = window.devicePixelRatio || 1, w = stage.clientWidth, hgt = stage.clientHeight;
    cv.width = w * dpr; cv.height = hgt * dpr; cv.style.width = w + 'px'; cv.style.height = hgt + 'px';
    if (!mapView || mapView.area !== a.id) {
      let b;
      if (a.image) b = [a.image.min[0], a.image.min[1], a.image.max[0], a.image.max[1]];
      else {
        const xs = [], zs = [];
        const grow = (x, z) => { xs.push(x); zs.push(z); };
        for (const m of W.monsters) if (m.areaID === a.id) for (const s of m.points) grow(s.x, s.z);
        for (const n of W.npcs) if (n.areaID === a.id) grow(n.x, n.z);
        for (const p of a.portals) grow(p.x, p.z);
        for (const z of a.safeZones) { grow(z.x - z.radius, z.z - z.radius); grow(z.x + z.radius, z.z + z.radius); }
        if (a.hasRecordPos) grow(a.recordPos[0], a.recordPos[2]);
        b = xs.length ? [Math.min(...xs), Math.min(...zs), Math.max(...xs), Math.max(...zs)] : [-50, -50, 50, 50];
      }
      const bw = Math.max(20, b[2] - b[0]), bh = Math.max(20, b[3] - b[1]);
      mapView = { area: a.id, cx: (b[0] + b[2]) / 2, cz: (b[1] + b[3]) / 2, ppu: Math.min((w - 60) / bw, (hgt - 60) / bh) };
    }
    if (a.image && a.image.url && mapImgFor !== a.id) { mapImgFor = a.id; mapImg = new Image(); mapImg.onload = mapDraw; mapImg.src = a.image.url; }
    if (!a.image) { mapImg = null; mapImgFor = null; }
    let pan = null, drag = null;
    const at = (e) => { const r = cv.getBoundingClientRect(); return [e.clientX - r.left, e.clientY - r.top]; };
    cv.onwheel = (e) => { e.preventDefault(); const [mx, my] = at(e), before = toWorld(mx, my, w, hgt); mapView.ppu = Math.min(60, Math.max(0.01, mapView.ppu * (e.deltaY > 0 ? 0.87 : 1.15))); const after = toWorld(mx, my, w, hgt); mapView.cx += before[0] - after[0]; mapView.cz += before[1] - after[1]; mapDraw(); };
    cv.onpointerdown = (e) => {
      if (e.button !== 0) return;
      const [mx, my] = at(e), hit = mapPick(mx, my, w, hgt);
      cv.setPointerCapture(e.pointerId);
      if (hit && hit.sel) {
        state.sel = hit.sel;
        const sel = selected();
        drag = { sel, canMove: writable(hit.sel.kind === 'spawn' ? 'Monster' : 'NpcData'), sx: mx, sy: my, ox: sel.obj.x, oz: sel.obj.z, moved: false };
        mapDraw();
      } else if (e.shiftKey && writable('Monster')) { const p = toWorld(mx, my, w, hgt); addSpawnAt(p[0], p[1]); }
      else pan = { x: e.clientX, y: e.clientY, moved: false };
    };
    cv.onpointerup = () => {
      if (drag) {
        const d = drag, o = d.sel.obj, nx = o.x, nz = o.z; drag = null;
        if (d.moved) { o.x = d.ox; o.z = d.oz; commit(() => moveTo(d.sel, nx, o.y, nz)); } else render();
      } else if (pan) { const wasClick = !pan.moved; pan = null; if (wasClick && state.sel) { state.sel = null; render(); } }
    };
    cv.onpointermove = (e) => {
      const [mx, my] = at(e), wp = toWorld(mx, my, w, hgt), tip = document.getElementById('mapTip');
      if (drag && drag.canMove && (drag.moved || Math.hypot(mx - drag.sx, my - drag.sy) > 3)) {      // 拖超過 3 個像素才算搬（免得點一下就動到）
        drag.moved = true; drag.sel.obj.x = Math.round((drag.ox + (mx - drag.sx) / mapView.ppu) * 100) / 100; drag.sel.obj.z = Math.round((drag.oz - (my - drag.sy) / mapView.ppu) * 100) / 100; mapDraw();
      } else if (pan) { if (Math.hypot(e.clientX - pan.x, e.clientY - pan.y) > 3) pan.moved = true; if (pan.moved) { mapView.cx -= (e.clientX - pan.x) / mapView.ppu; mapView.cz += (e.clientY - pan.y) / mapView.ppu; pan.x = e.clientX; pan.y = e.clientY; mapDraw(); } }
      document.getElementById('mapHint').textContent = `X ${wp[0].toFixed(1)}　Z ${wp[1].toFixed(1)}　｜　${mapHintText()}`;
      const hit = !pan && !drag ? mapPick(mx, my, w, hgt) : null;
      if (hit) { tip.style.display = 'block'; tip.style.left = mx + 14 + 'px'; tip.style.top = my + 12 + 'px'; tip.textContent = hit.text; } else tip.style.display = 'none';
      cv.style.cursor = drag && drag.moved ? 'grabbing' : hit && hit.sel ? 'pointer' : 'default';
    };
    mapDraw();
  }
  const toScreen = (x, z, w, hgt) => [w / 2 + (x - mapView.cx) * mapView.ppu, hgt / 2 - (z - mapView.cz) * mapView.ppu];
  const toWorld = (sx, sy, w, hgt) => [mapView.cx + (sx - w / 2) / mapView.ppu, mapView.cz - (sy - hgt / 2) / mapView.ppu];
  /** 滑鼠底下最近的東西（9 個像素內）。sel 有值的才選得到、搬得動 */
  function mapPick(mx, my, w, hgt) {
    const a = W.area(mapArea), L = state.layers; let best = 81, out = null;
    const test = (x, z, text, sel) => { const s = toScreen(x, z, w, hgt), d = (s[0] - mx) ** 2 + (s[1] - my) ** 2; if (d < best) { best = d; out = { text, sel }; } };
    if (L.portal) for (const p of a.portals) test(p.x, p.z, '傳送門　往 ' + ((W.area(p.targetMap) || {}).name || p.targetMap), null);
    if (L.spawn) for (const m of W.monsters) if (m.areaID === a.id && !state.hidden.has(m.id)) m.points.forEach((s, i) => test(s.x, s.z, `${m.name}　Lv ${m.lv}　第 ${i + 1} 個點　（${s.x}, ${s.y}, ${s.z}）`, { kind: 'spawn', id: m.id, i }));
    if (L.npc) for (const n of W.npcs) if (n.areaID === a.id) test(n.x, n.z, `NPC　${n.name}　（${n.x}, ${n.y}, ${n.z}）`, { kind: 'npc', id: n.id });
    return out;
  }
  function mapDraw() {
    const cv = document.getElementById('mapCanvas'); if (!cv || !mapView) return;
    const a = W.area(mapArea), L = state.layers, dpr = window.devicePixelRatio || 1, w = cv.width / dpr, hgt = cv.height / dpr, g = cv.getContext('2d');
    g.setTransform(dpr, 0, 0, dpr, 0, 0); g.fillStyle = '#1d1e24'; g.fillRect(0, 0, w, hgt);
    const S = (x, z) => toScreen(x, z, w, hgt);
    if (a.image && mapImg && mapImg.complete && mapImgFor === a.id) {
      const tl = S(a.image.min[0], a.image.max[1]), br = S(a.image.max[0], a.image.min[1]);
      g.drawImage(mapImg, tl[0], tl[1], br[0] - tl[0], br[1] - tl[1]); g.fillStyle = 'rgba(0,0,0,.25)'; g.fillRect(0, 0, w, hgt);
    } else {
      let step = 10; const seq = [2, 2.5, 2]; let k = 0; while (step * mapView.ppu < 40) { step *= seq[k % 3]; k++; }
      const mn = toWorld(0, hgt, w, hgt), mx = toWorld(w, 0, w, hgt); g.fillStyle = 'rgba(255,255,255,.05)';
      for (let x = Math.floor(mn[0] / step) * step; x <= mx[0]; x += step) g.fillRect(S(x, 0)[0], 0, 1, hgt);
      for (let z = Math.floor(mn[1] / step) * step; z <= mx[1]; z += step) g.fillRect(0, S(0, z)[1], w, 1);
      g.fillStyle = '#6f7380'; g.font = '11.5px "Microsoft JhengHei UI",sans-serif'; g.fillText(`格線 ${step} 單位`, 14, 20);
    }
    const disc = (c, r, fill) => { g.beginPath(); g.arc(c[0], c[1], r, 0, 6.2832); g.fillStyle = fill; g.fill(); };
    const tag = (c, text, col) => { g.font = '12px "Microsoft JhengHei UI",sans-serif'; const tw = g.measureText(text).width; g.fillStyle = 'rgba(18,19,23,.85)'; g.fillRect(c[0], c[1] - 9, tw + 10, 18); g.fillStyle = col; g.fillText(text, c[0] + 5, c[1] + 4); };
    if (L.zone) for (const z of a.safeZones) { const c = S(z.x, z.z); disc(c, z.radius * mapView.ppu, 'rgba(94,194,122,.13)'); g.strokeStyle = '#5ec27a'; g.lineWidth = 1.5; g.beginPath(); g.arc(c[0], c[1], z.radius * mapView.ppu, 0, 6.2832); g.stroke(); }
    if (L.spawn) for (const m of W.monsters) { if (m.areaID !== a.id || state.hidden.has(m.id)) continue; for (const s of m.points) { const c = S(s.x, s.z); disc(c, 5.5, 'rgba(0,0,0,.7)'); disc(c, 4.5, monColor(m.index)); } }
    if (a.hasRecordPos && !a.recordAtPortal) { const c = S(a.recordPos[0], a.recordPos[2]); g.strokeStyle = '#fff'; g.lineWidth = 2; g.beginPath(); g.moveTo(c[0] - 6, c[1]); g.lineTo(c[0] + 6, c[1]); g.moveTo(c[0], c[1] - 6); g.lineTo(c[0], c[1] + 6); g.stroke(); tag([c[0] + 9, c[1]], '出生點', '#8a8e99'); }
    if (L.npc) for (const n of W.npcs) { if (n.areaID !== a.id) continue; const c = S(n.x, n.z); for (const [r, col] of [[8, '#000'], [6.5, '#ffdb66']]) { g.beginPath(); g.moveTo(c[0], c[1] - r); g.lineTo(c[0] + r, c[1]); g.lineTo(c[0], c[1] + r); g.lineTo(c[0] - r, c[1]); g.closePath(); g.fillStyle = col; g.fill(); } tag([c[0] + 11, c[1]], n.name, '#e4e5e9'); }
    if (L.portal) for (const p of a.portals) {
      const c = S(p.x, p.z), t = W.area(p.targetMap);
      if (p.hasArrival) { const ar = S(p.arrivalX, p.arrivalZ); g.strokeStyle = '#7c8cf8'; g.lineWidth = 1; g.setLineDash([3, 3]); g.beginPath(); g.moveTo(c[0], c[1]); g.lineTo(ar[0], ar[1]); g.stroke(); g.setLineDash([]); g.beginPath(); g.arc(ar[0], ar[1], 4, 0, 6.2832); g.stroke(); }
      disc(c, 9, '#000'); disc(c, 7.5, '#7c8cf8'); disc(c, 3.5, '#000'); tag([c[0] + 12, c[1]], '往 ' + (t ? t.name : p.targetMap + '（不存在）'), t ? '#e4e5e9' : '#f06b6b');
    }
    if (L.names && L.spawn) for (const m of W.monsters) if (m.areaID === a.id && !state.hidden.has(m.id)) for (const s of m.points) { const c = S(s.x, s.z); tag([c[0] + 8, c[1]], m.name, monColor(m.index)); }
    const sel = selected();
    if (sel) { const c = S(sel.obj.x, sel.obj.z); g.strokeStyle = '#fff'; g.lineWidth = 2; g.beginPath(); g.arc(c[0], c[1], 11, 0, 6.2832); g.stroke(); }
  }

  // ── 成長曲線 ──
  function growth() {
    const lvRaw = W.table('LvAndExp'), rows = C.growth(lvRaw, W.table('Monster'));
    const total = rows.length ? rows[rows.length - 1].total : 0;
    const byLv = new Map(); for (const m of W.table('Monster')) { const lv = Math.trunc(C.num(m.Lv)); if (!byLv.has(lv)) byLv.set(lv, []); byLv.get(lv).push(m); }
    const avg = (k) => [...byLv.entries()].sort((a, b) => a[0] - b[0]).map(([lv, ms]) => [lv, ms.reduce((s, m) => s + C.num(m[k]), 0) / ms.length]);
    const s1 = [{ name: '升級要的經驗', color: COLORS[0], points: rows.filter((r) => r.need).map((r) => [r.lv, r.need]) }];
    const s2 = [{ name: '經驗', color: COLORS[0], points: avg('EXP') }, { name: '血量', color: COLORS[1], points: avg('MaxHP') }, { name: '攻擊', color: COLORS[2], points: avg('ATK') }];
    return h('div', { class: 'page col' },
      h('div', { class: 'mut', style: 'flex:none' }, `共 ${rows.length} 級；從 1 級練到 ${rows.length} 級累計要 ${fmt(total)} 經驗。　怪物 ${W.monsters.length} 隻，等級 ${Math.min(...W.monsters.map((m) => m.lv))}～${Math.max(...W.monsters.map((m) => m.lv))}。`),
      h('div', { style: 'display:flex;gap:12px;flex:none' },
        h('div', { class: 'panel grow' }, h('h2', {}, '每一級升級要的經驗（對數刻度）'), legend(s1), lineChart(s1, { log: true })),
        h('div', { class: 'panel grow' }, h('h2', {}, '怪物強度（同等級取平均，對數刻度）'), legend(s2), lineChart(s2, { log: true }))),
      h('div', { class: 'panel scroll grow' }, table(['等級', '>升下一級要的經驗', '>練到這級累計', '同等級的怪要打幾隻（一個人打、沒有加成）'],
        rows.map((r) => { const i = rowAt(lvRaw, 'Lv', r.lv), exp = i >= 0 ? lvRaw[i].EXP : undefined; return [r.lv, cell('LvAndExp', [[i, 'Lv', i >= 0 ? lvRaw[i].Lv : r.lv]], 'EXP', 'LvAndExpDataModel', exp, { show: r.need ? fmt(r.need) : '滿級', width: 110 }), fmt(r.total), !r.need ? '' : r.kills.length ? r.kills.map((k) => `${W.name(k.monster)} ×${k.kills === null ? '不給經驗' : fmt(k.kills)}`).join('　　') : h('span', { class: 'dim' }, '沒有同等級的怪')]; }), { wrap: 3 })));
  }

  // ── 掉落總覽 ──
  function drop() {
    const drops = W.table('DropItem'), tbl = C.dropTable(drops);
    const tab = (id, name) => h('button', { class: state.dropTab === id ? 'on' : null, onclick: () => { state.dropTab = id; render(); } }, name);
    let body;
    if (state.dropTab === 'monster') {
      const cur = tbl.find((m) => m.monster === state.dropMonster) || tbl[0];
      const mi = cur ? tbl.indexOf(cur) : -1, rawM = mi >= 0 ? drops[mi] : null, M = rawM ? [mi, 'MonsterCodeID', rawM.MonsterCodeID] : null;
      const list = rawM ? (rawM.DropItemList || []).map((d, i) => ({ d, i, calc: cur.rows[i] })).sort((x, y) => y.calc.chance - x.calc.chance) : [];
      const can = writable('DropItem'), A = state.dropAdd;
      const addInput = (key, placeholder, width, listId) => h('input', { placeholder, value: A[key], list: listId || null, style: `width:${width}px;padding:5px 8px`, oninput: (e) => { A[key] = e.target.value; } });
      function addRow() {
        const id = A.item.trim();
        const nums = ['p', 'lo', 'hi'].map((k) => (A[k].trim() === '' ? NaN : Number(A[k])));
        if (!id || !W.known.includes(id)) { state.msg = { text: '要掉的東西請從清單選（道具、武器或防具的 ID）。', bad: true }; keepScroll = true; render(); return; }
        if (nums.some((n) => !Number.isFinite(n))) { state.msg = { text: '機率、最少、最多三格都要填數字。', bad: true }; keepScroll = true; render(); return; }
        commit(() => { const ok = session.appendRow('DropItem', [M, 'DropItemList'], [['CodeID', rawM.MonsterCodeID], ['DropItemID', id], ['Probability', nums[0]], ['DropCountMin', nums[1]], ['DropCountMax', nums[2]]], 'DropItemDataList'); if (ok) state.dropAdd = { item: '', p: '', lo: '', hi: '' }; return ok; });
      }
      body = [h('div', { class: 'panel col', style: 'width:260px' }, h('div', { class: 'list grow' }, tbl.map((m) => h('button', { class: cur && m.monster === cur.monster ? 'on' : null, onclick: () => { state.dropMonster = m.monster; render(); } }, W.name(m.monster))))),
        h('div', { class: 'panel scroll grow' }, cur ? [h('h2', {}, W.label(cur.monster)),
          h('div', { class: 'mut', style: 'margin:-6px 0 10px;display:flex;gap:6px;align-items:center;flex-wrap:wrap' }, `${(W.area(cur.area) || {}).name || cur.area}　每次擊殺金幣`, cell('DropItem', [M], 'MinCoin', 'MonsterDropItemDataModel', rawM.MinCoin), '～', cell('DropItem', [M], 'MaxCoin', 'MonsterDropItemDataModel', rawM.MaxCoin), `（平均 ${fmt(cur.coin)}）　掉落 ${cur.rows.length} 種`),
          table(['掉什麼', '>機率', '>最少', '>最多', '>每次擊殺平均', ''], list.map(({ d, i, calc }) => { const R = [M, 'DropItemList', [i, 'DropItemID', d.DropItemID]]; return [W.label(calc.item),
            cell('DropItem', R, 'Probability', 'DropItemDataList', d.Probability, { unit: '%' }), cell('DropItem', R, 'DropCountMin', 'DropItemDataList', d.DropCountMin, { width: 52 }), cell('DropItem', R, 'DropCountMax', 'DropItemDataList', d.DropCountMax, { width: 52 }), fmt(calc.expected),
            can ? h('button', { class: 'gb', title: '刪掉這一列', style: 'padding:0 8px', onclick: () => commit(() => session.removeRow('DropItem', [M, 'DropItemList'], [i, 'DropItemID', d.DropItemID])) }, '刪') : '']; })),
          can ? h('div', { style: 'display:flex;gap:8px;align-items:center;margin-top:14px;flex-wrap:wrap' }, h('span', { class: 'mut' }, '加一種掉落：'), addInput('item', '搜尋道具、武器、防具…', 260, 'dropItems'), addInput('p', '機率 %', 80), addInput('lo', '最少', 60), addInput('hi', '最多', 60), h('button', { class: 'gb', onclick: addRow }, '加入'),
            h('datalist', { id: 'dropItems' }, W.known.map((id) => h('option', { value: id }, W.name(id))))) : null] : h('div', { class: 'mut' }, '沒有掉落資料'))];
    } else if (state.dropTab === 'item') {
      const src = C.dropSources(drops), q = state.dropQuery.trim().toLowerCase();
      const items = [...src.keys()].map((id) => ({ id, label: W.label(id) })).filter((it) => !q || it.label.toLowerCase().includes(q));
      body = [h('div', { class: 'panel col grow' }, h('input', { placeholder: '搜尋道具、武器、防具…', value: state.dropQuery, style: 'flex:none', oninput: (e) => { state.dropQuery = e.target.value; const pos = e.target.selectionStart; render(); const el = document.querySelector('.page input'); if (el) { el.focus(); el.setSelectionRange(pos, pos); } } }),
        h('div', { class: 'scroll grow', style: 'overflow:auto' }, table(['東西', '哪些怪會掉（機率・每次擊殺平均）'], items.slice(0, 300).map((it) => [it.label, src.get(it.id).map((s) => `${W.name(s.monster)} ${pct(s.chance)}・${fmt(s.expected)}`).join('　　')]), { wrap: 1 }), items.length > 300 ? h('div', { class: 'mut sm', style: 'padding:8px' }, `還有 ${items.length - 300} 筆，請用搜尋縮小`) : null))];
    } else {
      const nd = C.neverDropped(drops, W.catalog);
      body = Object.entries(nd).map(([cat, ids]) => h('div', { class: 'panel col grow' }, h('h2', {}, `${cat}　${ids.length} / ${W.catalog[cat].length} 個沒有怪會掉`), h('div', { class: 'scroll grow', style: 'overflow:auto' }, ids.length ? ids.map((id) => h('div', { style: 'padding:3px 0' }, W.label(id))) : h('div', { class: 'good' }, '全部都有怪會掉'))));
    }
    return h('div', { class: 'page col' }, h('div', { style: 'flex:none;display:flex;gap:12px;align-items:center' }, h('div', { class: 'seg' }, tab('monster', '看一隻怪掉什麼'), tab('item', '查一件東西哪裡掉'), tab('never', '沒有怪會掉的')), h('span', { class: 'mut sm' }, '每一列各擲一次；機率是百分比')),
      h('div', { class: 'grow', style: 'display:flex;gap:12px' }, body));
  }

  // ── 強化曲線 ──
  function forge() {
    const equips = W.table('Weapon').concat(W.table('Armor')).filter((e) => (e.ForgeConfigList || []).length > 0);
    const cur = equips.find((e) => e.CodeID === state.forgeId) || equips[0];
    if (!cur) return h('div', { class: 'page' }, h('div', { class: 'panel grow mut' }, '沒有強化資料'));
    const fc = C.forgeCurve(cur);
    const file = W.table('Weapon').some((e) => e.CodeID === cur.CodeID) ? 'Weapon' : 'Armor', ei = W.table(file).findIndex((e) => e.CodeID === cur.CodeID), rawF = cur.ForgeConfigList || [];
    const fcell = (r, key, opt) => { const j = rowAt(rawF, 'ForgeLv', r.lv); return cell(file, [[ei, 'CodeID', cur.CodeID], 'ForgeConfigList', [j, 'ForgeLv', j >= 0 ? rawF[j].ForgeLv : r.lv]], key, 'ForgeData', j >= 0 ? rawF[j][key] : undefined, opt); };
    const s1 = [{ name: '一般強化石成功率', color: STAT_COLOR.good, points: fc.rows.map((r) => [r.lv, r.success]) }, { name: '高純度強化石成功率', color: STAT_COLOR.blue, points: fc.rows.map((r) => [r.lv, r.superior]) }, { name: '失敗後損毀率', color: STAT_COLOR.bad, points: fc.rows.map((r) => [r.lv, r.destroy]) }];
    const s2 = fc.stats.slice(0, 6).map((k, i) => ({ name: k, color: COLORS[i % COLORS.length], points: [[0, fc.base[k] || 0]].concat(fc.rows.map((r) => [r.lv, (fc.base[k] || 0) + r.bonus[k]])) }));
    return h('div', { class: 'page' },
      h('div', { class: 'panel col', style: 'width:270px' }, searchList(equips.map((e) => ({ id: e.CodeID, label: W.label(e.CodeID) })), state.forgeQuery, cur.CodeID, (id) => { state.forgeId = id; render(); }, (q) => { state.forgeQuery = q; refocus(); }, '搜尋裝備…')),
      h('div', { class: 'col grow' },
        h('div', { class: 'panel', style: 'flex:none' }, h('h2', { style: 'font-size:15px;margin-bottom:4px' }, W.label(cur.CodeID)), h('div', { class: 'mut' }, `最高強化 +${fc.rows.length ? fc.rows[fc.rows.length - 1].lv : 0}。強化時看的是「要升到的那一級」的機率；先擲成功，失敗才擲損毀。`)),
        h('div', { style: 'display:flex;gap:12px;flex:none' },
          h('div', { class: 'panel grow' }, h('h2', {}, '成功率與損毀率'), legend(s1), lineChart(s1, { yMax: 100, yFmt: (v) => fmt(v) + '%', xTicks: fc.rows.map((r) => r.lv), height: 220 })),
          h('div', { class: 'panel grow' }, h('h2', {}, '強化後的屬性（裝備本身＋強化值）'), legend(s2), lineChart(s2, { xTicks: [0].concat(fc.rows.map((r) => r.lv)), yFmt: fmt, height: 220 }))),
        h('div', { class: 'panel scroll grow' }, table(['強化到', '>一般石成功率', '>高純度石成功率', '>失敗後損毀率', '>每按一次壞掉（一般）', '>每按一次壞掉（高純度）'].concat(fc.stats.map((k) => '>' + k)),
          fc.rows.map((r) => ['+' + r.lv, fcell(r, 'SuccessProbability', { unit: '%' }), fcell(r, 'SuperiorSuccessProbability', { unit: '%' }), fcell(r, 'DestroyedProbability', { unit: '%' }), pct(r.destroyPerTry), pct(r.destroyPerTrySuperior)].concat(fc.stats.map((k) => fcell(r, k, { width: 60 }))))))));
  }
  function refocus() { const el = document.activeElement, pos = el && el.selectionStart; render(); const inp = document.querySelector('.page .panel input'); if (inp) { inp.focus(); if (pos !== null && pos !== undefined) inp.setSelectionRange(pos, pos); } }

  // ── 抽卡機率 ──
  function card() {
    const draw = W.table('CardDraw'), odds = C.cardOdds(draw), lv = C.levelOdds(draw);
    const bonus = W.table('CardBonus'), cur = bonus.find((b) => String(b.CardID) === String(state.cardId)) || bonus[0];
    const rn = cur ? C.rankNeeds(cur) : null;
    const pity = ['CardPity1', 'CardPity2', 'CardPity3', 'CardPity4'];
    void pity;
    return h('div', { class: 'page' },
      h('div', { class: 'col', style: 'width:300px' },
        h('div', { class: 'panel', style: 'flex:none' }, h('h2', {}, '各等級合計機率'), lv.map(([l, c], i) => h('div', { style: 'margin-bottom:8px' }, h('div', { style: 'display:flex;justify-content:space-between' }, h('span', {}, `等級 ${l}`), h('span', {}, pct(c))), h('div', { style: 'height:6px;border-radius:3px;background:#2a2c35;margin-top:3px' }, h('div', { style: `height:6px;border-radius:3px;width:${Math.max(1, c)}%;background:${COLORS[i % COLORS.length]}` })))),
          h('div', { class: 'note', style: 'margin-top:10px' }, '這裡是沒有保底時每一抽的機率；保底沒有算進去。')),
        h('div', { class: 'panel scroll grow' }, h('h2', {}, cur ? `升階要幾張：${W.name(cur.CardID)}` : '升階'), rn ? [table(['目前階級', '>升下一階要幾張'], rn.steps.map(([r, n]) => { const bi = bonus.indexOf(cur), rl = cur.JobRankDataList || [], j = rowAt(rl, 'RankLv', r); return [r, cell('CardBonus', [[bi, 'CardID', cur.CardID], 'JobRankDataList', [j, 'RankLv', j >= 0 ? rl[j].RankLv : r]], 'NeedCount', 'CardRankData', j >= 0 ? rl[j].NeedCount : undefined, { show: n === 0 ? '滿階' : n, width: 60 })]; })), h('div', { class: 'mut sm', style: 'margin-top:4px' }, '填 0＝這一階是滿階'), h('div', { class: 'mut', style: 'margin-top:8px' }, `升到滿階總共要 ${fmt(rn.total)} 張`)] : h('div', { class: 'mut' }, '沒有升階資料'))),
      h('div', { class: 'panel scroll grow' }, h('h2', {}, `卡池 ${odds.length} 張（點一張看升階需求）`), table(['卡片', '>等級', '>權重', '>每一抽機率'], [...odds].sort((a, b) => b.chance - a.chance).map((o) => { const di = draw.findIndex((d) => String(d.CardID) === o.card); return [W.label(o.card), o.lv, cell('CardDraw', [[di, 'CardID', o.card]], 'Weight', 'CardDrawDataModel', di >= 0 ? draw[di].Weight : undefined, { width: 64 }), pct(o.chance)]; }), { onPick: (i) => { state.cardId = [...odds].sort((a, b) => b.chance - a.chance)[i].card; render(); } })));
  }

  // ── 技能範圍 ──
  function shapeSvg(s) {
    const size = 520, c = size / 2, pad = 34, svg = svgEl('svg', { viewBox: `0 0 ${size} ${size}`, width: '100%', style: 'max-width:620px;max-height:100%;margin:0 auto;display:block' });
    const reach = Math.max(1, s.kind === 'circle_self' ? s.radius : s.kind === 'circle_target' ? s.castRange + s.radius : s.kind === 'box' ? Math.max(s.length, s.width / 2) : s.kind === 'cone' ? s.radius : s.castRange);
    // 一格多大：挑 1、2、5 開頭的整數，讓半邊大約 4～8 格
    const raw = reach / 5, pow = Math.pow(10, Math.floor(Math.log10(raw))), step = [1, 2, 5, 10].map((m) => m * pow).find((v) => v >= raw) || raw;
    const span = Math.ceil(reach * 1.08 / step) * step, k = (c - pad) / span, fill = 'rgba(124,140,248,.28)', stroke = '#9aa6ff', dim = '#ffd479';
    svg.append(svgEl('rect', { x: pad, y: pad, width: size - pad * 2, height: size - pad * 2, rx: 6, fill: '#2b2e37' }));
    for (let v = -span; v <= span + step / 2; v += step) {
      const q = c + v * k, mid = Math.abs(v) < step / 2;
      svg.append(svgEl('line', { x1: q, y1: pad, x2: q, y2: size - pad, stroke: mid ? '#6b7080' : '#3f4350', 'stroke-width': mid ? 1.5 : 1 }), svgEl('line', { x1: pad, y1: q, x2: size - pad, y2: q, stroke: mid ? '#6b7080' : '#3f4350', 'stroke-width': mid ? 1.5 : 1 }));
      if (!mid) svg.append(svgEl('text', { x: q, y: size - pad + 15, fill: '#a9adb8', 'font-size': 11, 'text-anchor': 'middle' }, fmt(Math.abs(v))), svgEl('text', { x: pad - 6, y: c - v * k + 4, fill: '#a9adb8', 'font-size': 11, 'text-anchor': 'end' }, fmt(Math.abs(v))));
    }
    svg.append(svgEl('text', { x: pad, y: pad - 10, fill: '#a9adb8', 'font-size': 12 }, `一格 = ${fmt(step)}　數字是離自己的距離`));
    const label = (x, y, text, anchor) => { const w = String(text).length * 7.5 + 12, x0 = anchor === 'middle' ? x - w / 2 : x; return [svgEl('rect', { x: x0, y: y - 13, width: w, height: 18, rx: 4, fill: '#16171b', opacity: .88 }), svgEl('text', { x: x0 + w / 2, y, fill: dim, 'font-size': 12, 'font-weight': 700, 'text-anchor': 'middle' }, text)]; };
    const measure = (x1, y1, x2, y2) => svgEl('line', { x1, y1, x2, y2, stroke: dim, 'stroke-width': 1.5, 'stroke-dasharray': '4 3' });
    const marks = [];
    if (s.kind === 'circle_self' && s.radius > 0) { svg.append(svgEl('circle', { cx: c, cy: c, r: s.radius * k, fill, stroke, 'stroke-width': 2 })); marks.push(measure(c, c, c + s.radius * k, c), label(c + s.radius * k / 2, c - 8, '半徑 ' + fmt(s.radius), 'middle')); }
    if (s.kind === 'circle_target') {
      svg.append(svgEl('circle', { cx: c, cy: c, r: s.castRange * k, fill: 'none', stroke: '#c3c7d1', 'stroke-dasharray': '6 5' }), svgEl('circle', { cx: c, cy: c - s.castRange * k, r: s.radius * k, fill, stroke, 'stroke-width': 2 }));
      marks.push(measure(c, c, c, c - s.castRange * k), label(c + 8, c - s.castRange * k / 2, '施放距離 ' + fmt(s.castRange)), measure(c, c - s.castRange * k, c + s.radius * k, c - s.castRange * k), label(c + s.radius * k / 2, c - s.castRange * k - 8, '落點半徑 ' + fmt(s.radius), 'middle'));
    }
    if (s.kind === 'box' && s.length > 0 && s.width > 0) { svg.append(svgEl('rect', { x: c - s.width * k / 2, y: c - s.length * k, width: s.width * k, height: s.length * k, fill, stroke, 'stroke-width': 2 })); marks.push(label(c + s.width * k / 2 + 8, c - s.length * k / 2, '長 ' + fmt(s.length)), label(c, c - s.length * k - 8, '寬 ' + fmt(s.width), 'middle')); }
    if (s.kind === 'cone' && s.radius > 0 && s.angle > 0) {
      const half = Math.min(s.angle, 359.9) / 2 * Math.PI / 180, r = s.radius * k;
      svg.append(svgEl('path', { d: `M${c},${c} L${c - Math.sin(half) * r},${c - Math.cos(half) * r} A${r},${r} 0 ${s.angle > 180 ? 1 : 0} 1 ${c + Math.sin(half) * r},${c - Math.cos(half) * r} Z`, fill, stroke, 'stroke-width': 2 }));
      marks.push(measure(c, c, c, c - r), label(c + 8, c - r / 2, '半徑 ' + fmt(s.radius)), label(c, c - r - 8, '角度 ' + fmt(s.angle) + '°', 'middle'));
    }
    if (s.kind === 'single') { svg.append(svgEl('circle', { cx: c, cy: c, r: s.castRange * k, fill: 'rgba(124,140,248,.10)', stroke: '#c3c7d1', 'stroke-dasharray': '6 5' }), svgEl('circle', { cx: c, cy: c - s.castRange * k, r: 6, fill: stroke })); marks.push(measure(c, c, c, c - s.castRange * k), label(c + 8, c - s.castRange * k / 2, '施放距離 ' + fmt(s.castRange))); }
    svg.append(...marks.flat(), svgEl('circle', { cx: c, cy: c, r: 6, fill: '#fff', stroke: '#16171b', 'stroke-width': 2 }), svgEl('text', { x: c + 10, y: c + 18, fill: '#e4e5e9', 'font-size': 12 }, '自己（面朝上）'));
    return svg;
  }
  function shape() {
    const skills = W.table('SkillData'), cur = skills.find((s) => s.SkillID === state.skillId) || skills[0];
    if (!cur) return h('div', { class: 'page' }, h('div', { class: 'panel grow mut' }, '沒有技能資料'));
    const s = C.skillShape(cur);
    const KIND = { circle_self: '以自己為中心的圓', circle_target: '落點的圓', box: '前方長條（箭形）', cone: '前方扇形', single: '單一目標', none: '沒有範圍（自身效果）' };
    const facts = [['類型', `${KIND[s.kind]}　（Type：${cur.Type || '空白'}）`]];
    if (s.kind === 'circle_self') facts.push(['半徑', fmt(s.radius)]);
    if (s.kind === 'circle_target') facts.push(['施放距離', fmt(s.castRange)], ['落點半徑', fmt(s.radius)]);
    if (s.kind === 'box') facts.push(['長', fmt(s.length)], ['寬', fmt(s.width)]);
    if (s.kind === 'cone') facts.push(['半徑', fmt(s.radius)], ['角度', fmt(s.angle) + '°']);
    if (s.kind === 'single') facts.push(['施放距離', fmt(s.castRange)]);
    const bad = skills.filter((x) => C.skillShape(x).problems.length > 0);
    return h('div', { class: 'page' },
      h('div', { class: 'panel col', style: 'width:270px' }, searchList(skills.map((x) => ({ id: x.SkillID, label: W.label(x.SkillID) })), state.skillQuery, cur.SkillID, (id) => { state.skillId = id; render(); }, (q) => { state.skillQuery = q; refocus(); }, '搜尋技能…')),
      h('div', { class: 'panel grow col' }, h('h2', { style: 'font-size:15px' }, W.label(cur.SkillID)), s.problems.map((p) => h('div', { class: 'warn' }, '⚠ ' + p)), s.kind === 'none' ? h('div', { class: 'mut', style: 'margin:auto' }, '這一招沒有範圍可以畫') : shapeSvg(s), h('div', { class: 'mut sm' }, '俯視圖，不含技能強化的加成。')),
      h('div', { class: 'col', style: 'width:300px' },
        h('div', { class: 'panel', style: 'flex:none' }, h('h2', {}, '數值'), facts.map(([k, v]) => h('div', { style: 'display:flex;justify-content:space-between;padding:4px 0' }, h('span', { class: 'mut' }, k), h('span', {}, v))),
          h('div', { class: 'mut sm', style: 'margin-top:8px' }, `資料欄位：Distance ${cur.Distance ?? '—'}・Width ${cur.Width ?? '—'}・Height ${cur.Height ?? '—'}・CircleDistance ${cur.CircleDistance ?? '—'}`)),
        h('div', { class: 'panel scroll grow' }, h('h2', {}, `範圍是 0 的 ${bad.length} 招`), h('div', { class: 'list' }, bad.map((x) => h('button', { class: x.SkillID === cur.SkillID ? 'on' : null, onclick: () => { state.skillId = x.SkillID; render(); } }, W.label(x.SkillID)))))));
  }

  WB.ui = { render, load };
  if (typeof document !== 'undefined') { document.addEventListener('keydown', onKey); window.addEventListener('beforeunload', (e) => { if (session && session.dirtyFiles().length) { e.preventDefault(); e.returnValue = ''; } }); window.addEventListener('resize', () => { if (W && page === 'map') { render(); } }); document.addEventListener('DOMContentLoaded', render); }
})(typeof module !== 'undefined' ? (global.WB = global.WB || {}) : (window.WB = window.WB || {}));
