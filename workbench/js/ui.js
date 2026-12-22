// HLO 工作台：畫面。全部只讀；資料來自 data.js 的世界資料 W。
(function (WB) {
  'use strict';
  const C = WB.calc;
  const COLORS = ['#7c8cf8', '#34d399', '#fbbf24', '#f472b6', '#38bdf8', '#fb923c', '#a78bfa', '#f87171', '#4ade80', '#facc15'];
  const STAT_COLOR = { accent: '#7c8cf8', good: '#5ec27a', warn: '#f5b84a', bad: '#f06b6b', blue: '#38bdf8' };
  let W = null, fsNow = null, page = 'home', mapArea = null;
  const state = { dropTab: 'monster', dropMonster: null, dropQuery: '', forgeId: null, forgeQuery: '', cardId: null, skillId: null, skillQuery: '', hidden: new Set(), layers: { spawn: true, npc: true, portal: true, zone: true, names: false } };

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

  // ── 外框 ──
  const PAGES = [['home', '總覽'], ['graph', '世界連接'], ['map', '地圖俯視'], [null, '數值'], ['growth', '成長曲線'], ['drop', '掉落總覽'], ['forge', '強化曲線'], ['card', '抽卡機率'], ['shape', '技能範圍']];
  const app = () => document.getElementById('app');
  function go(p, arg) { page = p; if (p === 'map' && arg) mapArea = arg; render(); }

  function render() {
    const root = app(); root.replaceChildren();
    if (!W) { root.append(welcome()); return; }
    const warns = W.issues.filter((i) => i.warn).length;
    root.append(
      h('div', { class: 'nav' },
        h('div', { class: 'brand' }, h('div', { class: 'logo' }, 'H'), 'HLO 工作台'),
        PAGES.map(([id, name]) => (id === null ? h('div', { class: 'grp' }, name) : h('button', { class: page === id ? 'on' : null, onclick: () => go(id) }, name, id === 'home' && warns ? h('span', { class: 'badge' }, warns) : null))),
        h('div', { class: 'foot' }, '只讀不改', h('br'), fsNow ? fsNow.name : '')),
      h('div', { class: 'main' },
        h('div', { class: 'top' }, h('h1', {}, PAGES.find((p) => p[0] === page)[1]), h('div', { class: 'sp' }),
          h('button', { class: 'gb', onclick: () => load(fsNow) }, '重新讀取'), h('button', { class: 'gb', onclick: () => { W = null; render(); } }, '換專案')),
        ({ home, graph, map, growth, drop, forge, card, shape })[page]()));
    if (page === 'map') mapMount();
    for (const on of root.querySelectorAll('.list button.on')) on.scrollIntoView({ block: 'nearest' });
  }

  let status = '';
  function welcome() {
    const params = new URLSearchParams(location.search);
    const box = h('div', { class: 'welcome' }, h('div', { class: 'logo', style: 'width:56px;height:56px;font-size:26px;border-radius:14px;margin:0 auto' }, 'H'),
      h('h1', {}, 'HLO 工作台'),
      h('p', {}, '一個地方看完地圖怎麼連、怪生在哪、升級要打幾隻、掉落、強化、抽卡、技能範圍。'),
      h('p', {}, '資料直接讀你電腦上的專案資料夾，不會上傳到任何地方；這一版只看不改。'),
      WB.fs.canPick ? h('button', { class: 'pb', onclick: pick }, '選專案資料夾') : h('p', { class: 'warn', style: 'margin-top:16px' }, '這個瀏覽器不能選資料夾，請改用 Chrome 或 Edge。'),
      h('p', { class: 'sm', style: 'margin-top:14px' }, '請選 Unity 專案的根目錄（裡面有 Assets 的那一層）。'),
      status ? h('p', { class: status.startsWith('!') ? 'bad' : 'mut', style: 'margin-top:14px' }, status.replace(/^!/, '')) : null);
    if (WB.fs.canPick && !status) WB.fs.recall().then((handle) => { if (handle && !W) box.insertBefore(h('button', { class: 'pb', onclick: () => resume(handle) }, '繼續用「' + handle.name + '」'), box.querySelector('.sm')); });
    if (params.get('src') && !status) setTimeout(() => load(WB.fs.httpFS(params.get('src'))), 0);
    return box;
  }
  async function pick() { try { const handle = await window.showDirectoryPicker({ mode: 'read' }); await WB.fs.remember(handle); load(WB.fs.handleFS(handle)); } catch (e) { if (e.name !== 'AbortError') { status = '!' + e.message; render(); } } }
  async function resume(handle) { try { if ((await handle.requestPermission({ mode: 'read' })) === 'granted') load(WB.fs.handleFS(handle)); } catch (e) { status = '!' + e.message; render(); } }
  async function load(fs) {
    fsNow = fs; W = null; status = '讀取中…'; render();
    try {
      const raw = await WB.data.loadRaw(fs, (s) => { status = s + '…'; const p = app().querySelector('.welcome p:last-child'); if (p) p.textContent = status; });
      W = WB.data.buildWorld(raw); status = '';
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

  // ── 地圖俯視 ──
  let mapView = null;
  function map() {
    const a = W.area(mapArea);
    const here = W.monsters.filter((m) => m.areaID === a.id), L = state.layers;
    const layer = (key, name) => h('button', { class: L[key] ? 'on' : null, onclick: () => { L[key] = !L[key]; render(); } }, name);
    const rt = W.area(a.recordTarget);
    return h('div', { class: 'page' },
      h('div', { class: 'col grow' },
        h('div', { style: 'display:flex;gap:10px;align-items:center;flex:none' },
          h('select', { onchange: (e) => { mapArea = e.target.value; mapView = null; render(); } }, W.areas.map((x) => h('option', { value: x.id, selected: x.id === a.id }, `${x.name}　${x.id}`))),
          h('div', { class: 'seg' }, layer('spawn', '生怪點'), layer('npc', 'NPC'), layer('portal', '傳送門'), layer('zone', '安全區'), layer('names', '顯示名稱')),
          h('button', { class: 'gb', onclick: () => { mapView = null; render(); } }, '看全圖')),
        h('div', { class: 'stage grow', id: 'mapStage' }, h('canvas', { id: 'mapCanvas' }), h('div', { class: 'tip', id: 'mapTip', style: 'display:none' }), h('div', { class: 'hint', id: 'mapHint' }))),
      h('div', { class: 'panel scroll', style: 'width:300px' },
        h('h2', {}, a.name + (a.isDungeon ? '　副本' : '')), h('div', { class: 'mut sm', style: 'margin:-8px 0 12px' }, a.id + (a.image ? '' : '　還沒有地圖圖片')),
        h('h2', {}, '這張地圖的怪'),
        here.length ? here.map((m) => h('label', { class: 'chk' }, h('input', { type: 'checkbox', checked: !state.hidden.has(m.id), onchange: (e) => { if (e.target.checked) state.hidden.delete(m.id); else state.hidden.add(m.id); mapDraw(); } }), h('i', { style: `background:${monColor(m.index)}` }), h('span', { style: 'flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap', title: m.id }, `${m.name}　Lv ${m.lv}`), h('span', { class: 'mut sm' }, m.points.length + ' 點'))) : h('div', { class: 'mut' }, '（沒有怪）'),
        h('h2', { style: 'margin-top:16px' }, '傳送門'),
        a.portals.length ? a.portals.map((p) => { const t = W.area(p.targetMap); return h('div', { style: 'margin-bottom:6px' }, h('div', { class: t ? null : 'bad' }, `往 ${t ? t.name : p.targetMap + '（不存在）'}　X ${fmt(Math.round(p.x))}　Z ${fmt(Math.round(p.z))}`), h('div', { class: 'mut sm' }, p.hasArrival ? `從那邊過來的落點：X ${fmt(Math.round(p.arrivalX))}　Z ${fmt(Math.round(p.arrivalZ))}` : '沒設落點（從那邊過來會出現在出生點）')); }) : h('div', { class: 'mut' }, W.scenesKnown ? '（沒有傳送門）' : '（這次沒讀到場景檔）'),
        h('h2', { style: 'margin-top:16px' }, '死亡回城'), h('div', {}, a.recordTarget ? `回到 ${rt ? rt.name : a.recordTarget + '（不存在）'}${a.recordAtPortal ? '　落在傳送門旁' : ''}` : '（沒設，回這張地圖的出生點）'),
        W.issues.some((i) => i.areaID === a.id) ? [h('h2', { style: 'margin-top:16px' }, '這張地圖查到的'), W.issues.filter((i) => i.areaID === a.id).map((i) => h('div', { class: i.warn ? 'warn' : 'mut', style: 'margin-bottom:4px' }, '・' + i.text))] : null));
  }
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
    let pan = null;
    cv.onwheel = (e) => { e.preventDefault(); const r = cv.getBoundingClientRect(), mx = e.clientX - r.left, my = e.clientY - r.top, before = toWorld(mx, my, w, hgt); mapView.ppu = Math.min(60, Math.max(0.01, mapView.ppu * (e.deltaY > 0 ? 0.87 : 1.15))); const after = toWorld(mx, my, w, hgt); mapView.cx += before[0] - after[0]; mapView.cz += before[1] - after[1]; mapDraw(); };
    cv.onpointerdown = (e) => { pan = [e.clientX, e.clientY]; cv.setPointerCapture(e.pointerId); };
    cv.onpointerup = () => { pan = null; };
    cv.onpointermove = (e) => {
      const r = cv.getBoundingClientRect(), mx = e.clientX - r.left, my = e.clientY - r.top;
      if (pan) { mapView.cx -= (e.clientX - pan[0]) / mapView.ppu; mapView.cz += (e.clientY - pan[1]) / mapView.ppu; pan = [e.clientX, e.clientY]; mapDraw(); }
      const wp = toWorld(mx, my, w, hgt), tip = document.getElementById('mapTip'), hit = mapHit(mx, my, w, hgt);
      document.getElementById('mapHint').textContent = `X ${wp[0].toFixed(1)}　Z ${wp[1].toFixed(1)}　｜　滾輪縮放・拖曳平移・北朝上`;
      if (hit && !pan) { tip.style.display = 'block'; tip.style.left = mx + 14 + 'px'; tip.style.top = my + 12 + 'px'; tip.textContent = hit; } else tip.style.display = 'none';
    };
    mapDraw();
  }
  const toScreen = (x, z, w, hgt) => [w / 2 + (x - mapView.cx) * mapView.ppu, hgt / 2 - (z - mapView.cz) * mapView.ppu];
  const toWorld = (sx, sy, w, hgt) => [mapView.cx + (sx - w / 2) / mapView.ppu, mapView.cz - (sy - hgt / 2) / mapView.ppu];
  function mapHit(mx, my, w, hgt) {
    const a = W.area(mapArea), L = state.layers; let best = 81, out = null;
    const test = (x, z, text) => { const s = toScreen(x, z, w, hgt), d = (s[0] - mx) ** 2 + (s[1] - my) ** 2; if (d < best) { best = d; out = text; } };
    if (L.portal) for (const p of a.portals) test(p.x, p.z, '傳送門　往 ' + ((W.area(p.targetMap) || {}).name || p.targetMap));
    if (L.npc) for (const n of W.npcs) if (n.areaID === a.id) test(n.x, n.z, `NPC　${n.name}　（${n.x}, ${n.y}, ${n.z}）`);
    if (L.spawn) for (const m of W.monsters) if (m.areaID === a.id && !state.hidden.has(m.id)) m.points.forEach((s, i) => test(s.x, s.z, `${m.name}　Lv ${m.lv}　第 ${i + 1} 個點　（${s.x}, ${s.y}, ${s.z}）`));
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
  }

  // ── 成長曲線 ──
  function growth() {
    const rows = C.growth(W.table('LvAndExp'), W.table('Monster'));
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
        rows.map((r) => [r.lv, r.need ? fmt(r.need) : '滿級', fmt(r.total), !r.need ? '' : r.kills.length ? r.kills.map((k) => `${W.name(k.monster)} ×${k.kills === null ? '不給經驗' : fmt(k.kills)}`).join('　　') : h('span', { class: 'dim' }, '沒有同等級的怪')]), { wrap: 3 })));
  }

  // ── 掉落總覽 ──
  function drop() {
    const drops = W.table('DropItem'), tbl = C.dropTable(drops);
    const tab = (id, name) => h('button', { class: state.dropTab === id ? 'on' : null, onclick: () => { state.dropTab = id; render(); } }, name);
    let body;
    if (state.dropTab === 'monster') {
      const cur = tbl.find((m) => m.monster === state.dropMonster) || tbl[0];
      body = [h('div', { class: 'panel col', style: 'width:260px' }, h('div', { class: 'list grow' }, tbl.map((m) => h('button', { class: cur && m.monster === cur.monster ? 'on' : null, onclick: () => { state.dropMonster = m.monster; render(); } }, W.name(m.monster))))),
        h('div', { class: 'panel scroll grow' }, cur ? [h('h2', {}, W.label(cur.monster)), h('div', { class: 'mut', style: 'margin:-6px 0 10px' }, `${(W.area(cur.area) || {}).name || cur.area}　每次擊殺平均 ${fmt(cur.coin)} 金幣，掉落 ${cur.rows.length} 種`),
          table(['掉什麼', '>機率', '>數量', '>每次擊殺平均'], [...cur.rows].sort((x, y) => y.chance - x.chance).map((r) => [W.label(r.item), pct(r.chance), r.low === r.high ? r.low : `${r.low}～${r.high}`, fmt(r.expected)]))] : h('div', { class: 'mut' }, '沒有掉落資料'))];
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
          fc.rows.map((r) => ['+' + r.lv, pct(r.success), pct(r.superior), pct(r.destroy), pct(r.destroyPerTry), pct(r.destroyPerTrySuperior)].concat(fc.stats.map((k) => '+' + fmt(r.bonus[k]))))))));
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
        h('div', { class: 'panel scroll grow' }, h('h2', {}, cur ? `升階要幾張：${W.name(cur.CardID)}` : '升階'), rn ? [table(['目前階級', '>升下一階要幾張'], rn.steps.map(([r, n]) => [r, n === 0 ? '滿階' : n])), h('div', { class: 'mut', style: 'margin-top:8px' }, `升到滿階總共要 ${fmt(rn.total)} 張`)] : h('div', { class: 'mut' }, '沒有升階資料'))),
      h('div', { class: 'panel scroll grow' }, h('h2', {}, `卡池 ${odds.length} 張（點一張看升階需求）`), table(['卡片', '>等級', '>權重', '>每一抽機率'], [...odds].sort((a, b) => b.chance - a.chance).map((o) => [W.label(o.card), o.lv, fmt(o.weight), pct(o.chance)]), { onPick: (i) => { state.cardId = [...odds].sort((a, b) => b.chance - a.chance)[i].card; render(); } })));
  }

  // ── 技能範圍 ──
  function shapeSvg(s) {
    const size = 360, c = size / 2, svg = svgEl('svg', { viewBox: `0 0 ${size} ${size}`, width: '100%', style: 'max-width:420px;margin:0 auto' });
    const reach = Math.max(1, s.kind === 'circle_self' ? s.radius : s.kind === 'circle_target' ? s.castRange + s.radius : s.kind === 'box' ? Math.max(s.length, s.width / 2) : s.kind === 'cone' ? s.radius : s.castRange);
    const k = (size / 2 - 26) / reach, fill = 'rgba(124,140,248,.22)', stroke = '#7c8cf8';
    svg.append(svgEl('line', { x1: c, y1: 8, x2: c, y2: size - 8, stroke: '#2a2c35' }), svgEl('line', { x1: 8, y1: c, x2: size - 8, y2: c, stroke: '#2a2c35' }));
    if (s.kind === 'circle_self' && s.radius > 0) svg.append(svgEl('circle', { cx: c, cy: c, r: s.radius * k, fill, stroke }));
    if (s.kind === 'circle_target') svg.append(svgEl('circle', { cx: c, cy: c, r: s.castRange * k, fill: 'none', stroke: '#8a8e99', 'stroke-dasharray': '5 5' }), svgEl('circle', { cx: c, cy: c - s.castRange * k, r: s.radius * k, fill, stroke }));
    if (s.kind === 'box' && s.length > 0 && s.width > 0) svg.append(svgEl('rect', { x: c - s.width * k / 2, y: c - s.length * k, width: s.width * k, height: s.length * k, fill, stroke }));
    if (s.kind === 'cone' && s.radius > 0 && s.angle > 0) {
      const half = Math.min(s.angle, 359.9) / 2 * Math.PI / 180, r = s.radius * k;
      svg.append(svgEl('path', { d: `M${c},${c} L${c - Math.sin(half) * r},${c - Math.cos(half) * r} A${r},${r} 0 ${s.angle > 180 ? 1 : 0} 1 ${c + Math.sin(half) * r},${c - Math.cos(half) * r} Z`, fill, stroke }));
    }
    if (s.kind === 'single') svg.append(svgEl('line', { x1: c, y1: c, x2: c, y2: c - s.castRange * k, stroke: '#8a8e99', 'stroke-dasharray': '5 5' }), svgEl('circle', { cx: c, cy: c - s.castRange * k, r: 6, fill: stroke }));
    svg.append(svgEl('circle', { cx: c, cy: c, r: 5, fill: '#fff' }), svgEl('text', { x: c + 9, y: c + 16, fill: '#8a8e99', 'font-size': 11 }, '自己（面朝上）'));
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
  if (typeof document !== 'undefined') { window.addEventListener('resize', () => { if (W && page === 'map') { render(); } }); document.addEventListener('DOMContentLoaded', render); }
})(typeof module !== 'undefined' ? (global.WB = global.WB || {}) : (window.WB = window.WB || {}));
