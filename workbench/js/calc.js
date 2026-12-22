// HLO 工作台：純計算（不碰畫面、不碰檔案）。規則跟 JsonEditor 的 plugins/hlo_charts/charts_calc.py 一致，
// 出處都在 3D 專案 Assets/script（升級 PlayerProgression、掉落 CommonFunction／DropItemHandle、
// 強化 EquipmentForgeRules、抽卡 CardManager、技能範圍 SkillWorld）。查不到規則的數字一律不推算。
(function (WB) {
  'use strict';
  const FORGE_NOT_STAT = new Set(['CodeID', 'ForgeLv', 'SuccessProbability', 'SuperiorSuccessProbability', 'DestroyedProbability', 'Redeem']);

  function num(v, d = 0) {
    if (v === null || v === undefined || v === '' || typeof v === 'boolean') return d;
    const f = Number(String(v).trim());
    return Number.isFinite(f) ? f : d;
  }
  const r6 = (x) => Math.round(x * 1e6) / 1e6;
  const clampPct = (p) => Math.min(100, Math.max(0, p));

  // 成長：第 N 級的 EXP＝N 升 N+1 要的經驗；0 或沒填＝滿級
  function growth(lvExp, monsters) {
    const byLv = new Map();
    for (const m of monsters || []) {
      const lv = Math.trunc(num(m.Lv));
      if (!byLv.has(lv)) byLv.set(lv, []);
      byLv.get(lv).push(m);
    }
    const out = []; let total = 0;
    for (const row of [...(lvExp || [])].sort((a, b) => num(a.Lv) - num(b.Lv))) {
      const lv = Math.trunc(num(row.Lv)), need = Math.trunc(num(row.EXP));
      const kills = [];
      if (need > 0) for (const m of byLv.get(lv) || []) {
        const exp = Math.trunc(num(m.EXP));
        kills.push({ monster: String(m.MonsterCodeID ?? ''), exp, kills: exp > 0 ? Math.ceil(need / exp) : null });
      }
      out.push({ lv, need: need > 0 ? need : null, total, kills });
      total += Math.max(need, 0);
    }
    return out;
  }

  // 掉落：每列各擲一次（百分比），數量最少～最多含上限
  function dropRow(d) {
    const chance = clampPct(num(d.Probability));
    const low = Math.trunc(num(d.DropCountMin)), high = Math.trunc(num(d.DropCountMax));
    return { item: String(d.DropItemID ?? ''), chance, low, high, expected: r6(chance / 100 * (low + high) / 2) };
  }
  function dropTable(drops) {
    return (drops || []).map((m) => ({
      monster: String(m.MonsterCodeID ?? ''), area: String(m.AreaID ?? ''),
      coin: r6((num(m.MinCoin) + num(m.MaxCoin)) / 2), rows: (m.DropItemList || []).map(dropRow),
    }));
  }
  function dropSources(drops) {
    const out = new Map();
    for (const m of dropTable(drops)) for (const r of m.rows) {
      if (!out.has(r.item)) out.set(r.item, []);
      out.get(r.item).push({ monster: m.monster, chance: r.chance, low: r.low, high: r.high, expected: r.expected });
    }
    for (const v of out.values()) v.sort((a, b) => b.expected - a.expected);
    return out;
  }
  function neverDropped(drops, catalog) {
    const got = new Set();
    for (const m of dropTable(drops)) for (const r of m.rows) if (r.expected > 0) got.add(r.item);
    const out = {};
    for (const [cat, ids] of Object.entries(catalog)) out[cat] = ids.filter((i) => !got.has(i));
    return out;
  }
  function unknownDrops(drops, knownIds) {
    const known = new Set(knownIds), out = [];
    for (const m of dropTable(drops)) for (const r of m.rows) if (!known.has(r.item)) out.push([m.monster, r.item]);
    return out;
  }

  // 強化：看「要升到的那一級」；先擲成功，失敗才擲損毀
  function forgeCurve(equip) {
    const raw = [...(equip.ForgeConfigList || [])].sort((a, b) => num(a.ForgeLv) - num(b.ForgeLv));
    const stats = [];
    for (const r of raw) for (const [k, v] of Object.entries(r)) if (!FORGE_NOT_STAT.has(k) && !stats.includes(k) && num(v) !== 0) stats.push(k);
    const order = raw.length ? Object.keys(raw[0]).filter((k) => stats.includes(k)).concat(stats.filter((k) => !(k in raw[0]))) : stats;
    const fail = (p) => (100 - clampPct(p)) / 100;
    const rows = raw.map((r) => {
      const s = num(r.SuccessProbability), sup = num(r.SuperiorSuccessProbability), d = num(r.DestroyedProbability);
      const bonus = {}; for (const k of order) bonus[k] = num(r[k]);
      return { lv: Math.trunc(num(r.ForgeLv)), success: s, superior: sup, destroy: d, destroyPerTry: r6(fail(s) * d), destroyPerTrySuperior: r6(fail(sup) * d), bonus };
    });
    const base = {}; for (const k of order) if (k in equip) base[k] = num(equip[k]);
    return { rows, stats: order, base };
  }

  // 抽卡：整個卡池照權重比例；負的當 0；總和 ≤ 0 平均抽。保底不在這裡算
  function cardOdds(draw) {
    const list = draw || [], ws = list.map((c) => Math.max(0, num(c.Weight)));
    const total = ws.reduce((a, b) => a + b, 0);
    return list.map((c, i) => ({
      card: String(c.CardID ?? ''), lv: Math.trunc(num(c.LV)), weight: num(c.Weight),
      chance: r6(total > 0 ? ws[i] / total * 100 : 100 / ws.length),
    }));
  }
  function levelOdds(draw) {
    const m = new Map();
    for (const c of cardOdds(draw)) m.set(c.lv, r6((m.get(c.lv) || 0) + c.chance));
    return [...m.entries()].sort((a, b) => a[0] - b[0]);
  }
  function rankNeeds(bonus) {
    const steps = (bonus.JobRankDataList || []).map((r) => [Math.trunc(num(r.RankLv)), Math.trunc(num(r.NeedCount))]).sort((a, b) => a[0] - b[0] || a[1] - b[1]);
    return { steps, total: steps.reduce((a, s) => a + s[1], 0), maxRank: steps.reduce((a, s) => Math.max(a, s[0]), 0) };
  }

  // 技能範圍：SkillAreaBuilder.Build（不含強化加成）
  function skillShape(skill) {
    const typ = String(skill.Type ?? '').trim();
    const dist = num(skill.Distance), width = num(skill.Width), height = num(skill.Height), circle = num(skill.CircleDistance);
    const zero = (...checks) => checks.filter(([, v]) => v <= 0).map(([n]) => n + '是 0，範圍是空的');
    const S = (kind, o = {}) => Object.assign({ kind, radius: 0, length: 0, width: 0, angle: 0, castRange: 0, problems: [] }, o);
    if (typ === 'Circle') return circle <= 0 ? S('circle_self', { radius: dist, problems: zero(['半徑', dist]) }) : S('circle_target', { radius: circle, castRange: dist });
    if (typ === 'Arrow') return S('box', { length: height, width, problems: zero(['長', height], ['寬', width]).slice(0, 1) });
    if (typ === 'Cone') return S('cone', { radius: dist, angle: width, problems: zero(['半徑', dist], ['角度', width]).slice(0, 1) });
    if (typ === 'Target') return circle > 0 ? S('circle_target', { radius: circle, castRange: dist }) : S('single', { castRange: dist });
    if (typ === 'Buff' && circle > 0) return S('circle_self', { radius: circle });
    return S('none');
  }

  WB.calc = { num, growth, dropTable, dropSources, neverDropped, unknownDrops, forgeCurve, cardOdds, levelOdds, rankNeeds, skillShape };
})(typeof module !== 'undefined' ? (global.WB = global.WB || {}) : (window.WB = window.WB || {}));
