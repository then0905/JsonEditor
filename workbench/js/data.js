// HLO 工作台：把專案資料夾裡的 JSON、場景檔、地圖圖片表讀成一份「世界」資料，並找出問題。只讀不寫。
// 檔案怎麼讀由 fs 決定（瀏覽器選的資料夾、或網址），這裡只認相對於 Unity 專案根目錄的路徑。
(function (WB) {
  'use strict';
  const PATHS = {
    json: 'Assets/AddressablesAssets/Json',
    scenes: 'Assets/Scenes',
    mapTable: 'Assets/Resources/Maps/MapImageTable.asset',
    mapImages: 'Assets/Art/Maps',
    portalScriptMeta: 'Assets/script/Common/TeleportCommon.cs.meta',
    model: 'Assets/script/CommonToolScript/GameDataModel.cs',
    formulaDoc: 'docs/遊戲公式總表.md',
    formulaCalc: 'docs/公式試算.html',
  };
  const TABLES = ['Area', 'Monster', 'NpcData', 'LvAndExp', 'DropItem', 'Item', 'Armor', 'Weapon', 'CardDraw', 'CardBonus', 'SkillData', 'GameSetting', 'Quest'];
  // 每張表：ID 欄、名稱欄（名稱欄的值是文字表的 key）
  const ID_NAME = { Monster: ['MonsterCodeID', 'Name'], Item: ['CodeID', 'Name'], Armor: ['CodeID', 'Name'], Weapon: ['CodeID', 'Name'], SkillData: ['SkillID', 'Name'], NpcData: ['NpcID', 'NpcName'], Area: ['AreaID', 'AreaName'] };
  const CATALOG = [['道具', 'Item'], ['武器', 'Weapon'], ['防具', 'Armor']];
  const CARD_TEXT_PREFIX = 'TM_';
  const num = (v, d) => WB.calc.num(v, d);
  const oneLine = (s) => String(s ?? '').split(/\s+/).filter(Boolean).join(' ');   // 名稱裡的換行（稱號＋名字）收成一行

  function parseJson(text) { return JSON.parse(text.charCodeAt(0) === 0xFEFF ? text.slice(1) : text); }

  /** 地圖圖片表（.asset 的文字）→ [{areaID, guid, min:[x,z], max:[x,z]}] */
  function parseMapTable(text) {
    const out = [], re = /- AreaID: (\S+)\r?\n\s*Image: \{fileID: \d+, guid: ([0-9a-f]+)[^}]*\}\r?\n\s*Min: \{x: ([^,]+), y: ([^}]+)\}\r?\n\s*Max: \{x: ([^,]+), y: ([^}]+)\}/g;
    let m;
    while ((m = re.exec(text || '')) !== null) out.push({ areaID: m[1], guid: m[2], min: [parseFloat(m[3]), parseFloat(m[4])], max: [parseFloat(m[5]), parseFloat(m[6])] });
    return out;
  }

  /**
   * raw = { tables:{名:陣列}, texts:{TextID:文字}, scenes:{地圖名:場景文字}, portalGuid, mapTable:[…], missing:[表名], broken:{表名:訊息} }
   * → 世界資料（地圖、怪、NPC、問題）
   */
  function buildWorld(raw) {
    const T = (n) => raw.tables[n] || [];      // 每一筆的順序＝它在檔案裡的第幾筆（改檔時靠這個找位置）
    const word = (id) => (id != null && raw.texts[id] !== undefined ? raw.texts[id] : String(id ?? ''));
    const names = new Map();
    for (const [tb, [idCol, nameCol]] of Object.entries(ID_NAME))
      for (const r of T(tb)) { const t = raw.texts[r[nameCol]]; if (t && !names.has(String(r[idCol]))) names.set(String(r[idCol]), t); }
    for (const r of T('CardDraw').concat(T('CardBonus'))) { const t = raw.texts[CARD_TEXT_PREFIX + r.CardID]; if (t && !names.has(String(r.CardID))) names.set(String(r.CardID), t); }
    const name = (id) => names.get(String(id)) || String(id);

    const areas = T('Area').map((a, i) => ({
      index: i, id: a.AreaID, name: word(a.AreaName), isDungeon: a.IsDungeon === true, useRecord: a.UseRecord === true, recordAtPortal: a.RecordAtPortal === true,
      dailyLimit: Math.trunc(num(a.DailyEntryLimit)), recordTarget: a.RecordMapTarget || '',
      hasRecordPos: 'RecordPosX' in a && 'RecordPosZ' in a, recordPos: [num(a.RecordPosX), num(a.RecordPosY), num(a.RecordPosZ)],
      safeZones: (a.SafeZoneList || []).map((z) => ({ x: num(z.CenterX), z: num(z.CenterZ), radius: num(z.Radius) })),
      portals: [], hasScene: false, inData: true, image: null,
    }));
    const area = (id) => areas.find((a) => a.id === id) || null;

    for (const [sceneName, text] of Object.entries(raw.scenes || {})) {
      const portals = raw.portalGuid ? WB.sceneYaml.findPortals(text, raw.portalGuid) : [];
      let a = area(sceneName);
      if (!a) {
        if (portals.length === 0) continue;                    // 登入、選角這類不是地圖的場景
        a = { index: -1, id: sceneName, name: sceneName, isDungeon: false, useRecord: false, recordAtPortal: false, dailyLimit: 0, recordTarget: '', hasRecordPos: false, recordPos: [0, 0, 0], safeZones: [], portals: [], hasScene: true, inData: false, image: null };
        areas.push(a);
      }
      a.hasScene = true; a.portals = portals;
    }
    for (const e of raw.mapTable || []) { const a = area(e.areaID); if (a) a.image = e; }

    const monsters = T('Monster').map((m, i) => ({
      index: i, id: m.MonsterCodeID, name: word(m.Name), areaID: m.AreaID, lv: Math.trunc(num(m.Lv)), spawnAmount: Math.trunc(num(m.SpawnAmount)), rebirthCD: num(m.RebirthCD),
      points: (m.MonsterSpawnPosList || []).map((p) => ({ x: num(p.SpawnPosX), y: num(p.SpawnPosY), z: num(p.SpawnPosZ) })),
    }));
    const npcs = T('NpcData').map((n, i) => ({ index: i, id: n.NpcID, name: word(n.NpcName), areaID: n.AreaID, x: num(n.NpcPosX), y: num(n.NpcPosY), z: num(n.NpcPosZ) }));

    // ── 問題 ──
    const issues = [];
    const push = (areaID, text, warn) => issues.push({ areaID, text, warn });
    const incoming = new Set();
    for (const a of areas) for (const p of a.portals) incoming.add(p.targetMap);
    const scenesKnown = raw.scenes !== null && raw.scenes !== undefined;
    for (const a of areas) {
      if (!a.inData) push(a.id, '場景裡有傳送門，但 Area.json 沒有這張地圖', true);
      if (scenesKnown && !a.hasScene) push(a.id, '找不到同名的場景檔', true);
      for (const p of a.portals) {
        const t = area(p.targetMap);
        if (!t) { push(a.id, `傳送門通往「${p.targetMap}」，但沒有這張地圖`, true); continue; }
        if (!t.portals.some((q) => q.targetMap === a.id)) push(a.id, `單向門：去得了「${t.name}」，那邊沒有門回來`, true);
      }
      if (scenesKnown && !incoming.has(a.id)) push(a.id, '沒有任何傳送門通到這裡', true);
      if (a.recordTarget && !area(a.recordTarget)) push(a.id, `回城地圖「${a.recordTarget}」不存在`, true);
      const here = monsters.filter((m) => m.areaID === a.id);
      const noPoint = here.filter((m) => m.points.length === 0).length;
      if (noPoint > 0) push(a.id, `${noPoint} 種怪一個生怪點都沒有（進地圖不會出現）`, true);
      let outside = 0, inSafe = 0;
      for (const m of here) for (const s of m.points) {
        if (a.image && (s.x < a.image.min[0] || s.x > a.image.max[0] || s.z < a.image.min[1] || s.z > a.image.max[1])) outside++;
        if (a.safeZones.some((z) => (s.x - z.x) ** 2 + (s.z - z.z) ** 2 < z.radius ** 2)) inSafe++;
      }
      if (outside > 0) push(a.id, `${outside} 個生怪點在地圖圖片範圍外`, true);
      if (inSafe > 0) push(a.id, `${inSafe} 個生怪點在安全區裡`, true);
      if (a.hasScene && !a.image) push(a.id, '還沒有地圖圖片（俯視圖只畫點）', false);
    }
    for (const m of monsters) if (!area(m.areaID)) push(m.areaID, `怪物「${m.name}」的地圖「${m.areaID}」不存在`, true);
    for (const n of npcs) if (!area(n.areaID)) push(n.areaID, `NPC「${n.name}」的地圖「${n.areaID}」不存在`, true);

    // 資料面的問題（不屬於哪張地圖）
    const catalog = {}; for (const [cat, tb] of CATALOG) catalog[cat] = T(tb).map((r) => String(r.CodeID ?? ''));
    const known = [].concat(...Object.values(catalog));
    for (const [mon, item] of WB.calc.unknownDrops(T('DropItem'), known)) push(null, `「${name(mon)}」的掉落「${item}」對不到任何道具、武器、防具（遊戲會跳過）`, true);
    const emptyShape = T('SkillData').filter((s) => WB.calc.skillShape(s).problems.length > 0);
    if (emptyShape.length > 0) push(null, `${emptyShape.length} 招技能的範圍是 0：${emptyShape.slice(0, 6).map((s) => s.SkillID).join('、')}${emptyShape.length > 6 ? '…' : ''}`, true);
    const lvWith = new Set(monsters.map((m) => m.lv)), maxMonLv = monsters.reduce((a, m) => Math.max(a, m.lv), 0);
    const gaps = WB.calc.growth(T('LvAndExp'), []).filter((r) => r.need && r.lv <= maxMonLv && !lvWith.has(r.lv)).map((r) => r.lv);
    if (gaps.length > 0) push(null, `${gaps.join('、')} 級沒有同等級的怪`, false);
    for (const n of raw.missing || []) push(null, `找不到 ${n}.json`, true);
    for (const [n, msg] of Object.entries(raw.broken || {})) push(null, `${n}.json 讀不進來：${msg}`, true);

    return { areas, monsters, npcs, issues, area, name, word, table: T, catalog, known, scenesKnown,
      label: (id) => (name(id) !== String(id) ? `${name(id)}（${id}）` : String(id)),
      setting: (key) => { const r = T('GameSetting').find((x) => String(x.GameSettingID) === key); const v = r ? Number(r.GameSettingValue) : NaN; return Number.isFinite(v) ? v : null; } };
  }

  /** 從 fs（見 fs.js）把需要的檔案都讀進來 → raw */
  async function loadRaw(fs, onStep) {
    const step = onStep || (() => {});
    const raw = { tables: {}, texts: {}, scenes: null, portalGuid: null, mapTable: [], missing: [], broken: {}, source: {} };
    const jsonFiles = await fs.list(PATHS.json);
    if (jsonFiles === null) throw new Error(`這個資料夾裡找不到 ${PATHS.json}。請選 Unity 專案的根目錄（裡面有 Assets 的那一層）。`);
    for (const t of TABLES) {
      step('讀 ' + t + '.json');
      const text = await fs.readText(`${PATHS.json}/${t}.json`);
      if (text === null) { raw.missing.push(t); continue; }
      if (WB.edit && WB.edit.FILES.includes(t)) raw.source[t] = text;      // 可以改的檔留著原文（存檔時只動被改到的字）
      try { const rows = parseJson(text); if (!Array.isArray(rows)) throw new Error('最外層不是陣列'); raw.tables[t] = rows; }
      catch (e) { raw.broken[t] = e.message; }
    }
    for (const f of jsonFiles.filter((n) => /Text\.json$/.test(n))) {
      const text = await fs.readText(`${PATHS.json}/${f}`);
      if (text === null) continue;
      try { for (const r of parseJson(text)) if (r && r.TextID !== undefined && r.TextContent !== undefined) raw.texts[String(r.TextID)] = oneLine(r.TextContent); }
      catch (e) { /* 文字表壞了只是顯示 ID，不擋其他功能 */ }
    }
    step('讀欄位型別'); raw.model = parseModel(await fs.readText(PATHS.model));
    step('讀公式文件'); raw.docs = { formula: await fs.readText(PATHS.formulaDoc), calc: await fs.readText(PATHS.formulaCalc) };
    const meta = await fs.readText(PATHS.portalScriptMeta);
    const g = meta && /guid: ([0-9a-f]+)/.exec(meta);
    raw.portalGuid = g ? g[1] : null;
    const sceneFiles = await fs.list(PATHS.scenes);
    if (sceneFiles !== null && raw.portalGuid) {
      raw.scenes = {};
      for (const f of sceneFiles.filter((n) => /\.unity$/.test(n))) {
        step('掃場景 ' + f);
        const text = await fs.readText(`${PATHS.scenes}/${f}`);
        if (text !== null) raw.scenes[f.replace(/\.unity$/, '')] = text;
      }
    }
    raw.mapTable = parseMapTable(await fs.readText(PATHS.mapTable));
    if (raw.mapTable.length > 0) {
      const imgs = (await fs.list(PATHS.mapImages)) || [];
      for (const f of imgs.filter((n) => /\.(png|jpg)\.meta$/i.test(n))) {
        const m = await fs.readText(`${PATHS.mapImages}/${f}`);
        const mg = m && /guid: ([0-9a-f]+)/.exec(m);
        const entry = mg && raw.mapTable.find((e) => e.guid === mg[1]);
        if (entry) { step('讀地圖圖片 ' + f.replace(/\.meta$/, '')); entry.url = await fs.readUrl(`${PATHS.mapImages}/${f.replace(/\.meta$/, '')}`); }
      }
    }
    return raw;
  }

  /**
   * 遊戲程式的資料類別（.cs 文字）→ { 類別名: { 欄位: 'int'|'float' } }，父類別的欄位也算進來。
   * 改數值時靠這個知道哪些欄位是整數：整數欄寫了小數，遊戲讀檔會失敗。
   */
  function parseModel(text) {
    const own = {}, parent = {};
    let cur = null;
    for (const line of String(text || '').split(/\r?\n/)) {
      const c = /^\s*public\s+(?:partial\s+)?class\s+(\w+)(?:\s*:\s*([\w<>,\s]+))?/.exec(line);
      if (c) { cur = c[1]; own[cur] = own[cur] || {}; const base = c[2] ? c[2].split(',')[0].trim() : ''; if (base && !/^I[A-Z]/.test(base)) parent[cur] = base; continue; }
      const f = cur && /^\s*public\s+(int|long|short|byte|float|double|decimal)\s+(\w+)\s*(?:\{|;|=)/.exec(line);
      if (f) own[cur][f[2]] = /^(float|double|decimal)$/.test(f[1]) ? 'float' : 'int';
    }
    const out = {};
    const resolve = (name, depth) => (!own[name] || depth > 16 ? {} : Object.assign({}, resolve(parent[name], depth + 1), own[name]));
    for (const name of Object.keys(own)) out[name] = resolve(name, 0);
    return out;
  }

  /** 改過之後：用新的檔案文字重組世界（其他沒動的表沿用） */
  function rebuild(raw, texts) {
    for (const [t, text] of Object.entries(texts)) raw.tables[t] = parseJson(text);
    return buildWorld(raw);
  }

  WB.data = { PATHS, TABLES, parseJson, parseMapTable, parseModel, buildWorld, loadRaw, rebuild };
})(typeof module !== 'undefined' ? (global.WB = global.WB || {}) : (window.WB = window.WB || {}));
