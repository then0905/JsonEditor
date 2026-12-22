// 用真實專案資料檢查計算、傳送門掃描、問題清單。用法：node workbench/tests/run.js [Unity 專案根目錄]
const fs = require('fs'), path = require('path');
require('../js/calc.js'); require('../js/sceneyaml.js'); require('../js/data.js'); require('../js/jsontext.js'); require('../js/edit.js');
const WB = global.WB, ROOT = process.argv[2] || 'D:/HLO/HolyLand/engine/HLO';
let pass = 0, fail = 0;
function eq(got, want, name) { const a = JSON.stringify(got), b = JSON.stringify(want); if (a === b) pass++; else { fail++; console.log(`FAIL ${name}: got ${a} want ${b}`); } }
const nodeFs = {
  list: async (d) => { try { return fs.readdirSync(path.join(ROOT, d)); } catch (e) { return null; } },
  readText: async (p) => { try { return fs.readFileSync(path.join(ROOT, p), 'utf8'); } catch (e) { return null; } },
  readUrl: async (p) => (fs.existsSync(path.join(ROOT, p)) ? 'file:' + p : null),
};
(async () => {
  const c = WB.calc;
  // ── 純計算（手算得出來的小例子）──
  eq(c.num('1.5'), 1.5, 'num str'); eq(c.num(''), 0, 'num empty'); eq(c.num('x', 7), 7, 'num bad'); eq(c.num(true), 0, 'num bool');
  const g = c.growth([{ Lv: 2, EXP: 100 }, { Lv: 1, EXP: 50 }, { Lv: 3, EXP: 0 }], [{ MonsterCodeID: 'a', Lv: 1, EXP: 7 }, { MonsterCodeID: 'b', Lv: 1, EXP: 0 }]);
  eq(g.map((r) => [r.lv, r.need, r.total]), [[1, 50, 0], [2, 100, 50], [3, null, 150]], 'growth rows');
  eq(g[0].kills, [{ monster: 'a', exp: 7, kills: 8 }, { monster: 'b', exp: 0, kills: null }], 'growth kills ceil(50/7)=8');
  const dt = c.dropTable([{ MonsterCodeID: 'm', AreaID: 'x', MinCoin: 2, MaxCoin: 5, DropItemList: [{ DropItemID: 'i', Probability: 50, DropCountMin: 1, DropCountMax: 3 }, { DropItemID: 'j', Probability: 150, DropCountMin: 1, DropCountMax: 1 }] }]);
  eq(dt[0].coin, 3.5, 'coin avg'); eq(dt[0].rows[0].expected, 1, 'expected 0.5*2'); eq(dt[0].rows[1].chance, 100, 'clamp 100');
  eq(c.neverDropped([{ DropItemList: [{ DropItemID: 'i', Probability: 10, DropCountMin: 1, DropCountMax: 1 }, { DropItemID: 'k', Probability: 0, DropCountMin: 1, DropCountMax: 1 }] }], { 道具: ['i', 'k', 'z'] }), { 道具: ['k', 'z'] }, 'never dropped');
  const fc = c.forgeCurve({ DEF: 3, ForgeConfigList: [{ ForgeLv: 2, SuccessProbability: 40, SuperiorSuccessProbability: 43, DestroyedProbability: 80, DEF: 2, STR: 0 }, { ForgeLv: 1, SuccessProbability: 90, SuperiorSuccessProbability: 100, DestroyedProbability: 10, DEF: 1, STR: 0 }] });
  eq(fc.rows.map((r) => [r.lv, r.destroyPerTry, r.destroyPerTrySuperior]), [[1, 1, 0], [2, 48, 45.6]], 'forge destroy per try'); eq(fc.stats, ['DEF'], 'forge stats'); eq(fc.base, { DEF: 3 }, 'forge base');
  eq(c.cardOdds([{ CardID: 'a', LV: 1, Weight: 3 }, { CardID: 'b', LV: 2, Weight: 1 }, { CardID: 'c', LV: 2, Weight: -5 }]).map((x) => x.chance), [75, 25, 0], 'card odds');
  eq(c.cardOdds([{ CardID: 'a', Weight: 0 }, { CardID: 'b', Weight: 0 }]).map((x) => x.chance), [50, 50], 'card odds all zero');
  eq(c.levelOdds([{ CardID: 'a', LV: 1, Weight: 3 }, { CardID: 'b', LV: 2, Weight: 1 }]), [[1, 75], [2, 25]], 'level odds');
  eq(c.rankNeeds({ JobRankDataList: [{ RankLv: 1, NeedCount: 2 }, { RankLv: 0, NeedCount: 1 }, { RankLv: 2, NeedCount: 0 }] }), { steps: [[0, 1], [1, 2], [2, 0]], total: 3, maxRank: 2 }, 'rank needs');
  eq(c.skillShape({ Type: 'Circle', Distance: 5 }).kind, 'circle_self', 'shape circle self'); eq(c.skillShape({ Type: 'Circle', Distance: 0 }).problems.length, 1, 'shape zero radius');
  eq([c.skillShape({ Type: 'Arrow', Width: 2, Height: 9 }).length, c.skillShape({ Type: 'Cone', Distance: 6, Width: 90 }).angle], [9, 90], 'shape box/cone');
  eq(c.skillShape({ Type: 'Target', Distance: 8, CircleDistance: 3 }).kind, 'circle_target', 'shape target circle'); eq(c.skillShape({ Type: 'Buff' }).kind, 'none', 'shape none');
  eq(WB.data.parseMapTable('  Maps:\n  - AreaID: V\n    Image: {fileID: 2800000, guid: ab12, type: 3}\n    Min: {x: -1, y: -2.5}\n    Max: {x: 3, y: 4}\n'), [{ areaID: 'V', guid: 'ab12', min: [-1, -2.5], max: [3, 4] }], 'map table');

  // ── 場景文字（自己寫的小場景：直接掛的門、有落點、父物件位移＋轉 90 度＋放大 2 倍；預製物實例的門）──
  const GUID = 'abc123';
  const scene = [
    '%YAML 1.1', '--- !u!1 &10', 'GameObject:', '  m_Name: Root',
    '--- !u!4 &11', 'Transform:', '  m_GameObject: {fileID: 10}', '  m_LocalRotation: {x: 0, y: 0.7071068, z: 0, w: 0.7071068}', '  m_LocalPosition: {x: 100, y: 0, z: 50}', '  m_LocalScale: {x: 2, y: 2, z: 2}', '  m_Father: {fileID: 0}',
    '--- !u!1 &20', 'GameObject:', '  m_Name: Gate',
    '--- !u!4 &21', 'Transform:', '  m_GameObject: {fileID: 20}', '  m_LocalRotation: {x: 0, y: 0, z: 0, w: 1}', '  m_LocalPosition: {x: 0, y: 1, z: 10}', '  m_LocalScale: {x: 1, y: 1, z: 1}', '  m_Father: {fileID: 11}',
    '--- !u!114 &22', 'MonoBehaviour:', '  m_GameObject: {fileID: 20}', '  m_Script: {fileID: 11500000, guid: abc123, type: 3}', '  teleportMapName: MapB', '  arrival: {fileID: 31}',
    '--- !u!4 &31', 'Transform:', '  m_GameObject: {fileID: 0}', '  m_LocalRotation: {x: 0, y: 0, z: 0, w: 1}', '  m_LocalPosition: {x: 5, y: 0, z: -3}', '  m_LocalScale: {x: 1, y: 1, z: 1}', '  m_Father: {fileID: 0}',
    '--- !u!114 &40', 'MonoBehaviour:', '  m_GameObject: {fileID: 20}', '  m_Script: {fileID: 11500000, guid: other, type: 3}', '  teleportMapName: NotAPortal',
    '--- !u!1001 &50', 'PrefabInstance:', '  m_Modification:', '    m_TransformParent: {fileID: 0}', '    m_Modifications:',
    '    - target: {fileID: 1, guid: p, type: 3}', '      propertyPath: m_Name', '      value: PrefabGate', '      objectReference: {fileID: 0}',
    '    - target: {fileID: 2, guid: p, type: 3}', '      propertyPath: m_LocalPosition.x', '      value: -7.5', '      objectReference: {fileID: 0}',
    '    - target: {fileID: 2, guid: p, type: 3}', '      propertyPath: m_LocalPosition.z', '      value: 3', '      objectReference: {fileID: 0}',
    '    - target: {fileID: 3, guid: p, type: 3}', '      propertyPath: teleportMapName', '      value: MapC', '      objectReference: {fileID: 0}', ''].join('\r\n');
  const ps = WB.sceneYaml.findPortals(scene, GUID).map((p) => [p.targetMap, p.objectName, Math.round(p.x * 100) / 100, Math.round(p.y * 100) / 100, Math.round(p.z * 100) / 100, p.fromPrefab, p.hasArrival ? [p.arrivalX, p.arrivalZ] : null]);
  // 手算：父物件 (100,0,50)、繞 Y 轉 90 度、放大 2 倍 → 區域 (0,1,10) 變 (20,2,0) → 世界 (120,2,50)
  eq(ps, [['MapB', 'Gate', 120, 2, 50, false, [5, -3]], ['MapC', 'PrefabGate', -7.5, 0, 3, true, null]], 'portals from scene text');
  // 預製物實例的門只認「teleportMapName」這個覆寫欄位（跟 Unity 視窗同一套），所以換別的腳本編號時只剩它
  eq(WB.sceneYaml.findPortals(scene, 'nobody').map((p) => p.targetMap), ['MapC'], 'other guid: only the prefab override');

  // ── 問題清單（自己寫的小世界）──
  const mini = WB.data.buildWorld({ texts: { n1: '一村' }, portalGuid: GUID, missing: ['Quest'], broken: {}, mapTable: [{ areaID: 'A', guid: 'g', min: [0, 0], max: [10, 10] }],
    scenes: { A: scene.replace('MapB', 'B').replace('MapC', 'Nowhere'), B: '' },
    tables: { Area: [{ AreaID: 'A', AreaName: 'n1', RecordMapTarget: 'Gone', SafeZoneList: [{ CenterX: 5, CenterZ: 5, Radius: 2 }] }, { AreaID: 'B', AreaName: 'B' }, { AreaID: 'C', AreaName: 'C' }],
      Monster: [{ MonsterCodeID: 'm1', Name: 'x', AreaID: 'A', Lv: 1, MonsterSpawnPosList: [{ SpawnPosX: 5, SpawnPosY: 0, SpawnPosZ: 5 }, { SpawnPosX: 50, SpawnPosY: 0, SpawnPosZ: 5 }] }, { MonsterCodeID: 'm2', Name: 'y', AreaID: 'A', Lv: 3 }, { MonsterCodeID: 'm3', Name: 'z', AreaID: 'Zed', Lv: 1 }],
      LvAndExp: [{ Lv: 1, EXP: 10 }, { Lv: 2, EXP: 20 }, { Lv: 3, EXP: 0 }], DropItem: [{ MonsterCodeID: 'm1', DropItemList: [{ DropItemID: 'ghost', Probability: 5, DropCountMin: 1, DropCountMax: 1 }] }],
      SkillData: [{ SkillID: 's1', Type: 'Circle', Distance: 0 }] } });
  eq(mini.issues.map((i) => (i.areaID || '-') + ':' + i.text).sort(), [
    '-:1 招技能的範圍是 0：s1', '-:2 級沒有同等級的怪', '-:「m1」的掉落「ghost」對不到任何道具、武器、防具（遊戲會跳過）', '-:找不到 Quest.json',
    'A:1 個生怪點在地圖圖片範圍外', 'A:1 個生怪點在安全區裡', 'A:1 種怪一個生怪點都沒有（進地圖不會出現）', 'A:傳送門通往「Nowhere」，但沒有這張地圖', 'A:回城地圖「Gone」不存在', 'A:單向門：去得了「B」，那邊沒有門回來', 'A:沒有任何傳送門通到這裡',
    'B:還沒有地圖圖片（俯視圖只畫點）', 'C:找不到同名的場景檔', 'C:沒有任何傳送門通到這裡', 'Zed:怪物「z」的地圖「Zed」不存在'].sort(), 'issue list');
  eq(mini.area('A').name, '一村', 'area name from text');

  // ── 改檔：只動被改到的那幾個字 ──
  const J = WB.jsonText;
  eq([J.formatNumber(3, '0.0'), J.formatNumber(3, '7'), J.formatNumber(-14.236, '0.0'), J.formatNumber(-0.001, '0.0'), J.formatNumber(2.5, '7'), J.formatNumber(-2.345, '1.0')], ['3.0', '3', '-14.24', '0.0', '2.5', '-2.35'], 'number format');
  let threw = ''; try { J.parse('[1, 2'); } catch (e) { threw = e.message; } eq(threw !== '', true, 'broken json throws');
  const NL = '\r\n';
  const MON = '\uFEFF[' + NL + '  {' + NL + '    "MonsterCodeID": "m1",' + NL + '    "MonsterSpawnPosList": [' + NL + '      {' + NL + '        "MonsterCodeID": "m1",' + NL + '        "SpawnPosX": -14.2,' + NL + '        "SpawnPosY": 0.14,' + NL + '        "SpawnPosZ": 0.0' + NL + '      },' + NL + '      {' + NL + '        "MonsterCodeID": "m1",' + NL + '        "SpawnPosX": 5.0,' + NL + '        "SpawnPosY": 0.2,' + NL + '        "SpawnPosZ": 6.0' + NL + '      }' + NL + '    ]' + NL + '  },' + NL + '  {' + NL + '    "MonsterCodeID": "m2",' + NL + '    "MonsterSpawnPosList": []' + NL + '  }' + NL + ']' + NL;
  const NPC = '[\n  {\n    "NpcID": "n1",\n    "NpcPosX": 1,\n    "NpcPosY": 0.65,\n    "NpcPosZ": -3\n  }\n]';
  const AREA = '[\n  {\n    "AreaID": "A",\n    "SafeZoneList": [\n      {\n        "CenterX": 0.0,\n        "CenterZ": 0.0,\n        "Radius": 30.0\n      }\n    ]\n  }\n]';
  const mk = () => WB.edit.createSession({ Monster: MON, NpcData: NPC, Area: AREA });
  let s = mk();
  s.moveSpawn(0, 'm1', 0, -14.2, 0.14, 7);
  eq(s.text.Monster, MON.replace('"SpawnPosZ": 0.0', '"SpawnPosZ": 7.0'), 'move changes only that number');
  eq([s.dirtyFiles(), s.canUndo()], [['Monster'], true], 'dirty after move');
  s.undo(); eq([s.text.Monster === MON, s.dirtyFiles()], [true, []], 'undo restores exact text');
  s.moveSpawn(0, 'm1', 0, -14.2, 0.14, 0); eq(s.canUndo(), false, 'same value is not an edit');
  s.addSpawn(0, 'm1', 1.234, 0.2, -8); s.removeSpawn(0, 'm1', 2);
  eq(s.text.Monster === MON, true, 'add then remove gives back the original text');
  s = mk(); s.addSpawn(0, 'm1', 1.234, 0.2, -8);
  eq(JSON.parse(s.text.Monster.slice(1))[0].MonsterSpawnPosList[2], { MonsterCodeID: 'm1', SpawnPosX: 1.23, SpawnPosY: 0.2, SpawnPosZ: -8 }, 'added point values');
  eq(/"SpawnPosZ": -8\.0\r\n      \}\r\n    \]/.test(s.text.Monster), true, 'added point follows file style (.0, CRLF, indent)');
  s.addSpawn(1, 'm2', 3, 0, 4);
  eq(JSON.parse(s.text.Monster.slice(1))[1].MonsterSpawnPosList, [{ MonsterCodeID: 'm2', SpawnPosX: 3, SpawnPosY: 0, SpawnPosZ: 4 }], 'add into empty list');
  s.removeSpawn(1, 'm2', 0); s.removeSpawn(0, 'm1', 2); eq(s.text.Monster === MON, true, 'remove back to original (empty list stays [])');
  s = mk(); s.removeSpawn(0, 'm1', 0); eq(JSON.parse(s.text.Monster.slice(1))[0].MonsterSpawnPosList.map((p) => p.SpawnPosX), [5], 'remove first');
  threw = ''; try { s.moveSpawn(0, 'WRONG', 0, 1, 1, 1); } catch (e) { threw = e.message; } eq(/對不上/.test(threw), true, 'refuses when the row is not the expected monster');
  s = mk(); s.moveNpc(0, 'n1', 2.5, 0.65, -3); eq(s.text.NpcData, NPC.replace('"NpcPosX": 1,', '"NpcPosX": 2.5,'), 'move npc');
  s.setSafeZone(0, 'A', 0, 10, 0, 45); eq(s.text.Area, AREA.replace('"CenterX": 0.0', '"CenterX": 10.0').replace('"Radius": 30.0', '"Radius": 45.0'), 'safe zone');
  eq(s.dirtyFiles().sort(), ['Area', 'NpcData'], 'two dirty files'); s.revert(); eq([s.dirtyFiles(), s.canUndo(), s.text.NpcData === NPC], [[], false, true], 'revert all');

  // ── 存檔：先備份、只寫改過的檔、磁碟上的檔被別人改過就不蓋 ──
  const disk = { 'Assets/AddressablesAssets/Json/Monster.json': MON, 'Assets/AddressablesAssets/Json/NpcData.json': NPC, 'Assets/AddressablesAssets/Json/Area.json': AREA };
  const writes = [];
  const memFs = { ensureWrite: async () => true, readText: async (p) => (p in disk ? disk[p] : null), writeText: async (p, text) => { writes.push(p); disk[p] = text; } };
  s = mk(); s.moveSpawn(0, 'm1', 1, 9, 0.2, 6);
  const saved = await s.save(memFs, '20261222_120000');
  eq([saved, writes], [['Monster'], ['Library/WorkbenchBackup/Monster_20261222_120000.json', 'Assets/AddressablesAssets/Json/Monster.json']], 'save writes backup then file');
  eq([disk['Library/WorkbenchBackup/Monster_20261222_120000.json'] === MON, disk['Assets/AddressablesAssets/Json/Monster.json'] === MON.replace('"SpawnPosX": 5.0', '"SpawnPosX": 9.0'), s.dirtyFiles(), s.canUndo()], [true, true, [], false], 'backup is the old file, new file has the edit');
  s.moveSpawn(0, 'm1', 1, 10, 0.2, 6); disk['Assets/AddressablesAssets/Json/Monster.json'] += ' ';
  writes.length = 0; threw = ''; try { await s.save(memFs, 'x'); } catch (e) { threw = e.message; }
  eq([/被改過/.test(threw), writes, s.dirtyFiles()], [true, [], ['Monster']], 'refuses to overwrite a file changed on disk');
  threw = ''; try { await mk().save({ readText: async () => null }, 'x'); } catch (e) { threw = 'threw'; } eq(threw, '', 'nothing to save is fine');
  s = mk(); s.moveNpc(0, 'n1', 9, 0.65, -3); threw = ''; try { await s.save({ ensureWrite: async () => false, readText: memFs.readText, writeText: memFs.writeText }, 'x'); } catch (e) { threw = e.message; } eq(/沒有.*寫入/.test(threw), true, 'no write permission');
  threw = ''; try { WB.edit.createSession({ Monster: '[{"a":"\uFFFD"}]', NpcData: NPC, Area: AREA }).moveNpc(0, 'n1', 1, 1, 1); } catch (e) { threw = 'x'; } eq(threw, '', 'other files still editable');
  eq(WB.edit.createSession({ Monster: '[{"a":"\uFFFD"}]', NpcData: NPC, Area: AREA }).locked.Monster !== undefined, true, 'file with unreadable characters is locked');

  // ── 數值表：改一格、加一列、刪一列；整數欄不准填小數 ──
  const MODEL = 'public class Base\n{\n    public int DEF { get; set; }\n    public float Speed { get; set; }\n}\npublic class ForgeData : Base\n{\n    public int ForgeLv { get; set; }\n    public float SuccessProbability { get; set; }   // 成功率\n}\npublic class DropItemDataList\n{\n    public string DropItemID { get; set; }\n    public float Probability { get; set; }\n    public int DropCountMax { get; set; }\n}\n';
  const model = WB.data.parseModel(MODEL);
  eq([model.ForgeData.DEF, model.ForgeData.Speed, model.ForgeData.SuccessProbability, model.ForgeData.ForgeLv, model.DropItemDataList.Probability, model.DropItemDataList.DropItemID], ['int', 'float', 'float', 'int', 'float', undefined], 'field types from the game code (with inheritance)');
  eq([J.formatExact(5, '5.0'), J.formatExact(5, '5'), J.formatExact(0.125, '5.0'), J.formatExact(4.65, '5'), J.formatExact(-0, '1.0')], ['5.0', '5', '0.125', '4.65', '0.0'], 'exact number format keeps the file style');
  const DROP = '[\n  {\n    "MonsterCodeID": "m1",\n    "MinCoin": 5,\n    "MaxCoin": 10,\n    "DropItemList": [\n      {\n        "CodeID": "m1",\n        "DropItemID": "i1",\n        "Probability": 5.0,\n        "DropCountMin": 1,\n        "DropCountMax": 1\n      },\n      {\n        "CodeID": "m1",\n        "DropItemID": "i2",\n        "Probability": 0.5,\n        "DropCountMin": 2,\n        "DropCountMax": 3\n      }\n    ]\n  }\n]';
  const LV = '[\n  {\n    "Lv": 1,\n    "EXP": 50\n  },\n  {\n    "Lv": 2,\n    "EXP": 125\n  }\n]';
  const mk2 = () => WB.edit.createSession({ DropItem: DROP, LvAndExp: LV }, { DropItemDataList: { Probability: 'float', DropCountMin: 'int', DropCountMax: 'int' }, LvAndExpDataModel: { EXP: 'int' } });
  const M1 = [0, 'MonsterCodeID', 'm1'];
  s = mk2();
  s.setValue('DropItem', [M1, 'DropItemList', [1, 'DropItemID', 'i2']], 'Probability', 12.5, 'DropItemDataList');
  eq(s.text.DropItem, DROP.replace('"Probability": 0.5', '"Probability": 12.5'), 'set one cell');
  s.setValue('DropItem', [M1, 'DropItemList', [1, 'DropItemID', 'i2']], 'Probability', 3, 'DropItemDataList');
  eq(/"Probability": 3\.0,\n        "DropCountMin": 2/.test(s.text.DropItem), true, 'float column keeps .0');
  threw = ''; try { s.setValue('DropItem', [M1, 'DropItemList', [0, 'DropItemID', 'i1']], 'DropCountMax', 2.5, 'DropItemDataList'); } catch (e) { threw = e.message; } eq(/整數/.test(threw), true, 'whole-number column refuses decimals');
  threw = ''; try { s.setValue('DropItem', [M1], 'MinCoin', 7.5, 'NoSuchClass'); } catch (e) { threw = e.message; } eq(/整數/.test(threw), true, 'unknown type: a column written without a decimal point is treated as whole numbers');
  threw = ''; try { s.setValue('LvAndExp', [[0, 'Lv', 1]], 'EXP', NaN, 'LvAndExpDataModel'); } catch (e) { threw = e.message; } eq(/數字/.test(threw), true, 'refuses not-a-number');
  threw = ''; try { s.setValue('DropItem', [M1, 'DropItemList', [1, 'DropItemID', 'i1']], 'Probability', 1, 'DropItemDataList'); } catch (e) { threw = e.message; } eq(/對不上/.test(threw), true, 'refuses when the row is not the expected one');
  threw = ''; try { s.setValue('LvAndExp', [[1, 'Lv', 2]], 'Nope', 1, 'LvAndExpDataModel'); } catch (e) { threw = e.message; } eq(/沒有.*欄位/.test(threw), true, 'a missing field is not created');
  s.setValue('LvAndExp', [[1, 'Lv', 2]], 'EXP', 130, 'LvAndExpDataModel'); eq(s.text.LvAndExp, LV.replace('125', '130'), 'set exp');
  eq(s.dirtyFiles().sort(), ['DropItem', 'LvAndExp'], 'dirty tables');
  s = mk2();
  s.appendRow('DropItem', [M1, 'DropItemList'], [['CodeID', 'm1'], ['DropItemID', 'i3'], ['Probability', 2], ['DropCountMin', 1], ['DropCountMax', 4]], 'DropItemDataList');
  eq(JSON.parse(s.text.DropItem)[0].DropItemList[2], { CodeID: 'm1', DropItemID: 'i3', Probability: 2, DropCountMin: 1, DropCountMax: 4 }, 'append row values');
  eq(/"DropItemID": "i3",\n        "Probability": 2\.0,\n        "DropCountMin": 1,/.test(s.text.DropItem), true, 'appended row follows the file style');
  threw = ''; try { s.appendRow('DropItem', [M1, 'DropItemList'], [['CodeID', 'm1'], ['DropItemID', 'i4'], ['Probability', 2], ['DropCountMin', 1.5], ['DropCountMax', 4]], 'DropItemDataList'); } catch (e) { threw = e.message; } eq(/整數/.test(threw), true, 'append checks types too');
  s.removeRow('DropItem', [M1, 'DropItemList'], [2, 'DropItemID', 'i3']); eq(s.text.DropItem === DROP, true, 'append then remove gives back the original');
  s.removeRow('DropItem', [M1, 'DropItemList'], [0, 'DropItemID', 'i1']); eq(JSON.parse(s.text.DropItem)[0].DropItemList.map((r) => r.DropItemID), ['i2'], 'remove a row');
  eq(Object.keys(mk2().locked).length > 0 && mk2().canEdit('LvAndExp') && !mk2().canEdit('Monster'), true, 'tables that were not loaded are locked, loaded ones are editable');

  // ── 真實專案：數字會隨資料變，所以只跟「直接數原始檔」對，不寫死 ──
  if (!fs.existsSync(ROOT)) { console.log('找不到專案資料夾，略過真實資料檢查：' + ROOT); }
  else {
    const raw = await WB.data.loadRaw(nodeFs), w = WB.data.buildWorld(raw);
    const direct = (n) => JSON.parse(fs.readFileSync(path.join(ROOT, WB.data.PATHS.json, n + '.json'), 'utf8').replace(/^\uFEFF/, ''));
    eq(raw.missing, [], 'no missing tables'); eq(Object.keys(raw.broken), [], 'no broken tables');
    eq(w.areas.filter((a) => a.inData).length, direct('Area').length, 'area count');
    eq(w.monsters.reduce((a, m) => a + m.points.length, 0), direct('Monster').reduce((a, m) => a + (m.MonsterSpawnPosList || []).length, 0), 'spawn point count');
    eq(w.npcs.length, direct('NpcData').length, 'npc count');
    const portals = []; for (const a of w.areas) for (const p of a.portals) portals.push(p);
    eq(portals.length > 0 && portals.every((p) => p.targetMap && [p.x, p.y, p.z].every(Number.isFinite)), true, 'portals found with positions');
    eq(w.npcs.every((n) => !/\n/.test(n.name)), true, 'npc names one line');
    const gr = c.growth(w.table('LvAndExp'), w.table('Monster'));
    eq(gr[gr.length - 1].total + (gr[gr.length - 1].need || 0), direct('LvAndExp').reduce((a, r) => a + Math.max(0, Math.trunc(Number(r.EXP) || 0)), 0), 'growth total exp');
    // 真實的三個檔：每隻怪加一點再刪掉、搬走再搬回來，文字要跟原本一模一樣
    // （搬整數格。原本寫 40 的欄位搬到 43.5 再搬回來會寫成 40.0：值一樣、只差寫法，跟 Unity 世界總覽同一個規則）
    const real = WB.edit.createSession(raw.source);
    eq(Object.keys(real.locked), [], 'real files are editable');
    const before = Object.assign({}, real.text);
    for (const m of w.monsters) { real.addSpawn(m.index, m.id, 12.345, 1, -6); real.removeSpawn(m.index, m.id, m.points.length); }
    for (const m of w.monsters) if (m.points.length) { const p = m.points[0]; real.moveSpawn(m.index, m.id, 0, p.x + 3, p.y, p.z - 2); real.moveSpawn(m.index, m.id, 0, p.x, p.y, p.z); }
    for (const n of w.npcs) { real.moveNpc(n.index, n.id, n.x + 1, n.y, n.z); real.moveNpc(n.index, n.id, n.x, n.y, n.z); }
    for (const a of w.areas) a.safeZones.forEach((z, zi) => { real.setSafeZone(a.index, a.id, zi, z.x + 5, z.z, z.radius * 2); real.setSafeZone(a.index, a.id, zi, z.x, z.z, z.radius); });
    eq(WB.edit.FILES.filter((f) => real.text[f] !== before[f]), [], 'real files: edit and edit back is byte-identical');
    // 型別是從遊戲程式讀的
    const md = raw.model;
    eq([md.ForgeData.SuccessProbability, md.ForgeData.DEF, md.ForgeData.Speed, md.LvAndExpDataModel.EXP, md.CardDrawDataModel.Weight, md.DropItemDataList.Probability, md.DropItemDataList.DropCountMin, md.CardRankData.NeedCount, md.MonsterDropItemDataModel.MinCoin],
      ['float', 'int', 'float', 'int', 'float', 'float', 'int', 'int', 'int'], 'real field types');
    // 數值表：把格子填回它原本的值，文字不能變（抽樣：前 4 隻怪的掉落、前 2 件防具武器的強化、全部卡片與等級）
    const rt = WB.edit.createSession(raw.source, md), same = Object.assign({}, rt.text), TB = (n) => raw.tables[n];
    TB('LvAndExp').forEach((r, i) => 'EXP' in r && rt.setValue('LvAndExp', [[i, 'Lv', r.Lv]], 'EXP', r.EXP, 'LvAndExpDataModel'));
    TB('CardDraw').forEach((r, i) => rt.setValue('CardDraw', [[i, 'CardID', r.CardID]], 'Weight', r.Weight, 'CardDrawDataModel'));
    TB('CardBonus').slice(0, 6).forEach((r, i) => (r.JobRankDataList || []).forEach((k, j) => rt.setValue('CardBonus', [[i, 'CardID', r.CardID], 'JobRankDataList', [j, 'RankLv', k.RankLv]], 'NeedCount', k.NeedCount, 'CardRankData')));
    TB('DropItem').slice(0, 4).forEach((m, i) => { for (const k of ['MinCoin', 'MaxCoin']) rt.setValue('DropItem', [[i, 'MonsterCodeID', m.MonsterCodeID]], k, m[k], 'MonsterDropItemDataModel'); (m.DropItemList || []).forEach((d, j) => { for (const k of ['Probability', 'DropCountMin', 'DropCountMax']) rt.setValue('DropItem', [[i, 'MonsterCodeID', m.MonsterCodeID], 'DropItemList', [j, 'DropItemID', d.DropItemID]], k, d[k], 'DropItemDataList'); }); });
    for (const f of ['Armor', 'Weapon']) TB(f).slice(0, 2).forEach((e, i) => (e.ForgeConfigList || []).forEach((r, j) => { for (const k of ['SuccessProbability', 'SuperiorSuccessProbability', 'DestroyedProbability', 'DEF', 'Speed']) if (k in r) rt.setValue(f, [[i, 'CodeID', e.CodeID], 'ForgeConfigList', [j, 'ForgeLv', r.ForgeLv]], k, r[k], 'ForgeData'); }));
    eq([WB.edit.FILES.filter((f) => rt.text[f] !== same[f]), rt.canUndo()], [[], false], 'real tables: writing a cell back to its own value changes nothing');
    const d0 = TB('DropItem')[0], r0 = d0.DropItemList[0];
    rt.setValue('DropItem', [[0, 'MonsterCodeID', d0.MonsterCodeID], 'DropItemList', [0, 'DropItemID', r0.DropItemID]], 'Probability', r0.Probability + 1.25, 'DropItemDataList');
    eq([rt.text.DropItem.length - same.DropItem.length <= 3, WB.data.rebuild(raw, rt.text).table('DropItem')[0].DropItemList[0].Probability], [true, r0.Probability + 1.25], 'real drop table: one cell changed'); rt.revert(); WB.data.rebuild(raw, rt.text);
    const w2 = WB.data.rebuild(raw, real.text); eq(w2.monsters.reduce((a, m) => a + m.points.length, 0), w.monsters.reduce((a, m) => a + m.points.length, 0), 'rebuild from text');
    const nd = c.neverDropped(w.table('DropItem'), w.catalog);
    console.log(`真實資料：地圖 ${w.areas.length}、傳送門 ${portals.length}、怪 ${w.monsters.length}、生怪點 ${w.monsters.reduce((a, m) => a + m.points.length, 0)}、NPC ${w.npcs.length}、沒有怪掉的道具 ${nd['道具'].length}、累計經驗 ${gr[gr.length - 1].total}、要注意 ${w.issues.filter((i) => i.warn).length} 件`);
    for (const p of portals) console.log(`  門 → ${p.targetMap} (${p.x.toFixed(1)}, ${p.y.toFixed(1)}, ${p.z.toFixed(1)})`);
  }
  console.log(`pass ${pass} fail ${fail}`); process.exit(fail ? 1 : 0);
})();
