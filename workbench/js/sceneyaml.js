// HLO 工作台：不開 Unity，直接從場景檔（.unity）的文字找出傳送門（TeleportCommon）通往哪張地圖、站在哪裡。
// 跟 Unity 裡「世界總覽」視窗的 SceneYaml.cs 同一套做法：直接掛在物件上的、預製物實例覆寫的都認；
// 世界座標沿父物件一路乘上去（位置、旋轉、縮放）。
(function (WB) {
  'use strict';
  const D = (s) => { const v = parseFloat(String(s).trim()); return Number.isFinite(v) ? v : 0; };
  const add = (a, b) => [a[0] + b[0], a[1] + b[1], a[2] + b[2]];
  const mul = (a, b) => [a[0] * b[0], a[1] * b[1], a[2] * b[2]];
  const qmul = (a, b) => [
    a[3] * b[0] + a[0] * b[3] + a[1] * b[2] - a[2] * b[1],
    a[3] * b[1] + a[1] * b[3] + a[2] * b[0] - a[0] * b[2],
    a[3] * b[2] + a[2] * b[3] + a[0] * b[1] - a[1] * b[0],
    a[3] * b[3] - a[0] * b[0] - a[1] * b[1] - a[2] * b[2]];
  function rotate(q, v) {
    const cx = q[1] * v[2] - q[2] * v[1], cy = q[2] * v[0] - q[0] * v[2], cz = q[0] * v[1] - q[1] * v[0];
    const dx = q[1] * cz - q[2] * cy, dy = q[2] * cx - q[0] * cz, dz = q[0] * cy - q[1] * cx;
    return [v[0] + 2 * (q[3] * cx + dx), v[1] + 2 * (q[3] * cy + dy), v[2] + 2 * (q[3] * cz + dz)];
  }
  function line(body, key) {
    const i = body.indexOf('\n  ' + key + ':');
    if (i < 0) return null;
    const s = i + 4 + key.length; let e = body.indexOf('\n', s); if (e < 0) e = body.length;
    return body.slice(s, e).replace(/\r/g, '').trim();
  }
  function fileId(body, key) { const l = line(body, key); const m = l && /fileID: (-?\d+)/.exec(l); return m ? m[1] : '0'; }
  function v3(s) { const m = /\{x: ([^,]+), y: ([^,]+), z: ([^,}]+)\}/.exec(s || ''); return m ? [D(m[1]), D(m[2]), D(m[3])] : null; }
  function q4(s) { const m = /\{x: ([^,]+), y: ([^,]+), z: ([^,]+), w: ([^,}]+)\}/.exec(s || ''); return m ? [D(m[1]), D(m[2]), D(m[3]), D(m[4])] : null; }

  function findPortals(yaml, teleportScriptGuid) {
    const transforms = new Map(), goName = new Map(), goTransform = new Map(), prefabs = new Map(), monos = [];
    const header = /^--- !u!(\d+) &(-?\d+)/gm;
    const heads = []; let h;
    while ((h = header.exec(yaml)) !== null) heads.push({ cls: +h[1], id: h[2], index: h.index });
    for (let k = 0; k < heads.length; k++) {
      const { cls, id } = heads[k];
      if (cls !== 1 && cls !== 4 && cls !== 224 && cls !== 114 && cls !== 1001) continue;
      const body = yaml.slice(heads[k].index, k + 1 < heads.length ? heads[k + 1].index : yaml.length);
      if (cls === 1) goName.set(id, line(body, 'm_Name') || '');
      else if (cls === 4 || cls === 224) {
        const p = v3(line(body, 'm_LocalPosition'));
        const t = { pos: p || [0, 0, 0], rot: q4(line(body, 'm_LocalRotation')) || [0, 0, 0, 1], scale: v3(line(body, 'm_LocalScale')) || [1, 1, 1],
          father: fileId(body, 'm_Father'), go: fileId(body, 'm_GameObject'), prefab: fileId(body, 'm_PrefabInstance'), hasLocal: !!p };
        transforms.set(id, t);
        if (t.go !== '0') goTransform.set(t.go, id);
      } else if (cls === 114) {
        if (body.indexOf('guid: ' + teleportScriptGuid) < 0) continue;
        const map = line(body, 'teleportMapName');
        if (map === null) continue;                 // 預製物實例的殘留區塊，值在 PrefabInstance 那邊
        monos.push({ go: fileId(body, 'm_GameObject'), map: map.trim(), arrival: fileId(body, 'arrival') });
      } else {
        const pf = { parent: fileId(body, 'm_TransformParent'), pos: [0, 0, 0], rot: [0, 0, 0, 1], scale: [1, 1, 1], map: null, name: null };
        const mod = /propertyPath: (\S+)\r?\n\s*value: ?([^\r\n]*)/g; let m;
        const axis = { x: 0, y: 1, z: 2, w: 3 };
        while ((m = mod.exec(body)) !== null) {
          const path = m[1], val = m[2].trim();
          if (path === 'teleportMapName') pf.map = val;
          else if (path === 'm_Name') { if (pf.name === null) pf.name = val; }
          else {
            const mm = /^m_Local(Position|Rotation|Scale)\.([xyzw])$/.exec(path);
            if (mm) pf[mm[1] === 'Position' ? 'pos' : mm[1] === 'Rotation' ? 'rot' : 'scale'][axis[mm[2]]] = D(val);
          }
        }
        prefabs.set(id, pf);
      }
    }
    function matrix(tid, depth) {
      const t = transforms.get(tid);
      if (tid === '0' || depth > 64 || !t) return { pos: [0, 0, 0], rot: [0, 0, 0, 1], scale: [1, 1, 1] };
      const pf = !t.hasLocal && t.prefab !== '0' ? prefabs.get(t.prefab) : null;
      const lp = pf ? pf.pos : t.pos, lr = pf ? pf.rot : t.rot, ls = pf ? pf.scale : t.scale;
      const p = matrix(pf ? pf.parent : t.father, depth + 1);
      return { pos: add(p.pos, rotate(p.rot, mul(p.scale, lp))), rot: qmul(p.rot, lr), scale: mul(p.scale, ls) };
    }
    const result = [];
    for (const mo of monos) {
      const info = { targetMap: mo.map, objectName: goName.get(mo.go) || '', x: 0, y: 0, z: 0, hasArrival: false, fromPrefab: false };
      const tid = goTransform.get(mo.go);
      if (tid) { const w = matrix(tid, 0).pos; info.x = w[0]; info.y = w[1]; info.z = w[2]; }
      if (mo.arrival !== '0' && transforms.has(mo.arrival)) {
        const a = matrix(mo.arrival, 0).pos;
        info.hasArrival = true; info.arrivalX = a[0]; info.arrivalY = a[1]; info.arrivalZ = a[2];
      }
      result.push(info);
    }
    for (const pf of prefabs.values()) {
      if (!pf.map) continue;
      const p = matrix(pf.parent, 0), w = add(p.pos, rotate(p.rot, mul(p.scale, pf.pos)));
      result.push({ targetMap: pf.map, objectName: pf.name || '', x: w[0], y: w[1], z: w[2], hasArrival: false, fromPrefab: true });
    }
    return result;
  }

  WB.sceneYaml = { findPortals };
})(typeof module !== 'undefined' ? (global.WB = global.WB || {}) : (window.WB = window.WB || {}));
