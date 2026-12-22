// HLO 工作台：改資料。每一個動作都是「把檔案文字換成只差幾個字的新文字」，所以可以一步一步復原；
// 按存檔才真的寫回專案。存檔前先把磁碟上的原檔備份到 Library/WorkbenchBackup（Unity 的 Library 不進版控）。
(function (WB) {
  'use strict';
  const J = () => WB.jsonText;
  const FILES = ['Monster', 'NpcData', 'Area', 'LvAndExp', 'DropItem', 'Armor', 'Weapon', 'CardDraw', 'CardBonus'];
  const BACKUP_DIR = 'Library/WorkbenchBackup';
  const pathOf = (file) => `${WB.data.PATHS.json}/${file}.json`;

  /**
   * texts = { 表名: 剛從磁碟讀到的原文 }（開頭的 BOM 要留著）
   * model = { 類別名: { 欄位: 'int'|'float' } }：遊戲程式裡的型別（data.parseModel 讀出來的）；沒有就看檔案原本的寫法
   */
  function createSession(texts, model) {
    const text = {}, savedText = {}, locked = {}, undoStack = [];
    for (const f of FILES) {
      const t = texts[f];
      if (typeof t !== 'string') { locked[f] = '沒有讀到這個檔'; continue; }
      if (t.indexOf('\uFFFD') >= 0) locked[f] = '檔案裡有無法辨識的字元，為了不寫壞它，這個檔不能在這裡改';
      else { try { J().parse(t); } catch (e) { locked[f] = '格式有問題：' + e.message; } }
      text[f] = t; savedText[f] = t;
    }
    function apply(file, newText) {
      if (newText === text[file]) return false;
      undoStack.push([file, text[file]]); text[file] = newText; return true;
    }
    function open(file) { if (locked[file]) throw new Error(file + '.json：' + locked[file]); return J().parse(text[file]); }
    /** 第 index 筆，而且它的 idKey 欄位要等於 id（資料列對不上就不改，避免改到別筆） */
    function row(root, index, idKey, id) {
      const n = root.kind === 'array' ? root.items[index] : null, f = n ? J().field(n, idKey) : null;
      if (!f || f.text !== String(id)) throw new Error(`第 ${index + 1} 筆的 ${idKey} 跟「${id}」對不上，資料可能被改過，請重新讀取`);
      return n;
    }
    /** 一次改一個數字就重讀一次位置（前一個數字的字數變了，後面的位置會跟著動） */
    function setNumbers(file, pick, pairs) {
      let s = text[file]; open(file);
      for (const [key, value] of pairs) {
        const node = J().field(pick(J().parse(s)), key);
        if (!node) throw new Error('找不到欄位 ' + key);
        s = J().setNumber(s, node, value);
      }
      return apply(file, s);
    }
    function spawnList(root, mi, id) {
      const arr = J().field(row(root, mi, 'MonsterCodeID', id), 'MonsterSpawnPosList');
      if (!arr || arr.kind !== 'array') throw new Error('這隻怪沒有 MonsterSpawnPosList 欄位');
      return arr;
    }
    /** 這一格該寫成什麼字。整數欄填小數會讓遊戲讀檔失敗，所以在這裡就擋掉 */
    function numberText(cls, key, value, oldText) {
      if (typeof value !== 'number' || !Number.isFinite(value)) throw new Error(`「${key}」要填數字`);
      const known = model && model[cls] && model[cls][key];
      const type = known || (oldText && oldText.indexOf('.') >= 0 ? 'float' : 'int');      // 查不到型別：原本沒寫小數點的欄位當整數（寧可擋錯也不寫壞）
      if (type === 'int' && !Number.isInteger(value)) throw new Error(`「${key}」是整數欄位，不能填小數（${value}）`);
      return J().formatExact(value, type === 'float' && !oldText ? '0.0' : oldText);
    }
    /** steps：一路往下找的路徑。[第幾筆, 識別欄, 識別值] 取陣列裡那一筆（識別值對不上就不改）；字串取物件裡的那個欄位 */
    function locate(root, steps) {
      let n = root;
      for (const st of steps) {
        if (typeof st === 'string') { n = J().field(n, st); if (!n) throw new Error('找不到欄位 ' + st); }
        else n = row(n, st[0], st[1], st[2]);
      }
      return n;
    }
    const session = {
      text, locked,
      /** 改一格數字 */
      setValue(file, steps, key, value, cls) {
        const node = J().field(locate(open(file), steps), key);
        if (!node) throw new Error(`這一筆沒有「${key}」欄位，這裡不能幫它加欄位`);
        if (node.kind !== 'number') throw new Error(`「${key}」這一格原本不是數字，這裡不能改`);
        const t = numberText(cls, key, value, node.text);
        return apply(file, t === node.text ? text[file] : text[file].slice(0, node.start) + t + text[file].slice(node.end));
      },
      /** 在清單最後加一列。fields=[[欄位, 值]…]：字串原樣、數字照同一個清單裡已有那一列的寫法 */
      appendRow(file, steps, fields, cls) {
        const arr = locate(open(file), steps);
        if (!arr || arr.kind !== 'array') throw new Error('這裡不是清單，不能加一列');
        const sample = arr.items.length > 0 ? arr.items[arr.items.length - 1] : null;
        const out = fields.map(([k, v]) => { const old = sample ? J().field(sample, k) : null; return [k, typeof v === 'string' ? J().quote(v) : numberText(cls, k, v, old && old.kind === 'number' ? old.text : null)]; });
        return apply(file, J().appendObject(text[file], arr, out));
      },
      /** 刪掉清單裡的一列。which=[第幾筆, 識別欄, 識別值] */
      removeRow(file, steps, which) {
        const arr = locate(open(file), steps);
        if (!arr || arr.kind !== 'array') throw new Error('這裡不是清單');
        row(arr, which[0], which[1], which[2]);
        return apply(file, J().removeItem(text[file], arr, which[0]));
      },
      canEdit: (file) => !locked[file],
      canUndo: () => undoStack.length > 0,
      dirtyFiles: () => FILES.filter((f) => f in text && text[f] !== savedText[f]),
      moveSpawn: (mi, id, pi, x, y, z) => setNumbers('Monster', (r) => { const it = spawnList(r, mi, id).items[pi]; if (!it) throw new Error('沒有這個生怪點'); return it; }, [['SpawnPosX', x], ['SpawnPosY', y], ['SpawnPosZ', z]]),
      addSpawn(mi, id, x, y, z) {
        const arr = spawnList(open('Monster'), mi, id), first = arr.items.length > 0 ? J().field(arr.items[0], 'SpawnPosX') : null;
        const sample = arr.items.length === 0 || (first && first.text.indexOf('.') < 0) ? '0' : '0.0';   // 照同一個清單裡已有的寫法（有沒有小數點）
        const F = (v) => J().formatNumber(v, sample);
        return apply('Monster', J().appendObject(text.Monster, arr, [['MonsterCodeID', J().quote(id)], ['SpawnPosX', F(x)], ['SpawnPosY', F(y)], ['SpawnPosZ', F(z)]]));
      },
      removeSpawn: (mi, id, pi) => apply('Monster', J().removeItem(text.Monster, spawnList(open('Monster'), mi, id), pi)),
      moveNpc: (index, id, x, y, z) => setNumbers('NpcData', (r) => row(r, index, 'NpcID', id), [['NpcPosX', x], ['NpcPosY', y], ['NpcPosZ', z]]),
      setSafeZone: (ai, id, zi, x, z, radius) => setNumbers('Area', (r) => { const list = J().field(row(r, ai, 'AreaID', id), 'SafeZoneList'), it = list && list.kind === 'array' ? list.items[zi] : null; if (!it) throw new Error('沒有這個安全區'); return it; }, [['CenterX', x], ['CenterZ', z], ['Radius', radius]]),
      undo() { const u = undoStack.pop(); if (u) text[u[0]] = u[1]; return !!u; },
      revert() { for (const f of Object.keys(text)) text[f] = savedText[f]; undoStack.length = 0; },
      /** 寫回專案。全部檢查過才開始寫：新文字要是合法 JSON、磁碟上的檔要跟當初讀到的一樣（被別人改過就不蓋） */
      async save(fs, stamp) {
        const dirty = session.dirtyFiles();
        if (dirty.length === 0) return [];
        if (!fs.writeText) throw new Error('這個資料來源只能看，不能存檔');
        if (fs.ensureWrite && !(await fs.ensureWrite())) throw new Error('沒有拿到寫入這個資料夾的許可，沒有存檔');
        const onDisk = {};
        for (const f of dirty) {
          J().parse(text[f]);
          onDisk[f] = await fs.readText(pathOf(f));
          if (onDisk[f] !== savedText[f]) throw new Error(`${f}.json 在你編輯的這段時間被改過（可能是 Unity、JsonEditor 或 git）。為了不蓋掉那些改動，沒有存檔；請按「重新讀取」後再改一次。`);
        }
        for (const f of dirty) {
          await fs.writeText(`${BACKUP_DIR}/${f}_${stamp}.json`, onDisk[f]);
          await fs.writeText(pathOf(f), text[f]);
          savedText[f] = text[f];
        }
        undoStack.length = 0;
        return dirty;
      },
    };
    return session;
  }
  function stampNow(d = new Date()) { const p = (n) => String(n).padStart(2, '0'); return `${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}_${p(d.getHours())}${p(d.getMinutes())}${p(d.getSeconds())}`; }

  WB.edit = { FILES, BACKUP_DIR, createSession, stampNow };
})(typeof module !== 'undefined' ? (global.WB = global.WB || {}) : (window.WB = window.WB || {}));
