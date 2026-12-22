// HLO 工作台：檔案來源。兩種：
//  1. 瀏覽器「選資料夾」（Chrome／Edge 的 File System Access API）——一般使用方式，資料只在自己電腦上讀
//  2. 網址（?src=…）——工作台和專案一起放在某個網址底下時用，也是自動測試用的方式
// 介面一樣：list(資料夾) → 檔名陣列或 null；readText(檔案) → 文字或 null；readUrl(檔案) → 可以放進 <img> 的網址或 null
(function (WB) {
  'use strict';
  // 讀成文字時保留開頭的 BOM（存檔要原樣寫回去）
  const decode = (buf) => new TextDecoder('utf-8', { ignoreBOM: true }).decode(buf);

  function handleFS(root) {
    async function dir(path) {
      let d = root;
      for (const seg of path.split('/').filter(Boolean)) d = await d.getDirectoryHandle(seg);
      return d;
    }
    async function file(path) {
      const segs = path.split('/').filter(Boolean), name = segs.pop();
      const d = await dir(segs.join('/'));
      return (await d.getFileHandle(name)).getFile();
    }
    return {
      name: root.name,
      list: async (p) => { try { const out = []; for await (const [n] of (await dir(p)).entries()) out.push(n); return out; } catch (e) { return null; } },
      readText: async (p) => { try { return decode(await (await file(p)).arrayBuffer()); } catch (e) { return null; } },
      readUrl: async (p) => { try { return URL.createObjectURL(await file(p)); } catch (e) { return null; } },
      /** 存檔前要一次「可以寫入」的許可（瀏覽器會跳出來問） */
      ensureWrite: async () => { if (!root.requestPermission) return true; try { return (await root.requestPermission({ mode: 'readwrite' })) === 'granted'; } catch (e) { return false; } },
      writeText: async (p, text) => {
        const segs = p.split('/').filter(Boolean), name = segs.pop(); let d = root;
        for (const seg of segs) d = await d.getDirectoryHandle(seg, { create: true });
        const w = await (await d.getFileHandle(name, { create: true })).createWritable();
        await w.write(new TextEncoder().encode(text)); await w.close();      // 文字開頭的 BOM 會原樣寫回去
      },
    };
  }

  function httpFS(base) {
    const b = base.replace(/\/?$/, '/');
    return {
      name: b,
      list: async (p) => {
        try {
          const r = await fetch(b + p + '/'); if (!r.ok) return null;
          const out = [], re = /href="([^"?#]+)"/g, html = await r.text(); let m;
          while ((m = re.exec(html)) !== null) { const n = decodeURIComponent(m[1]).replace(/\/$/, ''); if (n && n !== '..' && n.indexOf('/') < 0) out.push(n); }
          return out;
        } catch (e) { return null; }
      },
      readText: async (p) => { try { const r = await fetch(b + p); return r.ok ? decode(await r.arrayBuffer()) : null; } catch (e) { return null; } },
      readUrl: async (p) => { try { const r = await fetch(b + p, { method: 'HEAD' }); return r.ok ? b + p : null; } catch (e) { return null; } },
    };
  }

  // 記住上次選的資料夾（瀏覽器規定：下次開啟仍要使用者按一下同意）
  const DB = 'hlo-workbench', STORE = 'handles';
  function idb(mode, fn) {
    return new Promise((resolve) => {
      const open = indexedDB.open(DB, 1);
      open.onupgradeneeded = () => open.result.createObjectStore(STORE);
      open.onerror = () => resolve(null);
      open.onsuccess = () => { try { const req = fn(open.result.transaction(STORE, mode).objectStore(STORE)); req.onsuccess = () => resolve(req.result); req.onerror = () => resolve(null); } catch (e) { resolve(null); } };
    });
  }
  const remember = (handle) => idb('readwrite', (s) => s.put(handle, 'project'));
  const recall = () => idb('readonly', (s) => s.get('project'));

  WB.fs = { handleFS, httpFS, remember, recall, canPick: typeof window !== 'undefined' && 'showDirectoryPicker' in window };
})(typeof module !== 'undefined' ? (global.WB = global.WB || {}) : (window.WB = window.WB || {}));
