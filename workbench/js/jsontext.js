// HLO 工作台：JSON 文字工具。讀出每個值在檔案裡的位置，只改被動到的那幾個字，其餘一個位元組都不動。
// 遊戲資料的縮排、換行（CRLF／LF）、數字寫法（0.0、-14.2）、開頭的 BOM 都要保留，所以不走「讀進來再整份寫出去」。
// 跟 Unity「世界總覽」的 JsonText.cs 同一套規則。
(function (WB) {
  'use strict';
  const WS = new Set([' ', '\t', '\r', '\n', '\uFEFF']);

  function parse(s) {
    let i = 0;
    const fail = (msg) => { throw new Error(msg); };
    const skip = () => { while (i < s.length && WS.has(s[i])) i++; };
    function str() {
      let out = ''; i++;
      while (i < s.length) {
        const c = s[i++];
        if (c === '"') return out;
        if (c !== '\\') { out += c; continue; }
        if (i >= s.length) break;
        const e = s[i++];
        if (e === 'n') out += '\n'; else if (e === 't') out += '\t'; else if (e === 'r') out += '\r'; else if (e === 'b') out += '\b'; else if (e === 'f') out += '\f';
        else if (e === 'u') { if (i + 4 > s.length) fail('\\u 後面不足四碼'); out += String.fromCharCode(parseInt(s.substr(i, 4), 16)); i += 4; }
        else out += e;
      }
      return fail('字串沒有結束');
    }
    function value() {
      if (i >= s.length) fail('JSON 提前結束');
      const c = s[i], start = i;
      if (c === '{') {
        const n = { kind: 'object', start, end: 0, fields: [] };
        i++; skip();
        if (s[i] === '}') { i++; n.end = i; return n; }
        for (;;) {
          skip();
          if (s[i] !== '"') fail('物件裡少了欄位名稱（位置 ' + i + '）');
          const keyStart = i, key = str();
          skip(); if (s[i] !== ':') fail('欄位「' + key + '」後面少了冒號');
          i++; skip();
          n.fields.push({ key, keyStart, value: value() });
          skip();
          if (s[i] === ',') { i++; continue; }
          if (s[i] === '}') { i++; n.end = i; return n; }
          fail('物件沒有正確結束（位置 ' + i + '）');
        }
      }
      if (c === '[') {
        const n = { kind: 'array', start, end: 0, items: [] };
        i++; skip();
        if (s[i] === ']') { i++; n.end = i; return n; }
        for (;;) {
          skip(); n.items.push(value()); skip();
          if (s[i] === ',') { i++; continue; }
          if (s[i] === ']') { i++; n.end = i; return n; }
          fail('陣列沒有正確結束（位置 ' + i + '）');
        }
      }
      if (c === '"') { const text = str(); return { kind: 'string', start, end: i, text }; }
      while (i < s.length && ',]} \t\r\n'.indexOf(s[i]) < 0) i++;
      const raw = s.slice(start, i);
      if (raw === 'true' || raw === 'false') return { kind: 'bool', start, end: i, text: raw };
      if (raw === 'null') return { kind: 'null', start, end: i, text: raw };
      if (!/^-?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(raw)) fail('看不懂的值「' + raw + '」（位置 ' + start + '）');
      return { kind: 'number', start, end: i, text: raw };
    }
    skip(); const n = value(); skip();
    if (i !== s.length) fail('JSON 結尾後面還有內容（位置 ' + i + '）');
    return n;
  }
  /** 物件的某個欄位（沒有就 null） */
  function field(node, key) { if (node && node.kind === 'object') for (const f of node.fields) if (f.key === key) return f.value; return null; }

  /** 數字要寫成什麼字：最多兩位小數；原本帶小數點的欄位，整數也補「.0」；不寫 -0 */
  function formatNumber(value, oldText) {
    let r = Math.sign(value) * Math.round(Math.abs(value) * 100 + 1e-9) / 100;
    if (r === 0 || !Number.isFinite(r)) r = 0;
    let t = String(r);
    if (t.indexOf('.') < 0 && oldText && oldText.indexOf('.') >= 0) t += '.0';
    return t;
  }
  /** 數值表用：值照填的寫（不四捨五入）；原本帶小數點的欄位，整數也補「.0」 */
  function formatExact(value, oldText) {
    const v = value === 0 ? 0 : value;
    let t = String(v);
    if (/^-?\d+$/.test(t) && oldText && oldText.indexOf('.') >= 0) t += '.0';
    return t;
  }
  function setNumber(src, number, value) {
    if (!number || number.kind !== 'number') throw new Error('不是數字欄位');
    const t = formatNumber(value, number.text);
    return t === number.text ? src : src.slice(0, number.start) + t + src.slice(number.end);
  }
  const newLineOf = (src) => (src.indexOf('\r\n') >= 0 ? '\r\n' : '\n');
  function indentAt(src, pos) {
    let ls = pos; while (ls > 0 && src[ls - 1] !== '\n') ls--;
    let e = ls; while (e < src.length && (src[e] === ' ' || src[e] === '\t')) e++;
    return src.slice(ls, e);
  }
  /** 在陣列最後加一個物件，縮排照同一個陣列裡已有的那一筆抄。fields=[[欄位, 已寫成 JSON 的值]…] */
  function appendObject(src, array, fields) {
    if (!array || array.kind !== 'array') throw new Error('不是陣列');
    const nl = newLineOf(src), outer = indentAt(src, array.start);
    let itemIndent, fieldIndent;
    if (array.items.length > 0) {
      const last = array.items[array.items.length - 1];
      itemIndent = indentAt(src, last.start);
      fieldIndent = last.kind === 'object' && last.fields.length > 0 ? indentAt(src, last.fields[0].keyStart) : itemIndent + '  ';
    } else { itemIndent = outer + '  '; fieldIndent = itemIndent + '  '; }
    let body = itemIndent + '{' + nl;
    fields.forEach(([k, v], idx) => { body += fieldIndent + '"' + k + '": ' + v + (idx < fields.length - 1 ? ',' : '') + nl; });
    body += itemIndent + '}';
    if (array.items.length > 0) { const at = array.items[array.items.length - 1].end; return src.slice(0, at) + ',' + nl + body + src.slice(at); }
    return src.slice(0, array.start) + '[' + nl + body + nl + outer + ']' + src.slice(array.end);
  }
  /** 拿掉陣列的第 index 筆（連同逗號與那幾行）；拿到空了就寫成 [] */
  function removeItem(src, array, index) {
    if (!array || array.kind !== 'array') throw new Error('不是陣列');
    if (index < 0 || index >= array.items.length) throw new Error('沒有第 ' + (index + 1) + ' 筆');
    if (array.items.length === 1) return src.slice(0, array.start) + '[]' + src.slice(array.end);
    const it = array.items[index];
    if (index < array.items.length - 1) return src.slice(0, it.start) + src.slice(array.items[index + 1].start);
    return src.slice(0, array.items[index - 1].end) + src.slice(it.end);
  }
  const quote = (s) => JSON.stringify(String(s));

  WB.jsonText = { parse, field, formatNumber, formatExact, setNumber, newLineOf, indentAt, appendObject, removeItem, quote };
})(typeof module !== 'undefined' ? (global.WB = global.WB || {}) : (window.WB = window.WB || {}));
