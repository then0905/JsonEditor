"""跨檔文字讀寫服務（無 Qt 依賴）。

text_ref 欄位指向另一個文字檔（如 ItemText.json）。要寫入文字時：
- 文字檔已開在某個分頁 → 直接寫進那份記憶體資料（不會有兩份互相覆蓋）
- 沒開 → 透過 open_bg 在背景開成分頁再寫
並記錄「哪個檔案帶動改了哪些文字檔」，存檔時可一併存。
"""
from __future__ import annotations

import os
from typing import Callable

import pandas as pd


def norm_path(p: str) -> str:
    return os.path.normcase(os.path.normpath(os.path.abspath(p)))


class TextStore:
    def __init__(self, find_open: Callable, open_bg: Callable,
                 on_changed: Callable = lambda p: None):
        self._find_open = find_open        # abs_path -> JsonDataManager | None
        self._open_bg_cb = open_bg         # abs_path -> JsonDataManager | None
        self._on_changed = on_changed      # abs_path -> None（UI 同步用）
        self._links: dict[str, set[str]] = {}   # norm(source) -> {norm(text path)}

    # ── 內部 ──
    def _find(self, path):
        return self._find_open(path)

    def _open_bg(self, path):
        return self._find(path) or self._open_bg_cb(path)

    @staticmethod
    def _table(mgr, key_col):
        for name, df in mgr.tables.items():
            if key_col in df.columns:
                return name, df
        return None, None

    @staticmethod
    def _row_of(df, key_col, key):
        hit = df.index[df[key_col].astype(str) == str(key)]
        return hit[0] if len(hit) else None

    # ── 查詢 ──
    def is_open(self, path) -> bool:
        return self._find(path) is not None

    def exists(self, path, key_col, key) -> bool:
        mgr = self._find(path)
        if mgr is None:
            return False
        _, df = self._table(mgr, key_col)
        return df is not None and self._row_of(df, key_col, key) is not None

    def resolve(self, path, key_col, key, val_col):
        """已開檔且 key 存在 → 文字（含未存修改）；否則 None。"""
        mgr = self._find(path)
        if mgr is None:
            return None
        _, df = self._table(mgr, key_col)
        if df is None or val_col not in df.columns:
            return None
        ri = self._row_of(df, key_col, key)
        return None if ri is None else str(df.at[ri, val_col])

    # ── 寫入 ──
    def set_text(self, path, key_col, key, val_col, text,
                 after_key=None, source=None) -> bool:
        mgr = self._open_bg(path)
        if mgr is None:
            return False
        tname, df = self._table(mgr, key_col)
        if df is None:
            return False
        ri = self._row_of(df, key_col, key)
        if ri is not None:
            if val_col not in df.columns:
                return False
            mgr.update_cell(tname, ri, val_col, text)
        else:
            row = {c: "" for c in df.columns}
            row[key_col] = str(key)
            if val_col in row:
                row[val_col] = text
            ai = self._row_of(df, key_col, after_key) if after_key else None
            pos = (df.index.get_loc(ai) + 1) if ai is not None else len(df)
            new_df = pd.concat([df.iloc[:pos], pd.DataFrame([row]), df.iloc[pos:]],
                               ignore_index=True)
            mgr.tables[tname] = new_df
            mgr.dirty = True
            try:
                mgr._build_search_index(tname, new_df)
                mgr.validator.validate_table(tname)
            except Exception:
                pass
        if source:
            self._links.setdefault(norm_path(source), set()).add(norm_path(path))
        self._on_changed(path)
        return True

    def manager_for(self, path):
        """已開的那份 manager；沒開則在背景開。"""
        return self._open_bg(path)

    def set_texts(self, path, key_col, val_col, items, after_key=None, source=None) -> int:
        """批次建立文字列：已存在的 key 略過（不覆蓋），其餘依序一次插在 after_key 之後
        （找不到則表尾）。索引／驗證／on_changed 都只做一次。回傳建立筆數。"""
        mgr = self._open_bg(path)
        if mgr is None:
            return 0
        tname, df = self._table(mgr, key_col)
        if df is None:
            return 0
        have = set(df[key_col].astype(str))
        rows, seen = [], set()
        for key, text in items:
            key = str(key)
            if key in have or key in seen:
                continue
            seen.add(key)
            row = {c: "" for c in df.columns}
            row[key_col] = key
            if val_col in row:
                row[val_col] = text
            rows.append(row)
        if rows:
            ai = self._row_of(df, key_col, after_key) if after_key else None
            pos = (df.index.get_loc(ai) + 1) if ai is not None else len(df)
            new_df = pd.concat([df.iloc[:pos], pd.DataFrame(rows), df.iloc[pos:]],
                               ignore_index=True)
            mgr.tables[tname] = new_df
            mgr.dirty = True
            try:
                mgr._build_search_index(tname, new_df)
                mgr.validator.validate_table(tname)
            except Exception:
                pass
            if source:
                self._links.setdefault(norm_path(source), set()).add(norm_path(path))
            self._on_changed(path)
        return len(rows)

    def update_texts(self, path, key_col, val_col, items, source=None) -> int:
        """批次改文字內容：已有的 key 改內容（走 update_cell，保留 dirty 標記），
        沒有的補在表尾。on_changed 只觸發一次。回傳寫入筆數。"""
        mgr = self._open_bg(path)
        if mgr is None:
            return 0
        tname, df = self._table(mgr, key_col)
        if df is None or val_col not in df.columns:
            return 0
        pos = {str(k): i for i, k in zip(df.index, df[key_col])}
        n, new_rows = 0, []
        for key, text in items:
            key = str(key)
            if key in pos:
                mgr.update_cell(tname, pos[key], val_col, text)
            else:
                row = {c: "" for c in df.columns}
                row[key_col] = key
                row[val_col] = text
                new_rows.append(row)
                pos[key] = None
            n += 1
        if new_rows:
            new_df = pd.concat([mgr.tables[tname], pd.DataFrame(new_rows)], ignore_index=True)
            mgr.tables[tname] = new_df
            mgr.dirty = True
            try:
                mgr._build_search_index(tname, new_df)
                mgr.validator.validate_table(tname)
            except Exception:
                pass
        if n:
            if source:
                self._links.setdefault(norm_path(source), set()).add(norm_path(path))
            self._on_changed(path)
        return n

    def linked_dirty(self, source) -> list[str]:
        out = []
        for p in sorted(self._links.get(norm_path(source), ())):
            mgr = self._find(p)
            if mgr is not None and mgr.dirty:
                out.append(p)
        return out
