"""對照補齊：把規則套到實際資料（manager / pandas，無 Qt）。

TableEditor.fill_preview / apply_fill 是這裡的薄包裝。流程：
1. compute()：讀來源表、檢查規則 → FillPlan（fill_rules.plan_fill）
2. build()：從底稿長出一筆新資料（母列＋子表列），整字換 ID、套用格子填的值、文字內容
3. apply()：一次插入母列／子表列，文字依欄分組一次寫入（TextStore.set_texts）
"""
from __future__ import annotations

import os
from dataclasses import dataclass

import pandas as pd

from copy_rename import plan_changes_pairs
from fill_rules import FillItem, FillPlan, _blank, placeholders, plan_fill, render, render_text
from text_lookup import lookup_key, lookup_spec
from text_store import norm_path


def _s(v) -> str:
    if v is None or (isinstance(v, float) and v != v):
        return ""
    return str(v)


@dataclass
class UpdateChange:
    """「更新已存在的」的一處變更。kind: "value"（欄位值）／"text"（該筆自己的文字）。"""
    row_id: str
    col: str
    kind: str
    old: str
    new: str
    fallback: bool = False


def _same(a, b) -> bool:
    return bool(a) and bool(b) and norm_path(a) == norm_path(b)


class FillJob:
    def __init__(self, manager, table, pk_key, rule, store, abs_path):
        self.m = manager
        self.table = table
        self.pk = pk_key
        self.rule = rule or {}
        self.store = store
        self.abs_path = abs_path                    # (manager, rel) -> abs
        self.cfg = manager.config.get(table, {}) or {}
        self.cols_cfg = self.cfg.get("columns", {}) or {}
        self.src_mgr = None
        self.src_table = self.rule.get("source_table") or ""
        self.base_idx = None
        self.base = {}
        self.base_subs = {}                         # 子表名 -> (完整名, fk, [rows])
        self.plan = FillPlan()
        self.src_rows = []
        self.src_cols = set()
        self.src_col_list = []                      # 來源欄位（原順序，給插入按鈕用）
        self._txt_cache = {}

    # ── 1. 計算 ──────────────────────────────────────────────────────────────
    def compute(self) -> FillPlan:
        r = self.rule
        errors = []
        df = self.m.tables.get(self.table)
        base_pk = str(r.get("base_pk") or "")
        if df is not None and self.pk in df.columns:
            hit = df.index[df[self.pk].astype(str) == base_pk]
            if len(hit):
                self.base_idx = hit[0]
        if self.base_idx is None:
            errors.append(f"底稿 {base_pk or '（未選）'} 不存在")
        else:
            self._load_base()                       # 有錯也載入：表單要顯示底稿現值
        src_abs = self.abs_path(self.m, r.get("source_path") or "")
        if not src_abs:
            errors.append("未選來源檔")
        elif _same(src_abs, self.m.json_path):
            self.src_mgr = self.m
        elif not os.path.exists(src_abs) and not (self.store and self.store.is_open(src_abs)):
            errors.append(f"找不到來源檔 {os.path.basename(src_abs)}")
        elif self.store is None:
            errors.append("無法讀取來源檔")
        else:
            self.src_mgr = self.store.manager_for(src_abs)
            if self.src_mgr is None:
                errors.append(f"無法開啟來源檔 {os.path.basename(src_abs)}")
        sdf = None
        if self.src_mgr is not None:
            sdf = self.src_mgr.tables.get(self.src_table)
            if sdf is None:
                errors.append(f"來源檔沒有資料表 {self.src_table or '（未選）'}")
        rows = sdf.to_dict("records") if sdf is not None else []
        self.src_rows = rows
        if sdf is not None:
            have = set(sdf.columns)
            self.src_cols = have
            self.src_col_list = [str(c) for c in sdf.columns]
            for pats in (r.get("text_patterns") or {}, r.get("field_patterns") or {}):
                for col, pat in pats.items():
                    for ph in placeholders(pat):
                        if ph not in have:
                            errors.append(f"{col} 格：來源沒有 {ph} 欄位")
        targets = list(df[self.pk].astype(str)) if df is not None and self.pk in df.columns else []
        plan = plan_fill(r.get("id_pattern") or "", rows, targets, base_pk)
        plan.errors = errors + plan.errors
        if plan.errors:
            plan.missing = []
        self.plan = plan
        return plan

    def _load_base(self):
        df = self.m.tables[self.table]
        self.base = df.loc[self.base_idx].to_dict()
        base_pk = str(self.base[self.pk])
        prefix = self.table + "."
        subs_cfg = self.cfg.get("sub_tables", {}) or {}
        for full, sdf in self.m.sub_tables.items():
            if not full.startswith(prefix):
                continue
            name = full[len(prefix):]
            fk = (subs_cfg.get(name) or {}).get("foreign_key") or self.pk
            if fk not in sdf.columns:
                continue
            rows = sdf[sdf[fk].astype(str) == base_pk].to_dict("records")
            if rows:
                self.base_subs[name] = (full, fk, rows)

    # ── 文字 ────────────────────────────────────────────────────────────────
    def _text_src(self, mgr, cols_cfg, col):
        cc = cols_cfg.get(col)
        if not isinstance(cc, dict) or cc.get("type") != "text_ref":
            return None
        tr = cc.get("text_ref") or {}
        jp = (tr.get("json_path") or "").strip()
        if not jp:
            return None
        return (self.abs_path(mgr, jp), tr.get("key_col") or "TextID",
                tr.get("val_col") or "TextContent")

    def _resolve_src(self, col, raw):
        key = (col, raw)
        if key in self._txt_cache:
            return self._txt_cache[key]
        scfg = (self.src_mgr.config.get(self.src_table, {}) or {}).get("columns", {}) or {}
        spec = lookup_spec(scfg.get(col))          # text_ref，或 text_lookup（key = 前綴 + 值）
        txt = None
        tkey = lookup_key(spec, raw) if spec else ""
        if tkey:
            txt = self.src_mgr.get_ref_text(self.abs_path(self.src_mgr, spec["json_path"]),
                                            spec["key_col"], tkey, spec["val_col"]) or None
        self._txt_cache[key] = txt
        return txt

    # ── 2. 長出一筆 ──────────────────────────────────────────────────────────
    def build(self, item):
        """回傳 (母列 dict, {子表名: [rows]}, {欄: (文字, 是否退回原始值)}, {欄: 值})。"""
        r = self.rule
        base_pk = str(self.base[self.pk])
        master = dict(self.base)
        master[self.pk] = item.new_id
        subs = {n: [dict(row, **{fk: item.new_id}) for row in rows]
                for n, (_full, fk, rows) in self.base_subs.items()}
        sub_cols = {n: ((self.cfg.get("sub_tables", {}) or {}).get(n) or {}).get("columns", {})
                    for n in subs}
        skip_sub = {n: {self.base_subs[n][1]} for n in subs}

        pairs = [(base_pk, item.new_id)]
        if self.plan.base_src:
            for n, old in self.plan.base_src.items():
                new = str(item.src_row.get(n, ""))
                if old and new and old != new:
                    pairs.append((old, new))
        for c in plan_changes_pairs(master, subs, pairs, self.cols_cfg, sub_cols,
                                    {self.pk}, skip_sub):
            if not c.scope:
                master[c.col] = c.new
            else:
                subs[c.scope][c.row][c.col] = c.new

        fields = {}
        for col, pat in (r.get("field_patterns") or {}).items():
            fields[col] = render(pat, item.src_row)
            master[col] = fields[col]

        texts = {}
        tpats = r.get("text_patterns") or {}
        for col in self.cols_cfg:
            ts = self._text_src(self.m, self.cols_cfg, col)
            if ts is None or col not in master:
                continue
            old_key, new_key = str(self.base.get(col) or ""), str(master.get(col) or "")
            if not new_key or new_key == old_key:
                continue
            if col in tpats:
                texts[col] = render_text(tpats[col], item.src_row, self._resolve_src)
            else:
                txt = self.m.get_ref_text(ts[0], ts[1], old_key, ts[2]) if old_key else ""
                texts[col] = (txt, txt == "")          # 底稿沒文字 → 新文字會是空的，預覽標黃
        return master, subs, texts, fields

    # ── 表單用的查詢 ─────────────────────────────────────────────────────────
    def base_text(self, col) -> str:
        """底稿這欄的文字內容（文字參照欄）；不是文字欄或找不到 → ""。"""
        ts = self._text_src(self.m, self.cols_cfg, col)
        key = _s(self.base.get(col))
        if ts is None or not key:
            return ""
        return self.m.get_ref_text(ts[0], ts[1], key, ts[2]) or ""

    def src_sample(self, col, row) -> str:
        """來源列這欄給人看的值：文字參照欄 → 解析後文字，否則原值。"""
        raw = _s((row or {}).get(col))
        if raw and self.src_mgr is not None:
            txt = self._resolve_src(col, raw)
            if txt:
                return txt
        return raw

    def example_item(self, prefer_id=None):
        """表單「→ 結果」用的範例列：指定的 ID → 第一筆還缺的 → 來源第一列（跳過底稿本身）。"""
        if self.plan.errors or not self.base:
            return None
        idp = self.rule.get("id_pattern") or ""
        names = placeholders(idp)
        cands = list(self.plan.missing)
        if prefer_id or not cands:
            base_pk = _s(self.base.get(self.pk))
            for r in self.src_rows:
                if any(_blank(r.get(n)) for n in names):
                    continue
                nid = render(idp, r)
                if (prefer_id and nid == prefer_id) or (not prefer_id and nid != base_pk):
                    return FillItem(nid, "/".join(_s(r.get(n)) for n in names), dict(r))
        return cands[0] if cands else None

    def column_results(self, item, kinds) -> dict:
        """{欄: (新資料的值, 旗標)}；旗標 "auto"＝空白格被自動換了 ID、"fallback"＝文字找不到。"""
        from fill_form import KIND_PK, KIND_VALUE
        master, _subs, texts, fields = self.build(item)
        out = {}
        for col, kind in kinds.items():
            if kind == KIND_PK:
                out[col] = (item.new_id, "")
            elif kind == KIND_VALUE:
                v = _s(master.get(col))
                auto = col not in fields and v != _s(self.base.get(col))
                out[col] = (v, "auto" if auto else "")
            elif col in texts:
                txt, fb = texts[col]
                out[col] = (txt, "fallback" if fb else "")
            else:
                out[col] = (self.base_text(col), "")
        return out

    def details(self) -> dict:
        """預覽清單用：{新 ID: {"texts": {欄: (文字, 退回)}, "fields": {欄: 值}}}。"""
        out = {}
        for it in self.plan.missing:
            _m, _sub, texts, fields = self.build(it)
            out[it.new_id] = {"texts": texts, "fields": fields}
        return out

    # ── 更新已存在的（只重新套用規則裡有填的格子）────────────────────────────
    def existing_items(self) -> list:
        """本表已存在、ID 對得上「ID 規則 × 來源某一列」的資料（來源順序；不含底稿）。"""
        if self.plan.errors or not self.plan.existing:
            return []
        idp = self.rule.get("id_pattern") or ""
        names = placeholders(idp)
        want, out, seen = set(self.plan.existing), [], set()
        want.discard(_s(self.base.get(self.pk)))     # 底稿是手做的範本，不跟著規則改
        for r in self.src_rows:
            if any(_blank(r.get(n)) for n in names):
                continue
            nid = render(idp, r)
            if nid in want and nid not in seen:
                seen.add(nid)
                out.append(FillItem(nid, "/".join(_s(r.get(n)) for n in names), dict(r)))
        return out

    def update_changes(self):
        """回傳 ([UpdateChange], 共用文字略過的處數)；內容一樣的不列。"""
        items = self.existing_items()
        if not items:
            return [], 0
        df = self.m.tables[self.table]
        pos = {str(v): i for i, v in zip(df.index, df[self.pk])}
        fps = self.rule.get("field_patterns") or {}
        tps = self.rule.get("text_patterns") or {}
        key_counts = {c: df[c].astype(str).value_counts().to_dict() for c in tps if c in df.columns}
        changes, skipped = [], 0
        for it in items:
            idx = pos.get(it.new_id)
            if idx is None:
                continue
            for col, pat in fps.items():
                if col not in df.columns or col == self.pk:
                    continue
                new, old = render(pat, it.src_row), _s(df.at[idx, col])
                if new != old:
                    changes.append(UpdateChange(it.new_id, col, "value", old, new))
            for col, pat in tps.items():
                ts = self._text_src(self.m, self.cols_cfg, col)
                key = _s(df.at[idx, col]) if col in df.columns else ""
                if ts is None or not key:
                    continue
                if key_counts.get(col, {}).get(key, 0) > 1:
                    skipped += 1
                    continue
                new, fb = render_text(pat, it.src_row, self._resolve_src)
                old = self.m.get_ref_text(ts[0], ts[1], key, ts[2]) or ""
                if new != old:
                    changes.append(UpdateChange(it.new_id, col, "text", old, new, fb))
        return changes, skipped

    def apply_updates(self, changes) -> tuple:
        """寫回勾選的變更。回傳 (改欄位值處數, 改文字處數)。"""
        df = self.m.tables[self.table]
        pos = {str(v): i for i, v in zip(df.index, df[self.pk])}
        n_val, groups = 0, {}
        for c in changes:
            idx = pos.get(c.row_id)
            if idx is None:
                continue
            if c.kind == "value":
                self.m.update_cell(self.table, idx, c.col, c.new)
                n_val += 1
            else:
                ts = self._text_src(self.m, self.cols_cfg, c.col)
                if ts is not None:
                    groups.setdefault(ts, []).append((_s(df.at[idx, c.col]), c.new))
        n_txt = 0
        if self.store is not None:
            for (ab, kc, vc), kv in groups.items():
                n_txt += self.store.update_texts(ab, kc, vc, kv, source=self.m.json_path)
        return n_val, n_txt

    # ── 3. 套用 ──────────────────────────────────────────────────────────────
    def apply(self, chosen_ids) -> tuple[int, int]:
        if self.plan.errors or self.base_idx is None:
            return 0, 0
        df = self.m.tables[self.table]
        have = set(df[self.pk].astype(str))
        want = [str(x) for x in chosen_ids]
        items = [i for i in self.plan.missing if i.new_id in want and i.new_id not in have]
        if not items:
            return 0, 0
        masters, sub_rows = [], {}
        text_groups = {}                     # (abs, key_col, val_col, 底稿 key) -> [(key, text)]
        for it in items:
            master, subs, texts, _fields = self.build(it)
            masters.append(master)
            for n, rows in subs.items():
                sub_rows.setdefault(n, []).extend(rows)
            for col, (txt, _fb) in texts.items():
                ts = self._text_src(self.m, self.cols_cfg, col)
                text_groups.setdefault((ts[0], ts[1], ts[2], str(self.base.get(col) or "")),
                                       []).append((str(master[col]), txt))
        pos = df.index.get_loc(self.base_idx) + 1
        new_df = pd.concat([df.iloc[:pos], pd.DataFrame(masters, columns=df.columns), df.iloc[pos:]],
                           ignore_index=True)
        self.m.tables[self.table] = new_df
        for n, rows in sub_rows.items():
            full = self.base_subs[n][0]
            sdf = self.m.sub_tables[full]
            self.m.sub_tables[full] = pd.concat([sdf, pd.DataFrame(rows, columns=sdf.columns)],
                                                ignore_index=True)
        self.m.dirty = True
        n_txt = 0
        if self.store is not None:
            for (ab, kc, vc, after), kv in text_groups.items():
                n_txt += self.store.set_texts(ab, kc, vc, kv, after_key=after or None,
                                              source=self.m.json_path)
        try:
            self.m._build_search_index(self.table, new_df)
        except Exception:
            pass
        return len(items), n_txt
