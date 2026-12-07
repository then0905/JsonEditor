"""HLO 擴充：把組出結果「只補不蓋」地寫回 SkillData，以及整表對帳（manager / pandas，無 Qt）。

- 技能欄位：空白（或數字 0＝未填的預設值）才預設勾選；已有不同值的列出來、預設不勾。
- 組件：依 SkillComponentID（組出有寫 InfluenceStatus 時也要相同）依序一對一配對既有列；
  配到的只補欄位，配不到的新增在該技能最後一列之後；既有組件一律不刪。
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Callable

import pandas as pd

from .intro_rules import Composed, compose

SUB_NAME = "SkillOperationDataList"
CID = "SkillComponentID"
IST = "InfluenceStatus"


# ── 值的正規化與比較 ──────────────────────────────────────────────────────
def norm_cell(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float):
        if v != v:
            return ""
        return str(int(v)) if v.is_integer() else repr(round(v, 6))
    if isinstance(v, (list, tuple)):
        return ", ".join(str(x) for x in v)
    return str(v).strip()


def _num(s: str):
    try:
        return float(s)
    except (TypeError, ValueError):
        return None


def _items(v) -> list[str]:
    if isinstance(v, (list, tuple)):
        return [str(x).strip() for x in v if str(x).strip()]
    return [x.strip() for x in norm_cell(v).split(",") if x.strip()]


def same_value(a, b) -> bool:
    sa, sb = norm_cell(a), norm_cell(b)
    if sa == sb:
        return True
    na, nb = _num(sa), _num(sb)
    if na is not None and nb is not None:
        return abs(na - nb) < 1e-9
    if isinstance(a, (list, tuple)) or isinstance(b, (list, tuple)) or "," in sa or "," in sb:
        return set(_items(a)) == set(_items(b))
    return False


def _is_unset(v) -> bool:
    s = norm_cell(v)
    return s == "" or _num(s) == 0


# ── 計畫 ────────────────────────────────────────────────────────────────
@dataclass
class Change:
    field: str
    old: str
    new: str
    checked: bool


@dataclass
class CompPlan:
    comp_id: str
    row_idx: int | None                 # None＝新增
    changes: list[Change]
    origin: str
    checked: bool = True


@dataclass
class ApplyPlan:
    skill: list[Change] = field(default_factory=list)
    comps: list[CompPlan] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)

    def count(self) -> int:
        n = sum(1 for c in self.skill if c.checked)
        for cp in self.comps:
            if cp.row_idx is None:
                n += 1 if cp.checked else 0
            else:
                n += sum(1 for c in cp.changes if c.checked)
        return n


def skill_shape(manager, table: str) -> tuple[str, str, str] | None:
    cfg = manager.config.get(table, {}) or {}
    intro = (cfg.get("columns", {}) or {}).get("Intro")
    if not (isinstance(intro, dict) and intro.get("type") == "text_ref"):
        return None
    if f"{table}.{SUB_NAME}" not in manager.sub_tables or table not in manager.tables:
        return None
    df = manager.tables[table]
    pk = cfg.get("primary_key") or (df.columns[0] if len(df.columns) else "")
    sub_cfg = (cfg.get("sub_tables", {}) or {}).get(SUB_NAME, {}) or {}
    fk = sub_cfg.get("foreign_key") or pk
    return pk, SUB_NAME, fk


def pair_components(composed_comps: list[dict], comp_rows: list[tuple[int, dict]]) -> list[int | None]:
    used, out = set(), []
    for c in composed_comps:
        want_id = norm_cell(c.get(CID))
        want_is = norm_cell(c.get(IST))
        hit = None
        for idx, row in comp_rows:
            if idx in used or norm_cell(row.get(CID)) != want_id:
                continue
            if want_is and norm_cell(row.get(IST)) != want_is:
                continue
            hit = idx
            break
        if hit is not None:
            used.add(hit)
        out.append(hit)
    return out


def _field_change(fname, new_val, old_val) -> Change | None:
    if isinstance(new_val, list):
        cur = _items(old_val)
        add = [x for x in new_val if x not in cur]
        if not add:
            return None
        return Change(fname, norm_cell(old_val), ", ".join(cur + add), True)
    if same_value(old_val, new_val):
        return None
    return Change(fname, norm_cell(old_val), norm_cell(new_val), _is_unset(old_val))


def plan_apply(master: dict, comp_rows: list[tuple[int, dict]], composed: Composed,
               master_cols: set, sub_cols: set) -> ApplyPlan:
    p = ApplyPlan()
    for fname, val in composed.skill_fields.items():
        if fname not in master_cols:
            p.errors.append(f"技能欄位「{fname}」不存在")
            continue
        ch = _field_change(fname, val, master.get(fname))
        if ch:
            p.skill.append(ch)
    rows = dict(comp_rows)
    pairs = pair_components(composed.components, comp_rows)
    for i, (c, idx) in enumerate(zip(composed.components, pairs)):
        origin = composed.origins[i] if i < len(composed.origins) else ""
        cp = CompPlan(norm_cell(c.get(CID)), idx, [], origin)
        old_row = rows.get(idx, {}) if idx is not None else {}
        for fname, val in c.items():
            if fname == CID:
                continue
            if fname not in sub_cols:
                p.errors.append(f"組件欄位「{fname}」不存在（{cp.comp_id}）")
                continue
            ch = _field_change(fname, val, old_row.get(fname))
            if ch:
                if idx is None:
                    ch.checked = True
                cp.changes.append(ch)
        p.comps.append(cp)              # 配到但不用改的也列出（預覽顯示「已有」）
    return p


def apply_plan(manager, table: str, pk_value: str, plan: ApplyPlan) -> tuple[int, int]:
    shape = skill_shape(manager, table)
    if shape is None:
        return 0, 0
    pk, sub_name, fk = shape
    sub_full = f"{table}.{sub_name}"
    df = manager.tables[table]
    hits = df.index[df[pk].astype(str) == str(pk_value)]
    if hits.empty:
        return 0, 0
    midx = hits[0]
    n_cells = 0
    for ch in plan.skill:
        if ch.checked:
            manager.update_cell(table, midx, ch.field, ch.new)
            n_cells += 1
    new_rows = []
    for cp in plan.comps:
        if cp.row_idx is None:
            if not cp.checked:
                continue
            new_rows.append(cp)
            continue
        for ch in cp.changes:
            if ch.checked:
                manager.update_cell(sub_full, cp.row_idx, ch.field, ch.new)
                n_cells += 1
    if new_rows:
        sdf = manager.sub_tables[sub_full]
        built = []
        for cp in new_rows:
            row = {c: "" for c in sdf.columns}
            row[fk] = str(pk_value)
            row[CID] = cp.comp_id
            for ch in cp.changes:
                if ch.checked:
                    row[ch.field] = ch.new
            built.append(row)
        mine = [i for i, v in enumerate(sdf[fk].astype(str)) if v == str(pk_value)]
        pos = (mine[-1] + 1) if mine else len(sdf)
        sdf = pd.concat([sdf.iloc[:pos], pd.DataFrame(built, columns=sdf.columns), sdf.iloc[pos:]],
                        ignore_index=True)
        manager.sub_tables[sub_full] = sdf
        try:
            manager._build_search_index(sub_full, sdf)
        except Exception:
            pass
    if n_cells or new_rows:
        manager.dirty = True
    return n_cells, len(new_rows)
