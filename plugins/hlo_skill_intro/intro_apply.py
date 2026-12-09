"""HLO 擴充：把組出結果「只補不蓋」地寫回 SkillData，以及整表對帳（manager / pandas，無 Qt）。

- 技能欄位：空白（或數字 0＝未填的預設值）才預設勾選；已有不同值的列出來、預設不勾。
- 組件：依 SkillComponentID（組出有寫 InfluenceStatus 時也要相同）依序一對一配對既有列；
  配到的只補欄位，配不到的新增在該技能最後一列之後；既有組件一律不刪。
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Callable

import pandas as pd

from json_data_manager import new_row_defaults

from .intro_placeholders import insert, make_ref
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
class IntroNum:
    """說明裡要換成佔位符的一個數字（座標是去掉佔位符後的純文字）。"""
    start: int
    end: int
    display: str
    comp: int | None                    # 對應 plan.comps 的序號；None＝技能欄位
    field: str
    checked: bool = True


@dataclass
class ApplyPlan:
    skill: list[Change] = field(default_factory=list)
    comps: list[CompPlan] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)
    intro: list[IntroNum] = field(default_factory=list)

    def count(self) -> int:
        n = sum(1 for c in self.skill if c.checked) + sum(1 for x in self.intro if x.checked)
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
    """依序一對一配對；先配有寫 InfluenceStatus 的（要完全相同），再配沒寫的，避免沒寫的先搶走。"""
    used, out = set(), [None] * len(composed_comps)
    for specific in (True, False):
        for i, c in enumerate(composed_comps):
            want_id = norm_cell(c.get(CID))
            want_is = norm_cell(c.get(IST))
            if bool(want_is) != specific:
                continue
            for idx, row in comp_rows:
                if idx in used or norm_cell(row.get(CID)) != want_id:
                    continue
                if want_is and norm_cell(row.get(IST)) != want_is:
                    continue
                out[i] = idx
                used.add(idx)
                break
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
            if (i, fname) in composed.assumed and idx is not None and not _is_unset(old_row.get(fname)):
                continue                # 規則預設值（說明沒寫）：Data 已經有值就不提示改
            if fname not in sub_cols:
                p.errors.append(f"組件欄位「{fname}」不存在（{cp.comp_id}）")
                continue
            ch = _field_change(fname, val, old_row.get(fname))
            if ch:
                if idx is None:
                    ch.checked = True
                cp.changes.append(ch)
        p.comps.append(cp)              # 配到但不用改的也列出（預覽顯示「已有」）
    p.intro = [IntroNum(n.start, n.end, n.display, n.comp, n.field) for n in composed.numbers]
    return p


def intro_refs(plan: ApplyPlan, comp_rows: list[tuple[int, dict]]) -> list[str | None]:
    """每個 plan.intro 數字的參照（照「套用後」的組件順序算第幾個，新組件接在最後）；
    沒勾的數字、或它的新組件沒勾 → None。"""
    final = [norm_cell(r.get(CID)) for _i, r in comp_rows]
    row_pos = {idx: i for i, (idx, _r) in enumerate(comp_rows)}
    pos_of = {}
    for i, cp in enumerate(plan.comps):
        if cp.row_idx is not None:
            pos_of[i] = row_pos.get(cp.row_idx)
        elif cp.checked:
            pos_of[i] = len(final)
            final.append(cp.comp_id)
    out = []
    for n in plan.intro:
        if not n.checked:
            out.append(None)
        elif n.comp is None:
            out.append(make_ref(None, 0, n.field, n.display))
        else:
            at = pos_of.get(n.comp)
            if at is None:
                out.append(None)        # 新組件沒勾：不轉，免得指到不存在的組件
            else:
                cid = final[at]
                out.append(make_ref(cid, final[:at + 1].count(cid), n.field, n.display))
    return out


def convert_intro(raw: str, plan: ApplyPlan, comp_rows: list[tuple[int, dict]]) -> str:
    """把勾選的數字換成 {顯示:參照}。"""
    refs = intro_refs(plan, comp_rows)
    return insert(raw, [(n.start, n.end, r) for n, r in zip(plan.intro, refs) if r])


def skill_data(manager, table: str, pk_value: str) -> tuple[dict | None, list[dict]]:
    """→ (母列 dict, 這筆技能的組件 dict 清單（資料順序）)；找不到技能回 (None, [])。"""
    shape = skill_shape(manager, table)
    if shape is None:
        return None, []
    pk, sub_name, fk = shape
    df = manager.tables[table]
    hits = df.index[df[pk].astype(str) == str(pk_value)]
    if hits.empty:
        return None, []
    sdf = manager.sub_tables[f"{table}.{sub_name}"]
    mine = sdf[sdf[fk].astype(str) == str(pk_value)]
    return dict(df.loc[hits[0]]), [dict(r) for _i, r in mine.iterrows()]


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
        sub_cols_cfg = ((manager.config.get(table, {}) or {}).get("sub_tables", {}) or {})             .get(sub_name, {}).get("columns", {})
        base = new_row_defaults(sdf.columns, sub_cols_cfg)     # 依欄位型別給預設值（同「新增列」）
        built = []
        for cp in new_rows:
            row = dict(base)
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


# ── 對帳 ────────────────────────────────────────────────────────────────
@dataclass
class SkillReport:
    skill_id: str
    job: str
    row_idx: int
    intro: str
    unmatched: list[str]
    missing: list[tuple[str, str]]
    extra: list[tuple[str, str]]
    value_diffs: list[tuple[str, str, str, str]]
    status: str                          # "ok" / "partial" / "none" / "empty"（還沒填組件）
    narrative: list[str] = field(default_factory=list)   # 敘述句：整句沒有認得的詞，不算落差


def collect_skills(manager, table: str, resolve_intro: Callable[[str], str]):
    """→ [(row_idx, 母列 dict, [(子表 idx, 組件 dict)], 說明文字)]（照母表順序）。"""
    shape = skill_shape(manager, table)
    if shape is None:
        return []
    pk, sub_name, fk = shape
    df = manager.tables[table]
    sdf = manager.sub_tables[f"{table}.{sub_name}"]
    by_skill = {}
    for i, row in sdf.iterrows():
        by_skill.setdefault(str(row.get(fk)), []).append((int(i), dict(row)))
    out = []
    for i, row in df.iterrows():
        m = dict(row)
        m["__pk__"] = norm_cell(m.get(pk))
        key = norm_cell(m.get("Intro"))
        text = resolve_intro(key) if key else ""
        if text == key:
            text = ""
        out.append((int(i), m, by_skill.get(str(m.get(pk)), []), text or ""))
    return out


def _ckey(c: dict) -> tuple[str, str]:
    return norm_cell(c.get(CID)), norm_cell(c.get(IST))


def _clabel(c: dict) -> str:
    cid, ist = _ckey(c)
    return f"{cid}({ist})" if ist else cid


def _cond_present(v: str, all_conds: list[str]) -> bool:
    """條件有沒有出現在這招 Data 的任一列；帶數字的（Random_0.35）只要同一個數字出現就算（Block_0.35）。"""
    if v in all_conds:
        return True
    _head, sep, num = v.rpartition("_")
    return bool(sep) and _num(num) is not None and any(
        x.rpartition("_")[1] and _num(x.rpartition("_")[2]) is not None
        and abs(_num(x.rpartition("_")[2]) - _num(num)) < 1e-9 for x in all_conds)


def reconcile(items, rules) -> list[SkillReport]:
    reports = []
    for row_idx, master, comp_rows, intro in items:
        c = compose(intro, rules, master)
        pairs = pair_components(c.components, comp_rows)
        rows = dict(comp_rows)
        missing = [_ckey(comp) for comp, idx in zip(c.components, pairs) if idx is None]
        used = {idx for idx in pairs if idx is not None}
        extra = [_ckey(r) for idx, r in comp_rows if idx not in used]
        diffs = []
        for fname, val in c.skill_fields.items():
            if fname in master and _field_change(fname, val, master.get(fname)) is not None:
                diffs.append(("技能", fname, norm_cell(val), norm_cell(master.get(fname))))
        all_conds = [x for _i, r in comp_rows for x in _items(r.get("ConditionOR"))]
        for k, (comp, idx) in enumerate(zip(c.components, pairs)):
            if idx is None:
                continue
            for fname, val in comp.items():
                if fname == CID or fname not in rows[idx] or (k, fname) in c.assumed:
                    continue            # 規則預設值不是說明寫的，不拿來要人改 Data
                if fname == "ConditionOR":
                    for v in (val if isinstance(val, list) else _items(val)):
                        if not _cond_present(v, all_conds):
                            diffs.append((_clabel(comp), fname, v, norm_cell(rows[idx].get(fname))))
                    continue
                if _field_change(fname, val, rows[idx].get(fname)) is not None:
                    diffs.append((_clabel(comp), fname, norm_cell(val), norm_cell(rows[idx].get(fname))))
        unmatched = [u[2] for u in c.unmatched]
        if not comp_rows:
            status = "empty"             # 資料還沒填組件：不算規則對不上
        elif not (unmatched or missing or extra or diffs):
            status = "ok"
        elif not used and (comp_rows or c.components):
            status = "none"
        else:
            status = "partial"
        pk_val = master.get("__pk__") or norm_cell(master.get("SkillID")) or str(row_idx)
        reports.append(SkillReport(pk_val, norm_cell(master.get("Job")), row_idx, intro,
                                   unmatched, missing, extra, diffs, status,
                                   [n[2] for n in c.narrative]))
    return reports


def unmatched_ranking(reports: list[SkillReport]) -> list[tuple[str, int]]:
    cnt = {}
    for r in reports:
        for s in r.unmatched:
            cnt[s] = cnt.get(s, 0) + 1
    return sorted(cnt.items(), key=lambda kv: (-kv[1], kv[0]))
