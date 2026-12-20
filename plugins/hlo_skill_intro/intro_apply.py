"""HLO 擴充：把組出結果「只補不蓋」地寫回 SkillData，以及整表對帳（manager / pandas，無 Qt）。

- 技能欄位：空白（或數字 0＝未填的預設值）才預設勾選；已有不同值的列出來、預設不勾。
- 組件：依 SkillComponentID（組出有寫 InfluenceStatus 時也要相同）依序一對一配對既有列；
  配到的只補欄位，配不到的新增在該技能最後一列之後；既有組件一律不刪。
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Callable
import re

import pandas as pd

from json_data_manager import new_row_defaults

from .intro_placeholders import insert, make_ref, parse_ref
from .intro_rules import ATTACK_KEY, SKILLS_KEY, TRIGGER, Composed, NumRef, compose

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
    key: str = ""                       # 清單欄位裡的代碼（Random、CDRefund）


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


def pair_components(composed_comps: list[dict], comp_rows: list[tuple[int, dict]], alt=None) -> list[int | None]:
    """依序一對一配對；先配有寫 InfluenceStatus 的（要完全相同），再配沒寫的，避免沒寫的先搶走。
    alt＝Composed.zone_alt：「在痕跡上提升…」沒寫秒數組成區域效果（Utility），資料卻是原本那種增益時，
    照資料改回原本的組件再配（說明沒寫秒數、資料有：補數字時會補上「持續N秒」）。"""
    used, out = set(), [None] * len(composed_comps)
    for specific in (True, False):
        for i, c in enumerate(composed_comps):
            want_is = norm_cell(c.get(IST))
            if bool(want_is) != specific:
                continue
            ids = [norm_cell(c.get(CID))] + ([norm_cell(alt[id(c)])] if alt and id(c) in alt else [])
            for want_id in ids:
                idx = next((idx for idx, row in comp_rows if idx not in used and norm_cell(row.get(CID)) == want_id
                            and (not want_is or norm_cell(row.get(IST)) == want_is)), None)
                if idx is not None:
                    out[i] = idx
                    used.add(idx)
                    c[CID] = want_id
                    break
    return out


def _field_change(fname, new_val, old_val) -> Change | None:
    if isinstance(new_val, list):
        cur = _items(old_val)
        add = [x for x in new_val if x not in cur]
        if not add:
            return None
        # 已填而且與說明互斥的條件，不應在套用時自動放寬成二選一。
        return Change(fname, norm_cell(old_val), ", ".join(cur + add), not cur or set(cur) <= set(new_val))
    if same_value(old_val, new_val):
        return None
    return Change(fname, norm_cell(old_val), norm_cell(new_val), _is_unset(old_val))


def ref_conflicts(c, pairs, comp_rows):
    """既有佔位符與句意指向不同列時，保留兩邊，交給使用者確認。"""
    conflicts = {}
    for ph in c.placeholders:
        n = next((n for n in c.numbers if ph.plain_start <= n.start < ph.plain_end), None)
        if not n:
            continue
        if n.comp is None:
            expected = "技能." + n.field
        else:
            cid = c.components[n.comp][CID]
            idx = pairs[n.comp]
            same = [j for j, row in comp_rows if norm_cell(row.get(CID)) == cid]
            nth = (same.index(idx) + 1 if idx is not None else len(same) +
                   sum(pairs[j] is None and x[CID] == cid for j, x in enumerate(c.components[:n.comp + 1])))
            expected = make_ref(cid, nth, n.field, ph.display, n.key)
        if parse_ref(ph.ref, ph.display) != parse_ref(expected, ph.display):
            conflicts[n.comp, n.field] = f"「{ph.display}」指向 {ph.ref}，依語句會落在 {expected}，請確認"
    return conflicts


def _receiver(c, index, comp):
    # 僅供新列。既有列的 0 代表自己，不能當成空格改成敵人。
    cid = comp[CID]
    if cid in {"Damage", "MultipleDamage", "ElementDamage", "DotDamage", "Debuff", "CrowdControl"}:
        return 0 if comp.get("TargetCount") == 0 else -1
    if cid in {"ContinuanceBuff", "Health", "HealthOverTime"}:
        if comp.get("TargetCount") == -1:
            return -3
        if comp.get("TargetCount") == 1 and any(w in c.target_words.get(index, "") for w in ("友軍", "友方", "隊友")):
            return -2
    return None


def plan_apply(master: dict, comp_rows: list[tuple[int, dict]], composed: Composed,
               master_cols: set, sub_cols: set) -> ApplyPlan:
    p = ApplyPlan()
    pairs = pair_components(composed.components, comp_rows, composed.zone_alt)
    conflicts = ref_conflicts(composed, pairs, comp_rows)
    p.errors.extend(conflicts.values())
    for fname, val in composed.skill_fields.items():
        if (None, fname) in conflicts:
            continue
        if fname not in master_cols:
            p.errors.append(f"技能欄位「{fname}」不存在")
            continue
        ch = _field_change(fname, val, master.get(fname))
        if ch:
            p.skill.append(ch)
    rows = dict(comp_rows)
    for i, (c, idx) in enumerate(zip(composed.components, pairs)):
        origin = composed.origins[i] if i < len(composed.origins) else ""
        cp = CompPlan(norm_cell(c.get(CID)), idx, [], origin)
        old_row = rows.get(idx, {}) if idx is not None else {}
        receiver = _receiver(composed, i, c)
        if idx is None and "EffectReceive" in sub_cols and receiver is not None and "EffectReceive" not in c:
            cp.changes.append(Change("EffectReceive", "", str(receiver), True))
        for fname, val in c.items():
            if (i, fname) in conflicts or (fname == "AddType" and (i, "EffectValue") in conflicts):
                continue
            if fname == "AddType" and (fname not in sub_cols or (idx is not None and norm_cell(old_row.get(fname)))):
                continue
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
    p.intro = [IntroNum(n.start, n.end, n.display, n.comp, n.field, key=n.key) for n in composed.numbers
               if n.field in (master_cols if n.comp is None else sub_cols)
               and not any(n.start < ph.plain_end and ph.plain_start < n.end for ph in composed.placeholders)]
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
            skipped = any(ch.field == n.field and not ch.checked and _is_unset(ch.old) for ch in plan.skill)
            out.append(None if skipped else make_ref(None, 0, n.field, n.display))
        else:
            at = pos_of.get(n.comp)
            cp = plan.comps[n.comp]
            skipped = any(ch.field == n.field and not ch.checked and _is_unset(ch.old) for ch in cp.changes)
            if at is None or skipped:
                out.append(None)        # 新組件沒勾：不轉，免得指到不存在的組件
            else:
                cid = final[at]
                out.append(make_ref(cid, final[:at + 1].count(cid), n.field, n.display, n.key))
    return out


def convert_intro(raw: str, plan: ApplyPlan, comp_rows: list[tuple[int, dict]]) -> str:
    """把勾選的數字換成 {顯示:參照}。"""
    refs = intro_refs(plan, comp_rows)
    return insert(raw, [(n.start, n.end, r) for n, r in zip(plan.intro, refs) if r])


def other_sub_lists(manager, table: str) -> dict[str, dict[str, list[dict]]]:
    """技能的其他子表（ExtraCostList…）→ {技能主鍵: {欄位: [列 dict…]}}。
    說明的「(消耗{3支:技能.ExtraCostList.Arrow}箭)」要讀消耗子表（2026-12-17）。"""
    shape = skill_shape(manager, table)
    if shape is None:
        return {}
    pk, sub_name, _fk = shape
    subs_cfg = (manager.config.get(table, {}) or {}).get("sub_tables", {}) or {}
    out: dict[str, dict[str, list[dict]]] = {}
    for full, sdf in manager.sub_tables.items():
        if not full.startswith(table + ".") or full == f"{table}.{sub_name}":
            continue
        name = full[len(table) + 1:]
        fk = (subs_cfg.get(name, {}) or {}).get("foreign_key") or pk
        if fk not in sdf.columns:
            continue
        for _i, r in sdf.iterrows():
            out.setdefault(str(r.get(fk)), {}).setdefault(name, []).append(dict(r))
    return out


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
    master = dict(df.loc[hits[0]])
    master.update(other_sub_lists(manager, table).get(str(pk_value), {}))
    return master, [dict(r) for _i, r in mine.iterrows()]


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
    review: list[str] = field(default_factory=list)
    narrative: list[str] = field(default_factory=list)   # 敘述句：整句沒有認得的詞，不算落差
    silent: list[tuple[str, str]] = field(default_factory=list)   # 資料有填、required 裡的欄位，說明沒寫到


def job_attack_types(rows) -> dict[str, str]:
    """職業 → 這個職業用過的 AdditionMode（多種用「、」連起來、照字母排；沒有攻擊技能 → 空字串）。
    給「依職業」的詞用：說明只寫「攻擊力」時，照職業判斷是近戰、遠程還是魔法。"""
    seen: dict[str, set] = {}
    for r in rows:
        job = norm_cell(r.get("Job"))
        if not job:
            continue
        modes = seen.setdefault(job, set())
        for part in re.split(r"[、,，/]", norm_cell(r.get("AdditionMode"))):
            if part.strip():
                modes.add(part.strip())
    return {job: "、".join(sorted(m)) for job, m in seen.items()}


def with_attack(master: dict, types: dict[str, str]) -> dict:
    """母列複本＋職業攻擊類型（ATTACK_KEY）。"""
    m = dict(master)
    m[ATTACK_KEY] = types.get(norm_cell(m.get("Job")), "")
    return m


def table_attack_types(manager, table: str) -> dict[str, str]:
    df = manager.tables.get(table)
    if df is None or "Job" not in df:
        return {}
    return job_attack_types(dict(r) for _i, r in df.iterrows())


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
    types = table_attack_types(manager, table)
    for i, row in df.iterrows():
        m = with_attack(dict(row), types)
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


def review_notes(c, pairs):
    """只提醒新組件缺少的資訊，不把未寫的數值當成 0 或建議倍率。"""
    notes = list(c.review)
    missing = {}
    for comp, idx in zip(c.components, pairs):
        if idx is not None:
            continue
        cid = comp[CID]
        if "EffectValue" not in comp:
            if cid in {"Damage", "ElementDamage", "MultipleDamage", "DotDamage", "Health", "HealthOverTime"}:
                missing.setdefault("倍率", []).append(_clabel(comp))
            elif cid in {"PassiveBuff", "ContinuanceBuff", "Debuff"}:
                missing.setdefault("效果數值", []).append(_clabel(comp))
        if cid in {"ContinuanceBuff", "PersistentZone", "DotDamage", "HealthOverTime"} and "EffectDurationTime" not in comp:
            missing.setdefault("持續時間", []).append(_clabel(comp))
    for key, labels in missing.items():
        notes.append("、".join(dict.fromkeys(labels)) + " 未寫" + key)
    return list(dict.fromkeys(notes))


def skill_catalog(records):
    """職業 → 完整技能名 → 技能 ID 集合。同名時不能任選一筆。"""
    catalog = {}
    for job, name, skill_id in records:
        if job and name and skill_id:
            catalog.setdefault(job, {}).setdefault(name, set()).add(skill_id)
    return catalog


def _main_damage_from_skill(c, master):
    """說明沒寫主傷害倍率時，用技能的 Damage 欄位（前 267 招主傷害的 EffectValue 都等於它；2026-12-20）。
    只補第一個 Damage／ElementDamage；記成規則預設值，既有資料有值就不提示改。"""
    value = _num(norm_cell(master.get("Damage")))
    if not value or value <= 0:
        return
    for i, comp in enumerate(c.components):
        if comp.get(CID) in ("Damage", "ElementDamage"):
            if "EffectValue" not in comp:
                comp["EffectValue"] = value
                c.assumed.add((i, "EffectValue"))
            return


def compose_skill(intro, rules, master, catalog):
    job = norm_cell(master.get("Job"))
    if catalog and job in catalog:
        # 詞庫的「消耗所有{技能}」靠同職業技能名稱找 ID；放在母列上，之後補數字（fill_intro）也用得到
        master[SKILLS_KEY] = catalog[job]
    c = compose(intro, rules, master)
    _main_damage_from_skill(c, master)
    if not catalog or job not in catalog or not re.search("強化|升級|提升.+的傷害", c.text):
        return c

    # 升級會覆蓋原技能，強化會把後續組件接到原技能。兩者不可互換。
    matches = []
    for name, ids in catalog[job].items():
        if name not in c.text:
            continue
        quoted = rf"(?:「{re.escape(name)}」|{re.escape(name)})"
        match = re.search(rf"(強化|升級){quoted}(?=的效果|[，,。；;\n]|$)|提升{quoted}的傷害", c.text)
        if not match:
            continue
        if len(ids) != 1 or master.get("SkillID") in ids:
            c.review.append(f"「{name}」同名或指向自身，請確認目標技能")
            continue
        target = next(iter(ids))
        matches.append((match, target))
        c.review.append(f"「{name}」對應 {target}，請確認強化或覆蓋的內容")
    if len(matches) != 1:
        return c
    match, target = matches[0]
    if match.group(1) == "升級":
        # UpgradeSkill.Bonus 另含原組件與序號，只有名稱時保留為預覽提示。
        return c

    if len(c.components) == 1 and c.components[0][CID] == "EnhanceSkill":
        c.components[0].setdefault("Bonus", target)
    elif not c.components and norm_cell(master.get("Characteristic")).lower() in ("false", "0"):
        # 僅在原文也有明寫增傷時組出完整的強化段，避免孤立的 EnhanceSkill。
        damage = re.search(r"提升(?:(\d+(?:\.\d+)?)%)?造成的傷害|造成的傷害提升", c.text[match.end():])
        if damage:
            buff = {CID: "PassiveBuff", IST: "EffectValue", "AddType": "Value", "TargetCount": 0}
            if damage.group(1):
                buff["EffectValue"] = float(damage.group(1)) / 100
                start = match.end() + damage.start(1)
                end = match.end() + damage.end(1) + 1
                c.numbers.append(NumRef(start, end, c.text[start:end], 1, "EffectValue"))
            c.components.extend([{CID: "EnhanceSkill", "Bonus": target}, buff])
            c.origins.extend([match.group(), damage.group()])
            for m, offset, title in [(match, 0, "EnhanceSkill"), (damage, match.end(), "PassiveBuff(EffectValue)")]:
                start = offset + m.start()
                clause = next(cl for cl in c.clauses if cl.start <= start < cl.end)
                clause.made.append(title)
                c.hits.append((start, offset + m.end(), title))
                c.narrative = [n for n in c.narrative if n[0] != clause.start]
                # 規則表把「強化…，造成的傷害提升」列為待確認；這裡認出是哪一招，就不再列
                c.unmatched = [u for u in c.unmatched if u[0] != clause.start]
                c.review = [r for r in c.review if not r.startswith(f"「{clause.text}」")]
                c.anchors.append((start, clause.end, [], start))
    return c


def _inert_rows(comp_rows) -> set:
    """遊戲用不到的列：第一個觸發前、沒屬性也沒數值的 PassiveBuff。
    被動只套用觸發前有屬性的增益（遊戲 PassiveSkillManager.LearnPassive），這種空列說明不用寫，比對也不算多出來。"""
    inert = set()
    for idx, r in comp_rows:
        cid = norm_cell(r.get(CID))
        if cid == TRIGGER:
            break
        if cid == "PassiveBuff" and not norm_cell(r.get(IST)) and norm_cell(r.get("EffectValue")) in ("", "0", "0.0"):
            inert.add(idx)
    return inert


class Required(set):
    """必寫欄位：集合裡是 (組件, 欄位)；by_status 記每個 (組件, 狀態, 欄位) 學到的結果，狀態看過就照它。
    targets 記人寫的說明裡，每種作用對象的列用了哪些目標詞（目標詞只有人數、沒標敵我）。"""
    def __init__(self, items=(), by_status=None, targets=None):
        super().__init__(items)
        self.by_status = dict(by_status or {})
        self.targets = dict(targets or {})      # 作用對象（EffectReceive）→ {目標詞寫法: 人用了幾次}
        self.target_comps: dict[str, list[int]] = {}    # 組件 → [有目標數的列數, 其中人寫了目標詞的列數]


def is_required(required, cid: str, st: str, f: str) -> bool:
    by = getattr(required, "by_status", {})
    if (cid, st, f) in by:
        return by[cid, st, f]
    return (cid, f) in required


def reconcile(items, rules, catalog=None, required=None) -> list[SkillReport]:
    """required＝{(組件, 欄位)}：資料有填、這段說明卻沒寫到的這些欄位列進 silent（從資料寫說明時用）。"""
    reports = []
    for row_idx, master, comp_rows, intro in items:
        c = compose_skill(intro, rules, master, catalog)
        pairs = pair_components(c.components, comp_rows, c.zone_alt)
        rows = dict(comp_rows)
        missing = [_ckey(comp) for comp, idx in zip(c.components, pairs) if idx is None]
        used = {idx for idx in pairs if idx is not None}
        inert = _inert_rows(comp_rows)
        extra = [_ckey(r) for idx, r in comp_rows if idx not in used and idx not in inert]
        conflicts = ref_conflicts(c, pairs, comp_rows)
        diffs = []
        for fname, val in c.skill_fields.items():
            if (None, fname) in conflicts:
                continue
            if fname in master and _field_change(fname, val, master.get(fname)) is not None:
                diffs.append(("技能", fname, norm_cell(val), norm_cell(master.get(fname))))
        all_conds = [x for _i, r in comp_rows for x in _items(r.get("ConditionOR"))]
        for k, (comp, idx) in enumerate(zip(c.components, pairs)):
            if idx is None:
                continue
            for fname, val in comp.items():
                if fname == CID or fname not in rows[idx] or (k, fname) in c.assumed or (k, fname) in conflicts:
                    continue            # 規則預設值不是說明寫的，不拿來要人改 Data
                if fname == "ConditionOR":
                    for v in (val if isinstance(val, list) else _items(val)):
                        if not _cond_present(v, all_conds):
                            diffs.append((_clabel(comp), fname, v, norm_cell(rows[idx].get(fname))))
                    continue
                if _field_change(fname, val, rows[idx].get(fname)) is not None:
                    diffs.append((_clabel(comp), fname, norm_cell(val), norm_cell(rows[idx].get(fname))))
        silent = []
        if required:
            for comp, idx in zip(c.components, pairs):
                if idx is None:
                    continue
                cid = norm_cell(rows[idx].get(CID))
                st = norm_cell(rows[idx].get(IST))
                silent += [(_clabel(rows[idx]), f) for f, v in rows[idx].items()
                           if is_required(required, cid, st, f) and f not in comp and not _is_unset(v)]
        unmatched = [u[2] for u in c.unmatched] + list(conflicts.values())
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
                                   review_notes(c, pairs) + list(conflicts.values()), [n[2] for n in c.narrative],
                                   silent))
    return reports


def unmatched_ranking(reports: list[SkillReport]) -> list[tuple[str, int]]:
    cnt = {}
    for r in reports:
        for s in r.unmatched:
            cnt[s] = cnt.get(s, 0) + 1
    return sorted(cnt.items(), key=lambda kv: (-kv[1], kv[0]))
