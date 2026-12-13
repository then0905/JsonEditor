"""HLO 擴充：從 Data 把數字補進說明（直接寫成 {顯示:參照} 佔位符）。

規則檔第三張表「數值寫法」決定：哪種組件（＋AddType）的哪個欄位要補、寫成 % ／ 點 ／ 秒、放在名稱前或句尾。
說明裡已經寫了數字的不重複補；寫成純文字、又和 Data 一樣的數字直接換成佔位符（converted）。
和 Data 不一樣的純文字數字不動，留給說明對帳處理。Data 有、說明卻沒提到的組件列在 not_mentioned，留給人補。
"""
from __future__ import annotations

from dataclasses import dataclass, field

from .intro_apply import norm_cell, pair_components
from .intro_placeholders import _fmt, edit_at, insert, make_ref, parse_ref
from .intro_rules import FILL_UNITS, FillRule, RuleSet, compose

CID = "SkillComponentID"


@dataclass
class FillResult:
    text: str
    inserted: list[str] = field(default_factory=list)                  # 補上的顯示文字（例「110%」）
    not_mentioned: list[tuple[str, str]] = field(default_factory=list)  # (組件, 狀態)：Data 有、說明沒提到
    converted: list[str] = field(default_factory=list)                 # 原本是純文字、換成佔位符的數字


def _to_float(v):
    if v is None or isinstance(v, bool):
        return None
    try:
        f = float(str(v).strip())
    except ValueError:
        return None
    return None if f != f else f


def _rules_for(row: dict, fills: list[FillRule]) -> list[FillRule]:
    """每個欄位挑一條：AddType 完全相同的優先，再來「*」。"""
    cid, add = norm_cell(row.get(CID)), norm_cell(row.get("AddType"))
    best: dict[str, FillRule] = {}
    for fr in fills:
        if fr.component != cid:
            continue
        if fr.addtype == add:
            best[fr.field] = fr
        elif fr.addtype == "*" and fr.field not in best:
            best[fr.field] = fr
    return list(best.values())


def fill_intro(raw: str, master: dict, comps: list[dict], rules: RuleSet) -> FillResult:
    """raw＝現在的說明（可含佔位符）；comps＝這筆技能的組件（資料順序）。"""
    c = compose(raw, rules, master)
    pairs = pair_components(c.components, list(enumerate(comps)))
    have = {(n.comp, n.field) for n in c.numbers}
    items, shown, deletes = [], [], []
    referenced = {(ref.target, ref.index, ref.field) for ph in c.placeholders
                  if (ref := parse_ref(ph.ref, ph.display)) and not ref.is_skill}
    durations = set()
    zone_times = {x.get("EffectDurationTime") for x in c.components if x[CID] == "PersistentZone"}
    for k, idx in enumerate(pairs):
        if idx is None or k >= len(c.anchors):
            continue
        row = comps[idx]
        cid = norm_cell(row.get(CID))
        nth = sum(1 for r in comps[:idx + 1] if norm_cell(r.get(CID)) == cid)
        name_pos, clause_end, degree = c.anchors[k]
        for fr in _rules_for(row, rules.fills):
            if (cid, nth, fr.field) in referenced or (k, fr.field) in have or fr.field in c.components[k]:
                continue                    # 說明已經寫了這個數字（含「180秒內」這種整招共用的）
            v = _to_float(row.get(fr.field))
            if not v:
                continue
            if fr.field == "EffectDurationTime":
                if v < 0 or (clause_end, v) in durations or (cid in {"DotDamage", "HealthOverTime", "Debuff"} and v in zone_times):
                    continue  # -1 不是一秒；同句同時間只補一次
                durations.add((clause_end, v))
            display = _fmt(abs(v) * FILL_UNITS[fr.unit]) + fr.unit      # 絕對值：增減由「提升／降低」表達
            ph = f"{{{display}:{make_ref(cid, nth, fr.field, display)}}}"
            if fr.position == "名稱前":
                items.append((name_pos, ph))
                deletes += degree           # 數字取代程度詞（較高的、大量、稍微…）
            else:
                items.append((clause_end, "，持續" + ph))
            shown.append(display)
    used = {p for p in pairs if p is not None}
    missing = []
    for i, row in enumerate(comps):
        if i in used:
            continue
        if any(_to_float(row.get(f)) for f in ("EffectValue", "EffectDurationTime")):
            missing.append((norm_cell(row.get(CID)), norm_cell(row.get("InfluenceStatus"))))
    raw2, converted = _convert_plain(raw or "", c, pairs, master, comps)
    return FillResult(edit_at(raw2, items, deletes) if items else raw2, shown, missing, converted)


def _same(a, b) -> bool:
    fa, fb = _to_float(a), _to_float(b)
    return fa is not None and fb is not None and abs(abs(fa) - abs(fb)) < 1e-9


def _convert_plain(raw: str, c, pairs, master: dict, comps: list[dict]) -> tuple[str, list[str]]:
    """說明裡認得、還是純文字的數字：和 Data 一樣就包成佔位符（只加括號，純文字座標不變）。"""
    placed = [(p.plain_start, p.plain_end) for p in c.placeholders]
    conv, shown = [], []
    for n in c.numbers:
        if any(n.start < e and s < n.end for s, e in placed):
            continue
        if n.comp is None:
            if n.field in master and _same(c.skill_fields.get(n.field), master.get(n.field)):
                conv.append((n.start, n.end, make_ref(None, 0, n.field, n.display)))
                shown.append(n.display)
            continue
        idx = pairs[n.comp] if n.comp < len(pairs) else None
        if idx is None or not _same(c.components[n.comp].get(n.field), comps[idx].get(n.field)):
            continue
        cid = norm_cell(comps[idx].get(CID))
        nth = sum(1 for r in comps[:idx + 1] if norm_cell(r.get(CID)) == cid)
        conv.append((n.start, n.end, make_ref(cid, nth, n.field, n.display)))
        shown.append(n.display)
    return (insert(raw, conv) if conv else raw), shown


# ── 整張表 ────────────────────────────────────────────────────────────────
@dataclass
class FillItem:
    skill_id: str
    row_idx: int
    intro_key: str
    before: str
    after: str
    inserted: list[str]
    checked: bool = True
    converted: list[str] = field(default_factory=list)   # 純文字換成佔位符的數字


@dataclass
class MissingComp:
    skill_id: str
    row_idx: int
    component: str
    status: str


def plan_fill_all(manager, table: str, rules: RuleSet) -> tuple[list[FillItem], list[MissingComp]]:
    """整張表每筆技能算一次「補完的說明」：有改到的列進 items；Data 有、說明沒提到的列進 missing。"""
    from .intro_apply import skill_shape, table_attack_types, with_attack
    from .intro_sync import read_intro
    shape = skill_shape(manager, table)
    if shape is None:
        return [], []
    pk, sub, fk = shape
    df = manager.tables[table]
    sdf = manager.sub_tables[f"{table}.{sub}"]
    by_skill: dict[str, list[dict]] = {}
    for _i, r in sdf.iterrows():
        by_skill.setdefault(str(r.get(fk)), []).append(dict(r))
    items, missing = [], []
    types = table_attack_types(manager, table)
    for i, row in df.iterrows():
        m = with_attack(dict(row), types)
        sid = norm_cell(m.get(pk))
        comps = by_skill.get(str(m.get(pk)), [])
        key = norm_cell(m.get("Intro"))
        raw = read_intro(manager, table, key)
        if not comps or not raw:
            continue
        res = fill_intro(raw, m, comps, rules)
        if res.text != raw:
            items.append(FillItem(sid, int(i), key, raw, res.text, res.inserted, converted=res.converted))
        missing += [MissingComp(sid, int(i), cid, st) for cid, st in res.not_mentioned]
    return items, missing


def apply_fill(manager, table: str, items: list[FillItem]) -> int:
    """把勾選的補完說明寫回文字檔；回傳寫了幾筆。"""
    from .intro_sync import write_intro
    n = 0
    for it in items:
        if it.checked and write_intro(manager, table, it.intro_key, it.after):
            n += 1
    return n
