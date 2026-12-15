"""HLO 擴充：從 Data 把數字補進說明（直接寫成 {顯示:參照} 佔位符）。

規則檔第三張表「數值寫法」決定：哪種組件（＋AddType）的哪個欄位要補、寫成 % ／ 點 ／ 秒、放在名稱前或句尾。
說明裡已經寫了數字的不重複補；寫成純文字、又和 Data 一樣的數字直接換成佔位符（converted）。
和 Data 不一樣的純文字數字不動，留給說明公式化健檢處理。Data 有、說明卻沒提到的組件列在 not_mentioned，留給人補。
"""
from __future__ import annotations

from dataclasses import dataclass, field

from .intro_apply import norm_cell, pair_components
import re

from .intro_placeholders import _fmt, edit_at, insert, keyed_value, make_ref, parse_ref
from .intro_rules import DEGREE, FILL_UNITS, PERCENT_POINT, FillRule, RuleSet, compose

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
    """每個欄位挑一條：狀態完全相同的最優先，再來組件、AddType 完全相同的，最後「*」。"""
    cid, add, st = norm_cell(row.get(CID)), norm_cell(row.get("AddType")), norm_cell(row.get("InfluenceStatus"))
    best: dict[str, FillRule] = {}
    rank = {}
    for fr in fills:
        if fr.component not in (cid, "*"):
            continue
        if fr.addtype not in (add, "*") or fr.status not in (st, "*"):
            continue
        r = (fr.status == st) * 4 + (fr.component == cid) * 2 + (fr.addtype == add)   # 狀態 > 組件 > AddType > 「*」
        if r >= rank.get(fr.field, -1):
            best[fr.field], rank[fr.field] = fr, r
    return list(best.values())


def _value(v_holder: dict, fname: str):
    """「ConditionOR.Random」→ 清單裡 Random_0.3 的 0.3；一般欄位就是那格的數字。"""
    field_name, _, key = fname.partition(".")
    return keyed_value(v_holder.get(field_name), key) if key else _to_float(v_holder.get(field_name))


_CLAUSE_EDGE = re.compile(r"[，。；,;!！?？\n]")
_SENTENCE_EDGE = re.compile(r"[。！？!?\n]")
_DAMAGES = {"Damage", "ElementDamage", "DotDamage", "MultipleDamage"}


def _said_in_sentence(text: str, at: int, display: str) -> bool:
    """at 所在的那一整句（句號為界）已經寫了一樣的秒數（「持續10秒」）。「180秒內」那種另外算。"""
    lo = max((m.end() for m in _SENTENCE_EDGE.finditer(text, 0, at)), default=0)
    hi = next((m.start() for m in _SENTENCE_EDGE.finditer(text, at)), len(text))
    return re.search(r"(?<![\d.])" + re.escape(display) + r"(?!內)", text[lo:hi]) is not None


def _later_degree(text: str, start: int, end: int, degrees: list[str], others: list[int]):
    """傷害名稱後面、同一句裡的「較高／小量…傷害」：回傳程度詞的 (起, 迄)；中間隔著別的組件名稱就不算。"""
    stop = min([p for p in others if start < p < end], default=end)
    for i in range(start, stop):
        for d in degrees:
            if text.startswith(d, i):
                rest = text[i + len(d):min(i + len(d) + 6, end)]
                if "傷害" in rest.split("、")[0]:
                    return i, i + len(d)
    return None


def _anchor_pos(text: str, name_pos: int, clause_end: int, anchor: str):
    """同一句裡 anchor 那段字的位置：名稱前最近的那個優先，沒有再找名稱後的；都沒有回 None。"""
    starts = [m.end() for m in _CLAUSE_EDGE.finditer(text, 0, name_pos)]
    lo = starts[-1] if starts else 0
    before = [m.start() for m in re.finditer(re.escape(anchor), text[lo:name_pos])]
    if before:
        return lo + before[-1]
    i = text.find(anchor, name_pos, clause_end)
    return None if i < 0 else i


def fill_intro(raw: str, master: dict, comps: list[dict], rules: RuleSet, externals=None) -> FillResult:
    """raw＝現在的說明（可含佔位符）；comps＝這筆技能的組件（資料順序）；
    externals(前綴, 主鍵)＝別的表的值（數值寫法 Field 寫「設定.TrapInstallTime」時用）。"""
    c = compose(raw, rules, master)
    pairs = pair_components(c.components, list(enumerate(comps)))
    have = {(n.comp, n.field + (f".{n.key}" if n.key else "")) for n in c.numbers}
    items, shown, deletes = [], [], []
    referenced = {(ref.target, ref.index, ref.field + (f".{ref.key}" if ref.key else "")) for ph in c.placeholders
                  if (ref := parse_ref(ph.ref, ph.display)) and not ref.is_skill}
    durations = set()
    zone_times = {x.get("EffectDurationTime") for x in c.components if x[CID] == "PersistentZone"}
    degrees = sorted((w.word for w in rules.words if w.kind == DEGREE), key=len, reverse=True)
    for k, idx in enumerate(pairs):
        if idx is None or k >= len(c.anchors):
            continue
        row = comps[idx]
        cid = norm_cell(row.get(CID))
        nth = sum(1 for r in comps[:idx + 1] if norm_cell(r.get(CID)) == cid)
        name_pos, clause_end, degree, name_end = c.anchors[k]
        beside = id(c.components[k]) not in c.no_fill     # _Slot=-：名稱旁不插數字
        for fr in _rules_for(row, rules.fills):
            if fr.position != "句尾" and not beside:
                continue
            ext = _EXT_FIELD.fullmatch(fr.field)
            if ext:
                _fill_external(c, fr, ext.group(1), ext.group(2), externals, name_pos, items, deletes, shown)
                continue
            if (cid, nth, fr.field) in referenced or (k, fr.field) in have or _value(c.components[k], fr.field) is not None:
                continue                    # 說明已經寫了這個數字（含「180秒內」這種整招共用的）
            v = _value(row, fr.field)
            if not v:
                continue
            if fr.field == "EffectDurationTime":
                if v < 0 or (clause_end, v) in durations or (cid in {"DotDamage", "HealthOverTime", "Debuff"} and v in zone_times):
                    continue  # -1 不是一秒；同句同時間只補一次
                durations.add((clause_end, v))
            num = _fmt(abs(v) * FILL_UNITS[fr.unit])                    # 絕對值：增減由「提升／降低」表達
            point = fr.unit == PERCENT_POINT                             # 格擋率：{15:…}% ，% 在括號外
            display = num + ("%" if point else fr.unit)
            if fr.field == "EffectDurationTime" and _said_in_sentence(c.text, clause_end, display):
                continue    # 同一句已經寫了「持續10秒」：不再每個效果各補一次（Swashbuckler_17）
            fname, _, key = fr.field.partition(".")
            inner = num if point else display
            ph = f"{{{inner}:{make_ref(cid, nth, fname, inner, key)}}}" + ("%" if point else "")
            if fr.position == "指定字前":
                at = _anchor_pos(c.text, name_pos, clause_end, fr.anchor)
                if at is None:
                    continue                # 這句沒寫「機率」這類字：不補，留給 not_mentioned／人工
                items.append((at, ph))
            elif fr.position == "名稱後":
                at = name_end + len(fr.anchor) if fr.anchor and c.text.startswith(fr.anchor, name_end) else name_end
                items.append((at, ph))         # 筆記寫法「灼傷x x秒」；Anchor 緊接在後就放它後面（擊退目標x距離）
                after = next((d for d in degrees if c.text.startswith(d, at)), None)
                if after:                       # 「擊退一小段距離」→ 數字換掉程度詞（Mage_4）
                    deletes.append((at, at + len(after)))
            elif fr.position == "名稱前":
                later = None if degree or cid not in _DAMAGES else _later_degree(
                    c.text, name_pos, clause_end, degrees, [a[0] for j, a in enumerate(c.anchors) if j != k])
                if later:                   # 「使用突刺的話會有較高傷害」→ 數字換掉「較高」（Rogue_2）
                    items.append((later[0], ph))
                    deletes.append(later)
                    shown.append(display)
                    continue
                items.append((name_pos, ph))
                deletes += degree           # 數字取代程度詞（較高的、大量、稍微…）
            else:
                items.append((clause_end, "，持續" + ph))
            shown.append(display)
    tails = [t for sr in rules.sentences if (t := _sentence_text(sr, c, pairs, comps, referenced))]
    shown += tails
    used = {p for p in pairs if p is not None}
    missing = []
    for i, row in enumerate(comps):
        if i in used:
            continue
        if any(_to_float(row.get(f)) for f in ("EffectValue", "EffectDurationTime")):
            missing.append((norm_cell(row.get(CID)), norm_cell(row.get("InfluenceStatus"))))
    raw2, converted = _convert_plain(raw or "", c, pairs, master, comps)
    items, deletes = _move_misplaced(raw or "", c, items, deletes)
    out = edit_at(raw2, items, deletes) if items else raw2
    for t in tails:                             # 補句接在最後（同一句尾補的「，持續N秒」之後）
        out = out.rstrip()
        out += ("" if out.endswith("。") else "。") + t + "。"
    return FillResult(out, shown, missing, converted)


_EXT_FIELD = re.compile(r"([^\x00-\x7f.#]+)\.([A-Za-z_]\w*)")


def _fill_external(c, fr, prefix: str, key: str, externals, name_pos: int, items, deletes, shown):
    """數字來自別的表（設定.TrapInstallTime → GameSetting 的 TrapInstallTime）：
    說明已經寫了同值的純文字就包成佔位符，沒寫就插進去；值不一樣的純文字不動。"""
    from .intro_placeholders import parse_ref
    for ph in c.placeholders:
        r = parse_ref(ph.ref, ph.display)
        if r is not None and r.is_external and (r.target, r.field) == (prefix, key):
            return
    v = _to_float(externals(prefix, key)) if externals else None
    if v is None:
        return
    display = _fmt(abs(v) * FILL_UNITS[fr.unit]) + fr.unit
    ph = f"{{{display}:{prefix}.{key}}}"
    if fr.position == "指定字前":
        at = c.text.find(fr.anchor, name_pos)
        at = c.text.find(fr.anchor) if at < 0 else at
        if at < 0:
            return
    else:
        at = name_pos
    m = re.search(r"(\d+(?:\.\d+)?)\s*" + re.escape(fr.unit) + r"\s*$", c.text[:at])
    if m:
        if abs(float(m.group(1)) - abs(v) * FILL_UNITS[fr.unit]) > 1e-9:
            return                                  # 和設定不一樣：留給人看
        deletes.append((m.start(), at))
        at = m.start()
    items.append((at, ph))
    shown.append(display)


def _sentence_text(sr, c, pairs, comps: list[dict], referenced: set) -> str:
    """補句範本：Data 第一個該組件有值、說明卻沒寫到 → 範本填上佔位符；不用補回 ""。"""
    idx = next((i for i, r in enumerate(comps) if norm_cell(r.get(CID)) == sr.component), None)
    if idx is None:
        return ""
    names = [f"{f}.{k}" if k else f for f, k, _u in sr.slots]
    vals = [_value(comps[idx], n) for n in names]
    if not vals[0] or any(v is None for v in vals):
        return ""
    k = next((k for k, ix in enumerate(pairs) if ix == idx), None)
    if (sr.component, 1, names[0]) in referenced or (k is not None and _value(c.components[k], names[0]) is not None):
        return ""                               # 說明已經寫了（別的寫法也算）
    out, pos = [], 0
    from .intro_rules import _SLOT_RX
    for m, v, (fld, key, unit) in zip(_SLOT_RX.finditer(sr.sentence), vals, sr.slots):
        display = _fmt(abs(v) * FILL_UNITS[unit]) + unit
        out += [sr.sentence[pos:m.start()], f"{{{display}:{make_ref(sr.component, 1, fld, display, key)}}}"]
        pos = m.end()
    return "".join(out) + sr.sentence[pos:]


def _move_misplaced(raw: str, c, items: list, deletes: list):
    """佔位符緊貼在別的組件名稱前、自己的名稱卻在別處（Chaser_15「獲得{0.3點:…#2}最大生命加成、生命回復量」）：
    搬到自己名稱前，原位留給那個組件補數字。"""
    items, deletes = list(items), list(deletes)
    names = [a[0] for a in c.anchors]
    for n in c.numbers:
        if n.comp is None or n.comp >= len(names):
            continue
        ph = next((p for p in c.placeholders if p.plain_start <= n.start < p.plain_end), None)
        if ph is None or names[n.comp] in (ph.plain_end, ph.plain_start):
            continue
        if not any(j != n.comp and at == ph.plain_end for j, at in enumerate(names)):
            continue
        deletes.append((ph.plain_start, ph.plain_end))
        items.append((names[n.comp], raw[ph.raw_start:ph.raw_end]))
    return items, deletes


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
        fname = n.field + (f".{n.key}" if n.key else "")
        if idx is None or not _same(_value(c.components[n.comp], fname), _value(comps[idx], fname)):
            continue
        cid = norm_cell(comps[idx].get(CID))
        nth = sum(1 for r in comps[:idx + 1] if norm_cell(r.get(CID)) == cid)
        conv.append((n.start, n.end, make_ref(cid, nth, n.field, n.display, n.key)))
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
    from .intro_sync import external_lookup, read_intro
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
    ext = external_lookup(manager, rules)
    for i, row in df.iterrows():
        m = with_attack(dict(row), types)
        sid = norm_cell(m.get(pk))
        comps = by_skill.get(str(m.get(pk)), [])
        key = norm_cell(m.get("Intro"))
        raw = read_intro(manager, table, key)
        if not comps or not raw:
            continue
        res = fill_intro(raw, m, comps, rules, ext)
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
