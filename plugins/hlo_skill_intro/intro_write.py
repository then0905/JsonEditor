"""從資料寫出說明（不碰 Qt）。

詞庫本來是「說明 → 資料」：拆詞、組組件。這裡反過來，照一列組件在詞庫裡找能組出它的詞，
組成句子；數字一律交給 intro_fill.fill_intro 放成佔位符，寫得對不對一律用 intro_apply.reconcile
組回去比對。說法有好幾種時，用人寫的說明裡最常用的那種（word_usage）。
"""
from __future__ import annotations

import itertools
import re
from collections import Counter
from dataclasses import dataclass, field

from .intro_apply import (CID, IST, _ckey, _clabel, _inert_rows, _is_unset, _items, compose_skill, norm_cell,
                          reconcile, same_value)
from .intro_fill import fill_intro
from .intro_placeholders import _fmt, strip
from .intro_rules import (ZONE_IN, _BUFFS, _LOWER, TEAM, ATTACK_KEY, JOB_STAT, NEEDS_REWRITE, PENDING, SKILL_SLOT, SKILLS_KEY, RuleSet, Word,
                          _attack_of, _extra_value, _meta, _replace, area_names, job_map, skill_rule_active, tokenize)

EFFECT = "效果"
_SKIP_KINDS = {NEEDS_REWRITE, PENDING, "忽略"}
_NUM_SLOT = re.compile(r"\{[^{}]*\}")
_PER_KIND = 2           # 組合裡「@詞類」（不是狀態那格）每種最多試幾個詞
_MAX_COMBOS = 40
_MAX_TRIES = 12         # 每列最多試幾種寫法（組回驗證很花時間）
_PAIR_TRIES = 3         # 和下一列合成一句時，兩邊各試幾種
_JOIN = "，"
_BODY = "\x01"        # 候選裡效果句本體開始的位置（目標詞插在這裡）
MULTI_HIT = "多段"
_HITS = ("Damage", "MultipleDamage")


class Usage(dict):
    """詞（Word.order）→ 在人寫的說明裡出現幾次。
    comma／attached＝後面緊接逗號／緊接別的詞的次數（照習慣決定要不要加逗號；接故事字的不算）。"""

    def __init__(self, *a, **kw):
        super().__init__(*a, **kw)
        self.comma: dict[int, int] = {}
        self.attached: dict[int, int] = {}


def word_usage(texts: list[str], rules: RuleSet) -> Usage:
    """每個詞（Word.order）在這些說明裡被拆出幾次。"""
    usage = Usage()
    for raw in texts:
        text, _phs = strip(raw or "")
        toks = tokenize(text, rules, areas=area_names(text, rules))
        starts = {t.start for t in toks}
        for tok in toks:
            o = tok.word.order
            usage[o] = usage.get(o, 0) + 1
            if text[tok.end:tok.end + 1] in ("，", ","):
                usage.comma[o] = usage.comma.get(o, 0) + 1
            elif tok.end in starts:
                usage.attached[o] = usage.attached.get(o, 0) + 1
    return usage


REQUIRED_SHARE = 0.9     # 資料有填時，人寫的說明至少這個比例有寫到，才算「一定要寫」


def learn_required(items, rules: RuleSet, catalog=None) -> set[tuple[str, str]]:
    """從人寫的說明學：資料有填這個欄位時，說明幾乎每次都寫到（≥ REQUIRED_SHARE）的 (組件, 欄位)；
    也照狀態分開記（失明效果從來不寫數值，就不要求），寫說明時狀態看過就照狀態的結果。
    從資料寫說明時這些欄位一定要寫到（沒寫到強化哪一招的「祭司授權的治癒術」會被擋下）；
    人常常不寫的（觸發效果的目標數）不要求。"""
    from .intro_apply import Required, _is_unset, pair_components
    seen, wrote, seen_st, wrote_st = Counter(), Counter(), Counter(), Counter()
    targets: dict[str, Counter] = {}
    target_comps: dict[str, list[int]] = {}
    for _r, master, comps, text in items:
        if not text or not comps:
            continue
        c = compose_skill(text, rules, dict(master), catalog)
        pairs = pair_components(c.components, comps, c.zone_alt)
        got = {idx: comp for comp, idx in zip(c.components, pairs) if idx is not None}
        rows_by = dict(comps)
        for k, idx in enumerate(pairs):
            if idx is not None and not _is_unset(rows_by[idx].get("TargetCount")):
                tc = target_comps.setdefault(norm_cell(rows_by[idx].get(CID)), [0, 0])
                tc[0] += 1
                tc[1] += k in c.target_words
        for k, said in c.target_words.items():
            if k < len(pairs) and pairs[k] is not None:
                rec = norm_cell(rows_by[pairs[k]].get("EffectReceive"))
                targets.setdefault(rec, Counter())[_target_key(said)] += 1
        for idx, row in comps:
            if idx not in got:
                continue
            cid, st = norm_cell(row.get(CID)), norm_cell(row.get(IST))
            for f, v in row.items():
                if f == CID or _is_unset(v):
                    continue
                seen[cid, f] += 1
                wrote[cid, f] += f in got[idx]
                seen_st[cid, st, f] += 1
                wrote_st[cid, st, f] += f in got[idx]

    def need(w, n):
        return bool(w) and w >= REQUIRED_SHARE * n
    req = Required({k for k, n in seen.items() if need(wrote[k], n)},
                   {k: need(wrote_st[k], n) for k, n in seen_st.items()}, targets)
    req.target_comps = target_comps
    return req


def _target_key(text: str) -> str:
    """目標詞的寫法（數字換回 {N}）：「3名敵人」和詞「{N}名敵人」算同一個。"""
    return re.sub(r"\d+(?:\.\d+)?", "{N}", text)

def _comma_after(words: list[Word], usage) -> bool:
    """這些詞後面通常接逗號嗎：緊接別的詞比接逗號多才不加（沒統計就加）。"""
    comma, attached = getattr(usage, "comma", {}), getattr(usage, "attached", {})
    return sum(attached.get(w.order, 0) for w in words) <= sum(comma.get(w.order, 0) for w in words)


# ── 一列組件 → 候選寫法 ─────────────────────────────────────────────────
def _is_num(v) -> bool:
    """數字或空白（空白＝0）。"""
    if norm_cell(v) == "":
        return True
    try:
        float(norm_cell(v))
        return True
    except ValueError:
        return False


def _extra_ok(word: Word, comp: dict, x: str | None = None, loose: bool = False) -> bool:
    """詞的 Extra（底線開頭的設定除外）每一格都要和資料相符；x＝詞裡數字填的值。
    loose＝數字欄位不同也放行（排在後面試，讀回驗證決定）。"""
    for k, op, v in word.extra:
        if k.startswith("_"):
            continue
        v = str(v)
        if x is not None:
            v = v.replace("{x}", x).replace("{N}", x)
        if op == "+=":
            have = _items(comp.get(k)) + (_items(comp.get("ConditionAND")) if k == "ConditionOR" else [])
            if not any(i == v or same_value(i, v) for i in have):     # 條件寫在 ConditionAND（裝備弩＋命中）也算
                return False
        elif not same_value(comp.get(k), v) and not (loose and _is_num(comp.get(k)) and _is_num(v)):
            return False        # 寬鬆只放過數字不同（目標數）；技能 ID 這種「是誰」的值一定要一樣
    return True


def _number_text(word: Word, comp: dict, points=frozenset()) -> str | None:
    """有數字的詞（{x}%、{N}秒）：從資料取那個數字（顯示用；百分比 ×100）。取不到回 None。
    points＝數值寫法標「百分點」的狀態（資料 15＝15%）：EffectValue 不乘 100。"""
    meta = _meta(word)
    fname = meta.get("_NumberTo") or meta.get("_ChanceTo")
    val = None
    if fname:
        val = comp.get(str(fname))
    else:
        for k, _op, v in word.extra:          # 「Bonus=RatioPrev_{x}」→ 從 Bonus 的 RatioPrev_0.3 取 0.3
            if not isinstance(v, str) or not ("{x}" in v or "{N}" in v):
                continue
            field_name = k.lstrip("_") if k.lstrip("_") in comp else k
            pat = re.escape(v).replace(re.escape("{x}"), r"(-?\d+(?:\.\d+)?)").replace(re.escape("{N}"), r"(-?\d+(?:\.\d+)?)")
            hit = next((m for i in _items(comp.get(field_name)) if (m := re.fullmatch(pat, i))), None)
            if hit:
                return hit.group(1)
        val = comp.get("EffectValue")
    try:
        f = abs(float(norm_cell(val)))
    except ValueError:
        return None
    as_points = norm_cell(comp.get(IST)) in points and str(fname or "EffectValue") == "EffectValue"
    return _fmt(f * 100 if word.percent and not as_points else f)


def _expand(word: Word, master: dict) -> list[tuple[Word, str]]:
    """→ [(詞, 寫進說明的字)]：{技能} 換成同職業的技能名稱（Extra 的 {技能} 換成 ID）。"""
    if not word.skill_slot:
        return [(word, word.word)]
    out = []
    for name, ids in sorted((master.get(SKILLS_KEY) or {}).items()):
        if len(ids) != 1:
            continue
        sid = next(iter(ids))
        extra = [(k, op, v.replace(SKILL_SLOT, sid) if isinstance(v, str) else v) for k, op, v in word.extra]
        w = Word(**{**word.__dict__, "extra": extra, "skill_slot": ()})
        out.append((w, word.skill_slot[0] + name + word.skill_slot[1]))
    return out


def _effect_candidates(comp: dict, rules: RuleSet, master: dict, loose: bool = False) -> list[tuple[list[Word], str]]:
    cid, st = norm_cell(comp.get(CID)), norm_cell(comp.get(IST))
    out = []
    for w in rules.words:
        if w.kind != EFFECT:
            continue
        own = (cid, f"{cid}:{st}" if st else cid)
        if w.value not in own and own[1] not in [p.strip() for p in w.value.split("+")][:1]:
            continue            # 一個詞代表 A＋B 兩個組件：寫 A 那列時用它，B 由讀回帶出
        if w.has_number and any(re.search(r"\{[xN]\}", str(_meta(w).get(a) or "")) for a in _ATTACH):
            continue            # 數字是 Bonus 某一項的（每次指令結束後{N}秒內 → Interval_{N}）：只當尾句寫
        for word, text in _expand(w, master):
            x = None
            if word.has_number:
                x = _number_text(word, comp, rules.percent_points())
                if x is None:
                    continue
                text = _NUM_SLOT.sub(x, text, count=1)
            if _extra_ok(word, comp, x, loose):
                needs = [n for n in str(_meta(word).get("_Requires") or "").split("|") if n]   # 陷阱|地雷：任一個
                if needs and not any(n in text for n in needs):
                    # 詞要求前文有某個字（減少冷卻要「擊中」）：用詞庫裡含這個字的忽略詞寫在前面，沒有就直接寫那個字
                    for need in needs:
                        out += [([word], g.word + text) for g in rules.words if g.kind == "忽略" and need in g.word]
                        out.append(([word], need + text))  # 沒有那種詞：直接寫要求的字（陷阱最多安裝10個）
                out.append(([word], text))
    return out


def _status_words(kind: str, key: str, st: str, rules: RuleSet, master: dict) -> list[Word]:
    """組合的狀態那格：詞類是 kind、值（或 Extra 的 key）＝ st 的詞；屬性另外看「依職業」的詞。"""
    out = []
    for w in rules.words:
        if w.has_number or w.skill_slot or w.area_slot:
            continue
        if w.kind == kind:
            val = _extra_value(w, key) if key else w.value
            if val is not None and str(val) == st:
                out.append(w)
        elif w.kind == JOB_STAT and kind == "屬性":
            # 依職業的詞：照這招的攻擊類型；隊友的增益另有「隊伍」那種（命中值：隊伍→Hit），讀回驗證決定
            attack, _cands = _attack_of(master, job_map(w.value))
            mapping = job_map(w.value)
            vals = [_extra_value(w, key)] if key else [mapping.get(attack), mapping.get(TEAM)]
            if any(val is not None and str(val) == st for val in vals):
                out.append(w)
    return out


def _by_usage(words: list[Word], usage: dict[int, int]) -> list[Word]:
    return sorted(words, key=lambda w: (-usage.get(w.order, 0), w.order))


def _combo_candidates(comp: dict, rules: RuleSet, master: dict, usage: dict[int, int]) -> list[tuple[list[Word], str]]:
    cid, st = norm_cell(comp.get(CID)), norm_cell(comp.get(IST))
    by_text = {}
    for w in rules.words:
        by_text.setdefault(w.word, w)
    out = []
    for cb in rules.combos:
        if cb.component != cid:
            continue
        if cb.status and not cb.status.startswith("@") and cb.status != st:
            continue
        if cb.status.startswith("@") and not st:
            continue
        choices = []
        for kind, val in cb.needs:
            if kind == "word":
                ws = [by_text.get(t) or Word(t, "") for t in sorted(val)]
                choices.append(_by_usage(ws, usage))
            elif cb.status.startswith("@") and val == cb.status_kind:
                choices.append(_by_usage(_status_words(val, cb.status_key, st, rules, master), usage))
            else:
                ws = [w for w in rules.words if w.kind == val and not (w.has_number or w.skill_slot or w.area_slot)]
                choices.append(_by_usage(ws, usage)[:_PER_KIND])
        if not all(choices):
            continue
        for pick in itertools.islice(itertools.product(*choices), _MAX_COMBOS):
            out.append((list(pick), "".join(w.word for w in pick)))
    return out


def _before_skill_rules(comp: dict, rules: RuleSet, master: dict) -> list[dict]:
    """整招規則會把說明組出的組件換掉（主動技能 PassiveBuff→ContinuanceBuff）：倒著換回去，
    得到「說明裡要寫成什麼組件」的所有可能（含原本的）。"""
    out = [dict(comp)]
    for r in reversed(rules.skill_rules):
        if not skill_rule_active(r, master):
            continue
        for c in list(out):
            back = dict(c)
            _replace(back, r.new, r.old)
            if back != c and back not in out:
                out.append(back)
    return out


_ARROWS = {"疊加": "後", "秒內": "前"}       # 會把組件換掉的詞類 → 詞寫在效果句的前或後
_ARROW_FIELD = {"秒內": "EffectDurationTime"}


def _arrow_candidates(comp: dict, rules: RuleSet, master: dict, usage: dict[int, int]) -> list[tuple[list[Word], str]]:
    """「最多疊加N次」（PassiveBuff>AdditiveBuff）、「N秒內」（PassiveBuff>ContinuanceBuff）這種會換組件的詞：
    資料是換完的組件時，照換之前的寫，再加上這個詞（數字取 _NumberTo 指的欄位）。"""
    cid = norm_cell(comp.get(CID))
    out = []
    for w in _by_usage([w for w in rules.words if w.kind in _ARROWS], usage):
        olds = [p.split(">")[0].strip() for p in w.value.split(",") if p.split(">")[-1].strip() == cid]
        olds = [o for o in olds if o and o != cid]
        if not olds:
            continue
        fname = _meta(w).get("_NumberTo") or _ARROW_FIELD.get(w.kind) or "EffectValue"
        try:
            v = float(norm_cell(comp.get(str(fname))))
        except ValueError:
            continue
        if w.kind == "秒內" and v <= 0:
            continue        # -1＝一直有效，不是「1秒內」
        n = _fmt(abs(v))
        word = _number_word(w, n) if w.has_number else w.word
        for old in olds:
            base = dict(comp)
            base[CID] = old
            for words, text in _direct(base, rules, master, usage):
                if _ARROWS[w.kind] == "後":
                    out.append((words + [w], text + _JOIN + word))
                else:       # 「10秒內，」後面的效果詞單獨成句可能被待確認句型擋下：也試不加逗號的
                    out += [(words + [w], word + g + _BODY + text) for g in (_JOIN, "")]
    return out


def _zone_candidates(comp: dict, rules: RuleSet, master: dict, usage) -> list[tuple[list[Word], str]]:
    """區域內詞（在{區域}上 → Utility）：讀說明時，寫在區域上、沒有自己秒數的增益會換成這個組件。
    反過來寫：當成增益寫，前面加「在{區域}上」；區域名稱試詞庫裡每個區域詞的 _Area，讀回驗證挑對的。"""
    cid = norm_cell(comp.get(CID))
    zones = [w for w in rules.words if w.kind == ZONE_IN and w.value.strip() == cid]
    if not zones or norm_cell(comp.get("EffectDurationTime")) not in ("", "0", "0.0"):
        return []
    areas = list(dict.fromkeys(str(_meta(w)["_Area"]) for w in rules.words if _meta(w).get("_Area")))
    bodies = [b for buff in sorted(_BUFFS) for b in _direct({**comp, CID: buff}, rules, master, usage)]
    return [(words + [z], z.word.replace("{區域}", a) + text.replace(_BODY, ""))
            for z in _by_usage(zones, usage) for a in areas for words, text in bodies]


def _swap_candidates(comp: dict, rules: RuleSet, master: dict, usage) -> list[tuple[list[Word], str]]:
    """更換詞（升級：Damage>UpgradeSkill）：資料是換完的組件、Bonus 第一項是被換的那招 →
    「升級{那招的名稱}，」接當成原組件寫的句子（Bonus 是更換的設定，原組件不寫它）。"""
    cid = norm_cell(comp.get(CID))
    first = (_items(comp.get("Bonus")) or [""])[0]
    names = [n for n, ids in (master.get(SKILLS_KEY) or {}).items() if ids == {first}]
    if not names:
        return []
    out = []
    for w in _by_usage([w for w in rules.words if w.kind == "更換"], usage):
        olds = [p.split(">")[0].strip() for p in w.value.split(",") if p.split(">")[-1].strip() == cid]
        for old in olds:
            base = {k: v for k, v in comp.items() if k != "Bonus"}
            base[CID] = old
            for words, text in _direct(base, rules, master, usage):
                out.append((words + [w], w.word + names[0] + _JOIN + _BODY + text))
    return out


def _direct(comp: dict, rules: RuleSet, master: dict, usage: dict[int, int]) -> list[tuple[list[Word], str]]:
    found = []
    for c in _before_skill_rules(comp, rules, master):
        found += _effect_candidates(c, rules, master) + _combo_candidates(c, rules, master, usage)
    return found


def candidates(comp: dict, rules: RuleSet, master: dict, usage: dict[int, int]) -> list[str]:
    """（見 _ranked）"""
    return list(dict.fromkeys(t.replace(_BODY, "") for t in _ranked(comp, rules, master, usage)))


def _ranked(comp: dict, rules: RuleSet, master: dict, usage: dict[int, int]) -> list[str]:
    """這一列組件的句子寫法（數字之外的字；有數字的詞已填資料值）。
    Extra 釘住越多資料欄位的排越前面（說得越完整，例「強化{技能}」寫出是哪一招），再來照人最常用的說法。"""
    found = (_direct(comp, rules, master, usage) + _arrow_candidates(comp, rules, master, usage)
             + _swap_candidates(comp, rules, master, usage) + _zone_candidates(comp, rules, master, usage))
    try:
        v = float(norm_cell(comp.get("EffectValue")))
        neg = None if v == 0 or norm_cell(comp.get(CID)) not in _BUFFS else v < 0   # 只有增益的「降低」會轉負數
    except ValueError:
        neg = None
    scored = []
    for seq, (words, text) in enumerate(found):
        if any(w.kind in _SKIP_KINDS for w in words):
            continue
        pins = sum(1 for w in words for k, _op, _v in w.extra if not k.startswith("_") and k in comp)
        lowers = any(w.word in _LOWER for w in words)       # 讀說明時「降低」類動作詞＝負數
        wrong_sign = (neg is not None) and lowers != neg
        scored.append((wrong_sign, -pins, -sum(usage.get(w.order, 0) for w in words if w.kind), seq, text))
    out = [t for *_k, t in sorted(scored)]
    # Extra 有欄位和資料不同的詞（仇恨值設定目標數 -4、資料 1）：排最後，讀回驗證對得上才用
    for c in _before_skill_rules(comp, rules, master):
        out += [t for ws, t in _effect_candidates(c, rules, master, loose=True)
                if not any(w.kind in _SKIP_KINDS for w in ws)]
    return list(dict.fromkeys(out))


# ── 整招寫出說明 ──────────────────────────────────────────────────────────
@dataclass
class WriteResult:
    text: str
    unwritten: list[str] = field(default_factory=list)      # 「組件(狀態)：原因」


def _number_word(word: Word, n: str) -> str:
    return _NUM_SLOT.sub(n, word.word, count=1)


def _only_ok(w, cid: str) -> bool:
    """詞庫標了只加在哪些組件（_Only＝Damage|CrowdControl）：別的組件不用這個詞。"""
    only = {x.strip() for x in str(_meta(w).get("_Only") or "").split("|") if x.strip()}
    return not only or cid in only


def _cond_hit(v: str, left: list[str]):
    """詞的條件值 v 對到資料的哪一項：同值；或「裝備X」（EquipWeapon_X）寫主手（EquipRight_X）——
    讀說明時有提到副手就把「裝備X時」讀成主手，寫出來一律組回驗證。"""
    if v in left:
        return v
    if v.startswith("EquipWeapon_"):
        main = "EquipRight_" + v[len("EquipWeapon_"):]
        if main in left:
            return main
    return None


def _cond_prefix(row: dict, prev: dict | None, rules: RuleSet, usage: dict[int, int], whole=()):
    """這列的 ConditionOR 和上一句不同時，用條件詞寫在句首（寫不全就不寫）。
    whole＝整招的條件（第一列空增益上的），寫在第一句。"""
    items = list(dict.fromkeys(_items(row.get("ConditionOR")) + _items(row.get("ConditionAND"))
                               + (list(whole) if prev is None else [])))
    lead, lead_used = _cond_to_field(row, items, rules, usage)
    if lead:
        text, used = _cond_prefix_items(row, prev, rules, usage, whole, items)
        return ("、".join(p for p in (lead, text) if p), lead_used + used)
    return _cond_prefix_items(row, prev, rules, usage, whole, items)


def _cond_to_field(row: dict, items: list[str], rules: RuleSet, usage) -> tuple[str, list[Word]]:
    """數字寫進欄位的條件詞（傷害量大於其最大生命值{x}% → HeavyDamage_true，_To=EffectValue）：
    這列有這個條件、那個欄位也有值，就用這個詞寫出那個數字（重傷門檻 50%）。"""
    cid = norm_cell(row.get(CID))
    for w in _by_usage([w for w in rules.words if w.kind == "條件" and w.has_number and _only_ok(w, cid)], usage):
        to = _meta(w).get("_To")
        want = [v.strip() for v in w.value.split(",") if v.strip()]
        if not to or len(want) != 1 or "{x}" in want[0] or want[0] not in items:
            continue
        try:
            v = float(norm_cell(row.get(str(to))))
        except ValueError:
            continue
        if v:
            return _number_word(w, _fmt(abs(v) * (100 if w.percent else 1))), [w]
    return "", []


def _cond_prefix_items(row: dict, prev, rules: RuleSet, usage, whole, items):
    if norm_cell(row.get(CID)) == "EventTrigger" and not whole:
        # 觸發列：觸發詞自己寫得出的條件（詞庫裡觸發詞的 Extra）交給觸發詞，其餘（裝備弩）寫在前面
        by_trigger = {str(v) for w in rules.words if w.value == "EventTrigger" for _k, _op, v in w.extra}
        items = [i for i in _items(row.get("ConditionAND")) + _items(row.get("ConditionOR")) if i not in by_trigger]
        prev = None
    if not items:
        return "", []
    if prev is not None and set(_items(prev.get("ConditionOR")) + _items(prev.get("ConditionAND"))) == set(items):
        return "", []
    left, parts, used = list(items), [], []
    cid = norm_cell(row.get(CID))
    conds = _by_usage([w for w in rules.words if w.kind == "條件" and _only_ok(w, cid)], usage)
    conds.sort(key=lambda w: -len([v for v in w.value.split(",") if v.strip()]))   # 一個詞蓋越多條件越先挑（穩定排序：同數量照用量）
    for w in conds:
        want = [v.strip() for v in w.value.split(",") if v.strip()]
        if w.has_number:
            pat = re.escape(want[0]).replace(re.escape("{x}"), r"(-?\d+(?:\.\d+)?)") if len(want) == 1 else None
            hit = next((i for i in left if pat and re.fullmatch(pat, i)), None)
            if hit is None:
                continue
            x = re.fullmatch(pat, hit).group(1)
            parts.append(_number_word(w, _fmt(abs(float(x)) * (100 if w.percent else 1))))
            used.append(w)
            left.remove(hit)
        elif want and all(_cond_hit(v, left) for v in want):
            parts.append(w.word)
            used.append(w)
            for v in want:
                left.remove(_cond_hit(v, left))
        if not left:
            break
    return ("、".join(parts), used) if not left else ("", [])


def _target_words(t, rules: RuleSet, usage: dict[int, int], receive=None, required=None) -> list[str]:
    """目標數 t 的目標詞；學過人寫的說明時，這種作用對象（隊友／敵人）用過的詞先試，只在別種作用對象用過的排最後。"""
    out = _target_words_raw(t, rules, usage)
    learned = getattr(required, "targets", None)
    if not learned:
        return out
    rec = norm_cell(receive)
    here = learned.get(rec, {})
    other = {k for r, cnt in learned.items() if r != rec for k in cnt}

    def rank(text):
        key = _target_key(text)
        return 0 if here.get(key) else (2 if key in other else 1)
    return sorted(out, key=rank)


def _target_words_raw(t, rules: RuleSet, usage: dict[int, int]) -> list[str]:
    try:
        n = float(norm_cell(t))
    except ValueError:
        return []
    if n == 0:
        return []
    out = []
    for w in _by_usage([w for w in rules.words if w.kind == "目標"], usage):
        if w.has_number and n > 1:
            out.append(_number_word(w, _fmt(n)))
        elif not w.has_number and w.value and same_value(w.value, n):
            out.append(w.word)
    return out


def _merge(prev: str, sent: str, rules: RuleSet) -> str | None:
    """兩句開頭一樣、到一個動作詞為止（「提升A」「提升B」、「180秒內，提升A」「180秒內，提升B」）
    → 「提升A、B」；開頭不同回 None。"""
    actions = [w.word for w in rules.words if w.kind == "動作"]
    for n in range(len(sent) - 1, 0, -1):
        head = sent[:n]
        if not any(head.endswith(a) for a in actions):
            continue            # 只共用到動作詞為止（「提升近距離物理攻擊」「提升近距離命中」→ 只共用「提升」）
        pos = prev.rfind(head)
        if pos < 0 or _JOIN in prev[pos + n:] or (pos and prev[pos - 1] != _JOIN and _JOIN in head):
            continue            # 上一句在這個開頭之後已經不只一句：接不上去
        return prev + "、" + sent[n:]
    return None


def _skill_lead(master: dict, rules: RuleSet, usage: dict[int, int]) -> str:
    """技能欄位詞（吟唱{N}秒 → ChantTime）：母列那一欄有值就寫（每欄用人最常用的那個詞）。"""
    out, seen = [], set()
    for w in _by_usage([w for w in rules.words if w.kind == "技能欄位" and w.has_number], usage):
        if w.value in seen:
            continue
        try:
            n = float(norm_cell(master.get(w.value)))
        except ValueError:
            continue
        if n > 0:
            out.append(_number_word(w, _fmt(n)))
            seen.add(w.value)
    return _JOIN.join(out)


def _hit_words(comp_rows, rules: RuleSet, usage: dict[int, int]) -> list[str]:
    n = sum(1 for _i, r in comp_rows if norm_cell(r.get(CID)) in _HITS)
    return [_number_word(w, str(n)) for w in _by_usage([w for w in rules.words if w.kind == MULTI_HIT], usage)
            if w.has_number] if n > 1 else []


def _leads(row: dict, rules: RuleSet, usage) -> list[str]:
    """這列自己沒有效果詞（只有秒數的時間框）：只寫「N秒內」這類會套到後面的詞，或什麼都不寫，
    交給下一列的句子一起組回（讀回時由後面的觸發帶出這列）。"""
    cid = norm_cell(row.get(CID))
    out = []
    try:
        n = float(norm_cell(row.get("EffectDurationTime")))
    except ValueError:
        n = 0
    for w in _by_usage([w for w in rules.words if w.kind == "秒內" and w.has_number], usage):
        if n > 0 and any(p.split(">")[-1].strip() == cid for p in w.value.split(",")):
            out.append(_number_word(w, _fmt(n)))
    return out + [""]


_ATTACH = ("_OnDamage", "_Bonus")      # 詞庫標明「這個詞負責 Bonus 的哪一項」的設定


def _tail_word(w, cid: str, left: list[str]):
    """詞 w 能寫 Bonus 的哪幾項：回 (寫出的字, 用掉的項目)，寫不了回 None。"""
    meta = _meta(w)
    hosts = [h for h in str(meta.get("_Hosts") or "").split("|") if h]
    if hosts and cid not in hosts:
        return None
    hits, x = [], None
    for pat in [p for a in _ATTACH for p in str(meta.get(a) or "").split("|") if p]:
        rx = re.escape(pat).replace(re.escape("{x}"), r"(-?\d+(?:\.\d+)?)").replace(re.escape("{N}"), r"(-?\d+(?:\.\d+)?)")
        got = next(((i, m) for i in left if i not in hits and (m := re.fullmatch(rx, i))), None)
        if got is None:
            return None
        hits.append(got[0])
        if got[1].groups():
            x = x or got[1].group(1)
    if not hits:
        return None
    if not w.has_number:
        return w.word, hits
    if x is None:
        return None
    return _number_word(w, _fmt(abs(float(x)) * (100 if w.percent else 1))), hits


def _tails(row: dict, rules: RuleSet, usage) -> list[str]:
    """這列 Bonus 的每一項（IgnoreDEF_0.2、Crt_1、RatioPrev_1.1）→ 找詞庫裡標明負責這項的詞（_OnDamage／_Bonus），
    接在效果句後面；全部項目都要有詞。同一項有好幾個詞寫得出來時，每個都當一種寫法（照用量排）。"""
    items = _items(row.get("Bonus"))
    cid = norm_cell(row.get(CID))
    if not items:
        return []
    words = _by_usage([w for w in rules.words if any(_meta(w).get(a) for a in _ATTACH)], usage)
    out = []
    for first in words:
        start = _tail_word(first, cid, items)
        if start is None:
            continue
        parts, left = [start[0]], [i for i in items if i not in start[1]]
        for w in words:
            if not left:
                break
            got = _tail_word(w, cid, left)
            if got is not None:
                parts.append(got[0])
                left = [i for i in left if i not in got[1]]
        if not left:
            out.append(_JOIN.join(parts))
    return list(dict.fromkeys(out))[:_PAIR_TRIES]


def _with_tails(bodies: list[str], row: dict, rules: RuleSet, usage) -> list[str]:
    """每種效果句後面接每種尾句；不接尾句的也留著（效果詞自己就寫了 Bonus：兩倍傷害）；尾句單獨也試。"""
    tails = _tails(row, rules, usage)
    # 尾句的詞自己就是這種組件（增加{x}%此傷害＝一個傷害）：單獨也試，排最後
    groups = [[b + g + t for t in tails for g in (_JOIN, "")] + [b] for b in bodies]
    # 排在第一種寫法後面，免得被每列試幾種的上限切掉
    flat = [x for grp in groups for x in grp]
    return flat[:1] + tails + flat[1:]


def _sentences(k: int, comp_rows, prev, rules, master, usage, target: str, whole=(), cond_last=False) -> list[str]:
    """第 k 列的幾種寫法（句首條件、目標＋效果句）；照試的先後排。"""
    row = comp_rows[k][1]
    if norm_cell(row.get(CID)) == "MultipleDamage":
        return _with_tails(_hit_words(comp_rows, rules, usage), row, rules, usage)
    bodies = _with_tails(_ranked(row, rules, master, usage), row, rules, usage)
    bare = _is_unset(row.get(IST)) and _is_unset(row.get("EffectValue"))     # 只有秒數／條件的列（時間框）
    if not bodies:
        return _leads(row, rules, usage)
    cond, cwords = _cond_prefix(row, prev, rules, usage, whole)
    glues = (_JOIN, "") if _comma_after(cwords, usage) else ("", _JOIN)
    out = []
    lead = ("對" + target) if target else ""
    inline = _inline_windows(row, rules, usage)
    for body, win in [(b, "") for b in bodies] + [(b, w) for w in inline for b in bodies]:     # 秒數別處已寫到就不重複
        pre, _m, main = body.rpartition(_BODY)
        body = pre + win + lead + main
        if cond and not cond_last:
            out += [cond + g + body for g in glues]
        out.append(body)
        if cond and cond_last:      # 條件往後排的版本（條件會傳到後面的句子、讀錯後面的列時用）
            out += [cond + g + body for g in glues]
    wins = _cast_windows(row, rules, usage)
    if wins:
        out = [w + _JOIN + s for w in wins for s in out] + out
    out = out[:_MAX_TRIES]
    return out + _leads(row, rules, usage) if bare else out


def _inline_windows(row: dict, rules: RuleSet, usage) -> list[str]:
    """效果列有持續秒數、數值寫法表沒有這個組件的秒數寫法：讀說明時句子中間的「N秒內」給同一句的效果秒數，
    反過來寫在效果句前面（同一句、不加逗號）。觸發列的秒數不是持續時間，不寫。"""
    cid = norm_cell(row.get(CID))
    wins = [w for w in rules.words if w.kind == "秒內" and w.has_number]
    if cid == "EventTrigger" or any(f.component == cid and f.field == "EffectDurationTime" for f in rules.fills) \
            or any(p.split(">")[-1].strip() == cid for w in wins for p in w.value.split(",")):
        return []       # 觸發的秒數不是持續時間；有寫法的、「N秒內」本身換成的組件（持續增益）另有寫法
    try:
        n = float(norm_cell(row.get("EffectDurationTime")))
    except ValueError:
        return []
    if n <= 0:
        return []
    return [_number_word(w, _fmt(n)) for w in _by_usage(wins, usage)]


def _cast_windows(row: dict, rules: RuleSet, usage) -> list[str]:
    """施放時才掛到對象身上的觸發（EffectReceive≠0）有秒數：讀說明時「N秒內，」寫在這種觸發前面，
    觸發和它的效果都持續那段秒數（Prophet_9）。反過來寫成「N秒內」。"""
    if norm_cell(row.get(CID)) != "EventTrigger" or norm_cell(row.get("EffectReceive")) in ("", "0", "0.0"):
        return []
    try:
        n = float(norm_cell(row.get("EffectDurationTime")))
    except ValueError:
        return []
    if n <= 0:
        return []
    return [_number_word(w, _fmt(n)) for w in _by_usage([w for w in rules.words if w.kind == "秒內" and w.has_number], usage)]


def _checkable(comp_rows):
    """組回比對用的資料：還沒填的 EffectValue 當 0（說明照寫 0）。"""
    out = []
    for i, r in comp_rows:
        r = dict(r)
        if norm_cell(r.get("EffectValue")) == "" and "EffectValue" in r:
            r["EffectValue"] = 0.0
        out.append((i, r))
    return out


_MARK = "\x02"         # 原文和新句子的分界：補數字只取分界後面那段，原文一字不動


@dataclass
class _Base:
    """補句時的原文：raw＋sep 之後才是新寫的；issues＝原文本來就有的落差（不算新句子造成的）。"""
    raw: str
    sep: str
    issues: tuple


def _fill(text, master, comp_rows, rules, externals, base: _Base | None = None):
    if base is None:
        return fill_intro(text, dict(master), [r for _i, r in comp_rows], rules, externals, blank_zero=True).text
    out = fill_intro(base.raw + base.sep + _MARK + text, dict(master), [r for _i, r in comp_rows], rules, externals,
                     blank_zero=True).text
    return base.raw + base.sep + out.partition(_MARK)[2]


def _issues(rep) -> tuple:
    return Counter(rep.unmatched), Counter(rep.missing), Counter(rep.value_diffs), Counter(rep.silent)


def _try(text, master, check_rows, rules, catalog, done: set, k_idx, base: _Base | None = None, required=None):
    """這段說明組回去：沒有新的沒認出、缺、數字不對（原文本來就有的不算），而且多出來的只能是還沒寫的列
    → 回寫到的列；否則 None。"""
    rep = reconcile([(0, dict(master), check_rows, text)], rules, catalog, required)[0]
    old = base.issues if base else (Counter(), Counter(), Counter(), Counter())
    if any(now - was for now, was in zip(_issues(rep), old)):
        return None
    inert = _inert_rows(check_rows)
    pending = [(i, r) for i, r in check_rows if i not in done and i != k_idx and i not in inert]
    left = Counter(rep.extra)
    if left - Counter(_ckey(r) for _i, r in pending):
        return None
    covered = set(i for i, _r in check_rows if i not in inert)
    for i, r in reversed(pending):          # 多出來的照順序算在還沒寫的後面幾列
        if left[_ckey(r)] > 0:
            left[_ckey(r)] -= 1
            covered.discard(i)
    return covered


def _why_not(row, tries, parts, text_of, master, check_rows, rules, catalog, required) -> str:
    """寫不出的原因：最接近的寫法差在哪個欄位（「ConditionOR＝OnBlock 沒寫到」），沒有任何寫法就說組不出。"""
    label = _clabel(row)
    if not tries:
        return f"{label}：詞庫組不出這個組件"
    rep = reconcile([(0, dict(master), check_rows, text_of(parts + [tries[0][0]]))], rules, catalog, required)[0]
    miss = [f"{f}＝{norm_cell(row.get(f))}" for lb, f in rep.silent if lb == label]
    if miss:
        return f"{label}：{'、'.join(miss)} 沒有詞寫得出來"
    return f"{label}：詞庫組不出這個組件"


def _writing_view(comp_rows):
    """寫句子用的資料（組回比對仍用原資料）：讀說明會把「當格擋時」＋「35%機率」合成觸發條件 Block_0.35，
    這裡反過來拆：觸發寫 OnBlock、機率 Random_0.35 放到被觸發的那一列。"""
    out = [(i, dict(r)) for i, r in comp_rows]
    for k, (_i, r) in enumerate(out):
        if norm_cell(r.get(CID)) != "EventTrigger" or k + 1 >= len(out):
            continue
        items = _items(r.get("ConditionOR"))
        if len(items) == 1 and re.fullmatch(r"Block_(\d+(?:\.\d+)?)", items[0]):
            r["ConditionOR"] = "OnBlock"
            pay = out[k + 1][1]
            pay["ConditionOR"] = ", ".join(_items(pay.get("ConditionOR")) + ["Random_" + items[0][len("Block_"):]])
    return out


def _with_skills(master: dict, catalog) -> dict:
    """詞裡的 {技能} 照同職業技能名單找名稱（和讀說明 compose_skill 一樣放在母列上）。"""
    job = norm_cell(master.get("Job"))
    if catalog and job in catalog and SKILLS_KEY not in master:
        master = {**master, SKILLS_KEY: catalog[job]}
    return master


def _write(master, comp_rows, rules, catalog, usage, externals, with_target: bool,
           base: _Base | None = None, done0: set = frozenset(), required=None,
           prefer: str | None = None, cond_last: bool = False) -> tuple[WriteResult, set]:
    """→ (結果, 寫到的列)。base＝補句時的原文（新句子接在後面，原文不動）；done0＝原文已經寫到的列。"""
    master = _with_skills(master, catalog)
    check_rows = _checkable(comp_rows)
    data_rows, comp_rows = comp_rows, _writing_view(comp_rows)
    inert = _inert_rows(comp_rows)
    whole = [] if base else [x for i, r in comp_rows if i in inert for x in _items(r.get("ConditionOR"))]
    parts, done, unwritten, prev = [], set(done0), [], None
    failed = []

    def text_of(ps):
        return _fill(_JOIN.join(ps), master, data_rows, rules, externals, base)     # 佔位符照原資料

    def attempt(ps, idx):
        return _try(text_of(ps), master, check_rows, rules, catalog, done, idx, base, required)

    lead = "" if base else _skill_lead(master, rules, usage)
    if lead and attempt([lead], None) is not None:
        parts.append(lead)
    target_used = not with_target
    zone_ids = {w.value.strip() for w in rules.words if w.kind == ZONE_IN}
    zone_later = [j for j, (_i, r) in enumerate(comp_rows) if norm_cell(r.get(CID)) in zone_ids]
    area_words = [w.word for w in rules.words if _meta(w).get("_Area") and not w.has_number]
    for k, (idx, row) in enumerate(comp_rows):
        if idx in done or idx in inert:
            continue
        targets = [""] if target_used else (_target_words(row.get("TargetCount"), rules, usage, row.get("EffectReceive"), required) or [""])
        tc = getattr(required, "target_comps", {}).get(norm_cell(row.get(CID)))
        skip_here = bool(tc and tc[0] and not tc[1])
        if skip_here:
            targets = [""] + [t for t in targets if t]     # 人在這種組件從來不寫目標詞（觸發列）：先試不寫
        if prefer in targets:       # 指定先試的目標詞（換目標詞整招重寫）
            targets = [prefer] + [t for t in targets if t != prefer]
        hit = None
        nxt = next(((j, i2) for j, (i2, _r) in enumerate(comp_rows) if j > k and i2 not in done and i2 not in inert),
                   None)
        hand = []       # 這列不寫目標詞時，交給一起寫的下一列（目標數在被觸發的那列）
        if skip_here and nxt is not None and not target_used:
            nrow = comp_rows[nxt[0]][1]
            hand = _target_words(nrow.get("TargetCount"), rules, usage, nrow.get("EffectReceive"), required)[:1]
        for target in targets:
            sents = _sentences(k, comp_rows, prev, rules, master, usage, target, whole, cond_last)
            if zone_later and any(j > k for j in zone_later):
                # 後面有區域內的列（在{區域}上）：先試帶區域名稱的詞（留下痕跡），區域名稱才接得上
                sents = sorted(sents, key=lambda s: not any(a in s for a in area_words))
            tries = [(s, ()) for s in sents]
            if nxt is not None:     # 單獨一句組不回來（觸發詞要接著效果）：和下一列寫成同一句
                tries += [(s + glue + s2 if s else s2, (nxt[1],)) for s in sents[:_PAIR_TRIES + 1]
                          for t2 in ((hand + [""]) if not target else [""])
                          for s2 in _sentences(nxt[0], comp_rows, row, rules, master, usage, t2, cond_last=cond_last)[:_PAIR_TRIES]
                          for glue in ((_JOIN, "") if s else ("",))]
            nxt2 = next(((j, i2) for j, (i2, _r) in enumerate(comp_rows)
                         if nxt is not None and j > nxt[0] and i2 not in done and i2 not in inert), None)
            if nxt2 is not None and sents[-1:] == [""]:     # 時間框：接「觸發句＋效果句」
                pairs2 = [(a + g + b) for a in _sentences(nxt[0], comp_rows, row, rules, master, usage, "", cond_last=cond_last)[:_PAIR_TRIES]
                          for b in _sentences(nxt2[0], comp_rows, comp_rows[nxt[0]][1], rules, master, usage, "", cond_last=cond_last)[:_PAIR_TRIES]
                          for g in (_JOIN, "")]
                tries += [(s + glue + p2 if s else p2, (nxt[1], nxt2[1])) for s in sents for p2 in pairs2
                          for glue in ((_JOIN, "") if s else ("",))]
            tries = [(t, a) for t, a in tries if t]
            for sent, also in tries:
                covered = attempt(parts + [sent], idx)
                if covered is not None and idx in covered and all(a in covered for a in also):
                    hit = (sent, covered, target)
                    break
            if hit:
                break
        if hit is None:         # 後面的句子讀回時可能會帶出這列（觸發前的時間框）：最後再算
            failed.append((idx, tries, _why_not(row, tries, parts, text_of, master, check_rows, rules, catalog,
                                                 required)))
            continue
        merged = _merge(parts[-1], hit[0], rules) if parts and parts[-1] != lead else None
        covered = attempt(parts[:-1] + [merged], idx) if merged else None
        if covered is not None and hit[1] <= covered:
            parts[-1] = merged
        else:
            parts.append(hit[0])
            covered = hit[1]
        done |= covered
        target_used = target_used or bool(hit[2])
        prev = row
    for idx, tries, _why in failed:     # 要等後面的列寫了才讀得對（主手要等「裝備第二把」）：插回每個位置再試一次
        if idx in done:
            continue
        for sent in dict.fromkeys(t for t, _a in tries[:_MAX_TRIES]):
            spot = next(((p, cov) for p in range(len(parts) + 1)
                         if (cov := attempt(parts[:p] + [sent] + parts[p:], idx)) is not None
                         and idx in cov and done <= cov), None)
            if spot:
                parts.insert(spot[0], sent)
                done |= spot[1]
                break
    unwritten += [why for i, _t, why in failed if i not in done]
    if not parts:
        return WriteResult(base.raw if base else "", unwritten), set(done0)
    return WriteResult(text_of(parts), unwritten), done


def write_from_data(master: dict, comp_rows: list[tuple[int, dict]], rules: RuleSet, catalog: dict,
                    usage: dict[int, int], externals=None, required=None) -> WriteResult:
    """有資料、沒說明的技能：照組件順序一列一句寫出說明（數字是佔位符）。
    每一句都組回去驗證；組不出來的列不寫，列進 unwritten。目標詞會套到整招，寫了反而對不上時改成不寫目標。"""
    best, _done = _write(master, comp_rows, rules, catalog, usage, externals, True, required=required)
    if best.unwritten:
        plain, _done = _write(master, comp_rows, rules, catalog, usage, externals, False, required=required)
        if len(plain.unwritten) < len(best.unwritten):
            best = plain
    if best.unwritten:      # 最常用的目標詞讓後面的列讀不對（敵方目標不會被「使其」繼承）：換別的目標詞整招重寫
        first = next((r for i, r in comp_rows if i not in _inert_rows(comp_rows)), {})
        for t in _target_words(first.get("TargetCount"), rules, usage, first.get("EffectReceive"), required)[1:_PAIR_TRIES + 2]:
            alt, _done = _write(master, comp_rows, rules, catalog, usage, externals, True, required=required, prefer=t)
            if len(alt.unwritten) < len(best.unwritten):
                best = alt
            if not best.unwritten:
                break
    if best.unwritten:      # 句首條件會傳到後面的句子（「裝備匕首時」讓下一句也限定匕首）：條件往後排再寫一次
        alt, _done = _write(master, comp_rows, rules, catalog, usage, externals, True, required=required, cond_last=True)
        if len(alt.unwritten) < len(best.unwritten):
            best = alt
    return best


# ── 兩邊都有：句尾補效果句 ────────────────────────────────────────────────
@dataclass
class AppendResult:
    text: str
    added: list[str] = field(default_factory=list)          # 補上的組件「組件(狀態)」
    unwritten: list[str] = field(default_factory=list)


_ENDS = ("。", "！", "？", "!", "?")
_SOFT_ENDS = ("，", "、", "：", "；", ",", ";", ":")      # 原文停在逗號：直接接，不補句號


def append_missing(raw: str, master: dict, comp_rows: list[tuple[int, dict]], rules: RuleSet, catalog: dict,
                   usage: dict[int, int], externals=None, required=None) -> AppendResult:
    """說明和資料都有、資料多了說明沒提到的效果：只在原文後面補句（原文一字不動；沒句號先補「。」）。
    遊戲用不到的空列（_inert_rows）不補；組不出來的列進 unwritten。"""
    raw = raw or ""
    check_rows = _checkable(comp_rows)
    rep = reconcile([(0, dict(master), check_rows, raw)], rules, catalog, required)[0]
    base = _Base(raw, "" if raw.rstrip().endswith(_ENDS + _SOFT_ENDS) else "。", _issues(rep))
    done0 = _try(raw, master, check_rows, rules, catalog, set(), None, base, required) or set()
    if not any(i not in done0 and i not in _inert_rows(comp_rows) for i, _r in comp_rows):
        return AppendResult(raw)
    res, done = _write(master, comp_rows, rules, catalog, usage, externals, False, base, done0, required)
    added = [_clabel(r) for i, r in comp_rows if i in done and i not in done0]
    return AppendResult(res.text, added, res.unwritten)
