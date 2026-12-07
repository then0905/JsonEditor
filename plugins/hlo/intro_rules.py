"""HLO 擴充：技能說明 → SkillData 的規則引擎（無 Qt、無 pandas）。

規則檔（SkillIntroRules.json）一列一條規則：
  RuleID / Category / Pattern / Priority / Note ＋ 子表 Actions（Kind / Target / Field / Value）

Pattern 裡 ``{名稱}`` 抓一個數字（阿拉伯數字或 一～十、兩）；緊接 ``%`` 時自動 ÷100；
``…`` 連接關鍵字：同一句裡依序出現就算，中間隔幾個字都行（如「回復…生命值」）；
``*`` 略過最多 6 個字（如「造成*傷害」吃得下「造成較高的傷害」），不跨標點。
Kind「更換組件」：把 Field 指定的組件換成 Value（例「180秒內」把 PassiveBuff 換成 ContinuanceBuff）；
可寫成「組件(InfluenceStatus)」連狀態一起比對／替換（例 PassiveBuff(MeleeATK) → PassiveBuff(RemoteATK)）。
比對順序：Priority 大的先，空白依 Pattern 長度（長的先）；已被比中的文字不能再比。
"""
from __future__ import annotations

import json
import re
from dataclasses import dataclass, field

NEEDS_REWRITE = "要改寫"   # Category＝要改寫：認得這個詞，但它說得不夠清楚 → 列為沒認出，提醒改 Intro
KINDS = ("新增組件", "設定欄位", "加入清單", "更換組件")
TARGETS = ("本規則組件", "前一個組件", "全部組件", "第一個組件", "技能")

_PH = re.compile(r"\{([^{}]+)\}")
KEYWORD_SEP = "…"
_GAP = r"[^，、。；,;]*?"          # 關鍵字之間：同一句裡任意字數
_WILD = r"[^，、。；,;]{0,6}?"      # Pattern 裡的 * ：略過最多 6 個字（不跨標點）
_NUM_RX = r"\d+(?:\.\d+)?|[零一二兩三四五六七八九十]+"
_CN_DIGIT = {"零": 0, "一": 1, "二": 2, "兩": 2, "三": 3, "四": 4,
             "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}


@dataclass
class Action:
    kind: str
    target: str
    field: str
    value: str


@dataclass
class Rule:
    rule_id: str
    category: str
    pattern: str
    priority: int | None
    note: str
    actions: list[Action]
    regex: re.Pattern = field(repr=False, default=None)
    percent: dict[str, bool] = field(default_factory=dict)
    order: int = 0
    groups: dict[str, str] = field(default_factory=dict, repr=False)   # 名稱 -> regex 群組名


@dataclass
class Match:
    rule: Rule
    start: int
    end: int
    values: dict[str, int | float]
    spans: list[tuple[int, int]] = field(default_factory=list)   # 實際佔用的文字（關鍵字寫法只佔關鍵字）


def _s(v) -> str:
    if v is None or (isinstance(v, float) and v != v):
        return ""
    return str(v).strip()


def parse_number(s: str) -> int | float | None:
    s = _s(s)
    if not s:
        return None
    if re.fullmatch(r"\d+", s):
        return int(s)
    if re.fullmatch(r"\d+\.\d+", s):
        return float(s)
    if not re.fullmatch(r"[零一二兩三四五六七八九十]+", s):
        return None
    if "十" not in s:
        return _CN_DIGIT[s] if len(s) == 1 else None
    tens, _, ones = s.partition("十")
    if len(tens) > 1 or len(ones) > 1 or (tens and tens not in _CN_DIGIT)             or (ones and ones not in _CN_DIGIT):
        return None
    t = _CN_DIGIT[tens] if tens else 1
    o = _CN_DIGIT[ones] if ones else 0
    return t * 10 + o


def _num_out(v: float):
    v = round(v, 6)
    return int(v) if float(v).is_integer() else v


def _compile(pattern: str):
    """→ (regex, {名稱: 群組名}, {名稱: 是否 %})；同名重複拋 ValueError。
    「…」把 Pattern 切成幾個關鍵字：同一句裡依序出現就算，中間隔幾個字都可以（不跨標點）。"""
    groups, percent, pieces = {}, {}, []
    for k, part in enumerate(pattern.split(KEYWORD_SEP)):
        parts, pos = [], 0
        for m in _PH.finditer(part):
            name = m.group(1)
            if name in groups:
                raise ValueError(f"「{{{name}}}」重複出現")
            parts.append(_lit(part[pos:m.start()]))
            g = f"g{len(groups)}"
            groups[name] = g
            percent[name] = part[m.end():m.end() + 1] == "%"
            parts.append(f"(?P<{g}>{_NUM_RX})")
            pos = m.end()
        parts.append(_lit(part[pos:]))
        pieces.append(f"(?P<p{k}>{''.join(parts)})")
    return re.compile(_GAP.join(pieces)), groups, percent


def _lit(chunk: str) -> str:
    return _WILD.join(re.escape(x) for x in chunk.split("*"))


def _priority(v) -> int | None:
    s = _s(v)
    if not s:
        return None
    try:
        return int(float(s))
    except ValueError:
        return None


def rules_from_rows(rows: list[dict]) -> tuple[list[Rule], list[str]]:
    rules, errors = [], []
    for i, row in enumerate(rows or []):
        if not isinstance(row, dict):
            errors.append(f"第 {i + 1} 列：不是物件")
            continue
        rid = _s(row.get("RuleID")) or f"(第 {i + 1} 列)"
        pattern = _s(row.get("Pattern"))
        why = None
        if not pattern:
            why = "Pattern 空白"
        elif any(not p.strip() for p in pattern.split(KEYWORD_SEP)):
            why = "「…」的前後都要有關鍵字（不能放開頭、結尾或連用）"
        elif pattern.startswith("*") or pattern.endswith("*"):
            why = "Pattern 開頭或結尾不能是 *（* 只能夾在兩段文字中間）"
        acts = []
        has_add = False
        for a in row.get("Actions") or []:
            if why:
                break
            a = a if isinstance(a, dict) else {}
            act = Action(_s(a.get("Kind")), _s(a.get("Target")), _s(a.get("Field")), _s(a.get("Value")))
            if act.kind not in KINDS:
                why = f"Kind「{act.kind}」不認得（只能是 {'／'.join(KINDS)}）"
            elif act.target not in TARGETS:
                why = f"Target「{act.target}」不認得（只能是 {'／'.join(TARGETS)}）"
            elif act.kind == "新增組件":
                if act.target != "本規則組件":
                    why = "『新增組件』的 Target 要是『本規則組件』"
                elif not act.value:
                    why = "『新增組件』的 Value 要填組件名稱"
                has_add = True
            elif act.kind == "更換組件":
                if act.target not in ("全部組件", "第一個組件", "前一個組件"):
                    why = "『更換組件』的 Target 要是『全部組件』『第一個組件』或『前一個組件』"
                elif not (act.field and act.value):
                    why = "『更換組件』的 Field 填原組件、Value 填新組件"
            elif act.target == "本規則組件" and not has_add:
                why = "『本規則組件』前面要先有『新增組件』"
            elif not act.field:
                why = f"『{act.kind}』的 Field 空白"
            acts.append(act)
        if why is None:
            try:
                rx, groups, percent = _compile(pattern)
            except ValueError as e:
                why = str(e)
        if why:
            errors.append(f"規則 {rid}：{why}")
            continue
        rules.append(Rule(rid, _s(row.get("Category")), pattern, _priority(row.get("Priority")),
                          _s(row.get("Note")), acts, rx, percent, i, groups))
    rules.sort(key=_order_key)
    return rules, errors


def literal_len(pattern: str) -> int:
    """比對順序用的長度：只算實際的字，{名稱} 算 1 個字，… 和 * 不算。"""
    return len(_PH.sub("#", pattern).replace(KEYWORD_SEP, "").replace("*", ""))


def _order_key(r: Rule):
    """Priority 大的先 → 實際字數多的先 → 連在一起的片語先於關鍵字／* 寫法 → 檔案順序。"""
    loose = KEYWORD_SEP in r.pattern or "*" in r.pattern
    return (-(r.priority or 0), -literal_len(r.pattern), loose, r.order)


def load_rules(path: str) -> tuple[list[Rule], list[str]]:
    try:
        with open(path, encoding="utf-8") as f:
            raw = json.load(f)
    except FileNotFoundError:
        return [], [f"找不到規則檔：{path}"]
    except (OSError, ValueError) as e:
        return [], [f"規則檔讀不了：{e}"]
    if isinstance(raw, dict):          # {"表名": [...]} 也接受
        lists = [v for v in raw.values() if isinstance(v, list)]
        raw = lists[0] if lists else []
    if not isinstance(raw, list):
        return [], ["規則檔格式不對：最外層要是陣列"]
    return rules_from_rows(raw)


@dataclass
class Composed:
    skill_fields: dict[str, object] = field(default_factory=dict)
    components: list[dict[str, object]] = field(default_factory=list)
    origins: list[str] = field(default_factory=list)
    matches: list[Match] = field(default_factory=list)
    unmatched: list[tuple[int, int, str]] = field(default_factory=list)


_SEG_SPLIT = re.compile(r"[，、。；,;]|並")


def segments(text: str) -> list[tuple[int, int, str]]:
    """以 ，、。；,; 與「並」切段；括號（半形或全形）裡的不切。"""
    text = text or ""
    depth, inside = 0, [False] * len(text)
    for i, ch in enumerate(text):
        if ch in "(（":
            depth += 1
        elif ch in ")）" and depth:
            depth -= 1
        inside[i] = depth > 0
    seps = [m for m in _SEG_SPLIT.finditer(text) if not inside[m.start()]]
    out, pos = [], 0
    for m in seps + [None]:
        end = m.start() if m else len(text)
        chunk = text[pos:end]
        lead = len(chunk) - len(chunk.lstrip())
        body = chunk.strip()
        if body:
            s = pos + lead
            out.append((s, s + len(body), body))
        if m:
            pos = m.end()
    return out


def render_value(value: str, values: dict):
    """整格只有一個 {名稱} → 保留數字型別；否則代換成字串（不認得的 {x} 原樣留著）。"""
    m = _PH.fullmatch(value or "")
    if m and m.group(1) in values:
        return values[m.group(1)]
    return _PH.sub(lambda x: str(values[x.group(1)]) if x.group(1) in values else x.group(0),
                   value or "")


def _put(target: dict, act: Action, val):
    if act.kind == "加入清單":
        cur = target.get(act.field)
        lst = list(cur) if isinstance(cur, list) else []
        if str(val) not in lst:
            lst.append(str(val))
        target[act.field] = lst
    else:
        target[act.field] = val


_CID_IS = re.compile(r"^\s*([^()]+?)\s*(?:\(\s*([^()]*?)\s*\))?\s*$")


def _replace(comp: dict, old: str, new: str):
    """更換組件：``組件`` 或 ``組件(InfluenceStatus)``；兩邊都寫狀態時連狀態一起換。"""
    mo, mn = _CID_IS.match(old or ""), _CID_IS.match(new or "")
    if not (mo and mn):
        return
    if comp.get("SkillComponentID") != mo.group(1):
        return
    if mo.group(2) is not None and comp.get("InfluenceStatus", "") != mo.group(2):
        return
    comp["SkillComponentID"] = mn.group(1)
    if mn.group(2) is not None:
        comp["InfluenceStatus"] = mn.group(2)


def compose(text: str, rules: list[Rule]) -> Composed:
    c = Composed()
    found = find_matches(text, rules)
    vague = [m for m in found if m.rule.category == NEEDS_REWRITE]
    c.matches = [m for m in found if m.rule.category != NEEDS_REWRITE]
    deferred = []
    for m in c.matches:
        own = None
        for act in m.rule.actions:
            val = render_value(act.value, m.values)
            if act.kind == "新增組件":
                own = {"SkillComponentID": str(val)}
                c.components.append(own)
                c.origins.append(m.rule.rule_id)
            elif act.target == "本規則組件":
                _put(own, act, val)
            elif act.target == "前一個組件":      # 說明裡寫在它前面、最近的一個組件
                if c.components:
                    if act.kind == "更換組件":
                        _replace(c.components[-1], act.field, str(val))
                    else:
                        _put(c.components[-1], act, val)
            elif act.target == "技能":
                _put(c.skill_fields, act, val)
            else:
                deferred.append((act, val))
    for act, val in deferred:
        targets = c.components if act.target == "全部組件" else c.components[:1]
        for comp in targets:
            if act.kind == "更換組件":
                _replace(comp, act.field, str(val))
            elif act.kind == "設定欄位" and act.field in comp:
                continue        # 組件自己（本規則組件／前一個組件）設過的值優先，不被整批覆蓋
            else:
                _put(comp, act, val)
    spans = [sp for m in found for sp in (m.spans or [(m.start, m.end)])]
    c.unmatched = [seg for seg in segments(text)
                   if not any(s < seg[1] and seg[0] < e for s, e in spans)]
    c.unmatched += [(m.start, m.end, text[m.start:m.end]) for m in vague]   # 認得但要改寫
    c.unmatched.sort()
    return c


def find_matches(text: str, rules: list[Rule]) -> list[Match]:
    text = text or ""
    # 每個字被誰佔走：0＝沒人、1＝修飾（只設欄位，如目標數、秒數）、2＝效果（會新增組件，或忽略／要改寫）
    taken = [0] * len(text)
    out = []
    for r in rules:
        level = 1 if r.actions and all(a.kind != "新增組件" for a in r.actions) else 2
        for m in r.regex.finditer(text):
            s, e = m.start(), m.end()
            if e <= s:
                continue
            spans = [m.span(f"p{k}") for k in range(len(r.regex.groupindex))
                     if f"p{k}" in r.regex.groupindex]
            # 關鍵字本身不能被佔；關鍵字之間可以夾修飾，但不能夾另一個效果
            if any(taken[a:b][i] for a, b in spans for i in range(b - a)) or                     any(x == 2 for x in taken[s:e]):
                continue
            vals = {}
            for name, g in r.groups.items():
                n = parse_number(m.group(g))
                if n is None:
                    break
                vals[name] = _num_out(n / 100) if r.percent.get(name) else n
            else:
                for a, b in spans:
                    for k in range(a, b):
                        taken[k] = level
                out.append(Match(r, s, e, vals, spans))
    out.sort(key=lambda x: x.start)
    return out
