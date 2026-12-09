"""HLO 擴充：技能說明 → SkillData 的「拆詞＋組合」引擎（無 Qt、無 pandas）。

規則檔（SkillIntroRules.json）有兩張表：

詞庫（Word / Kind / Value / Extra / Note）——說明裡認得的詞，一個詞一列。
  Word 裡 ``{名稱}`` 抓一個數字（阿拉伯數字或 一～十、兩）；緊接 ``%`` 時自動 ÷100。
  Kind（詞類）決定這個詞做什麼，見 KIND_HELP。

組合（ComboID / Needs / Component / Status / OncePerClause / OnlyIfNone / Note）——同一句裡出現哪些詞就組出一個組件。
  Needs 用 ``;`` 分隔，每一段是「a|b」（其中一個詞）或「@詞類」（該詞類的任一個詞），順序不拘。
  Status 填狀態；寫「@詞類」就取那個詞的 Value（例 @元素 → FireDamage）。
  OncePerClause 打勾：同一句只組一次（例「造成火屬性傷害」只算一個屬性傷害）。
  OnlyIfNone 打勾：備胎——整段說明沒有別的組合組出同一種組件時才算（例「使用砍擊，造成…傷害」不再多算一個傷害）。

流程：說明用 ，。；,; 斷句 → 每句拆出詞庫裡的詞（長的詞先拆，故事字句不在詞庫就跳過）
→ 依組合表組出組件 → 單詞效果 → 秒數／百分比給最近的效果 → 目標、條件、更換套到整招。
"""
from __future__ import annotations

import json
import re
from dataclasses import dataclass, field

from .intro_placeholders import UNIT_FIELD, strip as strip_placeholders

WORDS_TABLE = "詞庫"
COMBOS_TABLE = "組合"
FILLS_TABLE = "數值寫法"
SKILL_RULES_TABLE = "整招規則"
FILL_UNITS = {"%": 100.0, "點": 1.0, "秒": 1.0}
FILL_POSITIONS = ("名稱前", "句尾")
NEEDS_REWRITE = "要改寫"
ACTION = "動作"

KIND_HELP = {
    "目標": "目標數：Word 有 {N} 就取數字，否則填 Value（如 1、-1）；套到整招每個組件（組件自己設過的不蓋）",
    "秒": "秒數 → 最近效果的 EffectDurationTime；那句沒有效果就給上一句最後一個",
    "秒內": "「N秒內」：Value 填「原組件>新組件」（如 PassiveBuff>ContinuanceBuff），整招換掉並設秒數",
    "百分比": "百分比 → 最近效果的 EffectValue（% 自動 ÷100）",
    "多段": "「N次」：多加 N-1 個 MultipleDamage",
    "動作": "提升、造成、回復…；給組合表用，同句可共用；下一句沒寫動作時沿用",
    "屬性": "增減益的屬性；Value 填 InfluenceStatus（如 AS）",
    "元素": "屬性傷害的元素；Value 填 InfluenceStatus（如 FireDamage）",
    "名詞": "傷害、生命值…；給組合表用",
    "效果": "單詞就是一個組件：Value 填「組件」或「組件:狀態」；Extra 可補欄位",
    "條件": "Value 填 ConditionOR 值（多個用逗號；可寫 {名稱} 放抓到的數字），加到第一個組件",
    "更換": "Value 填「原組件>新組件」，整招換掉；這一句本身不組組件（如「升級砍擊」）",
    "技能欄位": "Value 填技能欄位名，抓到的數字寫進去（如「吟唱{N}秒」→ ChantTime）",
    "忽略": "認得、但不產生資料（避免被列成沒認出）",
    "程度": "較高的、大量、稍微…；從 Data 補數字時，緊貼著數字的程度詞會被數字取代",
    "對敵": "其、對方、目標…：「降低其防禦力」這種對敵人的降低（給組合表用）",
    "參照": "處於、每層、的敵人…：緊貼著效果詞時表示在講條件，那個效果不組；Value 填 前（詞在效果前）或 後",
    "待補": "認得、但規則還沒資料（例裝備條件代碼還沒有）：列為沒認出；Value 寫原因",
    NEEDS_REWRITE: "認得但說得不夠清楚（如只寫「攻擊力」）→ 列為沒認出，提醒改說明",
}
REFERENCE, PENDING, ENEMY = "參照", "待補", "對敵"
KINDS = tuple(KIND_HELP)
_NEED_NUMBER = {"秒", "秒內", "百分比", "多段", "技能欄位"}
_NEED_VALUE = {"秒內", "屬性", "元素", "效果", "條件", "更換", "技能欄位"}
_ARROW = {"秒內", "更換"}
_MODIFIER = {"目標", "條件", "更換", "秒內", "忽略", "秒", "百分比", "技能欄位", NEEDS_REWRITE, "待補"}
_PURE_MOD = {"秒", "百分比", "忽略", "程度"}     # 整句只有這些詞：數字才能給上一句

_PH = re.compile(r"\{([^{}]+)\}")
_NUM_RX = r"\d+(?:\.\d+)?|[零一二兩三四五六七八九十]+"
_CN_DIGIT = {"零": 0, "一": 1, "二": 2, "兩": 2, "三": 3, "四": 4,
             "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}
CLAUSE_SPLIT = re.compile(r"[，。；,;!！?？]")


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
    if len(tens) > 1 or len(ones) > 1 or (tens and tens not in _CN_DIGIT) \
            or (ones and ones not in _CN_DIGIT):
        return None
    return (_CN_DIGIT[tens] if tens else 1) * 10 + (_CN_DIGIT[ones] if ones else 0)


def _num_out(v):
    v = round(v, 6)
    return int(v) if float(v).is_integer() else v


def _value(s: str):
    """表格裡的值：像數字就轉數字（-4、0.5），否則原字串。"""
    s = _s(s)
    if re.fullmatch(r"-?\d+", s):
        return int(s)
    if re.fullmatch(r"-?\d+\.\d+", s):
        return float(s)
    return s


def _truthy(v) -> bool:
    return v is True or _s(v).lower() in ("1", "true", "是", "y", "yes")


@dataclass
class Word:
    word: str
    kind: str
    value: str = ""
    extra: list[tuple[str, str, object]] = field(default_factory=list)   # (欄位, "=" 或 "+=", 值)
    regex: re.Pattern = field(default=None, repr=False)
    percent: bool = False
    has_number: bool = False
    order: int = 0


@dataclass
class Combo:
    combo_id: str
    needs: list[tuple[str, object]]          # ("kind", 詞類) 或 ("word", {詞…})
    component: str
    status: str = ""
    once: bool = False
    only_if_none: bool = False      # 備胎：整段說明沒組出同一種組件時才用
    status_kind: str = ""           # Status 寫「@詞類.Key」時：取那個詞 Extra 的 Key
    status_key: str = ""


@dataclass
class SkillRule:
    """整招規則：技能某欄位＝某值時，整招換組件（例 主動技能 PassiveBuff→ContinuanceBuff）。"""
    field: str
    value: str
    old: str
    new: str


@dataclass
class FillRule:
    """從 Data 補數字到說明時，某種組件（＋AddType）的某個欄位要寫成什麼、放哪。"""
    component: str
    addtype: str            # "*"＝不限
    field: str
    unit: str               # % ／ 點 ／ 秒
    position: str           # 名稱前 ／ 句尾（句尾寫成「，持續N秒」）


@dataclass
class RuleSet:
    words: list[Word] = field(default_factory=list)
    combos: list[Combo] = field(default_factory=list)
    fills: list[FillRule] = field(default_factory=list)
    skill_rules: list[SkillRule] = field(default_factory=list)


@dataclass
class Token:
    word: Word
    start: int
    end: int
    number: object = None
    nstart: int = -1                        # 數字本身在說明裡的位置（有數字的詞才有）
    nend: int = -1

    @property
    def kind(self) -> str:
        return self.word.kind


@dataclass
class Clause:
    start: int
    end: int
    text: str
    words: list[tuple[str, str]]            # [(說明裡的字, 詞類)]
    made: list[str]                         # 這句組出的組件（顯示用）


@dataclass
class NumRef:
    """說明裡的一個數字被填到哪：comp＝組件序號（None＝技能欄位），field＝欄位。"""
    start: int
    end: int
    display: str                            # 數字＋單位，例「135%」「2.5秒」「五名」
    comp: int | None
    field: str


@dataclass
class Composed:
    text: str = ""                          # 拆詞用的純文字（佔位符已換回顯示文字）
    numbers: list[NumRef] = field(default_factory=list)
    skill_fields: dict[str, object] = field(default_factory=dict)
    components: list[dict[str, object]] = field(default_factory=list)
    origins: list[str] = field(default_factory=list)
    hits: list[tuple[int, int, str]] = field(default_factory=list)        # 認得的詞 (起, 迄, 說明)
    unmatched: list[tuple[int, int, str]] = field(default_factory=list)   # 沒認出的句子／要改寫的詞
    narrative: list[tuple[int, int, str]] = field(default_factory=list)   # 敘述句：整句沒有任何認得的詞（不算落差）
    assumed: set = field(default_factory=set)   # (組件序號, 欄位)：規則預設值（詞的 Extra），不是說明寫的
    clauses: list[Clause] = field(default_factory=list)
    anchors: list[tuple] = field(default_factory=list)   # 每個組件的 (名稱前位置, 句尾位置, 要被數字取代的程度詞 [(起,迄)])


# ── 讀規則 ───────────────────────────────────────────────────────────────
def _parse_extra(s: str):
    out = []
    for part in filter(None, (p.strip() for p in _s(s).split(","))):
        m = re.fullmatch(r"([A-Za-z_][\w]*)\s*(\+?=)\s*(.*)", part)
        if not m or not m.group(3).strip():
            raise ValueError(f"Extra「{part}」要寫成 欄位=值 或 欄位+=值")
        out.append((m.group(1), m.group(2), _value(m.group(3))))
    return out


def _word_from_row(i: int, row: dict) -> Word:
    w, kind, value = _s(row.get("Word")), _s(row.get("Kind")), _s(row.get("Value"))
    if not w:
        raise ValueError("Word 空白")
    if kind not in KINDS:
        raise ValueError(f"詞類「{kind}」不認得（只能是 {'／'.join(KINDS)}）")
    phs = _PH.findall(w)
    if len(phs) > 1:
        raise ValueError("一個詞只能抓一個數字")
    if kind in _NEED_NUMBER and not phs:
        raise ValueError(f"詞類「{kind}」的詞要有 {{數字}}（例如 {{N}}秒）")
    if kind in _NEED_VALUE and not value:
        raise ValueError(f"詞類「{kind}」要填 Value")
    if kind == "目標" and not phs and not value:
        raise ValueError("詞類「目標」要有 {N} 或填 Value")
    if kind in _ARROW and value.count(">") != 1:
        raise ValueError(f"詞類「{kind}」的 Value 要寫成「原組件>新組件」")
    if kind == REFERENCE and value not in ("前", "後"):
        raise ValueError("詞類「參照」的 Value 要填 前 或 後")
    word = Word(w, kind, value, _parse_extra(row.get("Extra")), order=i, has_number=bool(phs))
    m = _PH.search(w)
    if m:
        word.percent = w[m.end():m.end() + 1] == "%"
        word.regex = re.compile(re.escape(w[:m.start()]) + f"({_NUM_RX})" + re.escape(w[m.end():]))
    else:
        word.regex = re.compile(re.escape(w))
    return word


def _combo_from_row(row: dict) -> Combo:
    cid, needs_s = _s(row.get("ComboID")), _s(row.get("Needs"))
    comp, status = _s(row.get("Component")), _s(row.get("Status"))
    if not needs_s:
        raise ValueError("Needs 空白")
    if not comp:
        raise ValueError("Component 空白")
    needs, need_kinds = [], set()
    for part in (p.strip() for p in needs_s.split(";")):
        if not part:
            raise ValueError("Needs 的「;」前後要有東西")
        if part.startswith("@"):
            if part[1:] not in KINDS:
                raise ValueError(f"Needs 的「{part}」不是詞類")
            needs.append(("kind", part[1:]))
            need_kinds.add(part[1:])
        else:
            needs.append(("word", {x.strip() for x in part.split("|") if x.strip()}))
    skind, _, skey = status[1:].partition(".") if status.startswith("@") else ("", "", "")
    if status.startswith("@") and skind not in need_kinds:
        raise ValueError(f"Status「{status}」要是 Needs 裡有的「@詞類」（或「@詞類.Key」）")
    return Combo(cid, needs, comp, status, _truthy(row.get("OncePerClause")),
                 _truthy(row.get("OnlyIfNone")), skind, skey)


def _skill_rule_from_row(row: dict) -> SkillRule:
    f, v, rp = (_s(row.get(k)) for k in ("Field", "Value", "Replace"))
    if not f:
        raise ValueError("Field 空白")
    if rp.count(">") != 1:
        raise ValueError("Replace 要寫成「原組件>新組件」")
    old, _, new = rp.partition(">")
    return SkillRule(f, v, old.strip(), new.strip())


def _fill_from_row(row: dict) -> FillRule:
    comp, field_, unit, pos = (_s(row.get(k)) for k in ("Component", "Field", "Unit", "Position"))
    if not comp:
        raise ValueError("Component 空白")
    if not field_:
        raise ValueError("Field 空白")
    if unit not in FILL_UNITS:
        raise ValueError(f"Unit「{unit}」不認得（只能是 {'／'.join(FILL_UNITS)}）")
    if pos not in FILL_POSITIONS:
        raise ValueError(f"Position「{pos}」不認得（只能是 {'／'.join(FILL_POSITIONS)}）")
    return FillRule(comp, _s(row.get("AddType")) or "*", field_, unit, pos)


def _literal_len(w: Word) -> int:
    return len(_PH.sub("#", w.word))


def rules_from_tables(word_rows: list[dict], combo_rows: list[dict],
                      fill_rows: list[dict] | None = None,
                      skill_rule_rows: list[dict] | None = None) -> tuple[RuleSet, list[str]]:
    rs, errors = RuleSet(), []
    for i, row in enumerate(word_rows or []):
        try:
            rs.words.append(_word_from_row(i, row if isinstance(row, dict) else {}))
        except ValueError as e:
            name = _s(row.get("Word")) if isinstance(row, dict) else ""
            errors.append(f"{WORDS_TABLE} 第 {i + 1} 列「{name}」：{e}")
    for i, row in enumerate(combo_rows or []):
        try:
            rs.combos.append(_combo_from_row(row if isinstance(row, dict) else {}))
        except ValueError as e:
            name = _s(row.get("ComboID")) if isinstance(row, dict) else ""
            errors.append(f"{COMBOS_TABLE} 第 {i + 1} 列「{name}」：{e}")
    for i, row in enumerate(fill_rows or []):
        try:
            rs.fills.append(_fill_from_row(row if isinstance(row, dict) else {}))
        except ValueError as e:
            errors.append(f"{FILLS_TABLE} 第 {i + 1} 列：{e}")
    for i, row in enumerate(skill_rule_rows or []):
        try:
            rs.skill_rules.append(_skill_rule_from_row(row if isinstance(row, dict) else {}))
        except ValueError as e:
            errors.append(f"{SKILL_RULES_TABLE} 第 {i + 1} 列：{e}")
    rs.words.sort(key=lambda w: (-_literal_len(w), w.order))
    return rs, errors


def load_rules(path: str) -> tuple[RuleSet, list[str]]:
    try:
        with open(path, encoding="utf-8-sig") as f:
            raw = json.load(f)
    except FileNotFoundError:
        return RuleSet(), [f"找不到規則檔：{path}"]
    except (OSError, ValueError) as e:
        return RuleSet(), [f"規則檔讀不了：{e}"]
    if isinstance(raw, list):
        return RuleSet(), ["規則檔是舊格式（一張片語規則表）；請換成新版 SkillIntroRules.json"
                           f"（「{WORDS_TABLE}」「{COMBOS_TABLE}」兩張表）"]
    if not isinstance(raw, dict) or not isinstance(raw.get(WORDS_TABLE), list):
        return RuleSet(), [f"規則檔要有「{WORDS_TABLE}」表（和「{COMBOS_TABLE}」表）"]
    lst = {k: (raw.get(k) if isinstance(raw.get(k), list) else [])
           for k in (COMBOS_TABLE, FILLS_TABLE, SKILL_RULES_TABLE)}
    return rules_from_tables(raw[WORDS_TABLE], lst[COMBOS_TABLE], lst[FILLS_TABLE], lst[SKILL_RULES_TABLE])


# ── 拆詞 ─────────────────────────────────────────────────────────────────
def tokenize(text: str, rules: RuleSet, offset: int = 0) -> list[Token]:
    """拆出詞庫裡的詞：長的詞先拆，拆走的字不能再被別的詞用；不在詞庫的字（故事）直接跳過。"""
    text = text or ""
    taken = [False] * len(text)
    out = []
    for w in rules.words:
        for m in w.regex.finditer(text):
            s, e = m.span()
            if e <= s or any(taken[s:e]):
                continue
            n, ns, ne = None, -1, -1
            if w.has_number:
                ns, ne = m.start(1) + offset, m.end(1) + offset
                n = parse_number(m.group(1))
                if n is None:
                    continue
                if w.percent:
                    n = _num_out(n / 100)
            for k in range(s, e):
                taken[k] = True
            out.append(Token(w, s + offset, e + offset, n, ns, ne))
    out.sort(key=lambda t: t.start)
    return out


def _clauses(text: str):
    pos = 0
    for m in list(CLAUSE_SPLIT.finditer(text)) + [None]:
        end = m.start() if m else len(text)
        chunk = text[pos:end]
        body = chunk.strip()
        if body:
            s = pos + len(chunk) - len(chunk.lstrip())
            yield s, body
        if m:
            pos = m.end()


# ── 組出 ─────────────────────────────────────────────────────────────────
def _new_comp(cid_status: str) -> dict:
    cid, _, st = cid_status.partition(":")
    comp = {"SkillComponentID": cid.strip()}
    if st.strip():
        comp["InfluenceStatus"] = st.strip()
    return comp


def _meta(word: Word) -> dict:
    """Extra 裡底線開頭的設定（例 _Scope=Effect、_ChanceTo=EffectValue），不寫進組件。"""
    return {k: v for k, op, v in word.extra if k.startswith("_")}


def _extra_value(word: Word, key: str):
    for k, op, v in word.extra:
        if k == key and op == "=":
            return v
    return None


def _apply_extra(comp: dict, extra):
    for k, op, v in extra:
        if k.startswith("_"):
            continue
        if op == "+=":
            lst = comp.get(k) if isinstance(comp.get(k), list) else []
            if str(v) not in lst:
                lst.append(str(v))
            comp[k] = lst
        else:
            comp[k] = v


_CID_IS = re.compile(r"^\s*([^()]+?)\s*(?:\(\s*([^()]*?)\s*\))?\s*$")


def _replace(comp: dict, old: str, new: str):
    """更換：``組件`` 或 ``組件(狀態)``；兩邊都寫狀態時連狀態一起換。"""
    mo, mn = _CID_IS.match(old or ""), _CID_IS.match(new or "")
    if not (mo and mn) or comp.get("SkillComponentID") != mo.group(1):
        return
    if mo.group(2) is not None and comp.get("InfluenceStatus", "") != mo.group(2):
        return
    comp["SkillComponentID"] = mn.group(1)
    if mn.group(2) is not None:
        comp["InfluenceStatus"] = mn.group(2)


def _label(comp: dict) -> str:
    st = comp.get("InfluenceStatus", "")
    return f"{comp['SkillComponentID']}({st})" if st else comp["SkillComponentID"]


def _hits_need(tok: Token, need) -> bool:
    kind, val = need
    return tok.kind == val if kind == "kind" else tok.word.word in val


def _run_combos(toks: list[Token], combos: list[Combo], made: list):
    used = set()
    for cb in combos:
        while True:
            pick = []
            for need in cb.needs:
                keyed = cb.status_key and need == ("kind", cb.status_kind)
                hit = next((i for i, t in enumerate(toks)
                            if i not in pick and (t.kind == ACTION or i not in used)
                            and _hits_need(t, need)
                            and (not keyed or _extra_value(t.word, cb.status_key) is not None)), None)
                if hit is None:
                    pick = None
                    break
                pick.append(hit)
            if not pick or all(toks[i].kind == ACTION for i in pick):
                break
            comp = {"SkillComponentID": cb.component}
            st = cb.status
            if st.startswith("@"):
                src = next(toks[i] for i in pick if toks[i].kind == cb.status_kind)
                st = str(_extra_value(src.word, cb.status_key)) if cb.status_key else src.word.value
            if st:
                comp["InfluenceStatus"] = st
            real = [toks[i] for i in pick if toks[i].start >= 0]
            span = (min(t.start for t in real), max(t.end for t in real))
            made.append([span, comp, cb.combo_id or cb.component, _name_pos(toks, pick, span)])
            for i in pick:
                if toks[i].kind != ACTION:
                    used.add(i)
            if cb.once:
                # 同一句只算一次：這個組合會用到的內容詞都算用過（「造成火屬性傷害」不再另算一個傷害）
                for j, t in enumerate(toks):
                    if t.kind != ACTION and any(_hits_need(t, n) for n in cb.needs):
                        used.add(j)
                break
    return used


DEGREE = "程度"


def _name_pos(toks: list[Token], pick: list[int], span) -> tuple[int, list[tuple[int, int]]]:
    """→ (數值要插的位置, 會被數字取代的程度詞)。
    位置＝組件名稱前面：名稱前一個詞（程度詞不算）是這個組合的動作詞 → 動作詞後；否則名稱前。
    程度詞：夾在那個詞和名稱之間的，加上緊貼在動作詞前面的（稍微提升）。"""
    content = [toks[i] for i in pick if toks[i].kind != ACTION and toks[i].start >= 0]
    if not content:
        return span[0], []
    first = min(content, key=lambda t: t.start)
    return _anchor_before(toks, first, [toks[i] for i in pick if toks[i].kind == ACTION and toks[i].start >= 0])


def _anchor_before(toks: list[Token], first: Token, actions: list[Token]) -> tuple[int, list[tuple[int, int]]]:
    degree = [t for t in toks if t.kind == DEGREE and t.start >= 0]
    before = [t for t in toks if t.start >= 0 and t.end <= first.start and t.kind != DEGREE]
    prev = max(before, key=lambda t: t.end) if before else None
    lo = prev.end if prev is not None else -1
    rm = [(t.start, t.end) for t in degree if t.start >= lo and t.end <= first.start]
    if prev is not None and prev.kind == ACTION and any(a is prev for a in actions):
        rm += [(t.start, t.end) for t in degree if t.end == prev.start]
        return prev.end, rm
    return first.start, rm


def _nearest(made, tok: Token):
    """同一句裡離這個詞最近的組件；一樣近時給前面那個。"""
    def gap(m):
        (s, e) = m[0]
        return max(0, s - tok.end, tok.start - e), s
    return min(made, key=gap)[1] if made else None


def compose(text: str, rules: RuleSet, master: dict | None = None) -> Composed:
    """拆詞＋組合。master＝這筆技能的母列（給整招規則用，例 主動技能的增益）。
    有備胎組合（OnlyIfNone）時：先不用備胎組一次，整段都沒組出那種組件才把備胎加回來重組。"""
    if not any(cb.only_if_none for cb in rules.combos):
        return _compose(text, rules, rules.combos, master)[0]
    first, made_ids = _compose(text, rules, [cb for cb in rules.combos if not cb.only_if_none], master)
    use = [cb for cb in rules.combos if not cb.only_if_none or cb.component not in made_ids]
    if all(not cb.only_if_none for cb in use):
        return first
    return _compose(text, rules, use, master)[0]


def _reference_idxs(toks: list[Token]) -> set[int]:
    """緊貼著「參照」詞的效果詞（處於出血、對出血的敵人）：在講條件，不組。"""
    out = set()
    refs = [t for t in toks if t.kind == REFERENCE and t.start >= 0]
    for i, t in enumerate(toks):
        if t.kind != "效果" or t.start < 0:
            continue
        for r in refs:
            if (r.word.value == "前" and r.end == t.start) or (r.word.value == "後" and r.start == t.end):
                out.add(i)
    return out


def _compose(text: str, rules: RuleSet, combos: list[Combo], master=None) -> tuple[Composed, set[str]]:
    """→ (組出結果, 「升級」替換之前組出的組件 ID)。"""
    text, _phs = strip_placeholders(text or "")
    c = Composed(text=text)
    pending: list[tuple[Token, dict | None, str]] = []      # (數字詞, 組件或 None＝技能, 欄位)
    skill_mods: list[Token] = []
    targets: list[tuple[int, Token]] = []                     # (第幾句, 目標詞)
    clause_of: dict[int, int] = {}                            # id(組件) → 第幾句
    meta_of: dict[int, dict] = {}                             # id(組件) → 效果詞的 _設定
    assumed_of: dict[int, set] = {}                           # id(組件) → 規則預設值設的欄位
    seen_effects: set[tuple[str, str]] = set()
    last_actions: list[Token] = []
    prev_made: list[dict] = []                                # 緊接的上一句組出的組件
    for ci, (off, body) in enumerate(_clauses(text)):
        toks = tokenize(body, rules, off)
        acts = [t for t in toks if t.kind == ACTION]
        if acts:
            last_actions = acts
        elif last_actions and any(t.kind == "屬性" for t in toks):
            # 「提升移動速度，攻擊速度」：沒寫動作的句子沿用上一句的動作
            toks = [Token(t.word, -1, -1) for t in last_actions] + toks
        real = [t for t in toks if t.start >= 0]
        made, used = [], set()
        if any(t.kind == "更換" for t in toks):
            # 「升級砍擊」這句是在說升級哪一招，不組組件
            skill_mods += [t for t in toks if t.kind == "更換"]
        else:
            used = _run_combos(toks, combos, made)
            refs = _reference_idxs(toks)
            for i, t in enumerate(toks):
                if t.kind != "效果" or i in used or i in refs:
                    continue
                comp = _new_comp(t.word.value)
                key = (comp["SkillComponentID"], comp.get("InfluenceStatus", ""))
                if key in seen_effects:
                    continue                    # 同一招同一種狀態只組一次（第二次多半是在講條件）
                seen_effects.add(key)
                _apply_extra(comp, t.word.extra)
                assumed_of[id(comp)] = {k for k, _op, _v in t.word.extra if not k.startswith("_")}
                meta_of[id(comp)] = _meta(t.word)
                made.append([(t.start, t.end), comp, t.word.word, _anchor_before(toks, t, [])])
            made.sort(key=lambda m: m[0])
            pure = bool(real) and all(t.kind in _PURE_MOD for t in real)
            for t in real:
                near = _nearest(made, t)
                if near is None and pure and prev_made:
                    near = prev_made[-1]        # 「…，持續2.5秒」整句只剩秒數：給緊接上一句最後的效果
                if t.kind == "秒" and near is not None:
                    near["EffectDurationTime"] = t.number
                    pending.append((t, near, "EffectDurationTime"))
                elif t.kind == "百分比" and near is not None:
                    near["EffectValue"] = t.number
                    pending.append((t, near, "EffectValue"))
                elif t.kind == "多段":
                    made += [[(t.start, t.end), {"SkillComponentID": "MultipleDamage"}, t.word.word, (t.start, [])]
                             for _ in range(max(0, int(t.number) - 1))]
                elif t.kind == "技能欄位":
                    c.skill_fields[t.word.value] = t.number
                    pending.append((t, None, t.word.value))
                elif t.kind == "目標":
                    targets.append((ci, t))
                elif t.kind == "條件" and _meta(t.word).get("_Scope") == "Effect":
                    _attach_chance(t, made, meta_of)
                elif t.kind == "條件":
                    skill_mods.append(t)
                elif t.kind == "秒內":
                    if body.strip() == t.word.word.replace("{N}", str(t.number)) or body.strip() == text[t.start:t.end]:
                        skill_mods.append(t)    # 「180秒內，」句首獨立：整招
                    else:
                        _within_clause(t, [m[1] for m in made], pending)   # 句子中間：只管這一句
        vague = [(t.start, t.end, text[t.start:t.end]) for i, t in enumerate(toks)
                 if t.start >= 0 and t.kind in (NEEDS_REWRITE, PENDING) and i not in used]
        c.unmatched += vague
        c.hits += [(t.start, t.end, f"{t.kind}　{t.word.value}".strip()) for i, t in enumerate(toks)
                   if t.start >= 0 and (t.kind not in (NEEDS_REWRITE, PENDING) or i in used)]
        if not made and not real:
            c.narrative.append((off, off + len(body), body))
        elif not made and not any(t.kind in _MODIFIER for t in real):
            c.unmatched.append((off, off + len(body), body))
        c.clauses.append(Clause(off, off + len(body), body,
                                [(text[t.start:t.end], t.kind) for t in real],
                                [_label(m[1]) for m in made]))
        for m in made:
            clause_of[id(m[1])] = ci
        c.components += [m[1] for m in made]
        c.origins += [m[2] for m in made]
        c.anchors += [(m[3][0], off + len(body), m[3][1]) for m in made]
        if made or not (real and all(t.kind in _PURE_MOD for t in real)):
            prev_made = [m[1] for m in made]        # 整句只剩數字的句子不算「上一句」
    made_ids = {comp["SkillComponentID"] for comp in c.components}
    _apply_targets(c, targets, clause_of, pending)
    _apply_skill_mods(c, skill_mods, pending)
    _apply_skill_rules(c, rules.skill_rules, master)
    c.numbers = _number_refs(c, pending)
    c.assumed = {(i, f) for i, comp in enumerate(c.components) for f in assumed_of.get(id(comp), ())}
    c.unmatched.sort()
    return c, made_ids


def _attach_chance(t: Token, made, meta_of):
    """「N%機率」給同一句後面那個效果（沒有就給最近的）；效果自己標 _ChanceTo 時，機率就是那個欄位的值。"""
    if not made:
        return
    after = [m for m in made if m[0][0] >= t.end]
    comp = (after[0] if after else min(made, key=lambda m: abs(m[0][0] - t.start)))[1]
    to = (meta_of.get(id(comp)) or {}).get("_ChanceTo")
    if to and t.number is not None:
        comp[to] = t.number
        return
    lst = comp.setdefault("ConditionOR", [])
    num = "" if t.number is None else str(t.number)
    for v in _PH.sub(num, t.word.value).split(","):
        v = v.strip()
        if v and v not in lst:
            lst.append(v)


def _within_clause(t: Token, comps: list[dict], pending: list):
    """句子中間的「在3秒內…」：只換這一句的組件、設這一句的秒數。"""
    old, _, new = t.word.value.partition(">")
    first = None
    for comp in comps:
        _replace(comp, old.strip(), new.strip())
        if "EffectDurationTime" not in comp and t.number is not None:
            comp["EffectDurationTime"] = t.number
            first = first or comp
    if first is not None:
        pending.append((t, first, "EffectDurationTime"))


def _apply_targets(c: Composed, targets: list, clause_of: dict, pending: list):
    """目標數：先看同一句；同一句沒寫就沿用前面最近一句的；前面都沒有就用整段第一個。組件自己設過的不蓋。"""
    if not targets:
        return
    by_clause: dict[int, Token] = {}
    for ci, t in targets:
        by_clause.setdefault(ci, t)
    firsts: dict[int, dict] = {}
    for comp in c.components:
        if "TargetCount" in comp:
            continue
        ci = clause_of.get(id(comp), 0)
        prev = [k for k in by_clause if k <= ci]
        tok = by_clause[max(prev)] if prev else targets[0][1]
        comp["TargetCount"] = tok.number if tok.number is not None else _value(tok.word.value)
        firsts.setdefault(id(tok), comp)
    for _ci, t in targets:
        if t.number is not None and id(t) in firsts:
            pending.append((t, firsts[id(t)], "TargetCount"))


def _apply_skill_rules(c: Composed, rules: list[SkillRule], master):
    if not master or not rules:
        return
    for r in rules:
        v = master.get(r.field)
        same = (_truthy(v) == _truthy(r.value)) if _s(r.value).lower() in ("true", "false") \
            else _s(v) == _s(r.value)
        if same:
            for comp in c.components:
                _replace(comp, r.old, r.new)


def _number_refs(c: Composed, pending) -> list[NumRef]:
    """每個數字最後填到哪；被後面的數字蓋掉的不算。"""
    pos = {id(comp): i for i, comp in enumerate(c.components)}
    last = {}
    for t, comp, fname in pending:
        if t.nstart < 0:
            continue
        if comp is None:
            ok, key = c.skill_fields.get(fname) == t.number, (None, fname)
        else:
            if id(comp) not in pos:
                continue
            ok, key = comp.get(fname) == t.number, (pos[id(comp)], fname)
        if not ok:
            continue
        end = t.nend + (1 if c.text[t.nend:t.nend + 1] in UNIT_FIELD else 0)
        last[key] = NumRef(t.nstart, end, c.text[t.nstart:end], key[0], fname)
    return sorted(last.values(), key=lambda n: n.start)


def _apply_skill_mods(c: Composed, mods: list[Token], pending: list):
    """整招的修飾：裝備這類整招條件（放第一個組件）、更換、句首獨立的「N秒內」。目標數另由 _apply_targets 處理。"""
    for t in mods:
        if t.kind == "條件" and c.components:
            lst = c.components[0].setdefault("ConditionOR", [])
            num = "" if t.number is None else str(t.number)
            for v in _PH.sub(num, t.word.value).split(","):
                v = v.strip()
                if v and v not in lst:
                    lst.append(v)
        elif t.kind in ("更換", "秒內"):
            old, _, new = t.word.value.partition(">")
            first = None
            for comp in c.components:
                _replace(comp, old.strip(), new.strip())
                if t.kind == "秒內" and "EffectDurationTime" not in comp \
                        and comp.get("SkillComponentID") == new.strip():
                    comp["EffectDurationTime"] = t.number
                    first = first or comp
            if first is not None:
                pending.append((t, first, "EffectDurationTime"))
