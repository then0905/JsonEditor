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
from dataclasses import dataclass, field, replace

from .intro_placeholders import Placeholder, keyed_value, strip as strip_placeholders

WORDS_TABLE = "詞庫"
COMBOS_TABLE = "組合"
FILLS_TABLE = "數值寫法"
SKILL_RULES_TABLE = "整招規則"
REVIEW_TABLE = "待確認句型"
SENTENCES_TABLE = "補句範本"
EXTERNALS_TABLE = "外部數值"
REVIEW_SCOPES = {"Clause": "本句", "Sentence": "句子（句首到本句）", "Before": "前文（本句之前的全文）",
                 "After": "後文（本句開頭到結尾）", "Whole": "全文"}
FILL_UNITS = {"%": 100.0, "點": 1.0, "秒": 1.0, "距離": 1.0, "百分點": 1.0, "": 1.0}
# 空白＝只寫數字（筆記「灼傷x」）；距離＝擊退x距離；百分點＝原值就是百分比（格擋率 15＝15%）：{15:…}% ，% 寫在括號外
PERCENT_POINT = "百分點"
FILL_POSITIONS = ("名稱前", "名稱後", "句尾", "指定字前")
NEEDS_REWRITE = "要改寫"
ACTION = "動作"

KIND_HELP = {
    "目標": "目標數：Word 有 {N} 就取數字，否則填 Value（如 1、-1）；套到整招每個組件（組件自己設過的不蓋）",
    "秒": "秒數 → 最近效果的 EffectDurationTime；那句沒有效果就給上一句最後一個（上一句是傷害這類不用秒數的，往前給區域這類會用秒數的）",
    "秒內": "「N秒內」填「原組件>新組件」（如 PassiveBuff>ContinuanceBuff），獨立時間套用到句號前的後續增益",
    "點數": "明寫的 N 點，對應屬性數值；降低時取負值",
    "百分比": "百分比 → 最近效果的 EffectValue（% 自動 ÷100）",
    "多段": "「N次」：多加 N-1 個 MultipleDamage",
    "動作": "提升、造成、回復…；給組合表用，同句可共用；下一句沒寫動作時沿用",
    "屬性": "增減益的屬性；Value 填 InfluenceStatus（如 AS）",
    "元素": "屬性傷害的元素；Value 填 InfluenceStatus（如 FireDamage）",
    "名詞": "傷害、生命值…；給組合表用",
    "依職業": "沒寫明近戰／遠程／魔法的屬性（攻擊力、命中…）；Value 填「攻擊類型=狀態」用；分隔，"
              "例 MeleeATK=MeleeATK；RemoteATK=RemoteATK；隊伍=ATK。照技能 AdditionMode、再照職業最常用的判斷；"
              "那句提到隊友／友軍時用「隊伍」",
    "效果": "單詞就是一個組件：Value 填「組件」或「組件:狀態」；Extra 可補欄位",
    "條件": "Value 填 ConditionOR 值。Extra 可指定 _Scope=Effect 給單一效果或 _Scope=Equipment 給同裝備分支",
    "更換": "Value 填「原組件>新組件」，整招換掉；這一句本身不組組件（如「升級砍擊」）",
    "疊加": "「最多疊加N次」：Value 填「原組件>新組件」（逗號分隔多組，如 PassiveBuff>AdditiveBuff,Debuff>AdditiveBuff），"
            "把同一句（這句沒有就上一句）最近的那個效果換掉；Extra 的 _NumberTo 指定次數寫進哪個欄位（如 Bonus）",
    "技能欄位": "Value 填技能欄位名，抓到的數字寫進去（如「吟唱{N}秒」→ ChantTime）",
    "忽略": "認得、但不產生資料（避免被列成沒認出）",
    "程度": "較高的、大量、稍微…；從 Data 補數字時，緊貼著數字的程度詞會被數字取代",
    "對敵": "其、對方、目標…：「降低其防禦力」這種對敵人的降低（給組合表用）",
    "參照": "處於、每層、的敵人…：緊貼著效果詞時表示在講條件，那個效果不組；Value 填 前（詞在效果前）或 後",
    "區域內": "「在{區域}上／中」：{區域} 換成同一段說明裡區域詞 Extra _Area 寫的名稱（「留下痕跡」_Area=痕跡）；"
             "同一句的增益若沒有自己的持續秒數＝站在區域上才有效，換成 Value 的組件（Utility，區域每次刷新）",
    "待補": "認得、但規則還沒資料（例裝備條件代碼還沒有）：列為沒認出；Value 寫原因",
    NEEDS_REWRITE: "認得但說得不夠清楚（如只寫「攻擊力」）→ 列為沒認出，提醒改說明",
}
REFERENCE, PENDING, ENEMY, STACK = "參照", "待補", "對敵", "疊加"
TRIGGER = "EventTrigger"
KINDS = tuple(KIND_HELP)
_NEED_NUMBER = {"點數", "秒", "秒內", "百分比", "多段", "技能欄位", "疊加"}
_NEED_VALUE = {"區域內", "秒內", "屬性", "依職業", "元素", "效果", "條件", "更換", "技能欄位", "疊加"}
JOB_STAT, TEAM = "依職業", "隊伍"
ATTACK_KEY = "__attack__"          # 母列上由外面算好的「這個職業最常用的 AdditionMode」
_TEAM_RX = re.compile(r"隊友|友軍|隊伍|友方|全隊")
_ARROW = {"秒內", "更換"}
_MODIFIER = {"點數", "目標", "條件", "更換", "秒內", "忽略", "區域內", "秒", "百分比", "技能欄位", "疊加", NEEDS_REWRITE, "待補"}
_PURE_MOD = {"點數", "秒", "百分比", "忽略", "程度", "疊加"}     # 整句只有這些詞：數字才能給上一句
# 描述招式的句子（「朝目標攻擊」「揮出巨大的雙手劍」）：只有這些詞類、同一句有組件時當敘述句
_FLAVOR_KINDS = {"名詞", "對敵", "參照", "程度", "忽略", "元素", "區域內"}
_NEUTRAL_ACTIONS = {"進行"}                               # 「進行攻擊」的進行不算施加效果
_NOT_FLAVOR = re.compile(r"若|當|如果|假如|期間|每|無法|不能|不得|不可|不會|不列|免疫|必定|只能|才|會|轉移|迫使|越|「"
                         r"|[0-9０-９]|時$|後$|前$")

_PH = re.compile(r"\{([^{}]+)\}")
SKILL_SLOT = "{技能}"
AREA_SLOT = "{區域}"            # 「在{區域}上」：同一段說明裡區域詞的 _Area 名稱
ZONE_IN = "區域內"
SKILLS_KEY = "__skills__"       # 母列上的同職業技能名單（技能名稱 → {ID}），compose_skill 放上去
_NUM_RX = r"\d+(?:\.\d+)?|[零一二兩三四五六七八九十]+"
_CN_DIGIT = {"零": 0, "一": 1, "二": 2, "兩": 2, "三": 3, "四": 4,
             "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}
_BREAK = re.compile(r"[。；;!！?？\n]")
# 「造成…傷害並附帶小量的火焰傷害」：主傷害和附帶的屬性傷害是兩個效果（Swashbuckler_14），也在這裡斷開
CLAUSE_SPLIT = re.compile(r"[，。；,;!！?？\n]|(?<=.)(?=(?:並且|並|但會|以及)(?:降低|減少|下降|增加|提高|提升|提昇))"
                          r"|(?<=傷害)(?=並(?:附帶|附加))")
_WIDTH = str.maketrans("０１２３４５６７８９．％（）", "0123456789.%()")


def _s(v) -> str:
    if v is None or (isinstance(v, float) and v != v):
        return ""
    return str(v).strip()


def parse_number(s: str) -> int | float | None:
    s = _s(s).translate(_WIDTH)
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
    area_slot: tuple = ()       # 「在{區域}上」：(前段, 後段)；拆詞時照這段說明出現的區域名稱展開
    skill_slot: tuple = ()      # 「消耗所有{技能}」：(前段, 後段)；{技能} 換成同職業的技能名稱，Extra 的 {技能} 換成那招的 ID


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
    position: str           # 名稱前 ／ 句尾（句尾寫成「，持續N秒」）／ 指定字前（插在 anchor 那段字前面）
    anchor: str = ""        # 指定字前：例「機率」→「有{30%}機率」
    status: str = "*"       # InfluenceStatus；* ＝不限（單位「百分點」一定要指定狀態，例 BlockRate）


@dataclass
class RuleSet:
    words: list[Word] = field(default_factory=list)
    combos: list[Combo] = field(default_factory=list)
    fills: list[FillRule] = field(default_factory=list)
    skill_rules: list[SkillRule] = field(default_factory=list)
    reviews: list["ReviewRule"] = field(default_factory=list)
    sentences: list["SentenceRule"] = field(default_factory=list)
    externals: list["ExternalSource"] = field(default_factory=list)

    def percent_points(self) -> frozenset:
        """數值寫法裡單位是「百分點」的狀態：說明寫 15% 就是資料的 15（不是 0.15）。"""
        return frozenset(f.status for f in self.fills if f.unit == PERCENT_POINT)


@dataclass
class ExternalSource:
    """說明裡 {1.5秒:設定.TrapInstallTime} 的「設定」：對應哪個 JSON、哪一欄是主鍵、哪一欄是值。"""
    prefix: str
    file: str                   # 相對於 SkillData 所在資料夾，或絕對路徑
    key_col: str
    val_col: str


def _external_from_row(row: dict) -> ExternalSource:
    vals = [_s(row.get(k)) for k in ("Prefix", "File", "KeyCol", "ValueCol")]
    for k, v in zip(("Prefix", "File", "KeyCol", "ValueCol"), vals):
        if not v:
            raise ValueError(f"{k} 空白")
    if not re.fullmatch(r"[^\x00-\x7f.#]+", vals[0]) or vals[0] == "技能":
        raise ValueError(f"Prefix「{vals[0]}」要是中文、不能是「技能」（例 設定）")
    return ExternalSource(*vals)


_SLOT_RX = re.compile(r"\{([A-Za-z_]\w*(?:\.[A-Za-z_]\w*)?):([%點秒]?)\}")


@dataclass
class SentenceRule:
    """補句範本：Data 有這個組件的值、說明整句都沒寫時，補數字時把這句加在說明最後；拆說明時認得這句。
    Sentence 裡的 {欄位:單位} 是數字位置，例「此傷害無視{Bonus.IgnoreDEF:%}防禦」「陷阱存在時間為{EffectDurationTime:秒}」。"""
    component: str
    sentence: str
    slots: list[tuple[str, str, str]]       # (欄位, 代碼, 單位)；「Bonus.IgnoreDEF」→ ("Bonus", "IgnoreDEF", "%")
    regex: re.Pattern


def _sentence_from_row(row: dict) -> SentenceRule:
    comp, sent = _s(row.get("Component")), _s(row.get("Sentence"))
    if not comp:
        raise ValueError("Component 空白")
    slots, pat, pos = [], "", 0
    for m in _SLOT_RX.finditer(sent):
        fld, _, key = m.group(1).partition(".")
        slots.append((fld, key, m.group(2)))
        pat += re.escape(sent[pos:m.start()]) + r"(\d+(?:\.\d+)?)\s*" + re.escape(m.group(2))
        pos = m.end()
    if not slots:
        raise ValueError("Sentence 要有 {欄位:單位} 數字位置（例 此傷害無視{Bonus.IgnoreDEF:%}防禦）")
    return SentenceRule(comp, sent, slots, re.compile(pat + re.escape(sent[pos:])))


@dataclass
class ReviewRule:
    """待確認句型：各範圍的句型都要對到、排除句型對不到時，這一句不組組件、列成待確認。"""
    patterns: dict[str, re.Pattern]          # 範圍（Clause／Sentence…）→ 句型
    exclude: re.Pattern | None
    reason: str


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
    key: str = ""                           # 清單欄位裡的代碼（Random_0.3 → Random）；空白＝整格就是這個數字


@dataclass
class Composed:
    text: str = ""                          # 拆詞用的純文字（佔位符已換回顯示文字）
    numbers: list[NumRef] = field(default_factory=list)
    zone_alt: dict[int, str] = field(default_factory=dict)  # id(組件) → 換成區域效果前的組件（資料有秒數時照資料，見 pair_components）
    counts: list[tuple[int, int, tuple]] = field(default_factory=list)    # 「最多3次」的「3次」(起, 迄, 數哪些組件)
    skill_fields: dict[str, object] = field(default_factory=dict)
    components: list[dict[str, object]] = field(default_factory=list)
    origins: list[str] = field(default_factory=list)
    hits: list[tuple[int, int, str]] = field(default_factory=list)        # 認得的詞 (起, 迄, 說明)
    unmatched: list[tuple[int, int, str]] = field(default_factory=list)   # 沒認出的句子／要改寫的詞
    review: list[str] = field(default_factory=list)  # 人工確認事項，不寫入遊戲欄位
    placeholders: list[Placeholder] = field(default_factory=list)
    target_words: dict[int, str] = field(default_factory=dict)  # 組件序號 → 對應的目標詞
    narrative: list[tuple[int, int, str]] = field(default_factory=list)   # 敘述句：整句沒有任何認得的詞（不算落差）
    assumed: set = field(default_factory=set)   # (組件序號, 欄位)：規則預設值（詞的 Extra），不是說明寫的
    clauses: list[Clause] = field(default_factory=list)
    anchors: list[tuple] = field(default_factory=list)   # 每個組件的 (名稱前位置, 句尾位置, 要被數字取代的程度詞 [(起,迄)], 名稱後位置)
    no_fill: set = field(default_factory=set)   # id(組件)：詞的 _Slot=-，從 Data 補數字時不插在名稱旁（句尾秒數照補）
    slotted: set = field(default_factory=set)   # id(組件)：詞的 _Slot 指定了數字位置（含動作詞開頭的預設），補數字照它放
    percent_points: frozenset = frozenset()     # 單位「百分點」的狀態（格擋率）：說明的 15% 就是資料 15


# ── 讀規則 ───────────────────────────────────────────────────────────────
def _slot_regex(w: str, cut: int) -> re.Pattern:
    """補數字插在詞中間（「降低{75%}接下來…」）：拆回時那個數字不能讓詞認不出來。"""
    return re.compile(re.escape(w[:cut]) + r"(?:[ \t]*(?P<slot>\d+(?:\.\d+)?[ \t]*(?:[%％點秒]|距離)?)[ \t]*)?"
                      + re.escape(w[cut:]))


NOT_GIVING = ("受到", "所受")       # 「受到…」是條件不是給數值的動作：數字不放它後面


def _default_action_slots(words: list) -> None:
    """動作詞開頭的詞（減少回復量、降低在煙霧中友軍受到的攻擊命中率）沒寫 _Slot 時，數字預設放動作詞後面
    （使用者 12-16：獲得／降低／提高／增加…後面接數值）。"""
    acts = sorted((w.word for w in words if w.kind == ACTION and w.word not in NOT_GIVING), key=len, reverse=True)
    for w in words:
        if w.kind == ACTION or w.has_number or any(k == "_Slot" for k, _op, _v in w.extra):
            continue
        a = next((a for a in acts if w.word.startswith(a) and len(a) < len(w.word)), None)
        if a:
            w.extra.append(("_Slot", "=", a))
            if not (w.skill_slot or w.area_slot):   # 有 {技能}／{區域} 的詞在拆詞時才照名稱建正規式（_named_words）
                w.regex = _slot_regex(w.word, len(a))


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
    slot = w.split(SKILL_SLOT) if SKILL_SLOT in w else None
    if slot is not None and len(slot) != 2:
        raise ValueError(f"一個詞只能有一個 {SKILL_SLOT}")
    area = w.split(AREA_SLOT) if AREA_SLOT in w else None
    if area is not None and len(area) != 2:
        raise ValueError(f"一個詞只能有一個 {AREA_SLOT}")
    if kind == ZONE_IN and area is None:
        raise ValueError(f"詞類「{ZONE_IN}」的詞要有 {AREA_SLOT}（例 在{AREA_SLOT}上）")
    phs = _PH.findall(w.replace(SKILL_SLOT, "").replace(AREA_SLOT, ""))
    if slot is not None and phs:
        raise ValueError(f"有 {SKILL_SLOT} 的詞不能再抓數字")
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
    if kind == JOB_STAT and not job_map(value):
        raise ValueError("詞類「依職業」的 Value 要寫「攻擊類型=狀態」，用；分隔（例 MeleeATK=MeleeATK；隊伍=ATK）")
    if kind == REFERENCE and value not in ("前", "後"):
        raise ValueError("詞類「參照」的 Value 要填 前 或 後")
    word = Word(w, kind, value, _parse_extra(row.get("Extra")), order=i, has_number=bool(phs))
    m = _PH.search(w)
    if slot is not None:
        word.skill_slot = tuple(slot)       # 正規式在拆詞時才照技能名單建
    elif area is not None:
        word.area_slot = tuple(area)        # 正規式在拆詞時才照說明裡的區域名稱建
    elif m:
        word.percent = w[m.end():m.end() + 1] == "%"
        prefix, suffix = re.escape(w[:m.start()]), re.escape(w[m.end():])
        word.regex = re.compile(prefix + (r"[ \t]*" if prefix else "") +
                                f"({_NUM_RX})" + (r"[ \t]*" if suffix else "") + suffix)
    else:
        slot = next((str(v) for k, _op, v in word.extra if k == "_Slot"), "")
        cut = w.find(slot) + len(slot) if slot and slot != "-" and slot in w else -1
        if 0 < cut < len(w):
            word.regex = _slot_regex(w, cut)
        else:
            word.regex = re.compile(re.escape(w))
    return word


def job_map(value: str) -> dict[str, str]:
    """「MeleeATK=MeleeATK；隊伍=ATK」→ {攻擊類型: 狀態}；格式不對回空 dict。"""
    out = {}
    for part in re.split(r"[;；]", value or ""):
        if not part.strip():
            continue
        k, eq, v = part.partition("=")
        if not eq or not k.strip() or not v.strip():
            return {}
        out[k.strip()] = v.strip()
    return out


def _modes(v) -> list[str]:
    return [p.strip() for p in re.split(r"[、,，/]", _s(v)) if p.strip()]


def _attack_of(master: dict | None, mapping: dict[str, str]) -> tuple[str, list[str]]:
    """→ (對照表裡用的攻擊類型, 候選)。技能自己的 AdditionMode 優先，否則用職業的；
    候選有好幾種時，只留對照表有的（混合職業的「物理攻擊力」只可能是近戰）。"""
    master = master or {}
    cands = _modes(master.get("AdditionMode")) or _modes(master.get(ATTACK_KEY))
    hit = [m for m in cands if m in mapping]
    return (hit[0] if len(hit) == 1 else ""), cands


def _is_team(body: str, sentence: str) -> bool:
    """本句或同一句前面提到隊友／友軍；本句自己寫「自身／自己」（沒寫隊友）就不算。"""
    if _TEAM_RX.search(body):
        return True
    return bool(_TEAM_RX.search(sentence)) and not re.search(r"自身|自己", body)


def _resolve_job_word(t: Token, body: str, master: dict | None, sentence: str = "") -> Token:
    """「依職業」的詞換成屬性詞；判斷不了就換成「要改寫」並寫原因。"""
    if t.kind != JOB_STAT:
        return t
    mapping = job_map(t.word.value)
    key, cands = (TEAM, []) if TEAM in mapping and _is_team(body, sentence) else _attack_of(master, mapping)
    if key in mapping:
        word = replace(t.word, kind="屬性", value=mapping[key])
    elif cands and not any(m in mapping for m in cands):
        word = replace(t.word, kind=NEEDS_REWRITE,
                       value=f"這個職業的攻擊類型是 {'、'.join(cands)}，對不到「{t.word.word}」，請寫明屬性")
    else:
        word = replace(t.word, kind=NEEDS_REWRITE,
                       value="這個職業的攻擊類型不只一種（或還沒有攻擊技能），請寫明近距離、遠距離或魔法")
    return Token(word, t.start, t.end, t.number, t.nstart, t.nend)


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
    anchor = _s(row.get("Anchor"))
    if pos == "指定字前" and not anchor:
        raise ValueError("Position 是「指定字前」時 Anchor 要填（例 機率）")
    status = _s(row.get("Status")) or "*"
    if unit == PERCENT_POINT and status == "*":
        raise ValueError("Unit 是「百分點」時 Status 要填（例 BlockRate）")
    return FillRule(comp, _s(row.get("AddType")) or "*", field_, unit, pos, anchor, status)


def _literal_len(w: Word) -> int:
    # 「區域持續5秒」先保留效果名稱，再由「5秒」取得時間。
    return len(_PH.sub("#", w.word)) + (1 if w.kind == "效果" and not w.has_number else 0)


def _review_from_row(row: dict) -> ReviewRule:
    reason = _s(row.get("Reason"))
    if not reason:
        raise ValueError("Reason 空白")
    pats = {}
    for col in (*REVIEW_SCOPES, "Exclude"):
        v = _s(row.get(col))
        if v:
            try:
                pats[col] = re.compile(v)
            except re.error as e:
                raise ValueError(f"{col} 的句型寫錯：{e}") from None
    exclude = pats.pop("Exclude", None)
    if not pats:
        raise ValueError(f"至少要填一個句型（{'／'.join(REVIEW_SCOPES)}）")
    return ReviewRule(pats, exclude, reason)


def rules_from_tables(word_rows: list[dict], combo_rows: list[dict],
                      fill_rows: list[dict] | None = None,
                      skill_rule_rows: list[dict] | None = None,
                      review_rows: list[dict] | None = None,
                      sentence_rows: list[dict] | None = None,
                      external_rows: list[dict] | None = None) -> tuple[RuleSet, list[str]]:
    _NAMED_CACHE.clear()              # 重新載入規則：舊詞的展開結果不會再用到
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
    for i, row in enumerate(review_rows or []):
        try:
            rs.reviews.append(_review_from_row(row if isinstance(row, dict) else {}))
        except ValueError as e:
            errors.append(f"{REVIEW_TABLE} 第 {i + 1} 列：{e}")
    for i, row in enumerate(sentence_rows or []):
        try:
            rs.sentences.append(_sentence_from_row(row if isinstance(row, dict) else {}))
        except ValueError as e:
            errors.append(f"{SENTENCES_TABLE} 第 {i + 1} 列：{e}")
    for i, row in enumerate(external_rows or []):
        try:
            rs.externals.append(_external_from_row(row if isinstance(row, dict) else {}))
        except ValueError as e:
            errors.append(f"{EXTERNALS_TABLE} 第 {i + 1} 列：{e}")
    _default_action_slots(rs.words)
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
           for k in (COMBOS_TABLE, FILLS_TABLE, SKILL_RULES_TABLE, REVIEW_TABLE, SENTENCES_TABLE, EXTERNALS_TABLE)}
    return rules_from_tables(raw[WORDS_TABLE], lst[COMBOS_TABLE], lst[FILLS_TABLE], lst[SKILL_RULES_TABLE],
                             lst[REVIEW_TABLE], lst[SENTENCES_TABLE], lst[EXTERNALS_TABLE])


# ── 拆詞 ─────────────────────────────────────────────────────────────────
_NAMED_CACHE: dict = {}


def _named_words(w: Word, names) -> list[tuple[Word, re.Pattern]]:
    """「消耗所有{技能}」→ 每個技能名稱一個詞（Extra 的 {技能} 換成 ID）；同名多招或沒給名單就不展開。
    names＝{技能名稱: {技能 ID…}}（同職業，見 intro_apply.skill_catalog）。
    同一個詞、同一份名單（同一個物件）結果一樣 → 快取（批次每段說明都會用到）。"""
    key = (id(w), id(names))
    hit = _NAMED_CACHE.get(key)
    if hit is not None and hit[0] is w and hit[1] is names:
        return hit[2]
    if len(_NAMED_CACHE) > 20000:
        _NAMED_CACHE.clear()
    out = _build_named(w, names)
    _NAMED_CACHE[key] = (w, names, out)
    return out


def _build_named(w: Word, names) -> list[tuple[Word, re.Pattern]]:
    out = []
    for name in sorted(names or {}, key=len, reverse=True):
        ids = names[name]
        if not name or len(ids) != 1:
            continue
        sid = next(iter(ids))
        extra = [(k, op, str(v).replace(SKILL_SLOT, sid) if isinstance(v, str) else v) for k, op, v in w.extra]
        word = replace(w, word=w.skill_slot[0] + name + w.skill_slot[1], extra=extra, skill_slot=())
        slot = next((str(v) for k, _op, v in word.extra if k == "_Slot"), "")
        cut = word.word.find(slot) + len(slot) if slot and slot != "-" and slot in word.word else -1
        out.append((word, _slot_regex(word.word, cut) if 0 < cut < len(word.word) else re.compile(re.escape(word.word))))
    return out


def _area_words(w: Word, areas) -> list[tuple[Word, re.Pattern]]:
    """「在{區域}上」→ 每個區域名稱一個詞（「在痕跡上」）；這段說明沒有區域就不展開。"""
    out = []
    for name in sorted(set(areas or ()), key=len, reverse=True):
        word = replace(w, word=w.area_slot[0] + name + w.area_slot[1], area_slot=())
        out.append((word, re.compile(re.escape(word.word))))
    return out


def area_names(text: str, rules: RuleSet) -> list[str]:
    """說明裡出現的區域詞（Extra 有 _Area）→ 區域名稱（「留下痕跡」→ 痕跡）。"""
    return [str(_meta(w)["_Area"]) for w in rules.words
            if _meta(w).get("_Area") and not w.has_number and w.word in (text or "")]


def tokenize(text: str, rules: RuleSet, offset: int = 0, names=None, areas=()) -> list[Token]:
    """拆出詞庫裡的詞：長的詞先拆，拆走的字不能再被別的詞用；不在詞庫的字（故事）直接跳過。
    names：技能名稱 → ID（詞裡有 {技能} 時用）；areas：這段說明的區域名稱（詞裡有 {區域} 時用）。"""
    text = (text or "").translate(_WIDTH)    # 一對一正規化，保留原文座標
    taken = [False] * len(text)
    out = []
    pairs = []
    for w in rules.words:
        pairs += (_named_words(w, names) if w.skill_slot else _area_words(w, areas) if w.area_slot
                  else [(w, w.regex)])
    for w, rx in pairs:
        for m in rx.finditer(text):
            s, e = m.span()
            if w.has_number and m.start(1) and text[m.start(1)-1] in "0123456789.":
                continue  # 不把較長數字的尾巴當成另一個數字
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
            inner = m.span("slot") if "slot" in rx.groupindex and m.group("slot") else (0, 0)
            for k in range(s, e):
                taken[k] = not inner[0] <= k < inner[1]    # 夾在詞中間的數字留給數字詞讀（「提升10%刺擊的傷害」）
            out.append(Token(w, s + offset, e + offset, n, ns, ne))
    out.sort(key=lambda t: t.start)
    return out


_NUM_OPT = r"(?:\d+(?:\.\d+)?\s*[%％]\s*)?"


def _clauses(text: str):
    pos = 0
    for m in list(CLAUSE_SPLIT.finditer(text)) + [None]:
        end = m.start() if m else len(text)
        # 「使其攻擊速度，移動速度降低」是共用句尾動作的一串屬性。
        # 從 Data 補回數字後（「並使25%其攻擊速度，25%移動速度降低」）也一樣。
        if (m and m.group() in ("，", ",") and re.search(rf"(?:[使令]{_NUM_OPT}其|目標的?){_NUM_OPT}攻擊速度$", text[pos:end])
                and re.match(rf"{_NUM_OPT}移動速度(?:降低|下降|減少)", text[m.end():])):
            continue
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
    shared = set()      # 已經被前一個組件當名稱開頭的對象詞（「並使其攻擊速度，移動速度降低」的「其」）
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
            st = cb.status
            if st.startswith("@"):
                src = next(toks[i] for i in pick if toks[i].kind == cb.status_kind)
                st = str(_extra_value(src.word, cb.status_key)) if cb.status_key else src.word.value
            # 「遠近攻擊」＝MeleeATK,RemoteATK：一個狀態一個組件
            comps = [{"SkillComponentID": cb.component, **({"InfluenceStatus": x} if x else {})}
                     for x in ([v.strip() for v in st.split(",") if v.strip()] or [""])]
            # 同一動作可以領多個屬性，數字距離必須從各自的名稱量起。
            real = [toks[i] for i in pick if toks[i].start >= 0 and toks[i].kind != ACTION]
            if not real:
                break
            span = (min(t.start for t in real), max(t.end for t in real))
            # 「降低其攻擊力、魔法攻擊力」兩種名稱可共用同一個弱化狀態。
            for comp in comps:
                shared_debuff = (cb.component == "Debuff" and any(m[1] == comp for m in made)
                                 and sum(t.kind in ("百分比", "點數") for t in toks) <= 1)
                if not shared_debuff:
                    made.append([span, comp, cb.combo_id or cb.component, _name_pos(toks, pick, span, shared)])
            shared |= {i for i in pick if toks[i].kind == ENEMY}
            share_enemy = any(toks[i].kind not in (ACTION, ENEMY) for i in pick)
            for i in pick:
                if toks[i].kind != ACTION and not (share_enemy and toks[i].kind == ENEMY):
                    used.add(i)
            if cb.once:
                # 同一句只算一次：這個組合會用到的內容詞都算用過（「造成火屬性傷害」不再另算一個傷害）
                for j, t in enumerate(toks):
                    if t.kind != ACTION and any(_hits_need(t, n) for n in cb.needs):
                        used.add(j)
                break
    return used


DEGREE = "程度"


def _name_pos(toks: list[Token], pick: list[int], span, shared=()) -> tuple[int, list[tuple[int, int]]]:
    """→ (數值要插的位置, 會被數字取代的程度詞)。
    位置＝組件名稱前面：名稱前一個詞（程度詞不算）是這個組合的動作詞 → 動作詞後；否則名稱前。
    程度詞：夾在那個詞和名稱之間的，加上緊貼在動作詞前面的（稍微提升）。"""
    content = [toks[i] for i in pick if toks[i].kind != ACTION and toks[i].start >= 0 and i not in shared] \
        or [toks[i] for i in pick if toks[i].kind != ACTION and toks[i].start >= 0]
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
    if prev is not None and prev.kind == ACTION:
        # 緊貼在動作詞前面的程度詞也換成數字（稍微提升、小量提升怪物的仇恨值 Monk_1）
        rm += [(t.start, t.end) for t in degree if t.end == prev.start]
        if any(a is prev for a in actions):
            return prev.end, rm
    return first.start, rm


_BUFFS = {"PassiveBuff", "ContinuanceBuff"}
_DAMAGE = {"Damage", "ElementDamage", "MultipleDamage"}
_LOWER = {"降低", "減少", "下降", "減低"}
_NUMERIC = {"百分比", "點數", "秒"}


def _review(c, tok, reason):
    raw = c.text[tok.start:tok.end]
    c.unmatched.append((tok.start, tok.end, raw))
    c.review.append(f"「{raw}」{reason}")


def _context_tokens(c, toks, body, off, reviews=()):
    """先隔開條件、資源與冷卻數字，避免被當成施加效果。"""
    # 只看本句已出現的限制。句號之後的自身效果獨立判斷。
    sentence = _BREAK.split(c.text[:off + len(body)])[-1]
    scope = {"Clause": body, "Sentence": sentence, "Before": c.text[:off], "After": c.text[off:], "Whole": c.text}
    for rv in reviews:
        if all(p.search(scope[k]) for k, p in rv.patterns.items()) and not (rv.exclude and rv.exclude.search(body)):
            c.unmatched.append((off, off + len(body), body))
            c.review.append(f"「{body}」{rv.reason}")
            return []
    if ("冷卻" in body and any(t.kind == "秒" for t in toks)
            and not any(t.kind == "效果" for t in toks)):
        c.unmatched.append((off, off + len(body), body))
        c.review.append(f"「{body}」請確認觸發條件或冷卻設定")
        return []
    keep = []
    for t in toks:
        if t.word.word == "治癒術的回復量" and "生命回復量" in body and "減少" in body:
            continue  # 同一組重傷效果列舉多種回復來源
        if t.kind == "效果" and t.word.word == "中毒" and "受到的中毒" in body:
            continue  # 提升受到的中毒傷害，並未再次施毒
        before, after = c.text[off:t.start], c.text[t.end:off + len(body)]
        if t.kind == "目標" and "所有友" in t.word.word and "區域" in body and "持續性" in body:
            continue  # 區域內友軍和隊伍全體使用不同的目標代碼
        if t.kind == "點數" and (after.startswith(("怒氣", "能量", "魔力消耗")) or before.endswith(("消耗", "花費", "每"))):
            _review(c, t, "資源數量，請確認消耗設定")
        elif t.kind == "秒" and (re.match(r"的?冷卻|後", after) or before.endswith(("冷卻", "冷卻時間", "間隔", "每"))):
            _review(c, t, "請確認冷卻、延遲或觸發間隔")
        else:
            keep.append(t)
    return keep


def _number_owner(made, t, text, used, toks):
    if t.kind not in _NUMERIC:
        return None
    # 沒有明寫是哪一種攻擊力時，連它的數字也要保留，不可移給旁邊的屬性。
    choices = [m for m in made if m[1]["SkillComponentID"] not in ("MultipleDamage", "EnhanceSkill")]
    for i, other in enumerate(toks):
        if other.kind in (NEEDS_REWRITE, PENDING) and i not in used:
            choices.append([(other.start, other.end), None])
    if len(choices) > 1:
        # 先在同一列舉項裡找，例如「提升8點防禦、5點格擋」。
        local = [m for m in choices if not re.search(
            r"、|以及|並且|與|及|並", text[min(m[0][1], t.end):max(m[0][0], t.start)])]
        if local:
            choices = local
    if t.kind == "秒":
        timed = [m for m in choices if m[1] is None or m[1]["SkillComponentID"] not in _DAMAGE]
        if timed:
            choices = timed
    return _nearest(choices, t)


def _placeholder_owner(t, phs, earlier: list[dict], made):
    """數字寫成 {3點:PassiveBuff#2} 時，照佔位符指定的第幾個給（只在同一句組出的效果裡找；Chaser_15）。
    增益在這時候還沒換成 ContinuanceBuff，所以 PassiveBuff／ContinuanceBuff 視為同一種。"""
    if t.kind not in _NUMERIC or t.nstart < 0:
        return None
    from .intro_placeholders import parse_ref
    ph = next((p for p in phs if p.plain_start <= t.nstart < p.plain_end), None)
    ref = parse_ref(ph.ref, ph.display) if ph else None
    if ref is None or ref.is_skill or ref.index < 2:
        return None
    same = (lambda cid: cid in _BUFFS) if ref.target in _BUFFS else (lambda cid: cid == ref.target)
    # #n 是 Data 第幾列，和組出順序不一定一樣：同種組件寫了好幾個佔位符時，各自看位置（Prophet_11 補數字後）
    refs = [parse_ref(p.ref, p.display) for p in phs]
    if sum(1 for r in refs if r is not None and not r.is_skill and same(r.target)) > 1:
        return None
    seq = [x for x in earlier + [m[1] for m in sorted(made, key=lambda m: m[0])] if same(x["SkillComponentID"])]
    hit = seq[ref.index - 1] if ref.index <= len(seq) else None
    return hit if hit is not None and any(m[1] is hit for m in made) else None


def _is_percent_point(comp, t, pct) -> bool:
    """數字是不是百分點（格擋率「15%」＝資料 15）：百分比詞，或數字後面接 % 的效果詞（「有10%機率格擋傷害」）。"""
    word = getattr(t, "word", None)
    return (word is not None and (t.kind == "百分比" or getattr(word, "percent", False)) and comp is not None
            and comp.get("InfluenceStatus") in pct)


def _set_value(comp, t, toks, made, pct=frozenset()):
    point = _is_percent_point(comp, t, pct)
    value = _num_out(t.number * 100) if point else t.number     # 格擋率「15%」＝資料 15、AddType Value
    if comp["SkillComponentID"] in _BUFFS:
        # 降低「自己的屬性」是負值；減傷率、縮短受控時間本身仍是正值。
        src = next((m for m in made if m[1] is comp), None)
        # 詞標 _LowerIsBuff：被降低的是「受到的」東西（「降低受到的攻擊命中率」＝迴避提高），降低不轉負值
        lower_is_buff = src is not None and any(
            q.word.word == src[2] and _meta(q.word).get("_LowerIsBuff") for q in toks)
        if (comp.get("InfluenceStatus") not in {"ReduceDmg", "ReduceCCTime", "DisorderResistance", "DamageReduction"}
                and not lower_is_buff):
            at = next(m[0][0] for m in made if m[1] is comp) if made else t.start
            actions = [a for a in toks if a.kind == ACTION]
            before = [a for a in actions if a.start <= at]
            action = before[-1] if before else actions[0] if actions else None
            if action and action.word.word in _LOWER:
                value = -value
        if comp.get("InfluenceStatus") not in {"MagicImmune", "DisorderResistance", "ReduceDmg", "ReduceCCTime"}:
            comp["AddType"] = "Value" if t.kind == "點數" or point else "Rate"
    elif comp["SkillComponentID"] == "Debuff":
        comp["AddType"] = "Value" if t.kind == "點數" or point else "Rate"
    comp["EffectValue"] = value


def _duration(near, group, t):
    # 並列同類增益共用句尾時間。已各自明寫秒數的保留，混合效果仍分別計時。
    group = [x for x in group if x["SkillComponentID"] != TRIGGER]   # 「戰鬥狀態中再稍微提升，持續5秒」：觸發不算
    if (len(group) > 1 and near is group[-1] and
            (all(x["SkillComponentID"] in _BUFFS for x in group)
             or all(x["SkillComponentID"] == "Debuff" for x in group))):
        owners = [x for x in group if "EffectDurationTime" not in x]
        for x in owners:
            x["EffectDurationTime"] = t.number
        if owners:
            return owners[0]
    near["EffectDurationTime"] = t.number
    return near


def _apply_whole_equipment(c, equipment):
    """「(僅限使用弩)」：寫在句尾、管整招的裝備條件（_Whole）。在機率、整招條件都放好之後才加，
    已有其他條件的組件放 ConditionAND（不能和機率混成任一成立）。"""
    whole = [t for _, t in equipment if _meta(t.word).get("_Whole")]
    # _Only 限定加在哪些組件（標準：傷害、控制、區域，負面狀態不加）
    for t in whole:
        only = {x.strip() for x in str(_meta(t.word).get("_Only") or "").split("|") if x.strip()}
        values = [v.strip() for v in t.word.value.split(",") if v.strip()]
        for comp in c.components:
            # 強化只是學會時把本招接到原技能，不看裝備（全部 Data 的 EnhanceSkill 都沒填條件：Paladin_13／14）
            if comp["SkillComponentID"] in (TRIGGER, "EnhanceSkill") or (only and comp["SkillComponentID"] not in only):
                continue
            others = [v for v in comp.get("ConditionOR") or [] if not v.startswith("Equip")]
            if others and len(values) == 1:
                comp.setdefault("ConditionAND", []).extend(v for v in values if v not in comp.get("ConditionAND", []))
            elif others:
                _review(c, t, "多種武器與其他條件並存，請確認 AND／OR")
            else:
                lst = comp.setdefault("ConditionOR", [])
                lst += [v for v in values if v not in lst]


def _apply_equipment(c, equipment, clause_of):
    """裝備限制延續至下一個裝備分支。機率等條件不能和裝備混成任一成立。"""
    if not equipment:
        return
    # 提到副手（EquipLeft_X）時，同種武器的「裝備X時」是主手（EquipRight_X）
    left = {v.strip()[len("EquipLeft_"):] for _, t in equipment for v in t.word.value.split(",")
            if v.strip().startswith("EquipLeft_")}
    equipment = [(j, t) for j, t in equipment if not _meta(t.word).get("_Whole")]   # 管整招的另外處理（_apply_whole_equipment）
    segment = None                          # 這一列屬於哪種觸發：None＝還沒遇到觸發；True＝命中觸發；False＝其他觸發
    carried = False                         # 觸發前面已經有效果拿到武器條件
    for comp in c.components:
        if comp["SkillComponentID"] == "EnhanceSkill":
            continue                        # 強化不看裝備（見 _apply_whole_equipment 那段）
        is_trigger = comp["SkillComponentID"] == TRIGGER
        if is_trigger:
            segment = any(str(v).startswith("OnHit_") for v in comp.get("ConditionOR") or [])
        if segment is False and (carried or is_trigger):
            continue                        # 格擋、受控這類觸發：武器只管觸發前面的效果（Swashbuckler_7、Paladin_16）
        ci = clause_of[id(comp)]
        match = [(j, t) for j, t in equipment if j <= ci]
        # 副手分支（全是 EquipLeft_）只管自己那一句；後面的句子回到前一個分支（Swashbuckler_1）
        while len(match) > 1 and match[-1][0] != ci and all(
                v.strip().startswith("EquipLeft_") for v in match[-1][1].word.value.split(",") if v.strip()):
            match.pop()
        match = [t for _, t in match]
        if not match:
            continue
        t = match[-1]
        if _BREAK.search(c.text[t.end:c.clauses[ci].start]):
            continue
        values = [v.strip() for v in t.word.value.split(",") if v.strip()]
        values = ["EquipRight_" + v[len("EquipWeapon_"):] if v.startswith("EquipWeapon_")
                  and v[len("EquipWeapon_"):] in left else v for v in values]
        if is_trigger:
            # 命中觸發：武器和命中都放 ConditionAND（標準 Shooter_9、Marksman_9、Marksman_11；2026-12-14 使用者選 B，
            # 遊戲端要改成也讀 ConditionAND 才會觸發）
            if len(values) == 1:
                comp["ConditionAND"] = values + [v for v in comp.pop("ConditionOR") if v not in values]
            else:
                _review(c, t, "多種武器與命中觸發並存，請確認 AND／OR")
            continue
        if segment is None:
            carried = True
        if _meta(t.word).get("_Join") == "AND":
            comp.setdefault("ConditionAND", []).extend(values)
        elif comp.get("ConditionOR"):
            if len(values) == 1:
                comp.setdefault("ConditionAND", []).extend(values)
            else:
                _review(c, t, "多種武器與其他條件並存，請確認 AND／OR")
        else:
            comp["ConditionOR"] = values


def _enemy_target(t, text):
    return not re.search(r"自身|自己|友|隊", text[t.start:t.end + 3])


def _order_zones(c, clause_of):
    """句尾「區域持續N秒」描述前面的區域效果。區域組件需排在其效果之前。"""
    for i, comp in enumerate(c.components):
        if comp["SkillComponentID"] != "PersistentZone" or c.origins[i] != "區域持續":
            continue
        j = i
        while j and c.components[j-1]["SkillComponentID"] in _DAMAGE | {"DotDamage", "HealthOverTime", "Debuff", "CrowdControl"}:
            left = c.clauses[clause_of[id(c.components[j-1])]]
            right = c.clauses[clause_of[id(comp)]]
            if _BREAK.search(c.text[left.end:right.start]):
                break
            j -= 1
        if j < i:
            for seq in (c.components, c.origins, c.anchors):
                seq.insert(j, seq.pop(i))
            # 區域裡的效果秒數一律＝區域秒數（使用者 2026-12-14 確認；Priest_16、Prophet_15）
            secs = comp.get("EffectDurationTime")
            if secs is not None:
                for inner in c.components[j + 1:i + 1]:
                    inner.setdefault("EffectDurationTime", secs)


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
    original, _phs = strip_placeholders(text or "")
    text, sentence_hits = _mask_sentences(original, rules.sentences)    # 補句範本的句子另外處理，不拆詞
    c = Composed(text=text, placeholders=_phs, percent_points=rules.percent_points())
    pending: list[tuple[Token, dict | None, str]] = []      # (數字詞, 組件或 None＝技能, 欄位)
    skill_mods: list[Token] = []
    targets: list[tuple[int, Token]] = []                     # (第幾句, 目標詞)
    shared_targets: set[int] = set()                         # 效果詞帶的目標數（也當目標詞用、數字不改指它處）
    clause_of: dict[int, int] = {}                            # id(組件) → 第幾句
    meta_of: dict[int, dict] = {}                             # id(組件) → 效果詞的 _設定
    assumed_of: dict[int, set] = {}                           # id(組件) → 規則預設值設的欄位
    seen_effects: set[tuple[str, str]] = set()
    last_actions: list[Token] = []
    prev_made: list[dict] = []                                # 緊接的上一句組出的組件
    secs_of = {f.component for f in rules.fills if f.field == "EffectDurationTime"}   # 數值寫法表：誰用秒數
    equipment = []
    pending_chance = None
    no_number: set[int] = set()                               # id(組件)：不拿說明數字的（觸發前的空 PassiveBuff）
    run: list[dict] = []                                      # 用「以及／並」直接接著的子句組出的組件（共用句尾秒數）
    echoes: list[Token] = []                                  # 標 _Echo 的詞：數字是同一句別處數字的重複
    areas = area_names(text, rules)                           # 「留下痕跡」→ 痕跡：「在痕跡上」才認得
    zone_in: dict[int, str] = {}                              # 只在區域上有效的增益 → 沒秒數時換成的組件
    sentence_start = 0
    sentence_no, sentence_of, flavor = 0, [], []            # 第幾句；每個子句屬於第幾句；待定的敘述句
    for ci, (off, body) in enumerate(_clauses(text)):
        if ci and _BREAK.search(text[c.clauses[-1].end:off]):
            prev_made, last_actions = [], []
            sentence_start = len(c.components)
            sentence_no += 1
            if pending_chance:
                _review(c, pending_chance, "請確認條件或機率對應的效果")
                pending_chance = None
        sentence_of.append(sentence_no)
        toks = tokenize(body, rules, off, (master or {}).get(SKILLS_KEY), areas)
        sentence = _BREAK.split(text[:off + len(body)])[-1]
        toks = [_resolve_job_word(t, body, master, sentence) for t in toks]
        toks = _context_tokens(c, toks, body, off, rules.reviews)
        echoes += [t for t in toks if t.start >= 0 and t.number is not None and _meta(t.word).get("_Echo")]
        if not toks and c.unmatched and c.unmatched[-1][:2] == (off, off + len(body)):
            c.clauses.append(Clause(off, off + len(body), body, [], []))
            prev_made, last_actions = [], []
            continue
        acts = [t for t in toks if t.kind == ACTION]
        continues_list = False
        if (acts and body.startswith(("並降低", "並且降低")) and
                not re.search(r"自身|自己|友軍|隊友|受到|所受", body) and
                any(t.kind == ENEMY for t in last_actions) and prev_made and
                all(x["SkillComponentID"] in _DAMAGE | {"CrowdControl", "Debuff"} for x in prev_made)):
            toks.insert(0, next(Token(t.word, -1, -1) for t in last_actions if t.kind == ENEMY))
        if acts:
            last_actions = [t for t in toks if t.kind in (ACTION, ENEMY)]
        elif any(t.kind == "忽略" for t in toks):
            last_actions = []
        elif last_actions and any(t.kind == "屬性" for t in toks):
            # 「提升移動速度，攻擊速度」：沒寫動作的句子沿用上一句的動作
            continues_list = bool(prev_made) and all(t.kind in {"屬性", "程度", "百分比", "點數", "秒"} for t in toks)
            toks = [Token(t.word, -1, -1) for t in last_actions if t.kind == ACTION or continues_list] + toks
        real = [t for t in toks if t.start >= 0]
        made, used, orphans, refined = [], set(), [], False
        enemy_state = None                  # 「目標提高受到的…」：主詞是敵人的句子（見下面）
        if any(t.kind == "更換" for t in toks):
            # 「升級砍擊」這句是在說升級哪一招，不組組件
            skill_mods += [t for t in toks if t.kind == "更換"]
        else:
            used = _run_combos(toks, combos, made)
            if not made and any(t.kind == "名詞" and t.word.word == "傷害" for t in toks):
                # 有明確 Damage 參照，即使原句省略「造成」也能保留這個組件。
                for ph in _phs:
                    if off <= ph.plain_start < off + len(body) and ph.ref == "Damage":
                        damage = next(t for t in toks if t.word.word == "傷害")
                        made.append([(damage.start, damage.end), _new_comp("Damage"), "說明佔位符",
                                     (ph.plain_start, [])])
                        break
            refs = _reference_idxs(toks)
            # 「遭受暈眩、緩速等控制狀態時」：「…時」的觸發詞前面列的效果是在講條件
            trig = [i for i, t in enumerate(toks) if t.kind == "效果" and t.start >= 0
                    and t.word.value.startswith("EventTrigger") and t.word.word.endswith("時")]
            if trig:
                refs |= {i for i, t in enumerate(toks) if t.kind == "效果" and i < trig[-1]}
            for i, t in enumerate(toks):
                if t.kind != "效果" or i in used or i in refs:
                    continue
                meta = _meta(t.word)
                required = meta.get("_Requires")
                # _Requires=陷阱|地雷：前文寫了其中一個就算（地雷照陷阱寫，2026-12-21）
                if required and not any(r and r in _BREAK.split(text[:t.start])[-1]
                                        for r in str(required).split("|")):
                    _review(c, t, f"請確認作用對象，前文未明寫「{'／'.join(str(required).split('|'))}」")
                    continue
                if meta.get("_OnDamage"):
                    # 「此傷害必定暴擊」：改的是同一句前面那個傷害（中間隔著觸發就不算），寫進它的 Bonus
                    # _Hosts 指定組件時，同一句裡那種組件全部都要（「每次傷害增加15%」→ 每段 MultipleDamage）
                    pool = [m[1] for m in made if m[0][0] < t.start] or c.components[sentence_start:]
                    hosts_of = {h.strip() for h in str(meta.get("_Hosts") or "").split("|") if h.strip()}
                    hosts = []
                    for x in reversed(pool):
                        if x["SkillComponentID"] == TRIGGER:
                            break
                        if x["SkillComponentID"] in (hosts_of or _DAMAGE | {"DotDamage"}):
                            hosts.append(x)
                            if not hosts_of:
                                break
                    if hosts:
                        _track_keyed(pending, t, hosts[0], "ConditionOR" if meta.get("_OnField") == "ConditionOR" else "Bonus",
                                     meta["_OnDamage"])
                    for host in hosts:
                        items = _bonus_of(meta["_OnDamage"], t)
                        if meta.get("_OnField") == "ConditionOR":
                            # 「若是觸發背刺必定造成更高傷害」：前面那個傷害多一個條件（Rogue_3）
                            lst = host.setdefault("ConditionOR", [])
                            lst += [v for v in items if v not in lst]
                        else:
                            _add_bonus(host, items)
                        if meta.get("_Become"):
                            host["SkillComponentID"] = str(meta["_Become"])   # 「依照攻擊速度給予攻擊頻率」→ DotDamage（Praetorian_14）
                    if hosts:
                        used.add(i)
                        refined = refined or not made
                        continue
                if meta.get("_Repeat"):
                    # 「戰鬥狀態中再稍微提升」：同一句前面的增益，觸發後再加一次（Berserker_8）
                    anchor = _anchor_before(toks, t, [])
                    for x in [x for x in c.components[sentence_start:] if x["SkillComponentID"] in _BUFFS]:
                        copy = {k: x[k] for k in ("InfluenceStatus", "AddType", "EffectValue") if k in x}
                        made.append([(t.start, t.end), {"SkillComponentID": "ContinuanceBuff", **copy}, t.word.word, anchor])
                    used.add(i)
                    continue
                # 「EnhanceSkill+PassiveBuff:Distance」：一個詞組出好幾列；Extra 只給第一列
                parts = [v.strip() for v in t.word.value.split("+") if v.strip()]
                comp = _new_comp(parts[0])
                key = (comp["SkillComponentID"], comp.get("InfluenceStatus", ""))
                key += tuple(str(v) for k, _op, v in t.word.extra if k == "Bonus")   # 強化不同招是不同列（Praetorian_8）
                if key[0] == "EventTrigger":
                    # 觸發看條件：「切換弓時…，切換弩時…」是兩個觸發
                    conds = tuple(v for k, _op, v in t.word.extra if k == "ConditionOR")
                    if (not made and len(prev_made) == 1 and prev_made[0].get("SkillComponentID") == "EventTrigger"
                            and conds and tuple(prev_made[0].get("ConditionOR") or ()) != conds):
                        # 「使用攻擊技能時，若與上一招屬性不同」：緊接的第二個觸發講得更細，換掉上一個的條件
                        prev_made[0]["ConditionOR"] = list(conds)
                        refined = True
                        continue
                    key += conds
                if key in seen_effects:
                    continue                    # 同一招同一種狀態只組一次（第二次多半是在講條件）
                seen_effects.add(key)
                _apply_extra(comp, t.word.extra)
                assumed_of[id(comp)] = {k for k, _op, _v in t.word.extra if not k.startswith("_")}
                if meta.get("_ByAttack"):
                    # 「任何物理攻擊」：照技能／職業的攻擊類型給條件（MeleeATK=OnHit_MeleeDamage；…）
                    by = job_map(str(meta["_ByAttack"]))
                    atk, _cands = _attack_of(master, by)
                    if atk:
                        comp.setdefault("ConditionOR", []).append(by[atk])
                        meta = {k: v for k, v in meta.items() if k != "_Review"}
                if meta.get("_Bonus"):
                    _add_bonus(comp, _bonus_of(meta["_Bonus"], t))   # 「增加此傷害50%」→ RatioPrev_0.5
                    _track_keyed(pending, t, comp, "Bonus", meta["_Bonus"])
                meta_of[id(comp)] = meta
                field_name = meta.get("_NumberTo")
                if field_name and t.number is not None:
                    point = field_name == "EffectValue" and _is_percent_point(comp, t, c.percent_points)
                    comp[field_name] = _num_out(t.number * 100) if point else t.number   # 格擋率「10%」＝資料 10
                    pending.append((t, comp, field_name))
                    if field_name == "TargetCount":
                        # 「地點內最多{N}名敵對目標傷害」：數字也是這招的目標數，像目標詞一樣給其他列（Echo_4；標準 Berserker_2）
                        targets.append((ci, t))
                        shared_targets.add(id(t))
                if "_Review" in meta_of[id(comp)]:
                    c.review.append(f"「{text[t.start:t.end]}」{meta_of[id(comp)]['_Review']}")
                anchor = _anchor_before(toks, t, [])
                slot = str(meta.get("_Slot") or "")
                if slot and slot in text[t.start:t.end]:
                    # 從 Data 補數字時插在詞中間（「…的技能會增加{30%}傷害」）
                    anchor = (t.start + text[t.start:t.end].index(slot) + len(slot), [])
                    c.slotted.add(id(comp))
                if slot == "-":
                    c.no_fill.add(id(comp))     # 數字放哪都不通順（「目標被視為死亡生物」）：留給人寫
                if meta.get("_Host"):
                    # 「當格檔時」：觸發前面多一列沒有數值的組件（Praetorian_12、Berserker_16、Paladin_16）
                    host = _new_comp(str(meta["_Host"]))
                    no_number.add(id(host))
                    made.append([(t.start, t.start), host, t.word.word, anchor])
                made.append([(t.start, t.end), comp, t.word.word, anchor])
                for extra_part in parts[1:]:
                    x = _new_comp(extra_part)
                    meta_of[id(x)] = {}
                    if slot == "-":
                        c.no_fill.add(id(x))
                    made.append([(t.start, t.end), x, t.word.word, anchor])
            made.sort(key=lambda m: m[0])
            zone = next((t for t in real if t.kind == ZONE_IN), None)
            if zone is not None:
                # 「路過的友軍在痕跡上增加移動速度」：同一句的增益只在區域上有效（秒數全部組完才判斷，見下面）
                for m in made:
                    if m[1]["SkillComponentID"] in _BUFFS:
                        zone_in[id(m[1])] = zone.word.value
            if made and real and real[0].kind == ENEMY and re.search(r"受到|所受", body):
                # 「目標提高受到的聖屬性傷害」：敵人受到的傷害改變，不是自身增益。
                # 同一句前面有負面狀態＝在說明那個狀態（Priest_11 的 Lichform）；沒有就列出來確認
                mine = [m for m in made if m[1]["SkillComponentID"] in _BUFFS]
                if mine:
                    made = [m for m in made if m not in mine]
                    enemy_state = next((x for x in reversed(c.components[sentence_start:])
                                        if x["SkillComponentID"] in ("Debuff", "CrowdControl")
                                        and x.get("InfluenceStatus")), False)
            if pending_chance and made:
                _attach_chance(pending_chance, made, meta_of, pending)
                pending_chance = None
            pure = bool(real) and all(t.kind in _PURE_MOD for t in real)
            repeats = [t for t in real if t.kind == "多段"]
            for t in real:
                near = _number_owner([m for m in made if id(m[1]) not in no_number], t, text, used, toks)
                near = _placeholder_owner(t, _phs, [x for x in c.components if id(x) not in no_number],
                                          [m for m in made if id(m[1]) not in no_number]) or near
                if near is None and pure and prev_made:
                    near = prev_made[-1]        # 「…，持續2.5秒」整句只剩秒數：給緊接上一句最後的效果
                    if t.kind == "秒":
                        near = _seconds_owner(near, c.components[sentence_start:], secs_of) or near
                elif near is None and pure and t.kind == "秒" and "持續" in t.word.word:
                    # 上一句沒認出（或沒組出東西）：「持續N秒」給同一句最後一個還沒有秒數的效果，並提示確認
                    near = next((x for x in reversed(c.components[sentence_start:])
                                 if x["SkillComponentID"] not in _DAMAGE | {TRIGGER} and "EffectDurationTime" not in x), None)
                    if near is not None:
                        c.review.append(f"「{text[t.start:t.end]}」前一句沒認出，秒數先給「{_label(near)}」，請確認")
                if near is not None and near.get("SkillComponentID") == TRIGGER:
                    near = None                 # 觸發那一列的數值＝門檻、秒數＝再觸發間隔，說明的數字不填這裡
                if t.kind == "秒" and near is not None:
                    group = [m[1] for m in made] if made else prev_made
                    if not made and any(near is x for x in run):
                        group = [x for x in run if not any(x is y for y in prev_made)] + prev_made
                    owner = _duration(near, group, t)
                    pending.append((t, owner, "EffectDurationTime"))
                elif t.kind == "秒" and near is None and any(
                        x.get("EffectDurationTime") == t.number for x in c.components[sentence_start:]):
                    pass                        # 重複寫同一句已經有的秒數（「持續3秒，…，持續3秒」）：不算漏掉
                elif t.kind in ("百分比", "點數", "秒") and near is None:
                    orphans.append(t)           # 數字沒有主人：這句若也沒組出東西，要列沒認出
                elif t.kind in ("百分比", "點數") and near is not None:
                    _set_value(near, t, toks, made, c.percent_points)
                    group = [m[1] for m in made]
                    if (len(group) > 1 and all(x["SkillComponentID"] == "Debuff" for x in group)
                            and sum(q.kind in ("百分比", "點數") for q in real) == 1
                            and any(q.kind == "對敵" for q in real)
                            and any(q.word.word in _LOWER for q in real)
                            and not re.search("並|附加|附帶", body.lstrip("並"))):
                        for x in group:
                            _set_value(x, t, toks, made, c.percent_points)
                        near = group[0]
                    elif len(group) > 1 and any(_meta(q.word).get("_Each") for q in toks):
                        # 「STR、DEX…各自提升20%」：同一句每個效果都拿這個數字（使用者 2026-12-14 決定）
                        for x in group:
                            _set_value(x, t, toks, made, c.percent_points)
                    pending.append((t, near, "EffectValue"))
                elif t.kind == "多段":
                    if t is not repeats[-1]:
                        if t.number != repeats[-1].number:
                            _review(c, t, "同句有多個次數，請確認段數")
                        continue
                    if not (1 <= t.number <= 100 and int(t.number) == t.number and
                            (any(m[1]["SkillComponentID"] in _DAMAGE for m in made)
                             or (pure or len(real) == 1) and any(x["SkillComponentID"] in _DAMAGE for x in prev_made))):
                        if t.number != 1:
                            _review(c, t, "請確認次數是否代表連續傷害")
                        continue
                    made += [[(t.start, t.end), {"SkillComponentID": "MultipleDamage"}, t.word.word, (t.start, [])]
                             for _ in range(max(0, int(t.number) - 1))]
                    host = next((x["SkillComponentID"] for x in [m[1] for m in made] + prev_made
                                 if x["SkillComponentID"] in _DAMAGE and x["SkillComponentID"] != "MultipleDamage"), None)
                    if host and t.nstart >= 0:
                        # 「最多3次」的次數＝傷害＋MultipleDamage 的數量：補數字時寫成 {3次:組件數.Damage+MultipleDamage}
                        unit = 1 if text[t.nend:t.nend + 1] in ("次", "段") else 0
                        c.counts.append((t.nstart, t.nend + unit, (host, "MultipleDamage")))
                elif t.kind == STACK:
                    _stack(c, t, [m[1] for m in made if m[0][0] < t.start] or prev_made, pending)
                elif t.kind == "技能欄位":
                    c.skill_fields[t.word.value] = t.number
                    pending.append((t, None, t.word.value))
                elif t.kind == "目標":
                    targets.append((ci, t))
                elif t.kind == "條件" and _meta(t.word).get("_Scope") == "Effect":
                    if made:
                        _attach_chance(t, made, meta_of, pending)
                    else:
                        if pending_chance:
                            _review(c, pending_chance, "請確認條件或機率對應的效果")
                        pending_chance = t
                elif t.kind == "條件" and _meta(t.word).get("_Scope") == "Equipment":
                    equipment.append((ci, t))
                elif t.kind == "條件":
                    skill_mods.append(t)
                elif t.kind == "秒內":
                    if not made and (len(real) == 1 or body.endswith("秒內")):
                        skill_mods.append(t)    # 「180秒內，」句首獨立：整招
                    else:
                        if not _within_clause(t, [m[1] for m in made], pending):   # 句子中間：只管這一句
                            why = "（觸發條件本身沒有持續時間）" if any(
                                m[1]["SkillComponentID"] == TRIGGER for m in made) else ""
                            _review(c, t, f"請確認這段時間是哪個效果的{why}")
        vague = [(t.start, t.end, text[t.start:t.end]) for i, t in enumerate(toks)
                 if t.start >= 0 and t.kind in (NEEDS_REWRITE, PENDING) and i not in used]
        c.unmatched += vague
        for i, t in enumerate(toks):
            if t.start >= 0 and t.kind in (NEEDS_REWRITE, PENDING) and i not in used:
                reason = t.word.value or "請寫明屬性，例如近距離物理攻擊力、遠距離命中或魔法命中"
                c.review.append(f"「{text[t.start:t.end]}」{reason}")
        c.hits += [(t.start, t.end, f"{t.kind}　{t.word.value}".strip()) for i, t in enumerate(toks)
                   if t.start >= 0 and (t.kind not in (NEEDS_REWRITE, PENDING) or i in used)]
        covered = any(off <= s < off + len(body) for s, _, _ in c.unmatched)
        lost = orphans or any(t.start >= 0 and t.kind == "屬性" and i not in used for i, t in enumerate(toks))
        if refined:
            pass
        elif enemy_state:
            c.narrative.append((off, off + len(body), body))
        elif enemy_state is False:
            c.unmatched.append((off, off + len(body), body))
            c.review.append(f"「{body}」主詞是敵人（敵人受到的傷害改變），不是自身增益，請確認是哪個負面狀態")
        elif not made and not real and not covered:
            c.narrative.append((off, off + len(body), body))
        elif not made and lost and not covered:
            # 有數字或屬性詞卻什麼都沒組出（例「造成的傷害提升10%」）：不能整句消失
            c.unmatched.append((off, off + len(body), body))
        elif not made and not any(t.kind in _MODIFIER for t in real) and not covered:
            if _is_flavor(body, real):
                flavor.append((off, off + len(body), body, sentence_no))
            else:
                c.unmatched.append((off, off + len(body), body))
        c.clauses.append(Clause(off, off + len(body), body,
                                [(text[t.start:t.end], t.kind) for t in real],
                                [_label(m[1]) for m in made]))
        for m in made:
            clause_of[id(m[1])] = ci
        c.components += [m[1] for m in made]
        c.origins += [m[2] for m in made]
        c.anchors += [(m[3][0], off + len(body), m[3][1], m[0][1]) for m in made]
        # 用「以及／並」直接接著的子句（中間沒有標點）：組出的增益算同一串，共用句尾秒數
        joined = len(c.clauses) > 1 and not text[c.clauses[-2].end:off].strip()
        run = (run if joined else []) + [m[1] for m in made]
        # 插入的目標上限「最多五名，持續3秒」仍修飾前一組效果。
        # 改前面傷害的句子（「依照攻擊速度給予攻擊頻率」）沒組出新東西：句尾秒數照舊給前面那個傷害
        if (made or not (real and all(t.kind in _PURE_MOD or t.kind == "目標" for t in real))) \
                and not (refined and not made):
            group = [m[1] for m in made]
            if continues_list and group and all(x["SkillComponentID"] == group[0]["SkillComponentID"] for x in prev_made + group):
                prev_made.extend(group)
            else:
                prev_made = group
        if enemy_state:
            prev_made = [enemy_state]       # 說明負面狀態的句子：後面的「持續N秒」照舊給那個狀態
    if pending_chance:
        _review(c, pending_chance, "請確認條件或機率對應的效果")
    with_comps = {sentence_of[clause_of[id(comp)]] for comp in c.components}
    for s, e, body, no in flavor:
        (c.narrative if no in with_comps else c.unmatched).append((s, e, body))
    made_ids = {comp["SkillComponentID"] for comp in c.components}
    _order_zones(c, clause_of)
    _apply_equipment(c, equipment, clause_of)
    _apply_targets(c, targets, clause_of, pending, meta_of, shared_targets)
    _apply_skill_mods(c, skill_mods, pending, clause_of, no_number)
    _apply_skill_rules(c, rules.skill_rules, master)
    for comp in c.components:
        if id(comp) in zone_in and not comp.get("EffectDurationTime"):
            # 沒有自己的秒數＝站在區域上才有效（Prophet_4 Utility:Speed）；同一句後面寫了「持續」（數字待補）算有自己的時間
            rest = _BREAK.split(text[c.clauses[clause_of[id(comp)]].end:])[0]
            if "持續" not in rest:
                c.zone_alt[id(comp)] = comp["SkillComponentID"]
                comp["SkillComponentID"] = zone_in[id(comp)]
    _apply_whole_equipment(c, equipment)
    _add_trigger_window(c, skill_mods, pending, clause_of, master)
    _check_triggers(c, clause_of, pending)
    for cl in c.clauses:
        cl.made.clear()
    for comp in c.components:
        c.clauses[clause_of[id(comp)]].made.append(_label(comp))
    _bare_placeholders(c, pending)
    _apply_sentences(c, sentence_hits, pending)
    c.text = original
    c.numbers = _number_refs(c, pending)
    c.numbers = _echo_numbers(c, echoes)
    c.assumed = {(i, f) for i, comp in enumerate(c.components) for f in assumed_of.get(id(comp), ())}
    for i, comp in enumerate(c.components):
        if "AddType" in comp:
            c.assumed.add((i, "AddType"))  # 單位只供新資料參考，既有 AddType 由設計者決定
    c.unmatched.sort()
    return c, made_ids


def _bonus_of(template, t: Token) -> list[str]:
    """「IgnoreDEF_{x}|IgnoreBlock_{x}」→ 把抓到的數字放進 {x}；「|」分開多個（Extra 裡逗號已經拿來分欄位）。"""
    num = "" if t.number is None else str(t.number)
    return [b.strip() for b in _PH.sub(num, str(template)).split("|") if b.strip()]


def _track_keyed(pending, t: Token, comp: dict, field_name: str, template: str):
    """「Random_{x}」「IgnoreDEF_{x}」：把說明的數字記成「欄位.代碼」（補得回說明、拆得出資料）。"""
    if t.number is None or t.nstart < 0:
        return
    for item in re.split(r"[,|]", str(template)):
        m = re.fullmatch(r"\s*([A-Za-z_]\w*?)_\{[^{}]+\}\s*", item)
        if m:
            pending.append((t, comp, f"{field_name}.{m.group(1)}"))
            return


def _add_bonus(comp: dict, items: list[str]):
    cur = [b.strip() for b in str(comp.get("Bonus") or "").split(",") if b.strip()]
    comp["Bonus"] = ",".join(cur + [b for b in items if b not in cur])


def _add_trigger_window(c: Composed, mods: list, pending: list, clause_of: dict, master):
    """主動技能「180秒內，命中的攻擊…」：學會就掛的觸發前面放一個沒有狀態的 ContinuanceBuff，
    EffectDurationTime＝那段秒數，當作這招的時效（標準：Marksman_11、Marksman_12、Swashbuckler_13）。"""
    if not _truthy((master or {}).get("Characteristic")):
        return
    t = next((t for t in mods if t.kind == "秒內" and t.number is not None), None)
    if t is not None:
        # 施放時才掛到對象身上的觸發（EffectReceive≠0）：觸發和它的效果都持續那段秒數（Prophet_9）
        on_cast = False
        for x in c.components:
            if x["SkillComponentID"] == TRIGGER:
                on_cast = bool(x.get("EffectReceive")) and (not c.anchors or t.start < c.anchors[c.components.index(x)][0])
            if on_cast and "EffectDurationTime" not in x:
                x["EffectDurationTime"] = t.number
                if not any(p[0] is t for p in pending):
                    pending.append((t, x, "EffectDurationTime"))
    first = next((i for i, x in enumerate(c.components)
                  if x["SkillComponentID"] == TRIGGER and not x.get("EffectReceive")), None)
    if first is None:
        return
    if t is None:
        # 沒寫「N秒內」、觸發在最前面：開著就一直有效，時效 -1（Hunter_10、Chaser_10）
        if first != 0:
            return
        window = {"SkillComponentID": "ContinuanceBuff", "EffectDurationTime": -1}
        c.components.insert(0, window)
        c.origins.insert(0, "")
        c.anchors.insert(0, c.anchors[0] if c.anchors else (0, 0, [], 0))
        c.target_words = {k + 1: v for k, v in c.target_words.items()}
        clause_of[id(window)] = clause_of.get(id(c.components[1]), 0)
        return
    if c.anchors and t.start > c.anchors[first][0]:
        return
    window = {"SkillComponentID": "ContinuanceBuff", "EffectDurationTime": t.number}
    pay = c.components[first + 1] if first + 1 < len(c.components) else {}
    equip = [v for v in pay.get("ConditionOR") or [] if v.startswith("Equip")]
    if equip:
        window["ConditionOR"] = equip       # 觸發的效果限定武器時，時效本身也要（Marksman_11）
    c.components.insert(first, window)
    c.origins.insert(first, c.text[t.start:t.end])
    c.anchors.insert(first, (t.start, t.end, [], t.end))
    c.target_words = {(k + 1 if k >= first else k): v for k, v in c.target_words.items()}
    clause_of[id(window)] = next((i for i, cl in enumerate(c.clauses) if cl.start <= t.start < cl.end), 0)
    pending.append((t, window, "EffectDurationTime"))


def _check_triggers(c: Composed, clause_of: dict, pending=None):
    """照遊戲的規則：觸發之後、到下一個觸發之前的組件，都是觸發時才執行。
    觸發後的增益有秒數＝觸發時掛一段時間（ContinuanceBuff）；觸發後面什麼都沒有＝遊戲裡不會發生任何事，要列出來。"""
    comps = c.components
    after = False
    for i, comp in enumerate(comps):
        if comp["SkillComponentID"] == TRIGGER:
            after = True
            pay = comps[i + 1:i + 2] if i + 1 < len(comps) and (
                i + 2 == len(comps) or comps[i + 2]["SkillComponentID"] == TRIGGER) else []
            # 「格檔後有50%機率反擊，造成…」：機率寫在觸發那句，但遊戲的觸發條件不認得 Random_（永遠不觸發），
            # 要放在觸發的效果上（Swashbuckler_7 的資料就是這樣）
            moved = [v for v in comp.get("ConditionOR") or [] if v.startswith("Random_")]
            if moved and pay:
                comp["ConditionOR"] = [v for v in comp["ConditionOR"] if v not in moved]
                pay[0]["ConditionOR"] = list(pay[0].get("ConditionOR") or []) + moved
                continue
            # 「當格檔時，有35%機率…」：標準把機率寫進觸發條件 Block_0.35（Praetorian_12）
            rnd = [v for v in (pay[0].get("ConditionOR") or []) if v.startswith("Random_")] if pay else []
            if comp.get("ConditionOR") == ["OnBlock"] and len(rnd) == 1:
                comp["ConditionOR"] = ["Block_" + rnd[0][len("Random_"):]]
                pay[0]["ConditionOR"].remove(rnd[0])
                for j, (t, owner, fname) in enumerate(pending or []):     # 35% 改記在觸發的 Block 上（補得回佔位符）
                    if owner is pay[0] and fname == "ConditionOR.Random":
                        pending[j] = (t, comp, "ConditionOR.Block")
                if not pay[0]["ConditionOR"]:
                    del pay[0]["ConditionOR"]
            if i + 1 == len(comps) or comps[i + 1]["SkillComponentID"] == TRIGGER:
                cl = c.clauses[clause_of[id(comp)]]
                if not any(s <= cl.start < e or cl.start <= s < cl.end for s, e, _ in c.unmatched):
                    c.unmatched.append((cl.start, cl.end, cl.text))
                c.review.append(f"「{cl.text}」觸發後面沒有組出效果，遊戲裡不會發生任何事，請確認要觸發什麼")
        elif after and comp["SkillComponentID"] == "PassiveBuff" and comp.get("EffectDurationTime"):
            comp["SkillComponentID"] = "ContinuanceBuff"


def _stack(c, t: Token, pool: list[dict], pending: list):
    """「最多疊加3次」：把最近一個可換的效果（Value 的原組件）換成新組件，次數寫進 _NumberTo 欄位。"""
    swap = {o.strip(): n.strip() for o, _, n in (p.partition(">") for p in t.word.value.split(",")) if n.strip()}
    target = next((x for x in reversed(pool) if x.get("SkillComponentID") in swap), None)
    if target is None and any(o == n for o, n in swap.items()):
        # 「上限為5個」只補數字、不換組件時，可以找前面句子的（SmokeScout_3：煙兵存在5秒。…上限為5個，2026-12-21）
        target = next((x for x in reversed(c.components) if swap.get(x.get("SkillComponentID")) == x.get("SkillComponentID")), None)
    if target is None:
        _review(c, t, "請確認疊加的是哪個效果")
        return
    target["SkillComponentID"] = swap[target["SkillComponentID"]]
    to = _meta(t.word).get("_NumberTo")
    if to and t.number is not None:
        target[to] = t.number
        pending.append((t, target, to))


def _is_flavor(body: str, real: list[Token]) -> bool:
    """只有名詞／對敵／程度詞（加上「進行」）、沒有數字、條件或否定的句子：在描述招式怎麼打。"""
    return (bool(real) and not _NOT_FLAVOR.search(body)
            and all(t.kind in _FLAVOR_KINDS or (t.kind == ACTION and t.word.word in _NEUTRAL_ACTIONS) for t in real))


def _seconds_owner(prev: dict, earlier: list[dict], secs_of: set[str]) -> dict | None:
    """整句只剩秒數、上一句的效果不用秒數（例：傷害）時，往前找還沒有秒數、會用秒數的組件（例：區域）。
    哪些組件用秒數看「數值寫法」表的 EffectDurationTime 列；表裡沒寫或前面找不到就回 None（照舊給上一句）。"""
    if not secs_of or prev.get("SkillComponentID") in secs_of or prev.get("SkillComponentID") in _BUFFS:
        return None
    for comp in reversed(earlier):
        if comp.get("SkillComponentID") in secs_of and "EffectDurationTime" not in comp:
            return comp
    return None


def _attach_chance(t: Token, made, meta_of, pending=None):
    """「N%機率」給同一句後面那個效果（沒有就給最近的）；效果自己標 _ChanceTo 時，機率就是那個欄位的值
    （記成說明裡的數字：拆得出、也補得回）。"""
    if not made:
        return
    after = [m for m in made if m[0][0] >= t.end]
    comp = (after[0] if after else min(made, key=lambda m: abs(m[0][0] - t.start)))[1]
    # 條件詞自己標 _To：數字寫進效果的那個欄位（「血量低於其最大生命值10%，直接擊殺」→ Execute 的 EffectValue，Magister_15）
    to = _meta(t.word).get("_To") or (meta_of.get(id(comp)) or {}).get("_ChanceTo")
    if to and t.number is not None:
        comp[to] = t.number
        if pending is not None:
            pending.append((t, comp, to))
        return
    lst = comp.setdefault("ConditionOR", [])
    num = "" if t.number is None else str(t.number)
    if pending is not None:
        _track_keyed(pending, t, comp, "ConditionOR", t.word.value)
    for v in _PH.sub(num, t.word.value).split(","):
        v = v.strip()
        if v and v not in lst:
            lst.append(v)


def _within_clause(t: Token, comps: list[dict], pending: list):
    """句子中間的「在3秒內…」：只換這一句的組件、設這一句的秒數。"""
    old, _, new = t.word.value.partition(">")
    first = None
    for comp in comps:
        if comp.get("SkillComponentID") == TRIGGER:
            continue                    # 觸發那一列的秒數是「每隔幾秒再觸發」，不是持續時間
        _replace(comp, old.strip(), new.strip())
        if "EffectDurationTime" not in comp and t.number is not None:
            comp["EffectDurationTime"] = t.number
            first = first or comp
    if first is not None:
        pending.append((t, first, "EffectDurationTime"))
    return first is not None


def _apply_targets(c: Composed, targets: list, clause_of: dict, pending: list, meta_of: dict | None = None,
                   shared=frozenset()):
    """目標數：先看同一句；同一句沒寫就沿用前面最近一句的；前面都沒有就用整段第一個。組件自己設過的不蓋。
    強化那一列不拿目標數；效果詞標 _TargetTo 時寫進那個欄位（位移到最遠距離 → Bonus，Ranger_8）。"""
    if not targets:
        return
    by_clause: dict[int, Token] = {}
    every: dict[int, list] = {}
    for ci, t in targets:
        by_clause.setdefault(ci, t)
        every.setdefault(ci, []).append(t)

    def is_self(t):
        return t.number is None and _value(t.word.value) == 0
    hostile = _DAMAGE | {"DotDamage", "Debuff", "CrowdControl"}
    firsts: dict[int, dict] = {}
    for index, comp in enumerate(c.components):
        if "TargetCount" in comp or comp["SkillComponentID"] in (TRIGGER, "EnhanceSkill", "PersistentZone"):
            continue                        # 觸發那一列的目標固定是自己（Data 全部是 0）；區域本身也是 0（標準 7 筆全部）
        ci = clause_of.get(id(comp), 0)
        if comp["SkillComponentID"] in _BUFFS and ci not in by_clause and re.search(
                r"(?:增加|提升|提高|降低)自身", c.clauses[ci].text):
            comp["TargetCount"] = 0
            continue
        prev = [k for k in by_clause if k <= ci]
        tok = by_clause[max(prev)] if prev else targets[0][1]
        if comp["SkillComponentID"] in hostile:
            # 標準資料裡傷害、控制、減益的目標數從來不是 0：同一句有別的目標詞就用它（離自己最近的最多3名）；
            # 「自己」也不從別句傳過來（包裹自己的劍氣，對周圍的敵方單位造成傷害）
            same = [t for t in every.get(ci, []) if not is_self(t)]
            if same:
                tok = same[0]
            elif ci not in by_clause:
                earlier = [k for k in prev if not is_self(by_clause[k])]
                if earlier:
                    tok = by_clause[max(earlier)]
                elif not prev and not is_self(targets[0][1]):
                    tok = targets[0][1]
                else:
                    continue
        if _BREAK.search(c.text[min(c.clauses[ci].start, tok.start):max(c.clauses[ci].start, tok.start)]):
            continue
        if comp["SkillComponentID"] in _BUFFS and ci not in by_clause and _enemy_target(tok, c.text):
            continue  # 打 N 名敵人不代表後續自身增益也要套到 N 人
        to = ((meta_of or {}).get(id(comp)) or {}).get("_TargetTo")
        if to:
            if tok.number is not None and to != "-":    # "-"：這個詞不拿目標數（位移到最遠距離）
                comp[str(to)] = str(tok.number)
            continue
        comp["TargetCount"] = tok.number if tok.number is not None else _value(tok.word.value)
        c.target_words[index] = c.text[tok.start:tok.end]
        firsts.setdefault(id(tok), comp)
    for _ci, t in targets:
        if t.number is not None and id(t) in firsts and id(t) not in shared:
            pending.append((t, firsts[id(t)], "TargetCount"))


def skill_rule_active(r: SkillRule, master) -> bool:
    """整招規則對這招有沒有作用（技能欄位＝規則的值；true/false 照布林比）。"""
    v = (master or {}).get(r.field)
    return (_truthy(v) == _truthy(r.value)) if _s(r.value).lower() in ("true", "false") else _s(v) == _s(r.value)


def _apply_skill_rules(c: Composed, rules: list[SkillRule], master):
    if not master or not rules:
        return
    for r in rules:
        if skill_rule_active(r, master):
            for comp in c.components:
                _replace(comp, r.old, r.new)


def _mask_sentences(text: str, sentences: list[SentenceRule]):
    """→ (補句範本的句子換成空白的說明（長度不變）, [(範本, 比對結果)])。"""
    hits = []
    for sr in sentences:
        for m in sr.regex.finditer(text):
            hits.append((sr, m))
            text = text[:m.start()] + " " * (m.end() - m.start()) + text[m.end():]
    return text, hits


def _apply_sentences(c: Composed, hits: list, pending: list):
    """補句範本的數字給這招第一個同名組件（Marksman_18 無視30%防禦 → Damage 的 Bonus IgnoreDEF_0.3）。"""
    from types import SimpleNamespace
    for sr, m in hits:
        comp = next((x for x in c.components if x["SkillComponentID"] == sr.component), None)
        if comp is None:
            c.review.append(f"「{m.group(0)}」要有 {sr.component} 組件才用得到，這招沒組出")
            continue
        for i, (fld, key, unit) in enumerate(sr.slots, 1):
            num = parse_number(m.group(i))
            if num is None:
                continue
            num = _num_out(num / 100) if unit == "%" else num
            if key:
                _add_bonus(comp, [f"{key}_{_num_out(num)}"]) if fld == "Bonus" else \
                    comp.setdefault(fld, []).append(f"{key}_{_num_out(num)}")
            else:
                comp.setdefault(fld, num)
            name = f"{fld}.{key}" if key else fld
            pending.append((SimpleNamespace(nstart=m.start(i), nend=m.end(i), number=num), comp, name))


def _bare_placeholders(c: Composed, pending: list):
    """只寫數字（或「距離」）的佔位符（筆記寫法「附帶灼傷{12:Debuff.EffectValue}」「擊退{5.4距離:CrowdControl.EffectValue}」）：
    詞庫認不出光禿禿的數字，照佔位符指定的組件（第幾個同名組件）和欄位給。"""
    from types import SimpleNamespace
    from .intro_placeholders import display_value, parse_ref, split_number
    read = {t.nstart for t, _comp, _f in pending}
    for ph in c.placeholders:
        parts = split_number(ph.display)
        ref = parse_ref(ph.ref, ph.display)
        if not parts or ref is None or ref.is_skill or ref.is_external or ref.key or not ref.field:
            continue
        if parts[2].strip() in ("", "距離"):
            num = parse_number(parts[1])
        elif ph.plain_start + len(parts[0]) not in read:
            num = display_value(ph.display)     # 夾在詞中間、詞把數字吞掉了（Paladin_16「降低{75%}接下來…」）
        else:
            continue
        same = [x for x in c.components if x["SkillComponentID"] == ref.target]
        if num is None or ref.index > len(same):
            continue
        comp = same[ref.index - 1]
        comp.setdefault(ref.field, num)
        unit = parts[2].strip()[:1]
        if ref.field == "EffectValue" and unit in ("點", "%") and "AddType" not in comp and (
                comp["SkillComponentID"] == "Debuff" or (comp["SkillComponentID"] in _BUFFS and comp.get(
                    "InfluenceStatus") not in {"MagicImmune", "DisorderResistance", "ReduceDmg", "ReduceCCTime"})):
            # 數字夾在詞中間（「加快{0.2點}攻擊技能的動畫」）：單位照讀，跟一般數字一樣（點＝Value、%＝Rate）
            comp["AddType"] = "Value" if unit == "點" else "Rate"
        nstart = ph.plain_start + len(parts[0])
        pending.append((SimpleNamespace(nstart=nstart, nend=nstart + len(parts[1]), number=num), comp, ref.field))


def _number_refs(c: Composed, pending) -> list[NumRef]:
    """每個數字最後填到哪；被後面的數字蓋掉的不算。"""
    pos = {id(comp): i for i, comp in enumerate(c.components)}
    last = {}
    for t, comp, fname in pending:
        if t.nstart < 0:
            continue
        field_name, _, code = fname.partition(".")
        if comp is None:
            ok, key = c.skill_fields.get(fname) == t.number, (None, fname)
        else:
            if id(comp) not in pos:
                continue
            if code:
                v = keyed_value(comp.get(field_name), code)
                ok = v is not None and abs(abs(v) - t.number) < 1e-9
            else:
                point = fname == "EffectValue" and _is_percent_point(comp, t, c.percent_points)
                ok = abs(comp.get(fname, 0)) == (_num_out(t.number * 100) if point else t.number)
            key = (pos[id(comp)], fname)
        if not ok:
            continue
        unit = re.match(r"[ \t]*([%％點秒名人位個])", c.text[t.nend:])
        if unit and comp is not None and getattr(t, "word", None) is not None and fname == "EffectValue" \
                and _is_percent_point(comp, t, c.percent_points):
            unit = None             # 格擋率「15%」：連動數字只包數字，% 留在括號外（遊戲照原值顯示）
        end = t.nend + (unit.end() if unit else 0)
        ref = NumRef(t.nstart, end, c.text[t.nstart:end], key[0], field_name, code)
        # 同一個值寫了兩次（「接下來3秒內…，3秒後造成」Prophet_16）兩個都算；值不同時後面的蓋掉前面的
        keep = [r for r in last.get(key, []) if r.start != ref.start and _num_of(r.display) == _num_of(ref.display)]
        last[key] = keep + [ref]
    return sorted((r for refs in last.values() for r in refs), key=lambda n: n.start)


def _echo_numbers(c: Composed, echoes: list[Token]) -> list[NumRef]:
    """「接下來3秒內承受的傷害累積，3秒後造成」（Prophet_16）：重複寫的數字跟著同一句、同值同單位的那個數字走。"""
    out = list(c.numbers)
    for t in echoes:
        unit = re.match(r"[ \t]*([%％點秒名人位個])", c.text[t.nend:])
        end = t.nend + (unit.end() if unit else 0)
        disp = c.text[t.nstart:end]
        for n in c.numbers:
            same_sentence = not _BREAK.search(c.text[min(n.end, t.end):max(n.start, t.start)])
            if same_sentence and _num_of(n.display) == _num_of(disp) and n.display[-1:] == disp[-1:]:
                out.append(NumRef(t.nstart, end, disp, n.comp, n.field, n.key))
                break
    return sorted(out, key=lambda n: n.start)


def _num_of(display: str):
    m = re.search(r"\d+(?:\.\d+)?", display)
    return float(m.group()) if m else display


def _apply_skill_mods(c: Composed, mods: list[Token], pending: list, clause_of, hosts: set | None = None):
    """整招的修飾：裝備這類整招條件（放第一個組件）、更換、句首獨立的「N秒內」。目標數另由 _apply_targets 處理。
    觸發前那一列空的 PassiveBuff（hosts）不換組件、不給秒數（Paladin_16「若短時間內(意指5秒內)」）。"""
    for t in mods:
        if t.kind == "條件" and c.components:
            # 整招條件每個效果都要（標準：Berserker_5、Berserker_10）；觸發那一列只看事件條件
            num = "" if t.number is None else str(t.number)
            for comp in c.components:
                if comp["SkillComponentID"] in (TRIGGER, "EnhanceSkill"):     # 強化不看條件（見上面 _Only 那段）
                    continue
                lst = comp.setdefault("ConditionOR", [])
                for v in _PH.sub(num, t.word.value).split(","):
                    v = v.strip()
                    if v and v not in lst:
                        lst.append(v)
        elif t.kind in ("更換", "秒內"):
            old, _, new = t.word.value.partition(">")
            first = None
            for comp in c.components:
                start = c.clauses[clause_of[id(comp)]].start
                if t.kind == "秒內" and (start < t.start or _BREAK.search(c.text[t.end:start]) or id(comp) in (hosts or ())):
                    continue
                _replace(comp, old.strip(), new.strip())
                if t.kind == "秒內" and "EffectDurationTime" not in comp \
                        and comp.get("SkillComponentID") == new.strip():
                    comp["EffectDurationTime"] = t.number
                    first = first or comp
            if first is not None:
                pending.append((t, first, "EffectDurationTime"))
