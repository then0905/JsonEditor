"""HLO 擴充：說明數值佔位符（無 Qt、無 pandas）。

說明裡寫 ``{顯示文字:參照}``，例如「造成{135%:Damage}傷害」：
- 人看得到數字（135%），擴充能從說明拆出數值；
- 遊戲顯示時把整個 {…} 換成 Data 的值，數值只要改 Data。

參照寫法：
  ``Damage``            第 1 個 Damage 組件；欄位依顯示文字的單位決定（見 UNIT_FIELD）
  ``Debuff#2``          第 2 個 Debuff
  ``Damage.Bonus``      指定欄位
  ``技能.ChantTime``    技能本身的欄位
  ``技能.ExtraCostList.Arrow``  技能的清單欄位裡，有值等於代碼（Arrow）那一筆的數字（CostQty：消耗幾支箭）
  ``Debuff.ConditionOR.Random``  清單欄位裡「代碼_數字」的數字（Random_0.3 → 30%）
  ``ComboSystem.Bonus.CDRefund`` 同上（CDRefund_1 → 1秒）
  ``組件數.Damage+MultipleDamage``  這招有幾個指定的組件（「最多{3次:…}」：1 個 Damage＋2 個 MultipleDamage）
  ``設定.TrapInstallTime``      別的表的值（前綴在規則檔「外部數值」表設定：設定 → GameSetting.json）
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field

PH_RX = re.compile(r"\{([^{}:]+):([^{}]+)\}")
SKILL_PREFIX = "技能."
COUNT_PREFIX = "組件數."
UNIT_FIELD = {"％": "EffectValue", "%": "EffectValue", "點": "EffectValue", "秒": "EffectDurationTime",
              "名": "TargetCount", "人": "TargetCount", "位": "TargetCount", "個": "TargetCount"}
_NUM_RX = re.compile(r"\d+(?:[.．]\d+)?|[零一二兩三四五六七八九十]+")
_REF_RX = re.compile(r"([A-Za-z_]\w*)(?:#(\d+))?(?:\.([A-Za-z_]\w*))?(?:\.([A-Za-z_]\w*))?")


@dataclass
class Ref:
    target: str                 # 組件 ID；技能欄位時為 ""
    index: int                  # 第幾個同名組件（1 起算）
    field: str
    is_skill: bool = False
    key: str = ""               # 清單欄位裡的代碼（Random、CDRefund）；空白＝整格就是數字
    is_external: bool = False   # 別的表的值：target＝前綴（設定），field＝那張表的主鍵值（TrapInstallTime）
    count_of: tuple = ()        # 組件數：要數的組件 ID（Damage、MultipleDamage）


@dataclass
class Placeholder:
    raw_start: int
    raw_end: int
    plain_start: int
    plain_end: int
    display: str
    ref: str


@dataclass
class SyncResult:
    text: str
    changes: list[tuple[str, str]] = field(default_factory=list)    # (原顯示, 新顯示)
    errors: list[str] = field(default_factory=list)


def _parse_number(s):
    from .intro_rules import parse_number
    return parse_number(s)


def split_number(display: str):
    """→ (數字前的字, 數字, 數字後的字)；沒數字回 None。"""
    m = _NUM_RX.search(display or "")
    if not m:
        return None
    return display[:m.start()], m.group(0), display[m.end():]


def default_field(display: str) -> str:
    parts = split_number(display)
    unit = parts[2].lstrip()[:1] if parts else ""
    return UNIT_FIELD.get(unit, "")


def parse_ref(ref: str, display: str) -> Ref | None:
    ref = (ref or "").strip()
    if ref.startswith(SKILL_PREFIX):
        m = re.fullmatch(r"([A-Za-z_]\w*)(?:\.([A-Za-z_]\w*))?", ref[len(SKILL_PREFIX):].strip())
        return Ref("", 0, m.group(1), True, key=m.group(2) or "") if m else None
    if ref.startswith(COUNT_PREFIX):
        ids = tuple(x.strip() for x in ref[len(COUNT_PREFIX):].split("+"))
        if not all(re.fullmatch(r"[A-Za-z_]\w*", x) for x in ids):
            return None
        return Ref("+".join(ids), 0, "", count_of=ids)
    ext = re.fullmatch(r"([^\x00-\x7f.#]+)\.([A-Za-z_]\w*)", ref)
    if ext:
        return Ref(ext.group(1), 0, ext.group(2), is_external=True)
    m = _REF_RX.fullmatch(ref)
    if not m:
        return None
    f = m.group(3) or default_field(display)
    if not f:
        return None
    return Ref(m.group(1), int(m.group(2) or 1), f, key=m.group(4) or "")


def strip(raw: str) -> tuple[str, list[Placeholder]]:
    """→ (把 {顯示:參照} 換回顯示文字的純文字, 佔位符清單)。"""
    raw = raw or ""
    out, phs, pos = [], [], 0
    plain_len = 0
    for m in PH_RX.finditer(raw):
        out.append(raw[pos:m.start()])
        plain_len += m.start() - pos
        disp = m.group(1)
        phs.append(Placeholder(m.start(), m.end(), plain_len, plain_len + len(disp), disp, m.group(2).strip()))
        out.append(disp)
        plain_len += len(disp)
        pos = m.end()
    out.append(raw[pos:])
    return "".join(out), phs


def _fmt(v: float) -> str:
    v = round(float(v), 6)
    return str(int(v)) if v.is_integer() else f"{v:.6f}".rstrip("0").rstrip(".")


def _scale(display: str) -> float:
    parts = split_number(display)
    return 100.0 if parts and parts[2].lstrip().startswith(("%", "％")) else 1.0


def display_value(display: str):
    """顯示文字代表的資料值（135% → 1.35、五名 → 5）；讀不出來回 None。"""
    parts = split_number(display)
    if not parts:
        return None
    n = _parse_number(parts[1])
    return None if n is None else n / _scale(display)


def format_display(display: str, value) -> str:
    """一律顯示絕對值：增減由說明裡的「提升／降低」表達（-0.25 → 「降低0.25點」）。"""
    parts = split_number(display)
    if not parts:
        return display
    return f"{parts[0]}{_fmt(abs(float(value)) * _scale(display))}{parts[2]}"


def _to_float(v):
    if v is None or isinstance(v, bool):
        return None
    try:
        f = float(str(v).strip())
    except ValueError:
        return None
    return None if f != f else f


def list_items(v) -> list[str]:
    """清單欄位的每一項：list 或逗號／| 分隔的字串。"""
    if isinstance(v, (list, tuple)):
        return [str(x).strip() for x in v if str(x).strip()]
    return [x.strip() for x in re.split(r"[,|]", str(v or "")) if x.strip()]


def keyed_value(v, key: str):
    """「Random_0.3」這種項目裡的數字；找不到回 None。"""
    for item in list_items(v):
        m = re.fullmatch(re.escape(key) + r"_(-?\d+(?:\.\d+)?)", item)
        if m:
            return float(m.group(1))
    return None


def resolve(ref: Ref | None, master: dict, comps: list[dict], externals=None):
    """參照到的資料值（數字）；找不到組件、欄位空白或不是數字回 None。
    externals(前綴, 主鍵) → 別的表的值（見 intro_sync.external_lookup）。"""
    if ref is None:
        return None
    if ref.count_of:
        n = sum(1 for c in comps or [] if str(c.get("SkillComponentID", "")).strip() in ref.count_of)
        v = float(n) if n else None
    elif ref.is_external:
        v = _to_float(externals(ref.target, ref.field)) if externals else None
    elif ref.is_skill:
        raw = (master or {}).get(ref.field)
        v = list_item_value(raw, ref.key) if ref.key else _to_float(raw)
    else:
        same = [c for c in comps or [] if str(c.get("SkillComponentID", "")).strip() == ref.target]
        if ref.index < 1 or ref.index > len(same):
            return None
        raw = same[ref.index - 1].get(ref.field)
        v = keyed_value(raw, ref.key) if ref.key else _to_float(raw)
    if v is None:
        return None
    return int(v) if v.is_integer() else v


def list_item_value(raw, code: str):
    """清單欄位（技能的 ExtraCostList）裡，有值等於代碼的那一筆的數字；那一筆要剛好一個數字欄位，否則回 None。"""
    if not isinstance(raw, (list, tuple)):
        return None
    for item in raw:
        if not isinstance(item, dict) or not any(isinstance(v, str) and v.strip() == code for v in item.values()):
            continue
        nums = [x for x in (_to_float(v) for v in item.values()) if x is not None]
        return nums[0] if len(nums) == 1 else None
    return None


def sync_text(raw: str, master: dict, comps: list[dict], externals=None) -> SyncResult:
    """把每個 {顯示:參照} 的數字改成 Data 的值；數值相同就不動（「五名」不會被改成「5名」）。"""
    res = SyncResult(raw or "")
    _plain, phs = strip(raw)
    out, pos = [], 0
    for p in phs:
        out.append(raw[pos:p.raw_start])
        pos = p.raw_end
        ref = parse_ref(p.ref, p.display)
        val = resolve(ref, master, comps, externals)
        if val is None:
            res.errors.append(f"「{{{p.display}:{p.ref}}}」對不到資料（找不到 {p.ref}，或那格不是數字）")
            out.append(raw[p.raw_start:p.raw_end])
            continue
        cur = display_value(p.display)
        if cur is not None and abs(cur - abs(val)) < 1e-9:     # 顯示的是絕對值
            out.append(raw[p.raw_start:p.raw_end])
            continue
        new_disp = format_display(p.display, val)
        res.changes.append((p.display, new_disp))
        out.append(f"{{{new_disp}:{p.ref}}}")
    out.append(raw[pos:])
    res.text = "".join(out)
    return res


def make_ref(comp_id: str | None, index: int, field_name: str, display: str, key: str = "") -> str:
    if comp_id is None:
        return SKILL_PREFIX + field_name
    ref = comp_id + (f"#{index}" if index > 1 else "")
    if key:
        return f"{ref}.{field_name}.{key}"
    if field_name != default_field(display):
        ref += f".{field_name}"
    return ref


def edit_at(raw: str, inserts: list[tuple[int, str]], deletes: list[tuple[int, int]]) -> str:
    """純文字座標上：在 pos 插入文字、刪掉 (起, 迄) 那段；同一個位置先刪再插。"""
    raw = raw or ""
    _plain, phs = strip(raw)

    def to_raw(pos):
        shift = 0
        for p in phs:
            if p.plain_end <= pos:
                shift += (p.raw_end - p.raw_start) - (p.plain_end - p.plain_start)
            elif p.plain_start < pos < p.plain_end:
                return p.raw_end
        return pos + shift
    ops = [(to_raw(s), to_raw(e), "", 0, k) for k, (s, e) in enumerate(sorted(set(deletes)))]
    ops += [(to_raw(pos), to_raw(pos), text, 1, k) for k, (pos, text) in enumerate(inserts)]
    res = raw
    # 由右往左改；同一個起點：插入（先加入的排前面）最後做，才不會被刪掉
    for s, e, text, _kind, _k in sorted(ops, key=lambda o: (o[0], -o[3], -o[4]), reverse=True):
        res = res[:s] + text + res[e:]
    return res


def insert_at(raw: str, items: list[tuple[int, str]]) -> str:
    """在純文字座標 pos 插入文字（座標是去掉佔位符後的純文字）；落在佔位符裡面就改插在它後面。"""
    raw = raw or ""
    _plain, phs = strip(raw)
    out = []
    for order, (pos, text) in enumerate(items):
        shift = 0
        for p in phs:
            if p.plain_end <= pos:
                shift += (p.raw_end - p.raw_start) - (p.plain_end - p.plain_start)
            elif p.plain_start < pos < p.plain_end:
                pos, shift = p.plain_end, shift + (p.raw_end - p.raw_start) - (p.plain_end - p.plain_start)
        out.append((pos + shift, order, text))
    res = raw
    for rpos, _order, text in sorted(out, key=lambda x: (x[0], x[1]), reverse=True):
        res = res[:rpos] + text + res[rpos:]
    return res


def insert(raw: str, items: list[tuple[int, int, str]]) -> str:
    """把純文字座標 (起, 迄, 參照) 的數字包成 {顯示:參照}；已在佔位符裡的跳過。"""
    raw = raw or ""
    _plain, phs = strip(raw)
    # 純文字座標 → 原文座標：佔位符以外的字一對一，位移量累加
    def to_raw(pos):
        shift = 0
        for p in phs:
            if p.plain_end <= pos:
                shift += (p.raw_end - p.raw_start) - (p.plain_end - p.plain_start)
        return pos + shift
    ok = []
    for s, e, ref in items:
        if any(s < p.plain_end and p.plain_start < e for p in phs):
            continue
        ok.append((to_raw(s), to_raw(e), ref))
    out = raw
    for s, e, ref in sorted(ok, reverse=True):
        out = f"{out[:s]}{{{out[s:e]}:{ref}}}{out[e:]}"
    return out


DISPLAY_COLOR = "#38BDF8"    # 亮藍：遊戲裡會看到的數字
REF_COLOR = "#64748B"        # 灰藍：括號與參照（遊戲裡不顯示）


def highlight_spans(text: str) -> list[tuple[int, int, str]]:
    """編輯器文字框上色用：每個 {顯示:參照} → [(起點, 長度, 字色)]，顯示文字亮、其餘暗。"""
    out = []
    for m in PH_RX.finditer(text or ""):
        a, b = m.span(1)
        out += [(m.start(), 1, REF_COLOR), (a, b - a, DISPLAY_COLOR), (b, m.end() - b, REF_COLOR)]
    return out
