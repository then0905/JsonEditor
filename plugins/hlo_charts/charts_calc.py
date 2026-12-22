"""HLO 圖表：純計算（無 Qt）。只做遊戲程式裡查得到規則的算法，其餘不推算。

規則出處（3D 專案 Assets/script）：
- 升級：LvAndExp 第 N 級的 EXP＝N 升 N+1 要的經驗，沒填或 0＝滿級（Common/Character/PlayerProgression.cs:21、27）。
- 打怪經驗：怪物的 EXP（Common/Character/MonsterBehaviour.cs:598）。隊伍分配、經驗加成不算在內。
- 掉落：每一列各自擲一次，「亂數×100 < Probability」就掉（百分比；CommonToolScript/CommonFunction.cs:275）；
  數量是 DropCountMin～DropCountMax 的整數、含上限（Common/Bag/DropItemHandle.cs:161）；金幣同樣含上限（:121）。
- 強化：看「目標等級」那一列；一般強化石用 SuccessProbability、高純度用 SuperiorSuccessProbability；
  先擲成功，失敗才擲 DestroyedProbability（Common/System/EquipmentForgeRules.cs:21、82）。
  屬性＝裝備本身＋目前強化等級那一列（Common/Character/PlayerStatsCalculator.cs:179）。
- 抽卡：整個卡池照 Weight 比例抽，負的當 0，總和 ≤ 0 時平均抽（Common/System/CardManager.cs:199）。保底另計，不在這裡算。
- 升階：JobRankDataList 裡 RankLv＝目前階級的 NeedCount，0＝滿階（Common/System/CardManager.cs:217）。
- 技能範圍：SkillSystem/SkillWorld.cs:212 的 SkillAreaBuilder.Build（距離都不含強化加成）。
"""
from __future__ import annotations

import math
from dataclasses import dataclass, field

FORGE_NOT_STAT = {"CodeID", "ForgeLv", "SuccessProbability", "SuperiorSuccessProbability",
                  "DestroyedProbability", "Redeem"}
ZERO_AREA = "{}是 0，範圍是空的"


def num(v, default=0.0) -> float:
    try:
        f = float(str(v).strip())
    except (TypeError, ValueError):
        return default
    return f if math.isfinite(f) else default


def _r(x: float) -> float:
    return round(x, 6)


def _tidy(x: float):
    return int(x) if float(x).is_integer() else x


# ── 成長 ──────────────────────────────────────────────────────────────────────
@dataclass
class Kills:
    monster: str
    exp: int
    kills: int | None          # None＝這隻怪不給經驗


@dataclass
class GrowthRow:
    lv: int
    need: int | None           # 升到下一級要的經驗；None＝滿級
    total: int                 # 從 1 級練到這一級累計要的經驗
    kills: list = field(default_factory=list)


def growth(lv_exp: list, monsters: list) -> list[GrowthRow]:
    by_lv: dict[int, list] = {}
    for m in monsters or []:
        by_lv.setdefault(int(num(m.get("Lv"))), []).append(m)
    out, total = [], 0
    for row in sorted(lv_exp or [], key=lambda r: num(r.get("Lv"))):
        lv, need = int(num(row.get("Lv"))), int(num(row.get("EXP")))
        kills = []
        if need > 0:
            for m in by_lv.get(lv, []):
                exp = int(num(m.get("EXP")))
                kills.append(Kills(str(m.get("MonsterCodeID", "")), exp, math.ceil(need / exp) if exp > 0 else None))
        out.append(GrowthRow(lv, need if need > 0 else None, total, kills))
        total += max(need, 0)
    return out


# ── 掉落 ──────────────────────────────────────────────────────────────────────
@dataclass
class DropRow:
    item: str
    chance: float              # 每次擊殺掉這一列的機率（%），已夾在 0～100
    low: int
    high: int
    expected: float            # 每次擊殺平均掉幾個


@dataclass
class MonsterDrop:
    monster: str
    area: str
    coin: float                # 每次擊殺平均金幣
    rows: list


@dataclass
class Source:
    monster: str
    chance: float
    low: int
    high: int
    expected: float


def _drop_row(d: dict) -> DropRow:
    chance = min(100.0, max(0.0, num(d.get("Probability"))))
    low, high = int(num(d.get("DropCountMin"))), int(num(d.get("DropCountMax")))
    return DropRow(str(d.get("DropItemID", "")), chance, low, high, _r(chance / 100.0 * (low + high) / 2.0))


def drop_table(drops: list) -> list[MonsterDrop]:
    return [MonsterDrop(str(m.get("MonsterCodeID", "")), str(m.get("AreaID", "")),
                        _r((num(m.get("MinCoin")) + num(m.get("MaxCoin"))) / 2.0),
                        [_drop_row(d) for d in (m.get("DropItemList") or [])])
            for m in drops or []]


def drop_sources(drops: list) -> dict[str, list[Source]]:
    out: dict[str, list[Source]] = {}
    for m in drop_table(drops):
        for r in m.rows:
            out.setdefault(r.item, []).append(Source(m.monster, r.chance, r.low, r.high, r.expected))
    for v in out.values():
        v.sort(key=lambda s: -s.expected)
    return out


def never_dropped(drops: list, catalog: dict[str, list]) -> dict[str, list]:
    """每一類裡「沒有任何怪會掉」的 ID（機率 0 的列不算會掉）。"""
    got = {r.item for m in drop_table(drops) for r in m.rows if r.expected > 0}
    return {cat: [i for i in ids if i not in got] for cat, ids in catalog.items()}


def unknown_drops(drops: list, known_ids) -> list[tuple[str, str]]:
    """掉落表裡對不到任何道具／武器／防具的（怪, ID）：遊戲會跳過不生成。"""
    known = set(known_ids)
    return [(m.monster, r.item) for m in drop_table(drops) for r in m.rows if r.item not in known]


# ── 強化 ──────────────────────────────────────────────────────────────────────
@dataclass
class ForgeRow:
    lv: int
    success: float                     # 一般強化石成功率（%）
    superior: float                    # 高純度強化石成功率（%）
    destroy: float                     # 失敗後的損毀率（%）
    destroy_per_try: float             # 一般強化石：每按一次強化就壞掉的機率（%）
    destroy_per_try_superior: float
    bonus: dict


@dataclass
class ForgeCurve:
    rows: list
    stats: list                        # 至少有一級不是 0 的屬性欄（照資料欄位順序）
    base: dict                         # 裝備本身這些屬性的值（強化值是加在這上面）


def forge_curve(equip: dict) -> ForgeCurve:
    raw = sorted(equip.get("ForgeConfigList") or [], key=lambda r: num(r.get("ForgeLv")))
    stats: list[str] = []
    for r in raw:
        for k, v in r.items():
            if k not in FORGE_NOT_STAT and k not in stats and num(v) != 0:
                stats.append(k)
    order = [k for r in raw[:1] for k in r if k in stats] + [k for k in stats if not raw or k not in raw[0]]
    rows = []
    for r in raw:
        s, sup, d = num(r.get("SuccessProbability")), num(r.get("SuperiorSuccessProbability")), num(r.get("DestroyedProbability"))
        fail = lambda p: (100.0 - min(100.0, max(0.0, p))) / 100.0          # noqa: E731
        rows.append(ForgeRow(int(num(r.get("ForgeLv"))), s, sup, d, _r(fail(s) * d), _r(fail(sup) * d),
                             {k: _tidy(num(r.get(k))) for k in order}))
    return ForgeCurve(rows, order, {k: _tidy(num(equip.get(k))) for k in order if k in equip})


# ── 抽卡 ──────────────────────────────────────────────────────────────────────
@dataclass
class CardOdds:
    card: str
    lv: int
    weight: float
    chance: float              # 沒有保底時每一抽抽到這張的機率（%）


def card_odds(draw: list) -> list[CardOdds]:
    ws = [max(0.0, num(c.get("Weight"))) for c in draw or []]
    total = sum(ws)
    out = []
    for c, w in zip(draw or [], ws):
        chance = w / total * 100.0 if total > 0 else 100.0 / len(ws)
        out.append(CardOdds(str(c.get("CardID", "")), int(num(c.get("LV"))), num(c.get("Weight")), _r(chance)))
    return out


def level_odds(draw: list) -> dict[int, float]:
    out: dict[int, float] = {}
    for c in card_odds(draw):
        out[c.lv] = _r(out.get(c.lv, 0.0) + c.chance)
    return dict(sorted(out.items()))


@dataclass
class RankNeeds:
    steps: list                # [(目前階級, 升下一階要幾張)]，0＝滿階
    total: int                 # 升到滿階總共要交出幾張
    max_rank: int


def rank_needs(bonus: dict) -> RankNeeds:
    steps = sorted((int(num(r.get("RankLv"))), int(num(r.get("NeedCount"))))
                   for r in (bonus.get("JobRankDataList") or []))
    return RankNeeds(steps, sum(n for _, n in steps), max((r for r, _ in steps), default=0))


# ── 技能範圍 ──────────────────────────────────────────────────────────────────
@dataclass
class Shape:
    kind: str                  # circle_self / circle_target / box / cone / single / none
    radius: float = 0.0
    length: float = 0.0
    width: float = 0.0
    angle: float = 0.0
    cast_range: float = 0.0    # 施放距離（以自己為中心的形狀是 0）
    problems: list = field(default_factory=list)


def _zero(*checks) -> list:
    return [ZERO_AREA.format(name) for name, v in checks if v <= 0]


def skill_shape(skill: dict) -> Shape:
    typ = str(skill.get("Type", "")).strip()
    dist, width, height, circle = (num(skill.get(k)) for k in ("Distance", "Width", "Height", "CircleDistance"))
    if typ == "Circle":
        if circle <= 0:
            return Shape("circle_self", radius=dist, problems=_zero(("半徑", dist)))
        return Shape("circle_target", radius=circle, cast_range=dist)
    if typ == "Arrow":
        return Shape("box", length=height, width=width, problems=_zero(("長", height), ("寬", width))[:1])
    if typ == "Cone":
        return Shape("cone", radius=dist, angle=width, problems=_zero(("半徑", dist), ("角度", width))[:1])
    if typ == "Target":
        return Shape("circle_target", radius=circle, cast_range=dist) if circle > 0 else Shape("single", cast_range=dist)
    if typ == "Buff" and circle > 0:
        return Shape("circle_self", radius=circle)
    return Shape("none")
