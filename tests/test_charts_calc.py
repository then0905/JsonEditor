"""HLO 圖表擴充：純計算（無 Qt）。規則出處寫在 plugins/hlo_charts/charts_calc.py 檔頭。

用法：  .venv/Scripts/python.exe tests/test_charts_calc.py
"""
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
sys.path.insert(0, os.path.join(ROOT, "plugins"))

from hlo_charts import charts_calc as C  # noqa: E402


# ── 成長 ──
LV = [{"Lv": 1, "EXP": 50}, {"Lv": 2, "EXP": 125}, {"Lv": 3, "EXP": 200}, {"Lv": 4}]
MON = [{"MonsterCodeID": "A", "Lv": 1, "EXP": 5, "MaxHP": 25, "ATK": 3},
       {"MonsterCodeID": "B", "Lv": 2, "EXP": 8, "MaxHP": 32, "ATK": 5},
       {"MonsterCodeID": "B2", "Lv": 2, "EXP": 0, "MaxHP": 1, "ATK": 1},
       {"MonsterCodeID": "Z", "Lv": 9, "EXP": 99, "MaxHP": 1, "ATK": 1}]


def test_growth_need_total_and_max_level():
    g = C.growth(LV, MON)
    assert [(r.lv, r.need, r.total) for r in g] == [(1, 50, 0), (2, 125, 50), (3, 200, 175), (4, None, 375)]


def test_growth_kills_use_same_level_monsters_round_up():
    g = {r.lv: r for r in C.growth(LV, MON)}
    assert [(k.monster, k.exp, k.kills) for k in g[1].kills] == [("A", 5, 10)]           # 50 / 5
    assert [(k.monster, k.exp, k.kills) for k in g[2].kills] == [("B", 8, 16), ("B2", 0, None)]   # 125 / 8 = 15.6 → 16
    assert g[3].kills == [] and g[4].kills == []                                          # 沒有同級怪／已滿級


def test_growth_accepts_string_numbers_and_sorts_by_level():
    g = C.growth([{"Lv": "2", "EXP": "125"}, {"Lv": "1", "EXP": "50"}], [])
    assert [(r.lv, r.need) for r in g] == [(1, 50), (2, 125)]


# ── 掉落 ──
DROP = [{"MonsterCodeID": "A", "AreaID": "V", "MinCoin": 8, "MaxCoin": 12, "DropItemList": [
            {"DropItemID": "Sword", "Probability": 5.0, "DropCountMin": 1, "DropCountMax": 1},
            {"DropItemID": "Herb", "Probability": 50, "DropCountMin": 1, "DropCountMax": 3},
            {"DropItemID": "Sure", "Probability": 150, "DropCountMin": 2, "DropCountMax": 2}]},
        {"MonsterCodeID": "B", "AreaID": "V", "MinCoin": 0, "MaxCoin": 0, "DropItemList": [
            {"DropItemID": "Herb", "Probability": 10, "DropCountMin": 2, "DropCountMax": 2},
            {"DropItemID": "Ghost", "Probability": 0, "DropCountMin": 1, "DropCountMax": 1}]}]


def test_drop_expected_per_kill():
    t = {m.monster: m for m in C.drop_table(DROP)}
    assert t["A"].coin == 10.0                                    # 8~12 平均（含上限）
    rows = {r.item: r for r in t["A"].rows}
    assert rows["Sword"].expected == 0.05                         # 5% × 1
    assert rows["Herb"].expected == 1.0                           # 50% ×（1~3 平均 2）
    assert rows["Sure"].chance == 100.0 and rows["Sure"].expected == 2.0   # 超過 100 當 100
    assert {r.item: r.expected for r in t["B"].rows} == {"Herb": 0.2, "Ghost": 0.0}


def test_drop_sources_reverse_lookup_sorted_by_expected():
    s = C.drop_sources(DROP)
    assert [(x.monster, x.chance, x.expected) for x in s["Herb"]] == [("A", 50.0, 1.0), ("B", 10.0, 0.2)]
    assert [x.monster for x in s["Sword"]] == ["A"] and "Nope" not in s


def test_never_dropped_and_zero_chance_counts_as_not_dropped():
    cat = {"道具": ["Herb", "Potion"], "武器": ["Sword", "Axe"], "防具": ["Ghost"]}
    assert C.never_dropped(DROP, cat) == {"道具": ["Potion"], "武器": ["Axe"], "防具": ["Ghost"]}


def test_unknown_drop_ids():
    assert C.unknown_drops(DROP, {"Herb", "Sword", "Sure"}) == [("B", "Ghost")]


# ── 強化 ──
GEAR = {"CodeID": "H", "DEF": 4, "MDEF": 0, "ForgeConfigList": [
    {"ForgeLv": 2, "SuccessProbability": 50.0, "SuperiorSuccessProbability": 80.0, "DestroyedProbability": 20.0, "DEF": 3, "MDEF": 0, "Redeem": 5},
    {"ForgeLv": 1, "SuccessProbability": 90.0, "SuperiorSuccessProbability": 100.0, "DestroyedProbability": 10.0, "DEF": 1, "MDEF": 0, "Redeem": 5}]}


def test_forge_curve_sorted_with_rates():
    f = C.forge_curve(GEAR)
    assert [r.lv for r in f.rows] == [1, 2]
    r1, r2 = f.rows
    assert (r1.success, r1.superior, r1.destroy) == (90.0, 100.0, 10.0)
    # 遊戲規則：先擲成功，失敗才擲損毀 → 每次嘗試的損毀機率 =（1 − 成功率）× 損毀率
    assert (r1.destroy_per_try, r1.destroy_per_try_superior) == (1.0, 0.0)
    assert (r2.destroy_per_try, r2.destroy_per_try_superior) == (10.0, 4.0)


def test_forge_stats_only_columns_that_change_and_add_to_base():
    f = C.forge_curve(GEAR)
    assert f.stats == ["DEF"]                                      # MDEF 每級都是 0 不列；Redeem、機率欄不算屬性
    assert [r.bonus["DEF"] for r in f.rows] == [1, 3]
    assert f.base == {"DEF": 4} and [f.base["DEF"] + r.bonus["DEF"] for r in f.rows] == [5, 7]


def test_forge_empty():
    f = C.forge_curve({"CodeID": "X"})
    assert f.rows == [] and f.stats == []


# ── 抽卡 ──
DRAW = [{"CardID": "S", "LV": 1, "Weight": 5}, {"CardID": "W", "LV": 2, "Weight": 3},
        {"CardID": "K", "LV": 2, "Weight": 2}, {"CardID": "Bad", "LV": 5, "Weight": -1}]


def test_card_odds_weight_over_total_negative_is_zero():
    o = {c.card: c for c in C.card_odds(DRAW)}
    assert (o["S"].chance, o["W"].chance, o["K"].chance, o["Bad"].chance) == (50.0, 30.0, 20.0, 0.0)
    assert C.level_odds(DRAW) == {1: 50.0, 2: 50.0, 5: 0.0}


def test_card_odds_all_zero_weight_is_uniform():
    o = C.card_odds([{"CardID": "A", "LV": 1, "Weight": 0}, {"CardID": "B", "LV": 1, "Weight": 0}])
    assert [c.chance for c in o] == [50.0, 50.0]                   # 遊戲：總權重 ≤ 0 就平均抽


def test_rank_needs_and_total():
    b = {"CardID": "S", "JobRankDataList": [{"RankLv": 2, "NeedCount": 50}, {"RankLv": 1, "NeedCount": 20},
                                            {"RankLv": 3, "NeedCount": 0}]}
    r = C.rank_needs(b)
    assert r.steps == [(1, 20), (2, 50), (3, 0)] and r.total == 70 and r.max_rank == 3


# ── 技能範圍 ──
def _sk(typ, **kw):
    d = {"Type": typ, "Distance": 0, "Width": 0, "Height": 0, "CircleDistance": 0}
    d.update(kw)
    return C.skill_shape(d)


def test_shape_circle_self_vs_target():
    s = _sk("Circle", Distance=6)
    assert (s.kind, s.radius, s.cast_range) == ("circle_self", 6.0, 0.0)
    s = _sk("Circle", Distance=10, CircleDistance=3)
    assert (s.kind, s.radius, s.cast_range) == ("circle_target", 3.0, 10.0)


def test_shape_arrow_is_box_length_height_width_width():
    s = _sk("Arrow", Distance=12, Height=8, Width=2)
    assert (s.kind, s.length, s.width) == ("box", 8.0, 2.0)


def test_shape_cone_radius_distance_angle_width():
    s = _sk("Cone", Distance=5, Width=90)
    assert (s.kind, s.radius, s.angle) == ("cone", 5.0, 90.0)


def test_shape_target_and_buff():
    assert (_sk("Target", Distance=9).kind, _sk("Target", Distance=9).cast_range) == ("single", 9.0)
    s = _sk("Target", Distance=9, CircleDistance=2)
    assert (s.kind, s.radius, s.cast_range) == ("circle_target", 2.0, 9.0)
    assert _sk("Buff").kind == "none"
    s = _sk("Buff", CircleDistance=4)
    assert (s.kind, s.radius) == ("circle_self", 4.0)
    assert _sk("False", Distance=3).kind == "none" and _sk("???").kind == "none"


def test_shape_problems_flag_zero_sized_areas():
    assert _sk("Arrow", Height=8, Width=0).problems == ["寬是 0，範圍是空的"]
    assert _sk("Arrow", Height=0, Width=2).problems == ["長是 0，範圍是空的"]
    assert _sk("Cone", Distance=5, Width=0).problems == ["角度是 0，範圍是空的"]
    assert _sk("Cone", Distance=0, Width=90).problems == ["半徑是 0，範圍是空的"]
    assert _sk("Circle").problems == ["半徑是 0，範圍是空的"]
    assert _sk("Circle", Distance=6).problems == [] and _sk("Target").problems == []


def test_shape_accepts_strings():
    s = C.skill_shape({"Type": "Arrow", "Height": "8.0", "Width": "2", "Distance": "", "CircleDistance": ""})
    assert (s.kind, s.length, s.width) == ("box", 8.0, 2.0)


if __name__ == "__main__":
    tests = [v for k, v in dict(globals()).items() if k.startswith("test_") and callable(v)]
    failed = 0
    for fn in tests:
        try:
            fn(); print(f"  PASS  {fn.__name__}")
        except Exception as e:
            failed += 1
            import traceback
            print(f"  FAIL  {fn.__name__}: {e!r}"); traceback.print_exc()
    print(f"\n{len(tests) - failed}/{len(tests)} passed")
    sys.exit(1 if failed else 0)
