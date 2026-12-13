"""HLO 擴充：從 Data 把數字補進說明（直接寫成佔位符）。

用法：  .venv/Scripts/python.exe tests/test_intro_fill.py
"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
sys.path.insert(0, os.path.join(os.path.dirname(HERE), "plugins"))  # 擴充資料夾
sys.path.insert(0, HERE)

from hlo_skill_intro.intro_rules import rules_from_tables  # noqa: E402
from hlo_skill_intro.intro_fill import fill_intro  # noqa: E402


def W(word, kind, value="", extra=""):
    return {"Word": word, "Kind": kind, "Value": value, "Extra": extra}


def F(comp, addtype, field, unit, pos):
    return {"Component": comp, "AddType": addtype, "Field": field, "Unit": unit, "Position": pos}


WORDS = [W("造成", "動作"), W("提升", "動作"), W("傷害", "名詞"), W("砍擊", "名詞"),
         W("{N}秒", "秒"), W("{x}%", "百分比"), W("一個敵對目標", "目標", "1"),
         W("近距離物理攻擊", "屬性", "MeleeATK"), W("近距離命中", "屬性", "MeleeHit"),
         W("最大生命值", "屬性", "MaxHP"), W("緩速", "效果", "Debuff:SpeedSlow"),
         W("火屬性", "元素", "FireDamage")]
COMBOS = [{"ComboID": "屬性傷害", "Needs": "造成;@元素;傷害", "Component": "ElementDamage", "Status": "@元素",
           "OncePerClause": True},
          {"ComboID": "傷害", "Needs": "造成;傷害", "Component": "Damage", "OncePerClause": True},
          {"ComboID": "招式傷害", "Needs": "砍擊", "Component": "Damage", "OncePerClause": True, "OnlyIfNone": True},
          {"ComboID": "增益", "Needs": "提升;@屬性", "Component": "PassiveBuff", "Status": "@屬性"}]
FILLS = [F("Damage", "*", "EffectValue", "%", "名稱前"),
         F("ElementDamage", "*", "EffectValue", "%", "名稱前"),
         F("PassiveBuff", "Rate", "EffectValue", "%", "名稱前"),
         F("PassiveBuff", "Value", "EffectValue", "點", "名稱前"),
         F("Debuff", "Rate", "EffectValue", "%", "名稱前"),
         F("Debuff", "*", "EffectDurationTime", "秒", "句尾")]


def RS():
    rules, errs = rules_from_tables(WORDS, COMBOS, FILLS)
    assert errs == [], errs
    return rules


def C(cid, **kw):
    return {"SkillComponentID": cid, **kw}


def test_damage_percent_goes_right_after_action():
    r = fill_intro("對一個敵對目標使用砍擊，造成近距離物理傷害", {}, [C("Damage", EffectValue=1.1)], RS())
    assert r.text == "對一個敵對目標使用砍擊，造成{110%:Damage}近距離物理傷害"
    assert r.inserted == ["110%"]


def test_element_damage_before_element_name():
    r = fill_intro("造成火屬性傷害", {}, [C("ElementDamage", InfluenceStatus="FireDamage", EffectValue=1.25)], RS())
    assert r.text == "造成{125%:ElementDamage}火屬性傷害"


def test_buff_rate_percent_before_stat_name():
    r = fill_intro("稍微提升最大生命值", {},
                   [C("PassiveBuff", InfluenceStatus="MaxHP", AddType="Rate", EffectValue=0.25)], RS())
    assert r.text == "稍微提升{25%:PassiveBuff}最大生命值"


def test_buff_value_points_each_before_its_own_name():
    r = fill_intro("提升近距離物理攻擊以及近距離命中", {},
                   [C("PassiveBuff", InfluenceStatus="MeleeATK", AddType="Value", EffectValue=6),
                    C("PassiveBuff", InfluenceStatus="MeleeHit", AddType="Value", EffectValue=8)], RS())
    assert r.text == "提升{6點:PassiveBuff}近距離物理攻擊以及{8點:PassiveBuff#2}近距離命中"


def test_effect_value_before_effect_word_and_duration_at_clause_end():
    r = fill_intro("並緩速目標", {},
                   [C("Debuff", InfluenceStatus="SpeedSlow", AddType="Rate", EffectValue=0.15,
                      EffectDurationTime=2.5)], RS())
    assert r.text == "並{15%:Debuff}緩速目標，持續{2.5秒:Debuff}"


def test_numbers_already_in_text_are_not_added_again():
    """已經寫了的數字不重複補；和 Data 一樣的純文字數字直接換成佔位符（Warrior_1「附帶1秒暈眩」）。"""
    raw = "造成110%傷害，並緩速{15%:Debuff}，持續2秒"
    r = fill_intro(raw, {}, [C("Damage", EffectValue=1.1),
                             C("Debuff", InfluenceStatus="SpeedSlow", AddType="Rate", EffectValue=0.15,
                               EffectDurationTime=2)], RS())
    assert r.text == "造成{110%:Damage}傷害，並緩速{15%:Debuff}，持續{2秒:Debuff}"
    assert r.inserted == [] and r.converted == ["110%", "2秒"]


def test_plain_number_different_from_data_is_left_for_reconcile():
    raw = "造成150%傷害，並緩速20%，持續2秒"
    r = fill_intro(raw, {}, [C("Damage", EffectValue=1.1),
                             C("Debuff", InfluenceStatus="SpeedSlow", AddType="Rate", EffectValue=0.15,
                               EffectDurationTime=2)], RS())
    assert r.text == "造成150%傷害，並緩速20%，持續{2秒:Debuff}" and r.converted == ["2秒"]


def test_convert_and_insert_together_keep_positions():
    raw = "對一個敵對目標造成{150%:Damage}傷害，並緩速2秒"
    r = fill_intro(raw, {}, [C("Damage", EffectValue=1.5),
                             C("Debuff", InfluenceStatus="SpeedSlow", AddType="Rate", EffectValue=0.3,
                               EffectDurationTime=2)], RS())
    assert r.text == "對一個敵對目標造成{150%:Damage}傷害，並{30%:Debuff}緩速{2秒:Debuff}"
    assert r.inserted == ["30%"] and r.converted == ["2秒"]


def test_inserts_around_existing_placeholders_use_raw_positions():
    raw = "造成{110%:Damage}傷害，並緩速目標"
    r = fill_intro(raw, {}, [C("Damage", EffectValue=1.1),
                             C("Debuff", InfluenceStatus="SpeedSlow", AddType="Rate", EffectValue=0.15)], RS())
    assert r.text == "造成{110%:Damage}傷害，並{15%:Debuff}緩速目標"


def test_zero_blank_and_unlisted_values_skipped():
    r = fill_intro("造成傷害，並緩速目標", {},
                   [C("Damage", EffectValue=0),
                    C("Debuff", InfluenceStatus="SpeedSlow", AddType="Value", EffectValue=12)], RS())
    assert r.text == "造成傷害，並緩速目標"           # Debuff 的 Value 沒有寫法規則 → 不補


def test_data_components_not_mentioned_are_reported():
    r = fill_intro("造成傷害", {}, [C("Damage", EffectValue=1.1),
                                    C("ContinuanceBuff", InfluenceStatus="DEF", AddType="Value", EffectValue=3)], RS())
    assert r.text == "造成{110%:Damage}傷害"
    assert r.not_mentioned == [("ContinuanceBuff", "DEF")]


def test_skill_wide_seconds_cover_every_component():
    rules, errs = rules_from_tables(WORDS + [W("{N}秒內", "秒內", "PassiveBuff>ContinuanceBuff")], COMBOS,
                                    FILLS + [F("ContinuanceBuff", "*", "EffectDurationTime", "秒", "句尾")])
    assert errs == [], errs
    r = fill_intro("180秒內，提升近距離物理攻擊以及最大生命值", {},
                   [C("ContinuanceBuff", InfluenceStatus="MeleeATK", EffectDurationTime=180),
                    C("ContinuanceBuff", InfluenceStatus="MaxHP", EffectDurationTime=180)], rules)
    assert "持續" not in r.text                         # 「180秒內」已經講了，不重複補


DEGREE = [W(w, "程度") for w in ("較高的", "較高", "大量", "些許的", "稍微")]


def RS_DEG():
    rules, errs = rules_from_tables(WORDS + DEGREE + [W("防禦力", "屬性", "DEF"), W("格擋", "屬性", "BlockRate"),
                                                      W("提昇", "動作")],
                                    COMBOS[:3] + [dict(COMBOS[3], Needs="提升|提昇;@屬性")], FILLS)
    assert errs == [], errs
    return rules


def test_number_replaces_degree_word_after_action():
    r = fill_intro("對一個敵對目標造成較高的近距離物理傷害", {}, [C("Damage", EffectValue=1.5)], RS_DEG())
    assert r.text == "對一個敵對目標造成{150%:Damage}近距離物理傷害"


def test_number_replaces_degree_word_before_action():
    r = fill_intro("稍微提升最大生命值", {},
                   [C("PassiveBuff", InfluenceStatus="MaxHP", AddType="Rate", EffectValue=0.25)], RS_DEG())
    assert r.text == "提升{25%:PassiveBuff}最大生命值"


def test_each_number_replaces_its_own_degree_word():
    r = fill_intro("提昇大量防禦力及些許的格擋", {},
                   [C("PassiveBuff", InfluenceStatus="DEF", AddType="Value", EffectValue=10),
                    C("PassiveBuff", InfluenceStatus="BlockRate", AddType="Value", EffectValue=15)], RS_DEG())
    assert r.text == "提昇{10點:PassiveBuff}防禦力及{15點:PassiveBuff#2}格擋"


def test_degree_word_kept_when_not_next_to_number_or_nothing_inserted():
    r = fill_intro("使用較高近距離物理傷害的砍擊", {}, [C("Damage", EffectValue=1.2)], RS_DEG())
    assert r.text == "使用較高近距離物理傷害的{120%:Damage}砍擊"
    r = fill_intro("造成較高的傷害", {}, [C("Damage", EffectValue=0)], RS_DEG())
    assert r.text == "造成較高的傷害"


def test_plan_and_apply_fill_for_whole_table():
    from test_intro_sync import env, text_of
    from test_intro_apply import skill, comp
    from hlo_skill_intro.intro_fill import plan_fill_all, apply_fill
    skills = [skill("A", [comp("A", "Damage", EffectValue=1.1)]),
              skill("B", [comp("B", "Damage", EffectValue=1.2),
                          comp("B", "ContinuanceBuff", InfluenceStatus="DEF", AddType="Value", EffectValue=3)]),
              skill("C", [comp("C", "Damage", EffectValue=1.3)])]
    texts = {"TM_A_Intro": "造成近距離物理傷害", "TM_B_Intro": "造成較高的傷害", "TM_C_Intro": "造成130%傷害"}
    mgr, tm = env(skills, texts)
    items, missing = plan_fill_all(mgr, "SkillData", RS_DEG())
    assert [(i.skill_id, i.before, i.after) for i in items] == [
        ("A", "造成近距離物理傷害", "造成{110%:Damage}近距離物理傷害"),
        ("B", "造成較高的傷害", "造成{120%:Damage}傷害"),
        ("C", "造成130%傷害", "造成{130%:Damage}傷害")]
    assert items[2].inserted == [] and items[2].converted == ["130%"]
    assert [(m.skill_id, m.component, m.status) for m in missing] == [("B", "ContinuanceBuff", "DEF")]
    items[1].checked = False
    assert apply_fill(mgr, "SkillData", items) == 2
    assert text_of(tm, "TM_A_Intro") == "造成{110%:Damage}近距離物理傷害"
    assert text_of(tm, "TM_B_Intro") == "造成較高的傷害"
    assert text_of(tm, "TM_C_Intro") == "造成{130%:Damage}傷害"


def test_negative_value_filled_as_absolute():
    rules, errs = rules_from_tables(WORDS + [W("降低", "動作"), W("攻擊速度", "屬性", "AS")],
                                    COMBOS + [{"ComboID": "減益", "Needs": "降低;@屬性", "Component": "PassiveBuff",
                                               "Status": "@屬性"}], FILLS)
    assert errs == [], errs
    r = fill_intro("降低攻擊速度", {}, [C("PassiveBuff", InfluenceStatus="AS", AddType="Value", EffectValue=-0.25)], rules)
    assert r.text == "降低{0.25點:PassiveBuff}攻擊速度"


def test_fill_rules_validation():
    _r, errs = rules_from_tables(WORDS, COMBOS, FILLS + [F("Damage", "*", "EffectValue", "倍", "名稱前"),
                                                         F("Damage", "*", "EffectValue", "%", "中間"),
                                                         F("", "*", "EffectValue", "%", "名稱前")])
    assert len(errs) == 3 and any("倍" in e for e in errs) and any("中間" in e for e in errs)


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
