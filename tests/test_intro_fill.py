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
    # 有數值的效果秒數緊接名稱 → 「，持續2秒」（使用者 12-16，Prophet_8 同款）
    assert r.text == "對一個敵對目標造成{150%:Damage}傷害，並{30%:Debuff}緩速，持續{2秒:Debuff}"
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



def RS_CHANCE():
    fills = FILLS + [dict(F("*", "*", "ConditionOR.Random", "%", "指定字前"), Anchor="機率"),
                     F("Damage", "*", "Bonus.CDRefund", "秒", "名稱前")]
    rules, errs = rules_from_tables(WORDS + [W("有{x}%機率", "條件", "Random_{x}", "_Scope=Effect"), W("並", "忽略")],
                                    COMBOS, fills)
    assert errs == [], errs
    return rules


def test_chance_in_condition_inserted_before_anchor_word():
    """Data 的 Random_0.3 補回「有機率」：插在「機率」前，寫成 {30%:Debuff.ConditionOR.Random}（Rogue_3、Swashbuckler_8）。"""
    from hlo_skill_intro.intro_rules import compose
    comps = [C("Damage", EffectValue=1.1),
             C("Debuff", InfluenceStatus="SpeedSlow", ConditionOR="Random_0.3")]
    r = fill_intro("造成傷害，並有機率附帶緩速", {}, comps, RS_CHANCE())
    assert r.text == "造成{110%:Damage}傷害，並有{30%:Debuff.ConditionOR.Random}機率附帶緩速", r.text
    again = compose(r.text, RS_CHANCE())
    assert again.components[1].get("ConditionOR") == ["Random_0.3"], again.components
    assert fill_intro(r.text, {}, comps, RS_CHANCE()).text == r.text          # 補過就不再補


def test_plain_chance_number_converted_to_placeholder():
    """說明已寫「有35%機率」、和 Data 一樣：包成佔位符，之後改 Data 會跟著變（Praetorian_12、Hunter_10）。"""
    comps = [C("Damage", EffectValue=1.1),
             C("Debuff", InfluenceStatus="SpeedSlow", ConditionOR=["Random_0.35"])]
    r = fill_intro("造成{110%:Damage}傷害，並有35%機率附帶緩速", {}, comps, RS_CHANCE())
    assert r.text == "造成{110%:Damage}傷害，並有{35%:Debuff.ConditionOR.Random}機率附帶緩速", r.text
    assert r.converted == ["35%"]


def test_misplaced_placeholder_moves_to_its_own_name():
    """佔位符指第 2 個、卻寫在第 1 個名稱前：搬到自己名稱前，第 1 個的數字補在原位（Chaser_15）。"""
    comps = [C("PassiveBuff", InfluenceStatus="MeleeATK", AddType="Rate", EffectValue=0.1),
             C("PassiveBuff", InfluenceStatus="MaxHP", AddType="Value", EffectValue=8)]
    rules, errs = rules_from_tables(WORDS + [W("{N}點", "點數")], COMBOS, FILLS)
    assert errs == [], errs
    r = fill_intro("提升{8點:PassiveBuff#2}近距離物理攻擊、最大生命值", {}, comps, rules)
    assert r.text == "提升{10%:PassiveBuff}近距離物理攻擊、{8點:PassiveBuff#2}最大生命值", r.text


def test_same_value_written_twice_both_follow_data():
    """同一個資料值說明寫了兩次（Prophet_16「接下來3秒內…3秒後」）：兩個都包成佔位符。"""
    rules, errs = rules_from_tables(WORDS + [W("接下來{N}秒內不能跑", "忽略", "", "_Echo=1")], COMBOS, FILLS)
    assert errs == [], errs
    comps = [C("Debuff", InfluenceStatus="SpeedSlow", EffectDurationTime=3)]
    r = fill_intro("接下來3秒內不能跑，並緩速3秒", {}, comps, rules)
    assert r.text == "接下來{3秒:Debuff}內不能跑，並緩速{3秒:Debuff}", r.text
    r = fill_intro("接下來5秒內不能跑，並緩速3秒", {}, comps, rules)      # 值不一樣：不是重複，不動
    assert r.text == "接下來5秒內不能跑，並緩速{3秒:Debuff}", r.text

def RS_SENTENCE():
    rows = [{"Component": "Damage", "Sentence": "此傷害無視{Bonus.IgnoreDEF:%}防禦、{Bonus.IgnoreBlock:%}格檔"}]
    rules, errs = rules_from_tables(WORDS, COMBOS, FILLS, sentence_rows=rows)
    assert errs == [], errs
    return rules


def test_missing_sentence_appended_from_template():
    """Data 有、說明整句都沒寫（Marksman_18 無視30%防禦、格檔）：照補句範本加在說明最後。"""
    from hlo_skill_intro.intro_rules import compose
    comps = [C("Damage", EffectValue=2.0, Bonus="IgnoreDEF_0.3,IgnoreBlock_0.3")]
    r = fill_intro("造成傷害", {}, comps, RS_SENTENCE())
    assert r.text == ("造成{200%:Damage}傷害。此傷害無視{30%:Damage.Bonus.IgnoreDEF}防禦、"
                      "{30%:Damage.Bonus.IgnoreBlock}格檔。"), r.text
    again = compose(r.text, RS_SENTENCE())
    assert [x["SkillComponentID"] for x in again.components] == ["Damage"], again.components
    assert again.components[0]["Bonus"] == "IgnoreDEF_0.3,IgnoreBlock_0.3", again.components
    assert fill_intro(r.text, {}, comps, RS_SENTENCE()).text == r.text          # 補過就不再補
    assert fill_intro("造成傷害", {}, [C("Damage", EffectValue=2.0)], RS_SENTENCE()).text == "造成{200%:Damage}傷害"


def test_sentence_templates_same_field_only_newest_appended():
    """同一個組件、同一個數字有新舊兩種寫法（格檔→格擋，舊的留著認舊說明）：只補最後一條（新的），不補兩句。"""
    rows = [{"Component": "Damage", "Sentence": "此傷害無視{Bonus.IgnoreDEF:%}防禦、{Bonus.IgnoreBlock:%}格檔"},
            {"Component": "Damage", "Sentence": "此傷害無視{Bonus.IgnoreDEF:%}防禦、{Bonus.IgnoreBlock:%}格擋"}]
    rules, errs = rules_from_tables(WORDS, COMBOS, FILLS, sentence_rows=rows)
    assert errs == [], errs
    r = fill_intro("造成傷害", {}, [C("Damage", EffectValue=2.0, Bonus="IgnoreDEF_0.3,IgnoreBlock_0.3")], rules)
    assert r.text.count("此傷害無視") == 1 and r.text.endswith("格擋。"), r.text


def test_sentence_template_needs_number_slot():
    _rules, errs = rules_from_tables(WORDS, COMBOS, FILLS, sentence_rows=[{"Component": "Damage", "Sentence": "無視防禦"}])
    assert errs and "{欄位:單位}" in errs[0], errs


def test_number_from_other_table_wrapped_or_inserted():
    """陷阱安裝秒數記在 GameSetting：數值寫法 Field 寫「設定.TrapInstallTime」，說明的 1.5秒 包成佔位符。"""
    fills = FILLS + [dict(F("PlaceTrap", "*", "設定.TrapInstallTime", "秒", "指定字前"), Anchor="後安裝完畢")]
    rules, errs = rules_from_tables(WORDS + [W("安裝一個陷阱", "效果", "PlaceTrap")], COMBOS, fills)
    assert errs == [], errs
    ext = lambda prefix, key: 1.5 if (prefix, key) == ("設定", "TrapInstallTime") else None
    comps = [C("PlaceTrap")]
    r = fill_intro("安裝一個陷阱，1.5秒後安裝完畢", {}, comps, rules, ext)
    assert r.text == "安裝一個陷阱，{1.5秒:設定.TrapInstallTime}後安裝完畢", r.text
    assert fill_intro(r.text, {}, comps, rules, ext).text == r.text
    r = fill_intro("安裝一個陷阱，後安裝完畢", {}, comps, rules, ext)
    assert r.text == "安裝一個陷阱，{1.5秒:設定.TrapInstallTime}後安裝完畢", r.text
    assert fill_intro("安裝一個陷阱，1.5秒後安裝完畢", {}, comps, rules).text == "安裝一個陷阱，1.5秒後安裝完畢"


def test_external_lookup_reads_json_next_to_skilldata():
    """外部數值表：「設定」→ SkillData 同資料夾的 GameSetting.json（GameSettingID → GameSettingValue）。"""
    import json, tempfile, types
    from hlo_skill_intro.intro_sync import external_lookup
    d = tempfile.mkdtemp()
    with open(os.path.join(d, "GameSetting.json"), "w", encoding="utf-8") as f:
        json.dump([{"GameSettingID": "TrapInstallTime", "GameSettingValue": "1.5"}], f)
    rules, errs = rules_from_tables(WORDS, COMBOS, FILLS, external_rows=[
        {"Prefix": "設定", "File": "GameSetting.json", "KeyCol": "GameSettingID", "ValueCol": "GameSettingValue"}])
    assert errs == [], errs
    look = external_lookup(types.SimpleNamespace(json_path=os.path.join(d, "SkillData.json")), rules)
    assert look("設定", "TrapInstallTime") == "1.5"
    assert look("設定", "Nope") is None and look("別的", "TrapInstallTime") is None
    _r, errs = rules_from_tables(WORDS, COMBOS, FILLS, external_rows=[{"Prefix": "Setting", "File": "a.json",
                                                                       "KeyCol": "k", "ValueCol": "v"}])
    assert errs and "Prefix" in errs[0], errs


def RS_PLACE():
    rules, errs = rules_from_tables(
        WORDS + DEGREE + [W("被視為死亡生物", "效果", "Debuff:Lichform", "_Slot=-"), W("目標", "名詞"),
                          W("暈眩", "效果", "CrowdControl:Stun")],
        COMBOS, FILLS + [F("CrowdControl", "*", "EffectDurationTime", "秒", "句尾")])
    assert errs == [], errs
    return rules


def test_slot_dash_word_gets_no_number_but_keeps_duration():
    """詞的 _Slot=-：數字放哪都不通順（Priest_11「目標被視為死亡生物」），不補數字、留給人寫；句尾秒數照補。"""
    r = fill_intro("目標被視為死亡生物", {},
                   [C("Debuff", InfluenceStatus="Lichform", AddType="Rate", EffectValue=0.25, EffectDurationTime=10)],
                   RS_PLACE())
    assert r.text == "目標被視為死亡生物，持續{10秒:Debuff}", r.text
    assert r.inserted == ["10秒"], r.inserted


def test_number_inside_slotted_word_still_parses_back():
    """_Slot 插在詞中間（Paladin_16「降低{75%}接下來…」）：補完再拆回，詞照樣認得、不會再補一次。"""
    from hlo_skill_intro.intro_rules import compose
    rules, errs = rules_from_tables(
        WORDS + [W("降低接下來受到的控制時間", "效果", "PassiveBuff:ReduceCCTime", "_Slot=降低")], COMBOS,
        FILLS + [F("PassiveBuff", "*", "EffectValue", "%", "名稱前")])
    assert errs == [], errs
    comps = [C("PassiveBuff", InfluenceStatus="ReduceCCTime", AddType="Rate", EffectValue=0.75)]
    r = fill_intro("降低接下來受到的控制時間", {}, comps, rules)
    assert r.text == "降低{75%:PassiveBuff}接下來受到的控制時間", r.text
    again = compose(r.text, rules)
    assert [x.get("InfluenceStatus") for x in again.components] == ["ReduceCCTime"], again.components
    assert again.components[0].get("EffectValue") == 0.75, again.components      # 夾在詞裡的數字照佔位符給
    assert fill_intro(r.text, {}, comps, rules).text == r.text


def test_damage_number_replaces_degree_word_later_in_clause():
    """傷害的名稱前不通順、同一句後面有「較高／小量＋傷害」（Rogue_2、Marksman_15）：數字換掉那個程度詞。"""
    r = fill_intro("從背後使用砍擊的話會有較高傷害", {}, [C("Damage", EffectValue=0.35)], RS_PLACE())
    assert r.text == "從背後使用砍擊的話會有{35%:Damage}傷害", r.text


def test_duration_already_written_in_sentence_not_repeated():
    """同一句已經寫了一樣的秒數（Swashbuckler_17 三個效果都 10 秒）：不再每個效果各補一次「持續N秒」。"""
    r = fill_intro("並緩速目標，暈眩目標，持續3秒", {},
                   [C("Debuff", InfluenceStatus="SpeedSlow", AddType="Rate", EffectValue=0.15, EffectDurationTime=3),
                    C("CrowdControl", InfluenceStatus="Stun", EffectDurationTime=3)], RS_PLACE())
    assert r.text.count("持續") == 1, r.text
    assert "{15%:Debuff}緩速" in r.text, r.text


def RS_PCT():
    """格擋率：一個數字就是 1%（15＝15%，遊戲用 Random.value*100 < BlockRate 判定；使用者 2026-12-15）。"""
    rows = FILLS + [dict(F("PassiveBuff", "Value", "EffectValue", "百分點", "名稱前"), Status="BlockRate")]
    rules, errs = rules_from_tables(WORDS + [W("格擋", "屬性", "BlockRate")], COMBOS, rows)
    assert errs == [], errs
    return rules


def test_percent_point_status_filled_as_number_then_percent_sign():
    """百分點：佔位符只放數字、% 寫在括號外（遊戲照原值顯示 15，後面接 %），拆回仍是 Value 15。"""
    from hlo_skill_intro.intro_rules import compose
    from hlo_skill_intro.intro_placeholders import sync_text
    comps = [C("PassiveBuff", InfluenceStatus="BlockRate", AddType="Value", EffectValue=15)]
    r = fill_intro("提升格擋", {}, comps, RS_PCT())
    assert r.text == "提升{15:PassiveBuff.EffectValue}%格擋", r.text
    assert r.inserted == ["15%"], r.inserted
    back = compose(r.text, RS_PCT()).components[0]
    assert back.get("EffectValue") == 15 and back.get("AddType") == "Value", back
    assert fill_intro(r.text, {}, comps, RS_PCT()).text == r.text
    assert sync_text(r.text, {}, comps).text == r.text
    r = fill_intro("提升格擋", {}, [C("PassiveBuff", InfluenceStatus="MeleeHit", AddType="Value", EffectValue=8)], RS_PCT())
    assert "{15" not in r.text                                    # 別的狀態不受影響


def test_percent_point_plain_text_parsed_and_converted():
    """說明直接寫「提升15%格擋」：拆成 Value 15（不是 Rate 0.15），換成連動時 % 留在括號外。"""
    from hlo_skill_intro.intro_rules import compose
    back = compose("提升15%格擋", RS_PCT()).components[0]
    assert back.get("EffectValue") == 15 and back.get("AddType") == "Value", back
    comps = [C("PassiveBuff", InfluenceStatus="BlockRate", AddType="Value", EffectValue=15)]
    r = fill_intro("提升15%格擋", {}, comps, RS_PCT())
    assert r.text == "提升{15:PassiveBuff.EffectValue}%格擋", r.text


def test_distance_unit_after_knockback():
    """擊退寫成「擊退x距離」（使用者 2026-12-15）。"""
    from hlo_skill_intro.intro_placeholders import display_value
    rules, errs = rules_from_tables(WORDS + [W("擊退", "效果", "CrowdControl:Knockback")], COMBOS,
                                    FILLS + [F("CrowdControl", "*", "EffectValue", "距離", "名稱後")])
    assert errs == [], errs
    r = fill_intro("並擊退目標", {}, [C("CrowdControl", InfluenceStatus="Knockback", EffectValue=5.4)], rules)
    assert r.text.startswith("並擊退{5.4距離:CrowdControl"), r.text
    kb = dict(F("CrowdControl", "*", "EffectValue", "距離", "名稱後"), Anchor="目標")
    rules2, errs = rules_from_tables(WORDS + [W("擊退", "效果", "CrowdControl:Knockback")], COMBOS, FILLS + [kb])
    assert errs == [], errs
    r2 = fill_intro("並擊退目標", {}, [C("CrowdControl", InfluenceStatus="Knockback", EffectValue=5.4)], rules2)
    assert r2.text == "並擊退目標{5.4距離:CrowdControl.EffectValue}", r2.text   # 名稱後緊接 Anchor 就放 Anchor 後面
    r2 = fill_intro("並擊退", {}, [C("CrowdControl", InfluenceStatus="Knockback", EffectValue=5.4)], rules2)
    assert r2.text == "並擊退{5.4距離:CrowdControl.EffectValue}", r2.text
    assert r.inserted == ["5.4距離"] and display_value("5.4距離") == 5.4
    from hlo_skill_intro.intro_rules import compose
    assert compose(r.text, rules).components[0].get("EffectValue") == 5.4     # 拆回時讀得到距離
    deg = WORDS + DEGREE + [W("擊退", "效果", "CrowdControl:Knockback"), W("一小段距離", "程度")]
    rules, errs = rules_from_tables(deg, COMBOS, FILLS + [F("CrowdControl", "*", "EffectValue", "距離", "名稱後")])
    assert errs == [], errs
    r = fill_intro("並擊退一小段距離", {}, [C("CrowdControl", InfluenceStatus="Knockback", EffectValue=2.7)], rules)
    assert r.text == "並擊退{2.7距離:CrowdControl.EffectValue}", r.text     # 數字換掉緊接在後面的程度詞（Mage_4）



def test_repeat_count_becomes_component_count_placeholder():
    """「最多3次」：次數＝這招 Damage＋MultipleDamage 的數量 → 寫成 {3次:組件數.Damage+MultipleDamage}（2026-12-17）。"""
    words = WORDS + [W("最多{N}次", "多段")]
    rs, errs = rules_from_tables(words, COMBOS, FILLS)
    assert not errs, errs
    comps = [{"SkillComponentID": "Damage", "EffectValue": 1.25}] + \
            [{"SkillComponentID": "MultipleDamage", "EffectValue": 1.25} for _ in range(2)]
    r = fill_intro("造成125%傷害，最多3次", {}, comps, rs)
    assert "最多{3次:組件數.Damage+MultipleDamage}" in r.text, r.text
    r = fill_intro("造成125%傷害，最多5次", {}, comps, rs)      # 說明和資料不一樣：不包（留給健檢）
    assert "組件數" not in r.text, r.text


def test_area_buff_follows_data_when_data_has_its_own_duration():
    """「在痕跡上提升攻擊」沒寫秒數：說明看起來是只在區域上有效（Utility），但資料是有秒數的增益 → 照資料補數字與秒數。"""
    words = WORDS + [W("留下痕跡", "效果", "PersistentZone", "_Area=痕跡"), W("在{區域}上", "區域內", "Utility"),
                     W("持續{N}秒", "秒")]
    fills = FILLS + [F("PassiveBuff", "*", "EffectDurationTime", "秒", "句尾"),
                     F("PersistentZone", "*", "EffectDurationTime", "秒", "句尾"),
                     F("Utility", "Value", "EffectValue", "點", "名稱前")]
    rules, errs = rules_from_tables(words, COMBOS, fills)
    assert errs == [], errs
    buff = [C("PersistentZone", EffectDurationTime=3),
            C("PassiveBuff", InfluenceStatus="MeleeATK", AddType="Value", EffectValue=5, EffectDurationTime=2)]
    r = fill_intro("留下痕跡，持續3秒，在痕跡上提升近距離物理攻擊", {}, buff, rules)
    assert r.text == "留下痕跡，持續{3秒:PersistentZone}，在痕跡上提升{5點:PassiveBuff}近距離物理攻擊，持續{2秒:PassiveBuff}", r.text
    zone = [C("PersistentZone", EffectDurationTime=3), C("Utility", InfluenceStatus="MeleeATK", AddType="Value", EffectValue=5)]
    r = fill_intro("留下痕跡，持續3秒，在痕跡上提升近距離物理攻擊", {}, zone, rules)
    assert r.text == "留下痕跡，持續{3秒:PersistentZone}，在痕跡上提升{5點:Utility}近距離物理攻擊", r.text



def test_chant_seconds_do_not_count_as_effect_duration():
    """「吟唱{2秒:技能.ChantTime}」是吟唱時間，不是效果的持續時間：同一句的禁錮 2 秒還是要補。"""
    from hlo_skill_intro.intro_fill import _said_in_sentence
    text = "吟唱{2秒:技能.ChantTime}，造成傷害，禁錮"
    assert not _said_in_sentence(text, len(text), "2秒")
    text2 = "造成傷害，持續{2秒:Debuff}，禁錮"
    assert _said_in_sentence(text2, len(text2), "2秒")


def test_plain_chant_seconds_do_not_block_effect_duration():
    """說明裡的「吟唱2秒」（技能欄位，還沒包成佔位符）不算效果秒數：同一句的緩速 2 秒還是要補。"""
    rules, errs = rules_from_tables(WORDS + [W("吟唱{N}秒", "技能欄位", "ChantTime")], COMBOS, FILLS)
    assert errs == [], errs
    out = fill_intro("吟唱2秒，造成傷害，緩速", {"ChantTime": 2},
                     [C("Damage", EffectValue=1.2), C("Debuff", InfluenceStatus="SpeedSlow", AddType="Rate",
                                                       EffectValue=0.2, EffectDurationTime=2)], rules).text
    assert "持續{2秒:Debuff}" in out, out


def test_block_chance_number_gets_placeholder():
    """「當格擋時，有35%機率…」合成觸發條件 Block_0.35：35% 要包成 EventTrigger.ConditionOR.Block 的佔位符。"""
    rules, errs = rules_from_tables(WORDS + [W("當格擋時", "效果", "EventTrigger", "ConditionOR+=OnBlock"),
                                             W("{x}%機率", "條件", "Random_{x}", "_Scope=Effect")], COMBOS, FILLS)
    assert errs == [], errs
    out = fill_intro("當格擋時，有35%機率造成傷害", {},
                     [C("EventTrigger", ConditionOR="Block_0.35"), C("Damage", EffectValue=1)], rules).text
    assert "{35%:EventTrigger.ConditionOR.Block}" in out, out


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
