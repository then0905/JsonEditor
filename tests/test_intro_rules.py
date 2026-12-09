"""HLO 擴充：技能說明「拆詞＋組合」引擎（無 Qt）。

用法：  .venv/Scripts/python.exe tests/test_intro_rules.py
"""
import json
import os
import sys
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "plugins"))  # 擴充資料夾

from hlo_skill_intro.intro_rules import (  # noqa: E402
    parse_number, rules_from_tables, load_rules, compose, tokenize, WORDS_TABLE, COMBOS_TABLE)


def W(word, kind, value="", extra=""):
    return {"Word": word, "Kind": kind, "Value": value, "Extra": extra, "Note": ""}


def K(cid, needs, comp, status="", once=False):
    return {"ComboID": cid, "Needs": needs, "Component": comp, "Status": status,
            "OncePerClause": once, "Note": ""}


WORDS = [
    W("一名敵對目標", "目標", "1"), W("一名友軍", "目標", "1"), W("最多{N}名", "目標"),
    W("{N}秒", "秒"), W("持續{N}秒", "秒"), W("{N}秒內", "秒內", "PassiveBuff>ContinuanceBuff"),
    W("{x}%", "百分比"), W("{N}次", "多段"),
    W("提升", "動作"), W("造成", "動作"), W("附帶", "動作"), W("回復", "動作"),
    W("傷害", "名詞"), W("生命值", "名詞"), W("砍擊", "名詞"),
    W("火屬性", "元素", "FireDamage"),
    W("攻擊速度", "屬性", "AS"), W("暴擊率", "屬性", "Crt"), W("移動速度", "屬性", "Speed"),
    W("暈眩", "效果", "CrowdControl:Stun"), W("緩速", "效果", "Debuff:SpeedSlow"),
    W("仇恨值", "效果", "Utility:Threat", "TargetCount=-4"),
    W("最大生命值的生命量", "效果", "Health:Target_MaxHP"),
    W("戰鬥狀態中", "效果", "EventTrigger", "ConditionOR+=InCombatStatus_True"),
    W("劍類武器", "條件", "EquipWeapon_OneHandedSword,EquipWeapon_TwoHandedSword"),
    W("{x}%機率", "條件", "Random_{x}"),
    W("升級", "更換", "Damage>UpgradeSkill"),
    W("吟唱{N}秒", "技能欄位", "ChantTime"),
    W("命中目標", "忽略"),
    W("攻擊力", "要改寫"),
]
COMBOS = [
    K("屬性傷害", "造成|附帶;@元素;傷害", "ElementDamage", "@元素", True),
    K("傷害", "造成;傷害", "Damage", "", True),
    K("招式傷害", "砍擊", "Damage", "", True),
    K("治療", "回復;生命值", "Health", "", True),
    K("增益", "提升;@屬性", "PassiveBuff", "@屬性"),
]


def RS():
    rules, errs = rules_from_tables(WORDS, COMBOS)
    assert errs == [], errs
    return rules


def kinds(c):
    return [(x["SkillComponentID"], x.get("InfluenceStatus", "")) for x in c.components]


def test_parse_number():
    assert parse_number("3") == 3 and parse_number("2.5") == 2.5
    assert parse_number("三") == 3 and parse_number("兩") == 2 and parse_number("十") == 10
    assert parse_number("十五") == 15 and parse_number("二十五") == 25
    assert parse_number("abc") is None and parse_number("十十") is None


def test_tokenize_longest_word_first_story_skipped():
    toks = tokenize("使用長杖敲擊，回復最大生命值的生命量", RS())
    assert [(t.word.word, t.word.kind) for t in toks] == [("回復", "動作"), ("最大生命值的生命量", "效果")]
    assert toks[0].start == 7 and toks[1].start == 9


def test_element_damage_counts_once_and_sets_target():
    c = compose("使用火球對一名敵對目標造成火屬性傷害", RS())
    assert kinds(c) == [("ElementDamage", "FireDamage")]
    assert c.components[0]["TargetCount"] == 1
    assert c.origins == ["屬性傷害"]


def test_buff_combo_repeats_for_each_stat():
    c = compose("提升攻擊速度、暴擊率", RS())
    assert kinds(c) == [("PassiveBuff", "AS"), ("PassiveBuff", "Crt")]


def test_clause_without_action_reuses_previous_action():
    c = compose("提升移動速度，攻擊速度，暴擊率", RS())
    assert kinds(c) == [("PassiveBuff", "Speed"), ("PassiveBuff", "AS"), ("PassiveBuff", "Crt")]


def test_within_seconds_turns_buffs_timed():
    c = compose("180秒內，提升移動速度", RS())
    assert kinds(c) == [("ContinuanceBuff", "Speed")]
    assert c.components[0]["EffectDurationTime"] == 180


def test_seconds_in_own_clause_go_to_last_effect():
    c = compose("造成傷害，並緩速15%，持續2.5秒", RS())
    assert kinds(c) == [("Damage", ""), ("Debuff", "SpeedSlow")]
    assert c.components[1]["EffectValue"] == 0.15 and c.components[1]["EffectDurationTime"] == 2.5
    assert "EffectDurationTime" not in c.components[0]


def test_seconds_go_to_nearest_effect_in_clause():
    c = compose("造成傷害並附帶1秒暈眩", RS())
    assert kinds(c) == [("Damage", ""), ("CrowdControl", "Stun")]
    assert c.components[1]["EffectDurationTime"] == 1 and "EffectDurationTime" not in c.components[0]


def test_effect_extra_target_not_overwritten_by_skill_target():
    c = compose("回復一名友軍的生命值，提升怪物的仇恨值", RS())
    assert kinds(c) == [("Health", ""), ("Utility", "Threat")]
    assert c.components[0]["TargetCount"] == 1 and c.components[1]["TargetCount"] == -4


def test_target_number_from_word():
    c = compose("對最多五名造成傷害", RS())
    assert c.components[0]["TargetCount"] == 5


def test_extra_list_add():
    c = compose("戰鬥狀態中", RS())
    assert kinds(c) == [("EventTrigger", "")]
    assert c.components[0]["ConditionOR"] == ["InCombatStatus_True"]


def test_condition_goes_to_first_component_with_number():
    c = compose("裝備劍類武器時，15%機率造成傷害，並附帶1秒暈眩", RS())
    assert c.components[0]["ConditionOR"] == [
        "EquipWeapon_OneHandedSword", "EquipWeapon_TwoHandedSword", "Random_0.15"]
    assert "ConditionOR" not in c.components[1]
    assert "EffectValue" not in c.components[0]          # 15% 被條件吃掉，不當效果值


def test_multi_hit_adds_multiple_damage():
    c = compose("造成3次傷害", RS())
    assert kinds(c) == [("Damage", ""), ("MultipleDamage", ""), ("MultipleDamage", "")]


def test_upgrade_clause_makes_nothing_and_replaces():
    c = compose("升級砍擊，造成傷害", RS())
    assert kinds(c) == [("UpgradeSkill", "")]


def test_skill_field_word():
    c = compose("吟唱2秒，造成傷害", RS())
    assert c.skill_fields == {"ChantTime": 2} and kinds(c) == [("Damage", "")]
    assert "EffectDurationTime" not in c.components[0]


def test_unmatched_story_clause_and_absolute_spans():
    text = "使用長杖往目標用力敲擊，造成傷害"
    c = compose(text, RS())
    assert c.unmatched == [] and [n[2] for n in c.narrative] == ["使用長杖往目標用力敲擊"]   # 敘述句另列
    assert kinds(c) == [("Damage", "")]
    words = [text[s:e] for s, e, _tip in c.hits]
    assert words == ["造成", "傷害"]


def test_needs_rewrite_word_reported_not_whole_clause():
    text = "提升攻擊力，造成傷害"
    c = compose(text, RS())
    assert [u[2] for u in c.unmatched] == ["攻擊力"] and kinds(c) == [("Damage", "")]


def test_ignore_word_counts_as_recognised():
    c = compose("命中目標", RS())
    assert c.unmatched == [] and c.components == []


def test_clause_breakdown_for_display():
    c = compose("造成傷害，持續2秒", RS())
    assert [cl.text for cl in c.clauses] == ["造成傷害", "持續2秒"]
    assert c.clauses[0].words == [("造成", "動作"), ("傷害", "名詞")]
    assert c.clauses[0].made == ["Damage"] and c.clauses[1].made == []


def nums(c):
    return [(n.display, n.comp, n.field) for n in c.numbers]


def test_numbers_record_where_each_value_went():
    c = compose("對最多五名造成傷害，並緩速15%，持續2.5秒", RS())
    assert nums(c) == [("五名", 0, "TargetCount"), ("15%", 1, "EffectValue"),
                       ("2.5秒", 1, "EffectDurationTime")]
    text = "對最多五名造成傷害，並緩速15%，持續2.5秒"
    assert [text[n.start:n.end] for n in c.numbers] == ["五名", "15%", "2.5秒"]


def test_numbers_skill_field_and_within_seconds():
    c = compose("吟唱2秒，造成傷害", RS())
    assert nums(c) == [("2秒", None, "ChantTime")]
    c = compose("180秒內，提升移動速度", RS())
    assert nums(c) == [("180秒", 0, "EffectDurationTime")]


def test_numbers_skip_condition_and_overwritten():
    c = compose("15%機率造成傷害", RS())
    assert nums(c) == []
    c = compose("造成傷害，持續2秒，持續3秒", RS())
    assert nums(c) == [("3秒", 0, "EffectDurationTime")]


def test_compose_reads_through_placeholders():
    c = compose("造成傷害，並緩速{15%:Debuff}，持續{2.5秒:Debuff}", RS())
    assert c.text == "造成傷害，並緩速15%，持續2.5秒"
    assert c.components[1]["EffectValue"] == 0.15 and c.components[1]["EffectDurationTime"] == 2.5
    assert [c.text[s:e] for s, e, _t in c.hits][-2:] == ["15%", "持續2.5秒"]


def RS_FALLBACK():
    combos = [dict(c) for c in COMBOS]
    for c in combos:
        if c["ComboID"] == "招式傷害":
            c["OnlyIfNone"] = "TRUE"            # JsonEditor 存回來可能是字串
    rules, errs = rules_from_tables(WORDS, combos)
    assert errs == [], errs
    return rules


def test_only_if_none_combo_skipped_when_skill_already_has_component():
    c = compose("對一名敵對目標使用砍擊，造成110%傷害", RS_FALLBACK())
    assert kinds(c) == [("Damage", "")] and c.components[0]["EffectValue"] == 1.1
    assert [(n.display, n.comp, n.field) for n in c.numbers] == [("110%", 0, "EffectValue")]
    assert c.origins == ["傷害"]


def test_only_if_none_combo_used_when_nothing_else():
    c = compose("對一名敵對目標使用砍擊", RS_FALLBACK())
    assert kinds(c) == [("Damage", "")] and c.origins == ["招式傷害"]


def test_only_if_none_checks_before_upgrade_replacement():
    c = compose("升級砍擊，造成傷害", RS_FALLBACK())
    assert kinds(c) == [("UpgradeSkill", "")]           # 不會因為 Damage 被換掉而又補一個


def test_without_flag_both_combos_still_count():
    assert kinds(compose("使用砍擊，造成傷害", RS())) == [("Damage", ""), ("Damage", "")]


# ── 巡檢（2026-12-09）找出的「不夠聰明」 ─────────────────────────────────
SMART_WORDS = [w for w in WORDS if w["Word"] != "{x}%機率"] + [
    W("一名敵方目標", "目標", "1"), W("最多{N}名敵方目標", "目標"), W("自己的", "目標", "0"),
    W("降低", "動作"), W("減少", "動作"), W("增加", "動作"), W("所受", "動作"), W("受到", "動作"),
    W("其", "對敵"), W("對方", "對敵"),
    W("防禦力", "屬性", "DEF", "Debuff=ArmorBreak"), W("迴避值", "屬性", "Avoid"),
    W("出血", "效果", "Debuff:Bleeding"), W("中毒", "效果", "Debuff:Poisoned"), W("灼傷", "效果", "Debuff:Scorched"),
    W("任何物理攻擊", "效果", "EventTrigger"), W("位移到", "效果", "Teleportation", "TargetCount=0"),
    W("直接迴避", "效果", "PassiveBuff:AbsoluteAvoid", "_ChanceTo=EffectValue"),
    W("處於", "參照", "前"), W("的敵人", "參照", "後"),
    W("疊加{N}次", "忽略"), W("每次傷害增加{x}%", "忽略"),
    W("{x}%機率", "條件", "Random_{x}", "_Scope=Effect"),
    W("裝備皮甲時", "待補", "裝備條件代碼還沒有"),
]
SMART_COMBOS = [K("對敵降低", "降低|減少;@對敵;@屬性", "Debuff", "@屬性.Debuff"),
                K("減傷", "降低|減少;受到|所受;傷害", "PassiveBuff", "ReduceDmg", True)] + COMBOS + [
                K("減益", "降低|減少;@屬性", "PassiveBuff", "@屬性")]
SKILL_RULES = [{"Field": "Characteristic", "Value": "true", "Replace": "PassiveBuff>ContinuanceBuff"}]


def RS_SMART():
    rules, errs = rules_from_tables(SMART_WORDS, SMART_COMBOS, [], SKILL_RULES)
    assert errs == [], errs
    return rules


def test_narrative_clause_not_counted_as_unmatched():
    c = compose("揮出武器，對一名敵方目標造成傷害", RS_SMART())
    assert c.unmatched == [] and [n[2] for n in c.narrative] == ["揮出武器"]


def test_pending_word_reported_as_unmatched():
    c = compose("裝備皮甲時，提升迴避值", RS_SMART())
    assert [u[2] for u in c.unmatched] == ["裝備皮甲時"] and c.narrative == []


def test_active_skill_buff_becomes_continuance():
    assert kinds(compose("提升迴避值", RS_SMART(), {"Characteristic": True})) == [("ContinuanceBuff", "Avoid")]
    assert kinds(compose("提升迴避值", RS_SMART(), {"Characteristic": False})) == [("PassiveBuff", "Avoid")]
    assert kinds(compose("提升迴避值", RS_SMART())) == [("PassiveBuff", "Avoid")]


def test_lowering_enemy_stat_is_debuff_with_mapped_status():
    c = compose("造成傷害，並降低其防禦力15%", RS_SMART())
    assert kinds(c) == [("Damage", ""), ("Debuff", "ArmorBreak")] and c.components[1]["EffectValue"] == 0.15
    assert kinds(compose("降低防禦力", RS_SMART())) == [("PassiveBuff", "DEF")]      # 沒說對誰：照舊


def test_vague_word_used_by_combo_not_reported():
    words = SMART_WORDS + [W("攻擊力", "要改寫")]
    combos = [K("對敵降低攻擊力", "降低;@對敵;攻擊力", "Debuff", "Weakened")] + SMART_COMBOS
    rules, errs = rules_from_tables(words, combos)
    assert errs == []
    c = compose("降低其攻擊力30%", rules)
    assert kinds(c) == [("Debuff", "Weakened")] and c.unmatched == []
    assert [u[2] for u in compose("提升攻擊力", rules).unmatched] == ["攻擊力"]


def test_reduce_damage_taken_is_not_damage():
    assert kinds(compose("降低自己所受的傷害", RS_SMART())) == [("PassiveBuff", "ReduceDmg")]
    assert kinds(compose("降低受到的30%傷害", RS_SMART())) == [("PassiveBuff", "ReduceDmg")]


def test_status_mentioned_as_condition_is_skipped_and_deduped():
    c = compose("任何物理攻擊有30%機率造成出血，對出血的敵人提升暴擊率", RS_SMART())
    assert [k for k in kinds(c) if k[0] == "Debuff"] == [("Debuff", "Bleeding")]
    c = compose("造成傷害，若目標處於出血狀態，造成中毒", RS_SMART())
    assert kinds(c) == [("Damage", ""), ("Debuff", "Poisoned")]
    c = compose("造成中毒，中毒狀態可疊加5次", RS_SMART())
    assert kinds(c) == [("Debuff", "Poisoned")]                    # 疊加5次不是多段、第二個中毒不重複


def test_percent_increment_is_not_multiplier():
    c = compose("造成3次傷害，每次傷害增加15%", RS_SMART())
    assert all("EffectValue" not in x for x in c.components)


def test_numbers_do_not_jump_to_previous_clause_when_clause_has_content():
    c = compose("造成傷害，並降低攻擊力30%，持續2秒", RS_SMART())
    assert kinds(c) == [("Damage", "")]
    assert "EffectValue" not in c.components[0] and "EffectDurationTime" not in c.components[0]
    c = compose("並緩速15%，持續2.5秒", RS_SMART())                 # 整句只剩秒數：照舊給上一句
    assert c.components[0]["EffectDurationTime"] == 2.5


def test_within_seconds_inside_clause_only_affects_that_clause():
    c = compose("造成3次傷害，並在3秒內提升自己的迴避值", RS_SMART())
    assert kinds(c) == [("Damage", ""), ("MultipleDamage", ""), ("MultipleDamage", ""), ("ContinuanceBuff", "Avoid")]
    assert [x.get("EffectDurationTime") for x in c.components] == [None, None, None, 3]
    c = compose("180秒內，提升迴避值", RS_SMART())                   # 句首獨立：整招
    assert kinds(c) == [("ContinuanceBuff", "Avoid")] and c.components[0]["EffectDurationTime"] == 180


def test_chance_goes_to_the_effect_after_it():
    c = compose("造成火屬性傷害，並有15%機率附帶灼傷", RS_SMART())
    assert "ConditionOR" not in c.components[0] and c.components[1]["ConditionOR"] == ["Random_0.15"]
    c = compose("任何物理攻擊有30%機率造成出血", RS_SMART())
    assert "ConditionOR" not in c.components[0] and c.components[1]["ConditionOR"] == ["Random_0.3"]
    c = compose("有15%機率直接迴避", RS_SMART())                     # 這類效果的機率就是數值
    assert c.components[0]["EffectValue"] == 0.15 and "ConditionOR" not in c.components[0]
    assert "_ChanceTo" not in c.components[0]


def test_targets_follow_clause_then_previous():
    c = compose("位移到一名敵方目標身旁，造成傷害，並沉默", RS_SMART())
    assert c.components[0]["TargetCount"] == 0 and c.components[1]["TargetCount"] == 1
    c = compose("造成3次傷害，並在3秒內提升自己的迴避值", RS_SMART())
    assert [x["TargetCount"] for x in c.components if "TargetCount" in x][-1] == 0
    c = compose("對一名敵方目標造成傷害，擴散至最多兩名敵方目標，並對他們造成中毒", RS_SMART())
    assert [x["TargetCount"] for x in c.components] == [1, 2]
    c = compose("跳躍至指定地點，最多五名敵方目標造成傷害", RS_SMART())
    assert all(x.get("TargetCount") == 5 for x in c.components)


def test_rule_default_values_marked_as_assumed():
    c = compose("提升怪物的仇恨值", RS())
    assert c.components[0]["TargetCount"] == -4 and (0, "TargetCount") in c.assumed
    c = compose("對最多五名造成傷害", RS())
    assert (0, "TargetCount") not in c.assumed                     # 說明寫了「最多五名」


def test_skill_wide_within_seconds_only_on_converted_buffs():
    c = compose("180秒內，造成傷害，提升攻擊速度", RS())
    assert kinds(c) == [("Damage", ""), ("ContinuanceBuff", "AS")]
    assert "EffectDurationTime" not in c.components[0] and c.components[1]["EffectDurationTime"] == 180


def test_bad_rows_reported_others_work():
    rules, errs = rules_from_tables(
        WORDS + [W("", "名詞"), W("亂", "亂類"), W("秒數", "秒"), W("怪", "效果"),
                 W("壞", "效果", "Debuff", "TargetCount")],
        COMBOS + [K("x", "造成;@不存在", "Damage"), K("y", "", "Damage"),
                  K("z", "提升;@屬性", "PassiveBuff", "@元素")])
    assert len(errs) == 8, errs
    assert any("亂類" in e for e in errs) and any("{" in e and "秒數" in e for e in errs)
    assert any("不存在" in e for e in errs) and any("@元素" in e for e in errs)
    assert kinds(compose("造成傷害", rules)) == [("Damage", "")]


def test_load_rules_file_formats():
    d = tempfile.mkdtemp()
    p = os.path.join(d, "r.json")
    with open(p, "w", encoding="utf-8") as f:
        json.dump({WORDS_TABLE: WORDS, COMBOS_TABLE: COMBOS}, f, ensure_ascii=False)
    rules, errs = load_rules(p)
    assert errs == [] and kinds(compose("造成傷害", rules)) == [("Damage", "")]
    with open(p, "w", encoding="utf-8") as f:
        f.write("[]")
    rules, errs = load_rules(p)
    assert errs and "舊格式" in errs[0]
    rules, errs = load_rules(os.path.join(d, "none.json"))
    assert errs and "找不到" in errs[0]


def test_repo_rules_file_loads_clean():
    rules, errs = load_rules(os.path.join(ROOT, "plugins", "hlo_skill_intro", "SkillIntroRules.json"))
    assert errs == [], errs
    assert len(rules.words) > 100 and len(rules.combos) >= 5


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
