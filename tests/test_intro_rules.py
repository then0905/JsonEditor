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
    parse_number, rules_from_tables, load_rules, compose, tokenize, WORDS_TABLE, COMBOS_TABLE, ATTACK_KEY)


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


def test_condition_goes_to_every_component_with_number():
    """沒設 _Scope 的條件是整招條件：每個效果都要（2026-12-14 照標準 Berserker_5／10 改；原本只給第一個）。"""
    c = compose("裝備劍類武器時，15%機率造成傷害，並附帶1秒暈眩", RS())
    expect = ["EquipWeapon_OneHandedSword", "EquipWeapon_TwoHandedSword", "Random_0.15"]
    assert c.components[0]["ConditionOR"] == expect and c.components[1]["ConditionOR"] == expect, c.components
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


def F(comp, fld, unit, pos="句尾", add="*"):
    return {"Component": comp, "AddType": add, "Field": fld, "Unit": unit, "Position": pos, "Note": ""}


def test_pure_seconds_skip_component_without_duration_to_zone():
    """「造成傷害，持續5秒」前面有區域：傷害不用秒數，秒數算區域的（數值寫法表說誰用秒數）。"""
    words = WORDS + [W("對指定區域射出", "效果", "PersistentZone", "TargetCount=0")]
    fills = [F("Debuff", "EffectDurationTime", "秒"), F("PersistentZone", "EffectDurationTime", "秒")]
    rules, errs = rules_from_tables(words, COMBOS, fills)
    assert errs == [], errs
    c = compose("對指定區域射出箭矢，造成傷害，持續5秒，附帶緩速20%持續1.5秒", rules)
    assert kinds(c) == [("PersistentZone", ""), ("Damage", ""), ("Debuff", "SpeedSlow")]
    zone, dmg, slow = c.components
    assert zone["EffectDurationTime"] == 5 and "EffectDurationTime" not in dmg
    assert slow["EffectDurationTime"] == 1.5
    assert [(n.comp, n.field) for n in c.numbers if n.display == "5秒"] == [(0, "EffectDurationTime")]
    c = compose("造成傷害，持續5秒", rules)                      # 前面沒有用秒數的組件：照舊給上一句
    assert c.components[0]["EffectDurationTime"] == 5
    c = compose("並緩速15%，持續2.5秒", rules)                    # 上一句的效果本來就用秒數
    assert c.components[0]["EffectDurationTime"] == 2.5
    c = compose("附帶緩速20%持續2秒，造成傷害，持續5秒", rules)   # 已經有秒數的不蓋掉
    assert c.components[0]["EffectDurationTime"] == 2 and c.components[1]["EffectDurationTime"] == 5
    rules0, _ = rules_from_tables(words, COMBOS)                  # 沒有數值寫法表：照舊
    c = compose("對指定區域射出箭矢，造成傷害，持續5秒", rules0)
    assert c.components[1]["EffectDurationTime"] == 5 and "EffectDurationTime" not in c.components[0]


def test_job_dependent_stat_words():
    """「攻擊力」「命中」沒寫明近戰／遠程／魔法：隊伍增益用通用的，否則看技能的 AdditionMode，再看職業。"""
    words = [w for w in WORDS if w["Word"] != "攻擊力"] + [W("攻擊力", "依職業", "MeleeATK=MeleeATK；RemoteATK=RemoteATK；MageATK=MageATK；隊伍=ATK"),
                     W("物理攻擊力", "依職業", "MeleeATK=MeleeATK；RemoteATK=RemoteATK")]
    rules, errs = rules_from_tables(words, COMBOS)
    assert errs == [], errs
    st = lambda c: [x.get("InfluenceStatus") for x in c.components]
    assert st(compose("提升攻擊力", rules, {"__attack__": "RemoteATK"})) == ["RemoteATK"]
    assert st(compose("提升攻擊力", rules, {"AdditionMode": "MageATK", "__attack__": "RemoteATK"})) == ["MageATK"]
    assert st(compose("提升隊友與自身的攻擊力", rules, {"__attack__": "MeleeATK"})) == ["ATK"]
    c = compose("提升物理攻擊力", rules, {"__attack__": "MageATK"})          # 魔法職業的「物理攻擊力」對不到
    assert c.components == [] and [u[2] for u in c.unmatched] == ["物理攻擊力"] and c.review
    c = compose("提升物理攻擊力", rules, {"__attack__": "MageATK、MeleeATK"})  # 混合職業：物理只可能是近戰
    assert st(c) == ["MeleeATK"]
    for master in ({"__attack__": ""}, {}, None, {"__attack__": "MageATK、MeleeATK"}):   # 不知道／對到不只一種
        c = compose("提升攻擊力", rules, master)
        assert c.components == [] and [u[2] for u in c.unmatched] == ["攻擊力"], master
    _r, errs = rules_from_tables(WORDS + [W("命中", "依職業", "MeleeHit")], COMBOS)
    assert errs and "依職業" in errs[0]


def test_review_patterns_table():
    """待確認句型：範圍內的句型都對到、排除對不到 → 這句不組組件、列待確認。"""
    rows = [{"Clause": "召喚.+才可以使用$", "Reason": "請確認召喚獸"},
            {"Clause": "傷害", "Before": "機甲", "Exclude": "並造成", "Reason": "機甲限定"}]
    rules, errs = rules_from_tables(WORDS, COMBOS, None, None, rows)
    assert errs == [], errs
    c = compose("召喚雷亞才可以使用，造成傷害", rules)
    assert kinds(c) == [("Damage", "")] and c.review == ["「召喚雷亞才可以使用」請確認召喚獸"]
    c = compose("駕駛機甲時，造成傷害", rules)
    assert kinds(c) == [] and c.review == ["「造成傷害」機甲限定"]
    c = compose("駕駛機甲時，並造成傷害", rules)                       # 排除句型對到：照常組
    assert kinds(c) == [("Damage", "")]
    _r, errs = rules_from_tables(WORDS, COMBOS, None, None,
                                 [{"Clause": "(", "Reason": "x"}, {"Reason": "x"}, {"Clause": "a"}])
    assert len(errs) == 3 and "句型寫錯" in errs[0] and "至少" in errs[1] and "Reason" in errs[2]


def test_flavor_clause_beside_effect_is_narrative():
    """「朝目標攻擊，造成傷害」：只有名詞／對敵、沒動作沒數字的句子是在描述招式，不列沒認出。"""
    rules, _ = rules_from_tables(WORDS + [W("目標", "對敵"), W("攻擊", "名詞")], COMBOS)
    c = compose("朝目標攻擊，造成傷害", rules)
    assert kinds(c) == [("Damage", "")] and c.unmatched == []
    assert [n[2] for n in c.narrative] == ["朝目標攻擊"]
    c = compose("造成傷害。朝目標攻擊", rules)              # 不同句（句號隔開）沒有組件：照列
    assert [u[2] for u in c.unmatched] == ["朝目標攻擊"]
    for body in ("若目標攻擊", "目標無法攻擊", "朝目標攻擊3下"):  # 條件、否定、帶數字：照列
        c = compose(f"{body}，造成傷害", rules)
        assert body in [u[2] for u in c.unmatched], body
    c = compose("朝目標提升，造成傷害", rules)               # 有動作：照列
    assert "朝目標提升" in [u[2] for u in c.unmatched]
    c = compose("將火屬性注入大地，造成傷害", rules)          # 元素沒有動作也只是描述
    assert c.unmatched == [] and kinds(c) == [("Damage", "")]


def test_stat_word_with_several_statuses_makes_one_component_each():
    rules, _ = rules_from_tables(WORDS + [W("遠近攻擊", "屬性", "MeleeATK,RemoteATK")], COMBOS)
    c = compose("提升遠近攻擊、攻擊速度", rules)
    assert kinds(c) == [("PassiveBuff", "MeleeATK"), ("PassiveBuff", "RemoteATK"), ("PassiveBuff", "AS")]


def test_clause_with_lost_number_or_stat_is_unmatched():
    """有百分比／點數或屬性詞、卻沒組出任何組件、數字也沒給別人：要列沒認出，不能整句消失。"""
    rules, _ = rules_from_tables(WORDS + [W("此傷害", "忽略"), W("暴擊", "屬性", "Crt")], COMBOS)
    for body in ("提升使用的技能傷害10%", "此傷害必定暴擊"):
        c = compose(f"造成傷害，{body}", rules)
        assert body in [u[2] for u in c.unmatched], (body, c.unmatched)
    c = compose("提升攻擊速度，持續3秒", rules)              # 數字有主人：照舊
    assert c.unmatched == []
    c = compose("提升攻擊速度，10%", rules)                  # 整句只剩數字：給上一句
    assert c.unmatched == [] and c.components[0]["EffectValue"] == 0.1


def test_later_trigger_clause_refines_previous_trigger():
    """「使用攻擊技能時，若與上一招屬性不同，…」：同一句連續兩個觸發，後面那個講得更細，換掉前面的條件。"""
    rules, _ = rules_from_tables(WORDS + [
        W("使用攻擊技能時", "效果", "EventTrigger", "ConditionOR+=OnCastSkill_Attack"),
        W("若屬性不同", "效果", "EventTrigger", "ConditionOR+=ElementSwitchCast_true")], COMBOS)
    c = compose("使用攻擊技能時，若屬性不同，提升攻擊速度10%", rules)
    assert kinds(c) == [("EventTrigger", ""), ("PassiveBuff", "AS")], kinds(c)
    assert c.components[0]["ConditionOR"] == ["ElementSwitchCast_true"] and c.unmatched == []
    c = compose("使用攻擊技能時，提升攻擊速度10%。若屬性不同，提升暴擊率5%", rules)   # 不同句：不合併
    assert c.components[0]["ConditionOR"] == ["OnCastSkill_Attack"]
    c = compose("使用攻擊技能時，提升攻擊速度10%，若屬性不同，提升暴擊率5%", rules)    # 中間有效果：兩個觸發
    assert [x.get("ConditionOR") for x in c.components if x["SkillComponentID"] == "EventTrigger"] == [
        ["OnCastSkill_Attack"], ["ElementSwitchCast_true"]], kinds(c)


def test_effects_listed_before_trigger_word_are_the_condition():
    """「遭受暈眩、緩速等控制狀態時，…」：觸發詞前面列的效果是在講條件，不組成暈眩、緩速。"""
    rules, _ = rules_from_tables(WORDS + [
        W("等控制狀態時", "效果", "EventTrigger", "ConditionOR+=InCrowdControl_True")], COMBOS)
    c = compose("遭受暈眩、緩速等控制狀態時，提升攻擊速度10%", rules)
    assert kinds(c) == [("EventTrigger", ""), ("PassiveBuff", "AS")], kinds(c)
    assert c.components[0]["ConditionOR"] == ["InCrowdControl_True"] and c.unmatched == []


def test_second_weapon_is_its_own_equipment_branch():
    """「裝備單手劍時…，裝備第二把時…」：第二把是副手條件，各自套到自己的分支；
    提到同種武器的副手時，另一個就是主手（Data：Ranger_1、Swashbuckler_1 用 EquipRight）。"""
    rules, _ = rules_from_tables(WORDS + [
        W("裝備單手劍時", "條件", "EquipWeapon_OneHandedSword", "_Scope=Equipment"),
        W("裝備第二把", "條件", "EquipLeft_OneHandedSword", "_Scope=Equipment")], COMBOS)
    c = compose("裝備單手劍時提升攻擊速度，裝備第二把時提升暴擊率", rules)
    assert [x.get("ConditionOR") for x in c.components] == [
        ["EquipRight_OneHandedSword"], ["EquipLeft_OneHandedSword"]], c.components
    c = compose("裝備單手劍時提升攻擊速度", rules)                     # 沒提副手：照舊
    assert c.components[0]["ConditionOR"] == ["EquipWeapon_OneHandedSword"]
    c = compose("裝備單手劍時提升攻擊速度，裝備第二把時提升暴擊率，並提升移動速度", rules)
    # 副手那一句只管自己；後面的「並提升」回到主手（Data：Swashbuckler_1 的攻擊速度是 EquipRight）
    assert [x.get("ConditionOR") for x in c.components] == [
        ["EquipRight_OneHandedSword"], ["EquipLeft_OneHandedSword"], ["EquipRight_OneHandedSword"]], c.components


def test_stack_limit_turns_nearest_buff_into_additive():
    """「…提升攻擊速度10%，最多疊加3次」：最近的增益改成 AdditiveBuff，次數填 Bonus（Data：Magister_12、Marksman_11）。"""
    rules, _ = rules_from_tables(WORDS + [
        W("最多疊加{N}次", "疊加", "PassiveBuff>AdditiveBuff,Debuff>AdditiveBuff", "_NumberTo=Bonus")], COMBOS)
    c = compose("提升攻擊速度10%，持續5秒，最多疊加3次", rules)
    assert kinds(c) == [("AdditiveBuff", "AS")], kinds(c)
    assert c.components[0]["Bonus"] == 3 and c.components[0]["EffectValue"] == 0.1 and c.unmatched == []
    c = compose("提升攻擊速度10%，最多疊加3次，造成傷害", rules)        # 只改它前面那個
    assert kinds(c) == [("AdditiveBuff", "AS"), ("Damage", "")], kinds(c)
    c = compose("造成傷害，最多疊加3次", rules)                         # 前面不是增益：不改，要確認
    assert kinds(c) == [("Damage", "")] and "Bonus" not in c.components[0]
    assert any("最多疊加3次" in r for r in c.review), c.review


def _trigger_rules(*extra):
    return rules_from_tables(WORDS + [
        W("若遭受控制型的技能", "效果", "EventTrigger", "ConditionOR+=InCrowdControl_True"),
        W("任何物理攻擊", "效果", "EventTrigger",
          "_ByAttack=MeleeATK=OnHit_MeleeDamage;RemoteATK=OnHit_RemoteDamage,_Review=請確認近距離或遠距離的命中觸發條件"),
        *extra], COMBOS)[0]


def test_trigger_row_takes_no_duration_value_or_targets():
    """遊戲裡觸發那一列的秒數＝條件成立期間每隔幾秒再觸發、數值＝門檻，不能拿說明的「N秒內」、目標數去填。"""
    rules = _trigger_rules()
    c = compose("10秒內若遭受控制型的技能，提升攻擊速度10%", rules)
    assert kinds(c) == [("EventTrigger", ""), ("PassiveBuff", "AS")], kinds(c)
    assert "EffectDurationTime" not in c.components[0]
    assert any("10秒內" in r for r in c.review), c.review
    c = compose("戰鬥狀態中，對一名敵對目標造成傷害", rules)
    assert "TargetCount" not in c.components[0] and c.components[1]["TargetCount"] == 1
    c = compose("造成傷害，一名敵對目標3秒內無法移動", rules)                     # 沒有觸發：提示不提觸發
    assert c.review and not any("觸發" in r for r in c.review), c.review
    rules = _trigger_rules(W("裝備盾牌時", "條件", "EquipWeapon_HeavyShield", "_Scope=Equipment"))
    c = compose("裝備盾牌時，戰鬥狀態中，提升攻擊速度10%", rules)           # 裝備條件不放觸發那一列
    assert c.components[0]["ConditionOR"] == ["InCombatStatus_True"] and c.components[1]["ConditionOR"] == ["EquipWeapon_HeavyShield"]


def test_trigger_without_effect_after_it_is_reviewed():
    """觸發後面什麼都沒組出（例「戰鬥狀態中再稍微提升」）：遊戲裡不會發生任何事，要列出來。"""
    c = compose("提升攻擊速度10%，戰鬥狀態中", _trigger_rules())
    assert kinds(c) == [("PassiveBuff", "AS"), ("EventTrigger", "")]
    assert "戰鬥狀態中" in [u[2] for u in c.unmatched] and any("觸發" in r for r in c.review), c.review


def test_timed_buff_after_trigger_is_continuance():
    """觸發後的增益有秒數＝觸發時掛上一段時間：ContinuanceBuff（Data：Berserker_8、Berserker_16、Paladin_16）。"""
    c = compose("提升暴擊率5%，戰鬥狀態中，提升攻擊速度10%，持續5秒", _trigger_rules(), {"Characteristic": False})
    assert kinds(c) == [("PassiveBuff", "Crt"), ("EventTrigger", ""), ("ContinuanceBuff", "AS")], kinds(c)


def test_hit_trigger_condition_follows_attack_type():
    """「任何物理攻擊」：照技能／職業的攻擊類型給 OnHit_MeleeDamage 或 OnHit_RemoteDamage；判斷不了才要確認。"""
    rules = _trigger_rules()
    for master, cond in (({"AdditionMode": "MeleeATK"}, "OnHit_MeleeDamage"), ({ATTACK_KEY: "RemoteATK"}, "OnHit_RemoteDamage")):
        c = compose("任何物理攻擊造成緩速", rules, master)
        assert c.components[0]["ConditionOR"] == [cond] and c.review == [], (c.components, c.review)
    c = compose("任何物理攻擊造成緩速", rules, {})
    assert not c.components[0].get("ConditionOR") and c.review


def test_seconds_after_unrecognized_clause_go_to_sentence_effect():
    """「造成緩速，（認不出的一句），持續10秒」：秒數不能默默不見——給同一句的負面狀態，並提示確認（Data：Priest_11）。"""
    rules = rules_from_tables(WORDS, COMBOS)[0]
    c = compose("造成緩速，敵人會非常痛苦，持續10秒", rules)
    assert kinds(c) == [("Debuff", "SpeedSlow")] and c.components[0].get("EffectDurationTime") == 10, c.components
    assert any("10秒" in r for r in c.review), c.review
    c = compose("敵人會非常痛苦，持續10秒", rules)                    # 同一句沒有效果可給：列認不出
    assert "持續10秒" in [u[2] for u in c.unmatched], c.unmatched
    c = compose("造成緩速，敵人會非常痛苦，10秒", rules)               # 不是「持續」：可能是別的機制的秒數，不硬給
    assert "EffectDurationTime" not in c.components[0] and "10秒" in [u[2] for u in c.unmatched]
    c = compose("造成緩速，持續3秒，敵人會非常痛苦，持續3秒", rules)   # 重複寫同一個秒數：不算漏掉
    assert c.components[0]["EffectDurationTime"] == 3 and "持續3秒" not in [u[2] for u in c.unmatched], c.unmatched


def test_enemy_taking_more_damage_is_not_a_self_buff():
    """「目標提高受到的聖屬性傷害」主詞是敵人：不是自身增益。同一句前面有負面狀態＝在說明那個狀態（Data：Priest_11）。"""
    rules = rules_from_tables(WORDS + [
        W("目標", "對敵"), W("受到", "動作"), W("提高", "動作"), W("聖屬性", "元素", "HolyDamage"),
        W("被視為死亡生物", "效果", "Debuff:Lichform")],
        COMBOS + [K("屬性傷害加成", "提升|提高|增加;@元素;傷害", "PassiveBuff", "@元素", True)])[0]
    c = compose("目標被視為死亡生物，目標提高受到的聖屬性傷害，持續10秒", rules, {"Characteristic": True})
    assert kinds(c) == [("Debuff", "Lichform")] and c.components[0].get("EffectDurationTime") == 10, c.components
    assert not c.unmatched, c.unmatched
    c = compose("造成傷害，目標提高受到的聖屬性傷害", rules)          # 前面沒有負面狀態：列出來確認
    assert kinds(c) == [("Damage", "")] and "目標提高受到的聖屬性傷害" in [u[2] for u in c.unmatched], (kinds(c), c.unmatched)
    assert c.review, c.review
    c = compose("提高聖屬性傷害10%", rules)                           # 自己的增益照舊
    assert kinds(c) == [("PassiveBuff", "HolyDamage")]


def test_damage_modifiers_go_into_previous_damage_bonus():
    """「此傷害必定暴擊」「無視30%防禦、格檔」改的是前面那個傷害：寫進它的 Bonus（Data：Thieves_8、Marksman_19）。"""
    rules = rules_from_tables(WORDS + [
        W("必定暴擊", "效果", "Utility:AbsoluteCrt", "Bonus=Crt_1,_OnDamage=Crt_1"),
        W("此傷害無視{x}%防禦、格檔", "效果", "Damage", "_OnDamage=IgnoreDEF_{x}|IgnoreBlock_{x}"),
        W("切換弩時", "效果", "EventTrigger", "ConditionOR+=WeaponSwitchCast_Crossbow")], COMBOS)[0]
    c = compose("造成傷害，此傷害必定暴擊", rules)
    assert kinds(c) == [("Damage", "")] and c.components[0]["Bonus"] == "Crt_1", c.components
    assert not c.unmatched, c.unmatched
    c = compose("造成傷害，此傷害必定暴擊，此傷害無視30%防禦、格檔", rules)
    assert kinds(c) == [("Damage", "")] and c.components[0]["Bonus"] == "Crt_1,IgnoreDEF_0.3,IgnoreBlock_0.3", c.components
    c = compose("造成傷害，切換弩時必定暴擊", rules)                  # 中間隔著觸發：不是改前面的傷害（Marksman_15）
    assert kinds(c) == [("Damage", ""), ("EventTrigger", ""), ("Utility", "AbsoluteCrt")], kinds(c)
    assert "Bonus" not in c.components[0]
    rules = rules_from_tables(WORDS + [
        W("每次傷害增加{x}%", "效果", "Damage", "_OnDamage=Step_{x},_Hosts=MultipleDamage")], COMBOS)[0]
    c = compose("造成傷害，3次，每次傷害增加15%", rules)               # 每一段追加傷害都要（Data：Swashbuckler_9）
    assert [x.get("Bonus") for x in c.components] == [None, "Step_0.15", "Step_0.15"], c.components


def test_bonus_setting_formats_number_into_own_bonus():
    """「增加此傷害50%」：另一段傷害，Bonus=RatioPrev_0.5（Data：Assassin_14）。"""
    rules = rules_from_tables(WORDS + [
        W("目標若處於出血", "條件", "TargetHas_Bleeding", "_Scope=Effect"),
        W("增加此傷害{x}%", "效果", "Damage", "_Bonus=RatioPrev_{x}")], COMBOS)[0]
    c = compose("造成傷害，目標若處於出血，增加此傷害50%", rules)
    assert kinds(c) == [("Damage", ""), ("Damage", "")], kinds(c)
    assert c.components[1]["Bonus"] == "RatioPrev_0.5" and c.components[1]["ConditionOR"] == ["TargetHas_Bleeding"], c.components


def test_equipment_only_setting_limits_components():
    """「(僅限使用弩)」：照標準只加在傷害、控制、區域上，負面狀態不加（Data：Marksman_19、Shooter_4）。"""
    rules = rules_from_tables(WORDS + [
        W("(僅限使用弩)", "條件", "EquipWeapon_Crossbow", "_Scope=Equipment,_Whole=1,_Only=Damage|CrowdControl|PersistentZone")], COMBOS)[0]
    c = compose("造成傷害並暈眩2秒，造成緩速(僅限使用弩)", rules)
    assert [x.get("ConditionOR") for x in c.components] == [["EquipWeapon_Crossbow"], ["EquipWeapon_Crossbow"], None], c.components
    c = compose("15%機率造成暈眩(僅限使用弩)", rules)                  # 已有機率：武器要放 AND，不能變成任一成立
    assert c.components[0]["ConditionOR"] == ["Random_0.15"] and c.components[0]["ConditionAND"] == ["EquipWeapon_Crossbow"], c.components


def test_skill_level_condition_goes_to_every_effect():
    """「當生命值低於35%時可以使用，提高攻擊力以及攻擊速度」：整招條件每個效果都要（Data：Berserker_5、Berserker_10）。"""
    rules = rules_from_tables(WORDS + [W("生命值低於{x}%", "條件", "HpLess_{x}")], COMBOS)[0]
    c = compose("生命值低於35%，提升暴擊率10%、攻擊速度5%", rules, {"Characteristic": True})
    assert [x.get("ConditionOR") for x in c.components] == [["HpLess_0.35"], ["HpLess_0.35"]], c.components


def test_block_trigger_with_chance_becomes_block_x():
    """「當格檔時，有35%機率造成…」：照標準寫成觸發條件 Block_0.35（Data：Praetorian_12）；
    沒寫數字的「有機率」照舊 OnBlock（Data：Swashbuckler_7）。"""
    rules = rules_from_tables(WORDS + [
        W("當格檔時", "效果", "EventTrigger", "ConditionOR+=OnBlock"),
        W("有{x}%機率", "條件", "Random_{x}", "_Scope=Effect")], COMBOS)[0]
    c = compose("當格檔時，有35%機率造成傷害", rules)
    assert c.components[0]["ConditionOR"] == ["Block_0.35"] and "ConditionOR" not in c.components[1], c.components


def test_effect_word_number_to_percent_point_status():
    """效果詞「有10%機率格擋傷害」的數字寫進 EffectValue：格擋率是百分點，10% 就是資料 10（Data：Ranger_7、Swashbuckler_7）；
    不是百分點的狀態照舊（20% → 0.2）。"""
    words = WORDS + [W("有{x}%機率格擋傷害", "效果", "PassiveBuff:BlockRate", "_NumberTo=EffectValue"),
                     W("有{x}%機率閃避", "效果", "PassiveBuff:Avoid", "_NumberTo=EffectValue")]
    fills = [dict(F("PassiveBuff", "EffectValue", "百分點", "名稱前"), Status="BlockRate")]
    rules, errs = rules_from_tables(words, COMBOS, fills)
    assert errs == [], errs
    c = compose("裝備兩把單手劍時，有10%機率格擋傷害", rules)
    assert c.components[0]["EffectValue"] == 10, c.components
    c = compose("有20%機率閃避", rules)
    assert c.components[0]["EffectValue"] == 0.2, c.components


def test_active_skill_trigger_gets_time_window():
    """主動技能「180秒內，命中的攻擊有機率使對方…」：觸發前面放一個 180 秒的 ContinuanceBuff 當時效（Data：Marksman_12、Swashbuckler_13）；
    被動技能、沒寫「N秒內」的不加。"""
    rules = rules_from_tables(WORDS + [
        W("命中的攻擊", "效果", "EventTrigger", "_ByAttack=MeleeATK=OnHit_MeleeDamage;RemoteATK=OnHit_RemoteDamage")], COMBOS)[0]
    c = compose("180秒內，命中的攻擊使對方緩速", rules, {"Characteristic": True, "AdditionMode": "RemoteATK"})
    assert kinds(c) == [("ContinuanceBuff", ""), ("EventTrigger", ""), ("Debuff", "SpeedSlow")], kinds(c)
    assert c.components[0]["EffectDurationTime"] == 180 and len(c.anchors) == 3 and len(c.origins) == 3
    assert "EffectDurationTime" not in c.components[2]
    rules2 = rules_from_tables(WORDS + [
        W("命中的攻擊", "效果", "EventTrigger", "_ByAttack=MeleeATK=OnHit_MeleeDamage;RemoteATK=OnHit_RemoteDamage"),
        W("裝備弩", "條件", "EquipWeapon_Crossbow", "_Scope=Equipment")], COMBOS)[0]
    c = compose("180秒內，裝備弩命中的攻擊使對方緩速", rules2, {"Characteristic": True, "AdditionMode": "RemoteATK"})
    assert c.components[0].get("ConditionOR") == ["EquipWeapon_Crossbow"], c.components   # 時效也要武器條件（Marksman_11）
    c = compose("命中的攻擊使對方緩速", rules, {"AdditionMode": "RemoteATK"})     # 被動：不加
    assert kinds(c) == [("EventTrigger", ""), ("Debuff", "SpeedSlow")], kinds(c)


def test_active_trigger_without_window_gets_permanent_buff():
    """主動技能、觸發在最前面又沒寫「N秒內」：前面放一個 EffectDurationTime=-1 的 ContinuanceBuff（Data：Hunter_10、Chaser_10）。"""
    rules = rules_from_tables(WORDS + [
        W("命中的攻擊", "效果", "EventTrigger", "_ByAttack=MeleeATK=OnHit_MeleeDamage;RemoteATK=OnHit_RemoteDamage")], COMBOS)[0]
    c = compose("命中的攻擊使對方緩速", rules, {"Characteristic": True, "AdditionMode": "RemoteATK"})
    assert kinds(c) == [("ContinuanceBuff", ""), ("EventTrigger", ""), ("Debuff", "SpeedSlow")], kinds(c)
    assert c.components[0]["EffectDurationTime"] == -1 and len(c.anchors) == 3


def test_cast_installed_trigger_takes_skill_seconds():
    """「60秒內，若隊友受到重傷，位移到自身旁」：施放時掛在隊友身上的觸發和它的效果都持續 60 秒（Data：Prophet_9）。"""
    rules = rules_from_tables(WORDS + [
        W("若隊友受到重傷", "效果", "EventTrigger", "ConditionOR+=HeavyDamage_true,EffectReceive=-2"),
        W("位移到自身旁", "效果", "Utility:Teleportation", "Bonus=self")], COMBOS)[0]
    c = compose("60秒內，若隊友受到重傷，位移到自身旁", rules, {"Characteristic": True})
    assert kinds(c) == [("EventTrigger", ""), ("Utility", "Teleportation")], kinds(c)
    assert [x.get("EffectDurationTime") for x in c.components] == [60, 60], c.components


def test_plus_value_makes_several_components():
    """「提升刺擊的距離」：一個詞組出強化＋被動兩列（Data：Praetorian_13）；Extra 給第一個，數字給後面的（強化不拿數字）。"""
    rules = rules_from_tables(WORDS + [
        W("提升刺擊的距離", "效果", "EnhanceSkill+PassiveBuff:Distance", "Bonus=Praetorian_1"),
        W("{N}點", "點數")], COMBOS)[0]
    c = compose("8點提升刺擊的距離", rules)
    assert kinds(c) == [("EnhanceSkill", ""), ("PassiveBuff", "Distance")], kinds(c)
    assert c.components[0]["Bonus"] == "Praetorian_1" and "Bonus" not in c.components[1]
    assert c.components[1]["EffectValue"] == 8 and "EffectValue" not in c.components[0], c.components


def test_same_effect_with_different_bonus_both_made():
    """「提升刺擊的傷害，若使用衝鋒刺擊…」：強化兩招是兩列，不能當成重複（Data：Praetorian_8）。"""
    rules = rules_from_tables(WORDS + [
        W("提升刺擊的傷害", "效果", "EnhanceSkill", "Bonus=Praetorian_1"),
        W("若使用衝鋒刺擊", "效果", "EnhanceSkill", "Bonus=Praetorian_7")], COMBOS)[0]
    c = compose("提升刺擊的傷害，若使用衝鋒刺擊", rules)
    assert [x.get("Bonus") for x in c.components] == ["Praetorian_1", "Praetorian_7"], c.components


def test_host_setting_puts_bare_component_before_trigger():
    """「當格檔時，…」：觸發前面多一列沒有數值的 PassiveBuff（Data：Praetorian_12、Berserker_16、Paladin_16）。"""
    rules = rules_from_tables(WORDS + [
        W("當格檔時", "效果", "EventTrigger", "ConditionOR+=OnBlock,_Host=PassiveBuff")], COMBOS)[0]
    c = compose("當格檔時，造成傷害", rules)
    assert kinds(c) == [("PassiveBuff", ""), ("EventTrigger", ""), ("Damage", "")], kinds(c)
    assert c.components[0] == {"SkillComponentID": "PassiveBuff"}, c.components
    c = compose("若短時間內(意指5秒內)，當格檔時，提升攻擊速度", rules)        # 「N秒內」不換空的那一列（Paladin_16）
    assert kinds(c) == [("PassiveBuff", ""), ("EventTrigger", ""), ("ContinuanceBuff", "AS")], kinds(c)
    assert c.components[0] == {"SkillComponentID": "PassiveBuff"} and c.components[2]["EffectDurationTime"] == 5, c.components


def test_damage_then_attached_element_damage_are_two():
    """「造成…物理傷害並附帶小量的火焰傷害」：主傷害＋屬性傷害兩列（Data：Swashbuckler_14）。"""
    c = compose("對一名敵對目標造成傷害並附帶火屬性傷害", RS())
    assert kinds(c) == [("Damage", ""), ("ElementDamage", "FireDamage")], kinds(c)
    assert [x.get("TargetCount") for x in c.components] == [1, 1], c.components


def test_damage_modifier_can_change_type_and_condition():
    """「依照攻擊速度給予攻擊頻率」把前面的傷害改成持續傷害（Data：Praetorian_14）；
    「若是觸發背刺必定造成更高傷害」是前面那個傷害多一個條件，不是另一段傷害（Data：Rogue_3）。"""
    rules = rules_from_tables(WORDS + [
        W("依照攻擊速度給予攻擊頻率", "效果", "Damage", "_OnDamage=AS,_Become=DotDamage"),
        W("若是觸發背刺必定造成更高傷害", "效果", "Damage", "_OnDamage=FaceTarget_Back,_OnField=ConditionOR")], COMBOS)[0]
    c = compose("造成傷害，依照攻擊速度給予攻擊頻率，持續5秒", rules)
    assert kinds(c) == [("DotDamage", "")], kinds(c)
    assert c.components[0]["Bonus"] == "AS" and c.components[0]["EffectDurationTime"] == 5, c.components
    assert not c.unmatched, c.unmatched
    c = compose("15%機率造成傷害，若是觸發背刺必定造成更高傷害", rules)
    assert kinds(c) == [("Damage", "")], kinds(c)
    assert set(c.components[0]["ConditionOR"]) == {"Random_0.15", "FaceTarget_Back"} and "Bonus" not in c.components[0]


def test_chance_to_field_number_is_tracked():
    """「若…血量低於其最大生命值10%，直接擊殺」：10% 是擊殺的數值，也要記成說明裡的數字（拆得出、補得回）。"""
    rules = rules_from_tables(WORDS + [
        W("血量低於其最大生命值{x}%", "條件", "HpBelow_{x}", "_Scope=Effect,_To=EffectValue"),
        W("直接擊殺", "效果", "Utility:Execute", "Bonus=MaxHP")], COMBOS)[0]
    c = compose("若擊中目標的血量低於其最大生命值10%，直接擊殺", rules)
    assert c.components[0]["EffectValue"] == 0.1 and "ConditionOR" not in c.components[0], c.components
    assert [(n.display, n.comp, n.field) for n in c.numbers] == [("10%", 0, "EffectValue")], c.numbers


def test_placeholder_index_picks_component():
    """「獲得{0.3點:ContinuanceBuff#2}最大生命加成、生命回復量增加」：照佔位符指定的第 2 個給（Data：Chaser_15）。"""
    rules = rules_from_tables(WORDS + [W("{N}點", "點數")], COMBOS)[0]
    c = compose("提升{3點:PassiveBuff#2}攻擊速度、暴擊率", rules)
    assert [x.get("EffectValue") for x in c.components] == [None, 3], c.components
    c = compose("提升3點攻擊速度、暴擊率", rules)                       # 沒有佔位符：照舊給最近的
    assert [x.get("EffectValue") for x in c.components] == [3, None], c.components


def test_trailing_seconds_shared_by_joined_buffs():
    """「大量提高攻擊力以及降低1點防禦力，持續3秒」：「以及」斷開的兩個增益共用句尾秒數（Data：Berserker_9）。"""
    c = compose("提升攻擊速度以及提升暴擊率，持續3秒", RS())
    assert [x.get("EffectDurationTime") for x in c.components] == [3, 3], c.components


def test_targets_skip_enhance_and_can_go_to_bonus():
    """「最多三名，並位移到最遠距離」：目標數給傷害，位移寫進 Bonus（Data：Ranger_8、Swashbuckler_8）；強化那一列不拿目標數。"""
    rules = rules_from_tables(WORDS + [
        W("位移到最遠距離", "效果", "Lunge", "_TargetTo=Bonus"),
        W("升級突刺", "效果", "EnhanceSkill", "Bonus=Rogue_1")], COMBOS)[0]
    c = compose("造成傷害，最多三名，並位移到最遠距離", rules)
    assert c.components[0]["TargetCount"] == 3 and c.components[1].get("Bonus") == "3", c.components
    assert "TargetCount" not in c.components[1]
    c = compose("升級突刺，對一名敵對目標造成傷害", rules)
    assert "TargetCount" not in c.components[0] and c.components[1]["TargetCount"] == 1, c.components


def test_target_to_dash_takes_no_target_count():
    """_TargetTo=-：這個詞不拿目標數（位移到最遠距離：Bonus 是跳躍時間，2026-12-18 Ranger_8、Swashbuckler_8 改 0.5）。"""
    rules = rules_from_tables(WORDS + [W("位移到最遠距離", "效果", "Lunge", "_TargetTo=-")], COMBOS)[0]
    c = compose("造成傷害，最多三名，並位移到最遠距離", rules)
    assert c.components[0]["TargetCount"] == 3, c.components
    assert "TargetCount" not in c.components[1] and "Bonus" not in c.components[1] and "-" not in c.components[1], c.components


def test_equipment_goes_into_hit_trigger_condition_and():
    """丙1（2026-12-14 使用者選 B）：命中觸發照標準把武器和命中都放 ConditionAND（Data：Shooter_9、Marksman_9、Marksman_11）；
    格擋、受控這類觸發，武器只管觸發前面的效果（Data：Swashbuckler_7、Paladin_16）。"""
    rules = rules_from_tables(WORDS + [
        W("裝備弩時", "條件", "EquipWeapon_Crossbow", "_Scope=Equipment"),
        W("命中的攻擊", "效果", "EventTrigger", "_ByAttack=MeleeATK=OnHit_MeleeDamage;RemoteATK=OnHit_RemoteDamage"),
        W("擊退", "效果", "CrowdControl:Knockback"),
        W("當格檔時", "效果", "EventTrigger", "ConditionOR+=OnBlock")], COMBOS)[0]
    c = compose("裝備弩時，提升攻擊速度，命中的攻擊使目標擊退", rules, {"AdditionMode": "RemoteATK"})
    assert kinds(c) == [("PassiveBuff", "AS"), ("EventTrigger", ""), ("CrowdControl", "Knockback")], kinds(c)
    assert c.components[1].get("ConditionAND") == ["EquipWeapon_Crossbow", "OnHit_RemoteDamage"], c.components
    assert "ConditionOR" not in c.components[1] and c.components[2]["ConditionOR"] == ["EquipWeapon_Crossbow"]
    c = compose("裝備弩時，提升攻擊速度，當格檔時，造成傷害", rules)
    assert c.components[0]["ConditionOR"] == ["EquipWeapon_Crossbow"], c.components
    assert c.components[1]["ConditionOR"] == ["OnBlock"] and "ConditionAND" not in c.components[1]
    assert "ConditionOR" not in c.components[2] and "ConditionAND" not in c.components[2]


def test_repeat_copies_earlier_buffs_after_trigger():
    """「提升10點防禦力以及120點最大生命值，戰鬥狀態中再稍微提升」：觸發後把前面的增益再加一次（Data：Berserker_8）。"""
    rules = rules_from_tables(WORDS + [
        W("{N}點", "點數"),
        W("再稍微提升", "效果", "ContinuanceBuff", "_Repeat=1")], COMBOS)[0]
    c = compose("提升10點攻擊速度以及提升5點暴擊率，戰鬥狀態中再稍微提升", rules)
    assert kinds(c) == [("PassiveBuff", "AS"), ("PassiveBuff", "Crt"), ("EventTrigger", ""),
                        ("ContinuanceBuff", "AS"), ("ContinuanceBuff", "Crt")], kinds(c)
    assert [x.get("EffectValue") for x in c.components] == [10, 5, None, 10, 5], c.components
    assert not c.unmatched and len(c.anchors) == 5
    c = compose("提升10點攻擊速度以及提升5點暴擊率，戰鬥狀態中再稍微提升，持續5秒", rules)   # 從 Data 補上的秒數兩個都要
    assert [x.get("EffectDurationTime") for x in c.components] == [None, None, None, 5, 5], c.components


def test_placeholder_index_skips_bare_host():
    """觸發前那一列空的 PassiveBuff 不算進佔位符的第幾個（Berserker_16 補數字後再組回）。"""
    rules = rules_from_tables(WORDS + [
        W("{N}點", "點數"), W("及", "忽略"),
        W("持續戰鬥狀態中", "效果", "EventTrigger", "ConditionOR+=InCombatStatus_True,_Host=PassiveBuff")], COMBOS)[0]
    c = compose("持續戰鬥狀態中，提升{10點:ContinuanceBuff}攻擊速度、{0.8點:ContinuanceBuff#2}暴擊率", rules)
    assert [x.get("EffectValue") for x in c.components] == [None, None, 10, 0.8], c.components


def test_slot_setting_moves_number_insert_position():
    """數字要補在詞的中間（「…的技能會增加{30%}傷害」）：_Slot 指定插在哪段字後面。"""
    rules = rules_from_tables(WORDS + [
        W("使用指令出現的技能會增加傷害", "效果", "ComboSystem", "_Slot=會增加")], COMBOS)[0]
    c = compose("使用指令出現的技能會增加傷害", rules)
    assert kinds(c) == [("ComboSystem", "")] and c.anchors[0][0] == len("使用指令出現的技能會增加"), c.anchors


def test_each_shares_number_with_every_effect_in_clause():
    """「STR、DEX…各自提升20%」：同一句每個效果都拿到這個數字（2026-12-14 使用者決定：LoneExile_07）；沒寫「各自」照舊只給最近的。"""
    rules = rules_from_tables(WORDS + [W("各自", "忽略", "", "_Each=1")], COMBOS)[0]
    c = compose("攻擊速度、暴擊率各自提升20%", rules)
    assert [x.get("EffectValue") for x in c.components] == [0.2, 0.2], c.components
    c = compose("提升攻擊速度、暴擊率20%", rules)
    assert [x.get("EffectValue") for x in c.components] == [None, 0.2], c.components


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



def test_numbers_in_condition_and_bonus_are_tracked_with_key():
    """「30%機率」「無視30%防禦」的數字記成清單欄位裡的代碼：補得回說明、拆得出資料。"""
    rules = rules_from_tables(WORDS + [
        W("有{x}%機率", "條件", "Random_{x}", "_Scope=Effect"),
        W("此傷害無視{x}%防禦", "效果", "Damage", "_OnDamage=IgnoreDEF_{x}"),
        W("並回復{N}秒冷卻時間", "效果", "Damage", "_OnDamage=CDRefund_{N}")], COMBOS)[0]
    c = compose("造成傷害，並有30%機率附帶緩速", rules)
    n = next(n for n in c.numbers if n.display == "30%")
    assert (n.comp, n.field, n.key) == (1, "ConditionOR", "Random"), c.numbers
    c = compose("造成傷害，此傷害無視40%防禦，並回復2秒冷卻時間", rules)
    got = {(n.display, n.comp, n.field, n.key) for n in c.numbers}
    assert ("40%", 0, "Bonus", "IgnoreDEF") in got and ("2秒", 0, "Bonus", "CDRefund") in got, c.numbers


def test_skill_name_slot_reads_names_from_master():
    """「消耗所有{技能}」：怒氣是哪一招看技能名稱（Berserker_6 的名稱就叫「怒氣」），不寫死技能 ID（2026-12-17）。"""
    rs, errs = rules_from_tables([
        W("消耗所有{技能}", "效果", "Utility:RemoveAdditive", "Bonus={技能},ConditionOR+=Stack_{技能}"),
        W("消耗所有", "待補", "找不到這個名稱的技能")], [])
    assert not errs, errs
    names = {"怒氣": {"Berserker_6"}, "戰意": {"Berserker_2", "Berserker_7"}}
    m = {"SkillID": "Berserker_9", "__skills__": names}
    c = compose("消耗所有怒氣", rs, m)
    assert c.components == [{"SkillComponentID": "Utility", "InfluenceStatus": "RemoveAdditive",
                             "Bonus": "Berserker_6", "ConditionOR": ["Stack_Berserker_6"]}], c.components
    for text, meta in (("消耗所有殺意", m), ("消耗所有怒氣", {"SkillID": "Berserker_9"}), ("消耗所有戰意", m)):
        c = compose(text, rs, meta)     # 沒這個名稱、沒給名單、同名兩招：不組，列進待確認
        assert not c.components and any("消耗所有" in r for r in c.review), (text, c.components, c.review)


def test_hit_cd_every_n_targets():
    """每擊中N名目標：N 寫進 HitReduceEvery（一名＝預設，不另組）；「減少N秒冷卻」前面要有「擊中」才是命中減冷卻。"""
    rs, errs = rules_from_tables([
        W("每擊中一名目標", "忽略"),
        W("每擊中{N}名目標", "效果", "PassiveBuff:HitReduceEvery", "AddType=Value,_NumberTo=EffectValue"),
        W("減少{N}秒冷卻時間", "效果", "PassiveBuff:HitReduceSec", "AddType=Value,_NumberTo=EffectValue,_Requires=擊中")], [])
    assert not errs, errs
    got = lambda text: [(x["InfluenceStatus"], x.get("EffectValue")) for x in compose(text, rs, {}).components]
    assert got("每擊中兩名目標減少1秒冷卻時間") == [("HitReduceEvery", 2), ("HitReduceSec", 1)], got("每擊中兩名目標減少1秒冷卻時間")
    assert got("每擊中一名目標減少1秒冷卻時間") == [("HitReduceSec", 1)]
    c = compose("使用後減少2秒冷卻時間", rs, {})
    assert not c.components and c.review, (c.components, c.review)


def test_number_inside_slot_word_is_read():
    """「提升10%刺擊的傷害」：數字夾在詞中間也要讀到（原本被詞吞掉，補數字時會再補一次 10%）。"""
    rs, errs = rules_from_tables([
        W("提升", "動作"), W("{x}%", "百分比"),
        W("提升刺擊的傷害", "效果", "EnhanceSkill+PassiveBuff:EffectValue", "Bonus=Praetorian_1")], [])
    assert not errs, errs
    c = compose("提升10%刺擊的傷害", rs, {})
    buff = [x for x in c.components if x["SkillComponentID"] == "PassiveBuff"]
    assert buff and buff[0].get("EffectValue") == 0.1, c.components


def test_lower_is_buff_word_keeps_value_positive():
    """「降低15%受到的攻擊命中率」＝被打中的機率降低＝迴避提高：詞標 _LowerIsBuff，降低不轉負值（Chaser_12）。"""
    rs, errs = rules_from_tables([
        W("降低", "動作"), W("{x}%", "百分比"),
        W("受到的攻擊命中率", "效果", "PassiveBuff:AbsoluteAvoid", "_Requires=降低,_LowerIsBuff=1"),
        W("移動速度", "效果", "PassiveBuff:Speed")], [])
    assert not errs, errs
    val = lambda text: [(x["InfluenceStatus"], x.get("EffectValue")) for x in compose(text, rs, {}).components]
    assert val("降低15%受到的攻擊命中率") == [("AbsoluteAvoid", 0.15)], val("降低15%受到的攻擊命中率")
    assert val("降低15%移動速度") == [("Speed", -0.15)]           # 沒標的照舊轉負值


def test_buff_inside_area_becomes_zone_effect():
    """「留下痕跡，…，路過的友軍在痕跡上增加0.5點移動速度」：站在區域上才有效、沒有自己秒數的增益＝Utility（Prophet_4）；
    有自己秒數的照舊（Chaser_12「在煙霧中…持續1秒」）；說明裡沒有那個區域就不認「在X上」。"""
    rs, errs = rules_from_tables([
        W("留下痕跡", "效果", "PersistentZone", "TargetCount=0,_Area=痕跡"),
        W("在{區域}上", "區域內", "Utility"), W("在{區域}中", "區域內", "Utility"),
        W("增加", "動作"), W("移動速度", "屬性", "Speed"),
        W("{N}點", "點數"), W("持續{N}秒", "秒")],
        [K("增益", "增加;@屬性", "PassiveBuff", "@屬性")])
    assert not errs, errs
    got = lambda text: [(x["SkillComponentID"], x.get("InfluenceStatus"), x.get("EffectValue"), x.get("EffectDurationTime"))
                        for x in compose(text, rs, {}).components]
    assert got("留下痕跡，持續3秒，路過的友軍在痕跡上增加0.5點移動速度") == [
        ("PersistentZone", None, None, 3), ("Utility", "Speed", 0.5, None)], got("留下痕跡，持續3秒，路過的友軍在痕跡上增加0.5點移動速度")
    assert got("留下痕跡，持續3秒，在痕跡上增加0.5點移動速度，持續1秒")[1] == ("PassiveBuff", "Speed", 0.5, 1)
    assert got("留下痕跡，持續3秒，在痕跡上增加0.5點移動速度，持續")[1][0] == "PassiveBuff"   # 寫了「持續」、數字待補：有自己的時間
    assert got("持續3秒，在痕跡上增加0.5點移動速度")[-1][0] == "PassiveBuff"      # 沒有「留下痕跡」：不是區域
    assert got("留下痕跡，持續3秒，增加0.5點移動速度")[-1][0] == "PassiveBuff"   # 沒寫在區域上：一般增益



def test_named_cache_cleared_on_rules_reload():
    from hlo_skill_intro import intro_rules as ir
    ir._NAMED_CACHE[("x", "y")] = (None, None, [])
    ir.rules_from_tables([{"Word": "造成", "Kind": "動作", "Value": "", "Extra": ""}], [])
    assert ir._NAMED_CACHE == {}


def test_self_target_not_passed_to_attack():
    """「自己」（目標數 0）不從別句傳到攻擊類組件（標準資料裡傷害、控制、減益的目標數從來不是 0）：
    「包裹自己的劍氣，對周圍的敵方單位造成傷害」（SwordSoul_7）的傷害不能打自己。"""
    c = compose("形成包裹自己的劍氣，對周圍的敵方單位造成傷害", RS_SMART())
    assert c.components[-1]["SkillComponentID"] == "Damage" and c.components[-1].get("TargetCount") != 0, c.components


def test_attack_prefers_other_target_in_same_clause():
    """同一句有「自己」也有「最多3名」：攻擊類用「最多3名」（Scythemaster_16）。"""
    c = compose("對離自己的最近的敵人同時最多3名敵方目標造成傷害", RS_SMART())
    assert c.components[0]["TargetCount"] == 3, c.components


def test_effect_word_target_number_shared():
    """效果詞的數字寫進目標數（地點內最多{N}名敵對目標傷害）：也像目標詞一樣給同招其他列（Echo_4，對照 Berserker_2 的標準）。"""
    rules = rules_from_tables(WORDS + [W("地點內最多{N}名敵對目標傷害", "效果", "Damage", "_NumberTo=TargetCount")], COMBOS)[0]
    c = compose("並對地點內最多五名敵對目標傷害，並緩速，持續2.5秒", rules)
    assert [x.get("TargetCount") for x in c.components] == [5, 5], c.components



def test_cc_trigger_equipment_goes_to_empty_passive_gate():
    """「裝備重盾時，…等控制狀態時，…」：觸發前多一列空的 PassiveBuff 放裝備條件，整招的開關，觸發後的效果不帶條件
    （使用者 2026-12-18：照原本的設計，Data：Paladin_16；遊戲把這種列當整招開關）。用真的詞庫。"""
    rules, errs = load_rules(os.path.join(ROOT, "plugins", "hlo_skill_intro", "SkillIntroRules.json"))
    assert errs == [], errs
    c = compose("裝備重盾時，受到暈眩、緩速、禁錮、擊退等控制狀態時，接下來5秒內受到的控制狀態時間減少75%", rules)
    assert [x["SkillComponentID"] for x in c.components] == ["PassiveBuff", "EventTrigger", "ContinuanceBuff"], c.components
    assert c.components[0].get("ConditionOR") == ["EquipWeapon_HeavyShield"] and "InfluenceStatus" not in c.components[0]
    assert c.components[1]["ConditionOR"] == ["InCrowdControl_True"]
    assert not c.components[2].get("ConditionOR"), c.components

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

