"""以 3D 技能常見句型測試。無須讀取遊戲資料。"""
import sys
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT), str(ROOT / "plugins")]
from hlo_skill_intro.intro_rules import SKILLS_KEY, load_rules, compose
from hlo_skill_intro.intro_apply import compose_skill, plan_apply, convert_intro, skill_catalog
from hlo_skill_intro.intro_fill import fill_intro

RULES, ERRORS = load_rules(ROOT / "plugins/hlo_skill_intro/SkillIntroRules.json")


def parse(text, active=True):
    assert not ERRORS, ERRORS
    return compose(text, RULES, {"Characteristic": active, "Job": "Dragonknight"})


def stats(c):
    return [x.get("InfluenceStatus", x["SkillComponentID"]) for x in c.components]


class ContextTests(unittest.TestCase):
    def test_critical_stats_and_team_scope(self):
        for spelling in ("暴擊", "爆擊"):
            c = parse(f"賦予範圍內所有友方單位在1800秒內，提升{spelling}率、{spelling}傷害")
            self.assertEqual(stats(c), ["Crt", "CrtDamage"])
            for comp in c.components:
                self.assertEqual(comp["TargetCount"], -1)
                self.assertEqual(comp["EffectDurationTime"], 1800)

    def test_context_is_not_an_extra_attack(self):
        for text in ("使用權杖進行打擊，造成物理傷害", "對周圍最多3名敵人進行打擊",
                     "造成物理傷害，讓受到傷害的目標繳械2秒", "造成傷害，第2煙兵後的造成傷害減少至15%"):
            c = parse(text)
            self.assertEqual(stats(c).count("Damage"), 1, text)
            self.assertNotIn("EffectValue", c.components[0])
        for text in ("在180秒內，受到任何的傷害後，在未受到致命傷害的情況下，將傷害儲存起來",
                     "抵抗下一次會造成自身死亡的致命傷害", "自身受到的傷害，轉移一定傷害的比率到厄俄斯上",
                     "對目標造成傷害時，附上此負面狀態"):
            c = parse(text)
            self.assertFalse(c.components, text)
            self.assertTrue(c.review, text)
        # Voodoo_3：增傷疊在被詛咒的目標身上（2026-12-21 使用者定，原本 12-20 是施法者的 IncreaseDmg），「詛咒傷害」不是多打一下
        c = parse("當接收下次的詛咒傷害時每層增加25%傷害")
        self.assertEqual(stats(c), ["Branded"])
        self.assertNotIn("Damage", [x["SkillComponentID"] for x in c.components])

    def test_actor_and_condition_scopes(self):
        c = parse("駕駛任何類型的機甲時，提升攻擊力、命中與暴擊率。增加自己的移動速度與攻擊速度。")
        self.assertEqual(stats(c), ["Speed", "AS"])
        self.assertTrue(any("機甲" in s for s in c.review))
        c = parse("召喚獸會各自提升他們的能力值與附帶效果：厄俄斯降低受到的傷害，一定機率免疫受到的傷害。")
        self.assertFalse(c.components)
        c = parse("召喚厄俄斯才可以使用。在一定時間內提升自身最大生命值，提升自身與隊友的防禦值、魔法防禦。")
        self.assertEqual(stats(c), ["MaxHP", "DEF", "MDEF"])   # 「防禦值」Data 一律是 DEF
        self.assertEqual([x.get("TargetCount", 0) for x in c.components], [0, -1, -1])
        self.assertFalse(parse("無須吟唱，使用後立即將自己傳送到最近的休息區").components)
        self.assertEqual(stats(parse("10秒內使用任何技能無須吟唱")), ["ChantReduce"])
        self.assertFalse(parse("裝備弓時，提升攻擊力、命中值", False).components)

    def test_multiple_magic_effects(self):
        c = parse("造成神聖屬性傷害，並弱化30%與耗弱20%持續3秒")
        self.assertEqual(stats(c), ["HolyDamage", "Weakened", "MagicShred"])
        self.assertEqual([x.get("EffectValue") for x in c.components], [None, .3, .2])
        c = parse("蠱蟲會造成目標在5秒內收到持續的魔法傷害並耗弱30%持續3.5秒")
        self.assertEqual(stats(c), ["DotDamage", "MagicShred"])
        self.assertEqual([x["EffectDurationTime"] for x in c.components], [5, 3.5])
        self.assertNotIn("EffectValue", c.components[0])
        c = parse("在180秒內，所有造成的物理傷害造成額外10%的魔法傷害，提升屬性傷害增幅15%")
        self.assertEqual(stats(c), ["ElementDamageIncrease"])
        self.assertEqual(c.components[0]["EffectValue"], .15)

    def test_data_limits_and_dual_equipment(self):
        c = parse("可以安裝持有的陷阱，最多安裝20個", False)
        self.assertEqual(stats(c), ["TrapLimit"])
        self.assertEqual(c.components[0]["EffectValue"], 20)
        self.assertEqual(c.numbers[0].field, "EffectValue")
        c = parse("可以安裝持有的地雷，最多安裝20個", False)     # 地雷照陷阱寫（2026-12-21 使用者定）
        self.assertEqual(stats(c), ["TrapLimit"])
        self.assertEqual(c.components[0]["EffectValue"], 20)
        self.assertFalse(parse("安裝陷阱。最多安裝20個", False).components)
        self.assertEqual(parse("可以選擇一項信仰技能作使用", False).components[0]["EffectValue"], 1)
        c = parse("裝備兩把單手劍時，有機率格檔傷害", False)
        self.assertEqual(c.components[0]["ConditionAND"], ["EquipRight_OneHandedSword", "EquipLeft_OneHandedSword"])

    def test_enhance_only_unique_name_in_this_job(self):
        master = {"Job": "Echo", "SkillID": "Echo_13", "Characteristic": False}
        records = [("Echo", "以眼還眼", "Echo_8"), ("Other", "以眼還眼", "Other_1")]
        text = "強化「以眼還眼」，提升20%造成的傷害，並增加可造成傷害的目標"
        c = compose_skill(text, RULES, master, skill_catalog(records))
        self.assertEqual(stats(c), ["EnhanceSkill", "EffectValue"])
        self.assertEqual(c.components[0]["Bonus"], "Echo_8")
        self.assertEqual(c.components[1]["EffectValue"], .2)
        self.assertEqual(c.numbers[0].comp, 1)
        self.assertNotIn("提升20%造成的傷害", [u[2] for u in c.unmatched])     # 認出是強化哪一招，就不再列
        alone = compose("強化「以眼還眼」，提升20%造成的傷害", RULES, master)         # 不知道是哪一招：不當自身增傷
        self.assertFalse(alone.components)
        self.assertIn("提升20%造成的傷害", [u[2] for u in alone.unmatched])
        for name, sid in [("以眼還眼", "Echo_9"), ("以眼還眼", "Echo_13")]:
            dup = skill_catalog(records + [("Echo", name, sid)])
            self.assertFalse(compose_skill(text, RULES, master, dup).components)
        self.assertFalse(compose_skill(text, RULES, master, skill_catalog(records[1:])).components)
        upgrade = compose_skill("升級「以眼還眼」的效果", RULES, master, skill_catalog(records))
        self.assertFalse(upgrade.components)
        self.assertIn("Echo_8", upgrade.review[-1])

    def test_enemy_list_and_delayed_duration(self):
        c = parse("使指定範圍內敵方目標受到暈眩3秒，並降低魔法防禦力，最多五名，持續3秒")
        self.assertEqual(stats(c), ["Stun", "MagicShred"])
        self.assertEqual([x["EffectDurationTime"] for x in c.components], [3, 3])
        self.assertEqual([x["TargetCount"] for x in c.components], [5, 5])
        c = parse("沉默一名敵軍3秒，並使其攻擊速度，移動速度降低5秒")
        self.assertEqual(stats(c), ["Silence", "AtkSlow", "SpeedSlow"])
        self.assertEqual([x["EffectDurationTime"] for x in c.components], [3, 5, 5])
        c = parse("降低20%其攻擊力、魔法攻擊力3秒")
        self.assertEqual(stats(c), ["Weakened"])

    def test_group_time_and_equipment(self):
        c = parse("裝備皮甲時，提升防禦力、魔法防禦、最大生命值，持續180秒")
        self.assertEqual(stats(c), ["DEF", "MDEF", "MaxHP"])
        for x in c.components:
            self.assertEqual(x.get("EffectDurationTime"), 180)
            self.assertEqual(x.get("ConditionOR"), ["EquipArmor_LightArmor"])
        self.assertEqual([n.display for n in c.numbers], ["180秒"])

    def test_different_equipment_scopes(self):
        c = parse("裝備短法杖時，提升3點魔法攻擊力及2點移動速度，裝備長法杖時，提升8點魔法攻擊力", False)
        self.assertEqual([x.get("ConditionOR") for x in c.components],
                         [["EquipWeapon_Stick"], ["EquipWeapon_Stick"], ["EquipWeapon_LongStuff"]])
        self.assertEqual([x.get("EffectValue") for x in c.components], [3, 2, 8])

    def test_unclear_never_guessed_or_leaked(self):
        c = parse("裝備雙手劍時，提升10%物理攻擊力、命中、暴擊率", False)
        self.assertEqual(stats(c), ["Crt"])
        self.assertNotIn("EffectValue", c.components[0])
        self.assertTrue({"物理攻擊力", "命中"} <= {u[2] for u in c.unmatched})
        self.assertEqual(c.components[0].get("ConditionOR"), ["EquipWeapon_TwoHandedSword"])
        c = parse("提升防禦、命中", False)                       # 「防禦」＝DEF；「命中」要看職業，這裡不知道
        self.assertEqual(stats(c), ["DEF"])
        self.assertEqual({u[2] for u in c.unmatched}, {"命中"})

    def test_vague_stats_follow_job_attack_type(self):
        """說明只寫「攻擊力／命中」：照職業攻擊類型；隊伍增益用通用的（對照人工填的 Data）。"""
        knight = {"Job": "Knight", "Characteristic": False, "__attack__": "MeleeATK"}
        c = compose("使用單手近距離武器時提升攻擊力及命中", RULES, knight)
        self.assertEqual(stats(c), ["MeleeATK", "MeleeHit"])
        paladin = {"Job": "Paladin", "Characteristic": True, "__attack__": "MeleeATK"}
        c = compose("180秒內，提升隊友與自身的攻擊力、0.25點攻擊速度", RULES, paladin)
        self.assertEqual(stats(c), ["ATK", "AS"])
        shooter = {"Job": "Shooter", "Characteristic": True, "__attack__": "RemoteATK"}
        c = compose("180秒內，提升自身的命中值、些微提升8點暴擊率", RULES, shooter)
        self.assertEqual(stats(c), ["RemoteHit", "Crt"])
        c = compose("提升攻擊範圍", RULES, {"Characteristic": False, "__attack__": "RemoteATK"})
        self.assertEqual(stats(c), ["IncreaseRemoteDistance"])
        hero = {"Job": "Hero", "Characteristic": True, "__attack__": "MeleeATK"}   # 隊友寫在前一個子句
        c = compose("賦予範圍內所有友方單位在1800秒內，大幅提升攻擊力、防禦值。", RULES, hero)
        self.assertEqual(stats(c), ["ATK", "DEF"])
        c = compose("賦予一名友軍護盾，提升自身攻擊力", RULES, hero)              # 本句寫自身：不算隊伍
        self.assertIn("MeleeATK", stats(c))
        mixed = {"Job": "Battlemage", "Characteristic": False, "__attack__": ""}
        c = compose("提升攻擊力", RULES, mixed)
        self.assertFalse(c.components)
        self.assertTrue(any("不只一種" in r for r in c.review))

    def test_points_and_direction(self):
        c = parse("提升8點防禦力並降低0.25點攻擊速度，增加10%最大生命值", False)
        self.assertEqual(stats(c), ["DEF", "AS", "MaxHP"])
        self.assertEqual([x.get("EffectValue") for x in c.components], [8, -0.25, 0.1])
        self.assertEqual([x.get("AddType") for x in c.components], ["Value", "Value", "Rate"])
        self.assertEqual([n.display for n in c.numbers], ["8點", "0.25點", "10%"])

    def test_points_roundtrip_and_no_duplicate(self):
        t = "提升{8點:PassiveBuff}防禦力、{5點:PassiveBuff#2}格擋，下降{0.25點:PassiveBuff#3}攻擊速度"
        c = parse(t, False)
        self.assertEqual([x.get("EffectValue") for x in c.components], [8, 5, -0.25])
        self.assertEqual(fill_intro(t, {}, c.components, RULES).text, t)
        p = plan_apply({}, list(enumerate(c.components)), c, set(), set(c.components[0]))
        self.assertEqual(p.count(), 0)

    def test_zone_and_number_overlap(self):
        c = parse("造成持續性無屬性傷害，區域持續五秒。")
        self.assertEqual(stats(c), ["PersistentZone", "DotDamage"])
        self.assertEqual(c.components[0].get("EffectDurationTime"), 5)
        self.assertEqual(c.components[1].get("EffectDurationTime"), 5)   # 區域裡的效果秒數＝區域秒數
        self.assertEqual(c.numbers[0].comp, 0)

    def test_zone_seconds_go_to_every_effect_inside(self):
        t = ("指定區域範圍內的所有友軍獲得{35%:HealthOverTime}持續性回復血量的增益效果，範圍內所有敵軍獲得"
             "{55%:DotDamage}持續性減少血量並{50%:Debuff}減少回復量的負面狀態效果，區域持續{30秒:PersistentZone}。")
        c = parse(t)
        self.assertEqual(stats(c), ["PersistentZone", "HealthOverTime", "DotDamage", "Wounded"])
        self.assertEqual([x.get("EffectDurationTime") for x in c.components], [30, 30, 30, 30])
        self.assertEqual(c.components[1].get("EffectValue"), .35)

    def test_reduction_not_attack(self):
        c = parse("受到的任何傷害減低12%，減少受到的控制狀態持續時間", False)
        self.assertEqual(stats(c), ["ReduceDmg", "ReduceCCTime"])
        self.assertEqual(c.components[0].get("EffectValue"), 0.12)

    def test_dragon_mixed_targets(self):
        c = parse("擁有龍鱗的狀態時才可以使用，造成周圍敵人最多8名大量的物理傷害，並暈眩1秒，受到的傷害降低10%，持續3秒")
        self.assertEqual(stats(c), ["Damage", "Stun", "ReduceDmg"])
        self.assertEqual([x.get("TargetCount", 0) for x in c.components], [8, 8, 0])
        self.assertEqual([x.get("EffectDurationTime") for x in c.components], [None, 1, 3])
        self.assertTrue(any("龍鱗" in u[2] for u in c.unmatched))

    def test_local_numbers_and_chance(self):
        c = parse("對三名敵對目標造成150%近距離物理傷害，並有25%的機率附帶1秒暈眩，並破甲25%持續3秒")
        self.assertEqual(stats(c), ["Damage", "Stun", "ArmorBreak"])
        dmg, stun, armor = c.components
        self.assertEqual([x.get("TargetCount") for x in c.components], [3, 3, 3])
        self.assertEqual(dmg["EffectValue"], 1.5)
        self.assertEqual(stun.get("ConditionOR"), ["Random_0.25"])
        self.assertNotIn("EffectValue", stun)
        self.assertEqual(armor["EffectDurationTime"], 3)
        self.assertEqual(armor["EffectValue"], 0.25)

    def test_cooldown_and_stacks_do_not_become_effects(self):
        c = parse("造成傷害並暈眩2.5秒，減少此技能1秒的冷卻時間，最多疊加5次，每觸發一次會消耗魔力")
        self.assertEqual(stats(c), ["Damage", "Stun"])
        self.assertEqual(c.components[1]["EffectDurationTime"], 2.5)
        self.assertEqual([n.display for n in c.numbers], ["2.5秒"])

    def test_multi_hit_not_resource_count(self):
        c = parse("對單一目標造成三次物理傷害，每次消耗1點怒氣")
        self.assertEqual(stats(c), ["Damage", "MultipleDamage", "MultipleDamage"])
        self.assertTrue(all(x.get("TargetCount") == 1 for x in c.components))
        self.assertFalse(any("EffectValue" in x for x in c.components))

    def test_element_heal_and_controls(self):
        self.assertEqual(stats(parse("造成土屬性傷害並震退目標")), ["EarthDamage", "Knockback"])
        self.assertEqual(stats(parse("恢復一名友軍的生命值")), ["Health"])
        self.assertEqual(stats(parse("造成暗屬性魔法傷害，並使目標沈默1秒")), ["DarkDamage", "Silence"])
        self.assertEqual(stats(parse("對目標造成傷害，並會拖拽")), ["Damage", "Vacuum"])

    def test_no_status_from_reference(self):
        self.assertEqual(stats(parse("對處於出血的敵人造成120%傷害")), ["Damage"])
        # 暈眩、緩速、禁錮是觸發條件，不組；觸發本身用 Data 的 InCrowdControl_True
        # 被動技能的受控觸發前面多一列空的 PassiveBuff（標準 Paladin_16；2026-12-18 恢復：遊戲把它當整招開關）
        c = parse("受到暈眩、緩速、禁錮等控制狀態時，降低所受傷害10%", False)
        self.assertEqual(stats(c), ["PassiveBuff", "EventTrigger", "ReduceDmg"])
        self.assertEqual(c.components[1]["ConditionOR"], ["InCrowdControl_True"])

    def test_no_cooldown_in_buff(self):
        c = parse("對一個目標造成物理傷害，並使對手攻擊力降低10%持續5秒，其他正在冷卻的魔法攻擊降低1秒冷卻時間")
        self.assertEqual(stats(c), ["Damage", "Weakened"])
        self.assertEqual(c.components[1].get("EffectDurationTime"), 5)

    def test_fullwidth_and_sentence(self):
        c = parse("提升８點防禦力。移動速度不受影響。造成１５０％傷害，暈眩０．５秒")
        self.assertEqual(stats(c), ["DEF", "Damage", "Stun"])
        self.assertEqual([n.display for n in c.numbers], ["８點", "１５０％", "０．５秒"])
        self.assertEqual(c.components[1].get("EffectValue"), 1.5)

    def test_target_and_value_do_not_jump_after_period(self):
        c = parse("對一名敵人造成傷害。持續5秒")
        self.assertNotIn("EffectDurationTime", c.components[0])

    def test_explicit_attributes(self):
        c = parse("提升近距離物理攻擊力、遠距離命中、魔法命中、最大生命、最大魔力、智慧", False)
        self.assertEqual(stats(c), ["MeleeATK", "RemoteHit", "MageHit", "MaxHP", "MaxMP", "INT"])


    def test_chance_must_not_become_damage(self):
        c = parse("造成150%傷害，25%機率，附帶1秒暈眩")
        self.assertEqual(c.components[1].get("ConditionOR"), ["Random_0.25"])
        self.assertNotIn("ConditionOR", c.components[0])

    def test_multi_hit_reference(self):
        c = parse("給予八次{110%:Damage}傷害")
        self.assertEqual(len(c.components), 8)
        self.assertEqual(c.components[0].get("EffectValue"), 1.1)
        self.assertEqual(c.numbers[0].comp, 0)
        self.assertEqual(len(parse("對目標降下4次詛咒並造成4次傷害").components), 4)

    def test_grouped_debuff(self):
        c = parse("使其攻擊速度、移動速度降低25%，持續5秒")
        self.assertEqual(stats(c), ["AtkSlow", "SpeedSlow"])
        for x in c.components:
            self.assertEqual(x.get("EffectDurationTime"), 5)
            self.assertEqual(x.get("EffectValue"), .25)

    def test_cancelled_field_never_generates_zero_placeholder(self):
        c = parse("造成150%傷害")
        p = plan_apply({}, [], c, set(), {"EffectValue"})
        p.comps[0].changes[0].checked = False
        self.assertEqual(convert_intro(c.text, p, []), c.text)

    def test_no_permanent_seconds_and_no_repeat(self):
        rows = [dict(SkillComponentID="ContinuanceBuff", InfluenceStatus=s, EffectDurationTime=-1)
                for s in ("DEF", "AS")]
        raw = "提升防禦力、攻擊速度"
        self.assertEqual(fill_intro(raw, {"Characteristic": True}, rows, RULES).text, raw)
        for row in rows:
            row["EffectDurationTime"] = 10
        res = fill_intro(raw, {"Characteristic": True}, rows, RULES)
        self.assertEqual(res.text.count("持續"), 1)
        self.assertEqual(fill_intro(res.text, {"Characteristic": True}, rows, RULES).text, res.text)

    def test_placeholder_ref_picks_its_component(self):
        # 「{3點:PassiveBuff#2}」照佔位符給第 2 個（標準 Chaser_15）：不再和語句位置衝突
        raw = "提升{3點:PassiveBuff#2}最大生命、生命回復量"
        rows = [dict(SkillComponentID="PassiveBuff", InfluenceStatus=s, EffectValue=v, AddType="Value")
                for s, v in (("MaxHP", 0), ("HP_Recovery", 3))]
        c = parse(raw, False)
        self.assertEqual([x.get("EffectValue") for x in c.components], [None, 3])
        p = plan_apply({}, list(enumerate(rows)), c, set(), set(rows[0]))
        self.assertFalse(p.errors)
        self.assertFalse(any(ch.checked for cp in p.comps for ch in cp.changes))

    def test_conditional_and_immunity_are_not_attacks(self):
        self.assertEqual(parse("若時間內造成傷害重新刷新，此增益效果持續180秒").components, [])
        self.assertNotIn("Health", stats(parse("無法受到任何回復血量效果")))
        self.assertNotIn("Stun", stats(parse("免疫暈眩")))

    def test_explicit_receiver_new_rows_only(self):
        c = parse("對一名敵人造成傷害並暈眩1秒")
        cols = {"EffectValue", "InfluenceStatus", "EffectReceive", "TargetCount", "EffectDurationTime"}
        p = plan_apply({}, [], c, set(), cols)
        self.assertEqual([[x.new for x in cp.changes if x.field == "EffectReceive"] for cp in p.comps],
                         [["-1"], ["-1"]])
        old = [(i, dict(row, EffectReceive=0)) for i, row in enumerate(c.components)]
        self.assertFalse(any(ch.field == "EffectReceive" for cp in plan_apply({}, old, c, set(), cols).comps
                             for ch in cp.changes))

    def test_named_attacks_and_event_type(self):
        c = parse("對單一目標在短時間內進行20次物理傷害")
        self.assertEqual(stats(c), ["Damage"] + ["MultipleDamage"] * 19)
        c = parse("任何遠距離物理攻擊有15%機率附帶中毒")
        # 主動技能、觸發在最前面：前面多一個時效 -1 的 ContinuanceBuff（標準 Hunter_10、Chaser_10）
        self.assertEqual(stats(c), ["ContinuanceBuff", "EventTrigger", "Poisoned"])
        self.assertEqual(c.components[0]["EffectDurationTime"], -1)
        self.assertEqual(c.components[1]["ConditionOR"], ["OnHit_RemoteDamage"])
        self.assertEqual(c.components[2]["ConditionOR"], ["Random_0.15"])
        c = parse("任何物理攻擊有15%機率造成出血")
        self.assertNotIn("ConditionOR", c.components[0])
        self.assertTrue(c.review)

    def test_unresolved_conditions_not_invented(self):
        c = parse("當持有此負面技能的目標，降低異常狀態抗性持續3秒，若時間內造成傷害重新刷新，此增益效果持續180秒")
        self.assertEqual(c.components, [])
        self.assertTrue(c.review)

    def test_multiple_numbers_no_overwriting(self):
        c = parse("提升10點物理防禦、5點格擋，降低0.3點移動速度", False)
        self.assertEqual([x["EffectValue"] for x in c.components], [10, 5, -.3])
        c = parse("造成120%傷害並附帶1秒暈眩，20%機率造成出血持續2秒")
        self.assertEqual([x.get("EffectDurationTime") for x in c.components], [None, 1, 2])
        self.assertEqual(c.components[-1]["ConditionOR"], ["Random_0.2"])

    def test_two_sentences_and_timed_effect(self):
        c = parse("180秒內，提升防禦力。提升移動速度", False)
        self.assertEqual([x["SkillComponentID"] for x in c.components], ["ContinuanceBuff", "PassiveBuff"])
        self.assertNotIn("EffectDurationTime", c.components[1])

    def test_chance_and_existing_conditions_safe(self):
        c = parse("裝備皮甲時，提升防禦力", False)
        row = dict(c.components[0], ConditionOR=["EquipArmor_HeavyArmor"])
        p = plan_apply({}, [(0, row)], c, set(), set(row))
        self.assertFalse(any(ch.checked for cp in p.comps for ch in cp.changes))

    def test_no_ref_for_missing_column(self):
        c = parse("造成150%傷害")
        p = plan_apply({}, [], c, set(), {"SkillComponentID"})
        self.assertTrue(p.errors)
        self.assertEqual(convert_intro(c.text, p, []), c.text)

    def test_shared_target_word_keeps_separate_number_slots(self):
        # 「並使其攻擊速度，移動速度降低」：「其」只算第一個的名稱開頭，第二個從「移動速度」前補（標準 Prophet_11）
        raw = "沉默一名敵軍3秒，並使其攻擊速度，移動速度降低5秒。"
        c = parse(raw)
        self.assertEqual(len({a[0] for a in c.anchors}), 3)
        rows = [dict(SkillComponentID="CrowdControl", InfluenceStatus="Silence", EffectDurationTime=3, EffectReceive=1, TargetCount=1),
                dict(SkillComponentID="Debuff", InfluenceStatus="SpeedSlow", EffectValue=.25, EffectDurationTime=5, AddType="Rate", EffectReceive=1, TargetCount=1),
                dict(SkillComponentID="Debuff", InfluenceStatus="AtkSlow", EffectValue=.25, EffectDurationTime=5, AddType="Rate", EffectReceive=1, TargetCount=1)]
        text = fill_intro(raw, {}, rows, RULES).text
        self.assertNotIn("}{", text)
        again = parse(text)
        self.assertEqual(sorted(x.get("EffectValue") for x in again.components if x["SkillComponentID"] == "Debuff"), [.25, .25])
        self.assertFalse(again.review, again.review)

    def test_commas_in_stat_list(self):
        c = parse("提升10點防禦力，5點格擋，持續180秒")
        self.assertEqual([x.get("EffectDurationTime") for x in c.components], [180, 180])
        c = parse("降低對方攻擊速度15%，移動速度20%，持續5秒")
        self.assertEqual(stats(c), ["AtkSlow", "SpeedSlow"])
        self.assertEqual([x.get("EffectDurationTime") for x in c.components], [5, 5])

    def test_unit_spacing_keeps_original_offsets(self):
        from hlo_skill_intro.intro_placeholders import sync_text
        raw = "提升 ８ 點防禦力、 10 % 最大生命值"
        c = parse(raw, False)
        self.assertEqual([x.get("EffectValue") for x in c.components], [8, .1])
        p = plan_apply({}, [], c, set(), set(c.components[0]))
        wrapped = convert_intro(raw, p, [])
        self.assertIn("{10 %:PassiveBuff#2}", wrapped)
        self.assertEqual(sync_text(wrapped, {}, c.components).text, wrapped)

    def test_header_verb_does_not_steal_chance(self):
        c = parse("攻擊時有15%機率造成150%火屬性傷害並附帶2秒暈眩")
        self.assertEqual(c.components[0].get("ConditionOR"), ["Random_0.15"])
        self.assertNotIn("ConditionOR", c.components[1])

    def test_self_damage_not_enemy(self):
        c = parse("對自己造成120%傷害")
        p = plan_apply({}, [], c, set(), {"EffectReceive","EffectValue","TargetCount"})
        self.assertNotIn("-1", [ch.new for ch in p.comps[0].changes if ch.field == "EffectReceive"])

    def test_numbers_after_name_follow_notes(self):
        """灼傷寫「附帶12點灼傷」（使用者 12-16 改，原本筆記寫法「灼傷12」）；擊退寫「擊退目標x距離」（使用者 12-15 確認）。"""
        comps = [{"SkillComponentID": "ElementDamage", "InfluenceStatus": "FireDamage", "EffectValue": 1.4},
                 {"SkillComponentID": "Debuff", "InfluenceStatus": "Scorched", "EffectValue": 12,
                  "EffectDurationTime": 5, "ConditionOR": ["Random_0.15"]}]
        r = fill_intro("造成{140%:ElementDamage}火屬性傷害，並有15%機率附帶灼傷，持續5秒", {}, comps, RULES)
        self.assertIn("附帶{12點:Debuff}灼傷，持續{5秒:Debuff}", r.text)
        self.assertEqual(parse(r.text).components[1].get("EffectValue"), 12)
        comps = [{"SkillComponentID": "Damage", "EffectValue": 1.4},
                 {"SkillComponentID": "CrowdControl", "InfluenceStatus": "Knockback", "EffectValue": 5.4}]
        r = fill_intro("造成{140%:Damage}傷害並擊退目標", {}, comps, RULES)
        self.assertEqual(r.text, "造成{140%:Damage}傷害並擊退目標{5.4距離:CrowdControl.EffectValue}")
        self.assertEqual(parse(r.text).components[1].get("EffectValue"), 5.4)

    def test_names_before_action_get_number_after_action(self):
        """「並使其攻擊速度，移動速度降低5秒」：屬性在前、降低在後 → 數字放降低後面，同值只寫一次，屬性之間改「、」（使用者 12-16）。"""
        comps = [{"SkillComponentID": "CrowdControl", "InfluenceStatus": "Silence", "EffectDurationTime": 3},
                 {"SkillComponentID": "Debuff", "InfluenceStatus": "SpeedSlow", "AddType": "Rate", "EffectValue": 0.25,
                  "EffectDurationTime": 5},
                 {"SkillComponentID": "Debuff", "InfluenceStatus": "AtkSlow", "AddType": "Rate", "EffectValue": 0.25,
                  "EffectDurationTime": 5}]
        r = fill_intro("沉默一名敵軍{3秒:CrowdControl}，並使其攻擊速度，移動速度降低{5秒:Debuff#2}。", {}, comps, RULES)
        self.assertEqual(r.text, "沉默一名敵軍{3秒:CrowdControl}，並使其攻擊速度、移動速度降低{25%:Debuff#2}，持續{5秒:Debuff#2}。")
        back = parse(r.text).components
        self.assertEqual([(x["InfluenceStatus"], x.get("EffectValue")) for x in back[1:]],
                         [("AtkSlow", 0.25), ("SpeedSlow", 0.25)])
        self.assertEqual(fill_intro(r.text, {}, comps, RULES).text, r.text)          # 再補一次不會重複

    def test_names_before_action_different_values_stay_before_names(self):
        """並列屬性數字不同：照舊放各名稱前（拆說明不認得「分別」），拆回來數字要對。"""
        comps = [{"SkillComponentID": "Debuff", "InfluenceStatus": "SpeedSlow", "AddType": "Rate", "EffectValue": 0.1,
                  "EffectDurationTime": 5},
                 {"SkillComponentID": "Debuff", "InfluenceStatus": "AtkSlow", "AddType": "Rate", "EffectValue": 0.25,
                  "EffectDurationTime": 5}]
        r = fill_intro("使其攻擊速度，移動速度降低{5秒:Debuff#2}。", {}, comps, RULES)
        self.assertEqual(r.text, "使{25%:Debuff#2}其攻擊速度、{10%:Debuff}移動速度降低{5秒:Debuff#2}。")
        back = parse(r.text).components
        self.assertEqual([(x["InfluenceStatus"], x.get("EffectValue")) for x in back],
                         [("AtkSlow", 0.25), ("SpeedSlow", 0.1)])

    def test_number_right_after_action_word_inside_name(self):
        """名稱本身是動作詞開頭（減少回復量、降低在煙霧中…）：數字放動作詞後面（使用者 12-16：Priest_16、Chaser_12）。"""
        comps = [{"SkillComponentID": "PersistentZone", "EffectDurationTime": 30},
                 {"SkillComponentID": "HealthOverTime", "InfluenceStatus": "MageATK", "AddType": "Rate", "EffectValue": 0.35,
                  "EffectDurationTime": 30},
                 {"SkillComponentID": "DotDamage", "InfluenceStatus": "MageATK", "AddType": "Rate", "EffectValue": 0.55,
                  "EffectDurationTime": 30},
                 {"SkillComponentID": "Debuff", "InfluenceStatus": "Wounded", "AddType": "Rate", "EffectValue": 0.5,
                  "EffectDurationTime": 30}]
        raw = ("指定區域範圍內的所有友軍獲得持續性回復血量的增益效果，範圍內所有敵軍獲得持續性減少血量並減少回復量的負面狀態效果，"
               "區域持續{30秒:PersistentZone}。")
        r = fill_intro(raw, {}, comps, RULES)
        self.assertEqual(r.text, "指定區域範圍內的所有友軍獲得{35%:HealthOverTime}持續性回復血量的增益效果，範圍內所有敵軍獲得"
                                 "{55%:DotDamage}持續性減少血量並減少{50%:Debuff}回復量的負面狀態效果，區域持續{30秒:PersistentZone}。")
        back = parse(r.text).components
        self.assertEqual([(x["SkillComponentID"], x.get("EffectValue")) for x in back[1:]],
                         [("HealthOverTime", 0.35), ("DotDamage", 0.55), ("Debuff", 0.5)])
        self.assertEqual(fill_intro(r.text, {}, comps, RULES).text, r.text)
        comps = [{"SkillComponentID": "PersistentZone", "EffectDurationTime": 3},
                 {"SkillComponentID": "ContinuanceBuff", "InfluenceStatus": "AbsoluteAvoid", "AddType": "Rate",
                  "EffectValue": 0.15, "EffectDurationTime": 1}]
        r = fill_intro("施放煙霧，持續{3秒:PersistentZone}，降低在煙霧中友軍受到的攻擊命中率", {"Characteristic": True},
                       comps, RULES)                              # Chaser_12 是主動技
        self.assertEqual(r.text, "施放煙霧，持續{3秒:PersistentZone}，降低{15%:ContinuanceBuff}在煙霧中友軍受到的攻擊命中率，"
                                 "持續{1秒:ContinuanceBuff}")
        self.assertEqual(parse(r.text).components[1].get("EffectValue"), 0.15)

    def test_number_replaces_degree_word_inside_damage_name(self):
        """「造成持續性的大量火屬性魔法傷害」：數字換掉名稱裡的「大量」（使用者 12-16：Magister_15）。"""
        comps = [{"SkillComponentID": "DotDamage", "InfluenceStatus": "FireDamage", "AddType": "Rate", "EffectValue": 1.225,
                  "EffectDurationTime": 3}]
        r = fill_intro("對指定範圍內所有敵軍造成持續性的大量火屬性魔法傷害，持續{3秒:DotDamage}", {}, comps, RULES)
        self.assertEqual(r.text, "對指定範圍內所有敵軍造成持續性的{122.5%:DotDamage}火屬性魔法傷害，持續{3秒:DotDamage}")
        back = parse(r.text).components
        self.assertEqual([(x["SkillComponentID"], x.get("InfluenceStatus"), x.get("EffectValue")) for x in back],
                         [("DotDamage", "FireDamage", 1.225)])

    def test_number_after_action_word_before_name(self):
        """「降低其攻擊力、魔法攻擊力」：數字緊接在動作詞後面；秒數緊接屬性名稱改成「，持續3秒」（使用者 12-16：Prophet_8）。"""
        comps = [{"SkillComponentID": "Debuff", "InfluenceStatus": "Weakened", "AddType": "Rate", "EffectValue": 0.2,
                  "EffectDurationTime": 3}]
        want = "降低{20%:Debuff}其攻擊力、魔法攻擊力，持續{3秒:Debuff}。"
        self.assertEqual(fill_intro("降低其攻擊力、魔法攻擊力。", {}, comps, RULES).text, want)
        self.assertEqual(fill_intro("降低{20%:Debuff}其攻擊力、魔法攻擊力{3秒:Debuff}。", {}, comps, RULES).text, want)
        self.assertEqual(parse(want).components[0].get("EffectValue"), 0.2)
        self.assertEqual(fill_intro(want, {}, comps, RULES).text, want)
        # 沒有數值的控制效果「暈眩3秒」照舊，不加「持續」
        cc = [{"SkillComponentID": "CrowdControl", "InfluenceStatus": "Stun", "EffectDurationTime": 3}]
        self.assertEqual(fill_intro("使目標暈眩{3秒:CrowdControl}。", {}, cc, RULES).text, "使目標暈眩{3秒:CrowdControl}。")
        # 數字是機率不是數值（Magister_9「15%機率使目標凍結3秒」）、已經有「維持」（Berserker_16）：都不加
        cc = [{"SkillComponentID": "CrowdControl", "InfluenceStatus": "Freeze", "EffectDurationTime": 3,
               "ConditionOR": ["Random_0.15"]}]
        raw = "並有{15%:CrowdControl.ConditionOR.Random}機率使目標凍結{3秒:CrowdControl}。"
        self.assertEqual(fill_intro(raw, {}, cc, RULES).text, raw)
        buff = [{"SkillComponentID": "ContinuanceBuff", "InfluenceStatus": "ATK", "AddType": "Value", "EffectValue": 10,
                 "EffectDurationTime": 1.5}]
        raw = "提高{10點:ContinuanceBuff}攻擊力，脫離戰鬥狀態後維持{1.5秒:ContinuanceBuff}"
        self.assertEqual(fill_intro(raw, {}, buff, RULES).text, raw)

    def test_parallel_names_with_different_values_keep_own_numbers(self):
        """「提升攻擊力、命中」數值不同：各自放名稱前，第二個不能擠到「提升」後面（Archer_4、Knight_6）。"""
        bow = ["EquipWeapon_LongBow"]
        comps = [{"SkillComponentID": "PassiveBuff", "InfluenceStatus": "RemoteATK", "AddType": "Value", "EffectValue": 2,
                  "ConditionOR": bow},
                 {"SkillComponentID": "PassiveBuff", "InfluenceStatus": "RemoteHit", "AddType": "Value", "EffectValue": 3,
                  "ConditionOR": bow}]
        from hlo_skill_intro.intro_rules import ATTACK_KEY
        r = fill_intro("裝備弓時，些微提升攻擊力、命中值", {"Characteristic": False, "Job": "Archer", ATTACK_KEY: "RemoteATK"},
                       comps, RULES)
        self.assertEqual(r.text, "裝備弓時，提升{2點:PassiveBuff}攻擊力、{3點:PassiveBuff#2}命中值")
        buff = [{"SkillComponentID": "ContinuanceBuff", "InfluenceStatus": s, "AddType": "Value", "EffectValue": v,
                 "EffectDurationTime": 180} for s, v in (("ATK", 8), ("AS", 0.25), ("Speed", 0.5))]
        raw = ("{180秒:ContinuanceBuff}內，提升隊友與自身的攻擊力、{0.25點:ContinuanceBuff#2}攻擊速度、"
               "{0.5點:ContinuanceBuff#3}移動速度")
        r = fill_intro(raw, {"Characteristic": True, "Job": "Paladin"}, buff, RULES)
        # 第一個名稱前面隔著修飾字：數字放「提升」後（使用者 12-16 規則）
        self.assertEqual(r.text, "{180秒:ContinuanceBuff}內，提升{8點:ContinuanceBuff}隊友與自身的攻擊力、"
                                 "{0.25點:ContinuanceBuff#2}攻擊速度、{0.5點:ContinuanceBuff#3}移動速度")

    def test_word_with_own_slot_keeps_its_position(self):
        """「提升刺擊的傷害」數字放「提升」後（Praetorian_8；12-15 原本放詞後，使用者 12-16 改）。"""
        e = {"SkillComponentID": "EnhanceSkill"}
        comps = [e, {"SkillComponentID": "PassiveBuff", "InfluenceStatus": "EffectValue", "AddType": "Rate",
                     "EffectValue": 0.1}, dict(e),
                 {"SkillComponentID": "PassiveBuff", "InfluenceStatus": "HitReduceSec", "AddType": "Value",
                  "EffectValue": 0.5},
                 {"SkillComponentID": "PassiveBuff", "InfluenceStatus": "HitReduceSecMax", "AddType": "Value",
                  "EffectValue": 5}]
        raw = ("提升刺擊的傷害，若使用衝鋒刺擊，每擊中1名目標減少{0.5秒:PassiveBuff#2.EffectValue}冷卻時間，"
               "最多{5秒:PassiveBuff#3.EffectValue}")
        # 詞庫照同職業技能名稱找 ID（2026-12-17 起不寫死 Praetorian_1）
        m = {"Characteristic": False, "Job": "Praetorian", SKILLS_KEY: {"刺擊": {"Praetorian_1"}, "衝鋒刺擊": {"Praetorian_7"}}}
        r = fill_intro(raw, m, comps, RULES)
        self.assertTrue(r.text.startswith("提升{10%:PassiveBuff}刺擊的傷害，"), r.text)   # 使用者 12-16 改：數字放提升後
        back = compose(r.text, RULES, m).components[1]
        self.assertEqual((back.get("EffectValue"), back.get("AddType")), (0.1, "Rate"))

    def test_dot_number_written_as_points_after_action(self):
        """出血／中毒／灼傷的每秒傷害：「附帶12點灼傷」，跟「15點出血」同一種寫法（使用者 12-16）。"""
        comps = [{"SkillComponentID": "Debuff", "InfluenceStatus": "Scorched", "EffectValue": 12, "EffectDurationTime": 5,
                  "ConditionOR": ["Random_0.15"]}]
        r = fill_intro("並有{15%:Debuff.ConditionOR.Random}機率附帶灼傷，持續{5秒:Debuff}", {"Characteristic": True},
                       comps, RULES)
        self.assertEqual(r.text, "並有{15%:Debuff.ConditionOR.Random}機率附帶{12點:Debuff}灼傷，持續{5秒:Debuff}")
        self.assertEqual(parse(r.text).components[0].get("EffectValue"), 12)

    def test_trap_time_reduction_in_seconds_after_action(self):
        """安裝陷阱的時間縮短：單位是秒、放在「縮短」後面（使用者 12-16：Hunter_9）。"""
        comps = [{"SkillComponentID": "ContinuanceBuff", "InfluenceStatus": "ReducePlaceTrapTime", "AddType": "Value",
                  "EffectValue": 0.25, "EffectDurationTime": -1, "Bonus": "FaithSlot"}]
        r = fill_intro("安裝陷阱的時間縮短", {"Characteristic": True, "Job": "Hunter"}, comps, RULES)
        self.assertEqual(r.text, "安裝陷阱的時間縮短{0.25秒:ContinuanceBuff.EffectValue}")
        self.assertEqual(parse(r.text).components[0].get("EffectValue"), 0.25)

    def test_number_after_action_that_follows_name(self):
        """「攻擊範圍增加」：名稱後面緊接動作詞、接著句子結束 → 數字放動作詞後（使用者 12-16：Shooter_1、Marksman_1）。"""
        from hlo_skill_intro.intro_rules import ATTACK_KEY
        m = {"Characteristic": False, "Job": "Shooter", ATTACK_KEY: "RemoteATK"}
        comps = [{"SkillComponentID": "PassiveBuff", "InfluenceStatus": "IncreaseRemoteDistance", "AddType": "Value",
                  "EffectValue": 4}]
        r = fill_intro("攻擊範圍增加", m, comps, RULES)
        self.assertEqual(r.text, "攻擊範圍增加{4點:PassiveBuff}")
        self.assertEqual(compose(r.text, RULES, m).components[0].get("EffectValue"), 4)     # 攻擊範圍依職業：要帶攻擊類型
        comps += [{"SkillComponentID": "PassiveBuff", "InfluenceStatus": "Crt", "AddType": "Value", "EffectValue": 15}]
        r = fill_intro("攻擊範圍提升，並增加{15:PassiveBuff#2.EffectValue}%暴擊率", m, comps, RULES)
        self.assertEqual(r.text, "攻擊範圍提升{4點:PassiveBuff}，並增加{15:PassiveBuff#2.EffectValue}%暴擊率")

    def test_rewritten_sentences_keep_their_data(self):
        """使用者 12-16 改寫的三招：數字位置對、拆回的資料跟原本一樣。"""
        m = {"Characteristic": False, "Job": "Magister"}
        comps = [{"SkillComponentID": "ContinuanceBuff", "InfluenceStatus": "ChantReduce", "AddType": "Value",
                  "EffectValue": 1, "EffectDurationTime": 10}]
        r = fill_intro("{10秒:ContinuanceBuff}內使用任何技能無須吟唱。", m, comps, RULES)
        self.assertEqual(r.text, "{10秒:ContinuanceBuff}內使用任何技能無須吟唱。")      # 1＝全部縮減，不寫數字
        back = compose(r.text, RULES, m).components[0]
        self.assertEqual((back.get("EffectValue"), back.get("AddType")), (1, "Value"))
        m = {"Characteristic": False, "Job": "Paladin"}
        comps = [{"SkillComponentID": "ContinuanceBuff", "InfluenceStatus": "HolyDamage", "AddType": "Value",
                  "EffectValue": 3, "EffectDurationTime": 180, "ConditionOR": ["EquipWeapon_HeavyShield"]}]
        r = fill_intro("裝備重盾時，{180秒:ContinuanceBuff}內，自身所有傷害附帶神聖屬性傷害", m, comps, RULES)
        self.assertEqual(r.text, "裝備重盾時，{180秒:ContinuanceBuff}內，自身所有傷害附帶{3點:ContinuanceBuff}神聖屬性傷害")
        back = compose(r.text, RULES, m).components
        self.assertEqual([(x["SkillComponentID"], x.get("InfluenceStatus"), x.get("ConditionOR")) for x in back],
                         [("ContinuanceBuff", "HolyDamage", ["EquipWeapon_HeavyShield"])])
        m = {"Characteristic": False, "Job": "Rogue", SKILLS_KEY: {"突刺": {"Rogue_1"}}}     # 突刺＝Rogue_1 的技能名稱
        back = compose("強化突刺，從背後對敵對目標使用突刺時，額外造成{35%:Damage}傷害", RULES, m).components
        self.assertEqual([(x["SkillComponentID"], x.get("Bonus"), x.get("ConditionOR")) for x in back],
                         [("EnhanceSkill", "Rogue_1", None), ("Damage", None, ["FaceTarget_Back"])])

    def test_double_damage_adds_one_more_copy_of_this_hit(self):
        """「兩倍傷害」＝再加一份這一下的傷害（RatioPrev_1，比照 Assassin_14 的 RatioPrev_0.5），不寫數字（使用者 12-16）。"""
        m = {"Characteristic": False, "Job": "Assassin"}
        comps = [{"SkillComponentID": "Damage", "EffectValue": 1.55, "Bonus": "Crt_1"},
                 {"SkillComponentID": "Damage", "EffectValue": 0, "Bonus": "RatioPrev_1", "ConditionOR": ["Random_0.3"]}]
        r = fill_intro("造成{155%:Damage}物理傷害，此傷害必定暴擊，並有機率造成兩倍傷害", m, comps, RULES)
        self.assertEqual(r.text, "造成{155%:Damage}物理傷害，此傷害必定暴擊，並有{30%:Damage#2.ConditionOR.Random}機率造成兩倍傷害")
        back = compose(r.text, RULES, m).components[1]
        self.assertEqual((back.get("Bonus"), back.get("EffectValue"), back.get("ConditionOR")), ("RatioPrev_1", None, ["Random_0.3"]))

    def test_each_hit_is_a_ratio_of_the_previous_hit(self):
        """「之後每一段是前一段的110%」：每段 MultipleDamage 都是 RatioPrev（使用者 12-16：每段增加一律改 RatioPrev）。"""
        r = compose("對一名敵方目標造成{110%:Damage}物理傷害，最多3次，之後每一段是前一段的{110%:MultipleDamage.Bonus.RatioPrev}", RULES)
        self.assertEqual([(x["SkillComponentID"], x.get("EffectValue"), x.get("Bonus")) for x in r.components],
                         [("Damage", 1.1, None), ("MultipleDamage", None, "RatioPrev_1.1"), ("MultipleDamage", None, "RatioPrev_1.1")])
        r = compose("造成{120%:Damage}物理傷害，最多五次，之後每一次是前一次的{115%:MultipleDamage.Bonus.RatioPrev}。", RULES)
        self.assertEqual([x.get("Bonus") for x in r.components if x["SkillComponentID"] == "MultipleDamage"], ["RatioPrev_1.15"] * 4)

    def test_degree_word_before_action_removed_when_number_added(self):
        """「些微提升魔法攻擊力」補上數字後「些微」拿掉：不要程度詞，只要數字（使用者 12-16：Monk_7）。"""
        comps = [{"SkillComponentID": "PassiveBuff", "InfluenceStatus": "MageATK", "AddType": "Value", "EffectValue": 3,
                  "ConditionOR": ["EquipWeapon_Stick"]}]
        r = fill_intro("裝備單手法杖時，些微提升魔法攻擊力", {"Characteristic": False, "Job": "Monk"}, comps, RULES)
        self.assertEqual(r.text, "裝備單手法杖時，提升{3點:PassiveBuff}魔法攻擊力")

    def test_slot_after_speed_up_word(self):
        """「並加快攻擊技能的動畫」：數字放「加快」後（使用者 12-16：Swashbuckler_10）。"""
        comps = [{"SkillComponentID": "ContinuanceBuff", "InfluenceStatus": "AS", "AddType": "Value", "EffectValue": 0.15,
                  "EffectDurationTime": 180},
                 {"SkillComponentID": "ContinuanceBuff", "InfluenceStatus": "AccelerateSkillAnim", "AddType": "Value",
                  "EffectValue": 0.2, "EffectDurationTime": 180}]
        raw = "{180秒:ContinuanceBuff}內，提升{0.15點:ContinuanceBuff}攻擊速度，並加快攻擊技能的動畫"
        r = fill_intro(raw, {"Characteristic": True, "Job": "Swashbuckler"}, comps, RULES)
        self.assertEqual(r.text, "{180秒:ContinuanceBuff}內，提升{0.15點:ContinuanceBuff}攻擊速度，並加快"
                                 "{0.2點:ContinuanceBuff#2}攻擊技能的動畫")
        # 數字夾在詞中間：拆回時單位也要讀（點 → AddType Value），不能只有數值
        back = parse(r.text).components[1]
        self.assertEqual((back.get("EffectValue"), back.get("AddType")), (0.2, "Value"))

    def test_duration_right_after_value_number_gets_lead(self):
        """「並附帶破甲15%2秒」兩個數字黏在一起 → 「，持續2秒」（使用者 12-16：Praetorian_1）。"""
        comps = [{"SkillComponentID": "Damage", "EffectValue": 1.5},
                 {"SkillComponentID": "Debuff", "InfluenceStatus": "ArmorBreak", "AddType": "Rate", "EffectValue": 0.15,
                  "EffectDurationTime": 2}]
        raw = "造成{150%:Damage}物理傷害，並附帶{15%:Debuff}破甲{2秒:Debuff}"
        self.assertEqual(fill_intro(raw, {"Characteristic": True}, comps, RULES).text,
                         "造成{150%:Damage}物理傷害，並附帶{15%:Debuff}破甲，持續{2秒:Debuff}")
        raw = "造成{150%:Damage}物理傷害，並附帶破甲{15%:Debuff}{2秒:Debuff}"
        self.assertTrue(fill_intro(raw, {"Characteristic": True}, comps, RULES).text.endswith("{15%:Debuff}，持續{2秒:Debuff}"))

    def test_counter_attack_written_as_damage_with_attack_type(self):
        """反擊＝一次攻擊：寫成「反擊，造成100%近距離物理傷害」，類型照技能／職業的攻擊類型（使用者 12-16）。"""
        from hlo_skill_intro.intro_rules import ATTACK_KEY
        comps = [{"SkillComponentID": "EventTrigger", "ConditionOR": ["OnBlock"]},
                 {"SkillComponentID": "Damage", "EffectValue": 1.0, "ConditionOR": ["Random_0.5"]}]
        raw = "格檔後有機率造成反擊"
        for mode, word in [("MeleeATK", "近距離物理"), ("MageATK", "魔法"), ("", "")]:
            r = fill_intro(raw, {"Job": "Swashbuckler", ATTACK_KEY: mode}, comps, RULES)
            self.assertEqual(r.text, f"格檔後有{{50%:Damage.ConditionOR.Random}}機率反擊，造成{{100%:Damage}}{word}傷害")
        back = parse(r.text, active=False).components             # Swashbuckler_7 是被動技
        self.assertEqual([x["SkillComponentID"] for x in back], ["EventTrigger", "Damage"])
        # 50% 是反擊的機率：放在反擊傷害上（跟資料一樣）。觸發條件寫 Random_ 遊戲不認得、永遠不觸發
        self.assertEqual(back[0]["ConditionOR"], ["OnBlock"])
        self.assertEqual(back[1]["ConditionOR"], ["Random_0.5"])
        self.assertEqual(back[1].get("EffectValue"), 1)

    def test_percent_point_statuses_write_percent(self):
        """格擋、暴擊率、異常抗性：資料存 Value、1 就是 1%，說明寫 %（使用者 12-15、12-16 確認）。"""
        self.assertEqual(RULES.percent_points(), frozenset({"BlockRate", "Crt", "DisorderResistance"}))
        for cid, st, word in [("PassiveBuff", "Crt", "暴擊率"), ("ContinuanceBuff", "Crt", "暴擊率"),
                              ("ContinuanceBuff", "DisorderResistance", "異常抗性")]:
            comps = [{"SkillComponentID": cid, "InfluenceStatus": st, "AddType": "Value", "EffectValue": 12}]
            pre = "180秒內，" if cid == "ContinuanceBuff" else ""          # 持續型要寫秒數才組得出來
            r = fill_intro(f"{pre}提升{word}", {}, comps, RULES)
            self.assertIn(f"提升{{12:{cid}.EffectValue}}%{word}", r.text)
        comps = [{"SkillComponentID": "PassiveBuff", "InfluenceStatus": "Avoid", "AddType": "Value", "EffectValue": 12}]
        self.assertEqual(fill_intro("提升迴避值", {}, comps, RULES).text, "提升{12點:PassiveBuff}迴避值")   # 迴避是點數

    def test_threat_and_trail_speed_get_numbers(self):
        comps = [{"SkillComponentID": "Health", "EffectValue": 1.25},
                 {"SkillComponentID": "Utility", "InfluenceStatus": "Threat", "AddType": "Value", "EffectValue": 10}]
        r = fill_intro("回復一名友軍的{125%:Health}生命值，小量提升怪物的仇恨值", {}, comps, RULES)
        self.assertEqual(r.text, "回復一名友軍的{125%:Health}生命值，提升怪物的{10點:Utility}仇恨值")
        self.assertEqual(parse(r.text).components[1].get("EffectValue"), 10)
        comps = [{"SkillComponentID": "PersistentZone", "EffectDurationTime": 3},
                 {"SkillComponentID": "Utility", "InfluenceStatus": "Speed", "AddType": "Value", "EffectValue": 0.5}]
        r = fill_intro("留下痕跡，持續{3秒:PersistentZone}，路過的友軍在痕跡上增加移動速度", {}, comps, RULES)
        self.assertTrue(r.text.endswith("增加{0.5點:Utility}移動速度"), r.text)

    def test_accelerate_is_how_much_faster(self):
        """Accelerate 的 EffectValue 是「快多少」（0.2＝快 20%，使用者 12-15 改）。"""
        comps = [{"SkillComponentID": "Accelerate", "EffectValue": 0.2},
                 {"SkillComponentID": "Damage", "EffectValue": 1.3}]
        r = fill_intro("造成{130%:Damage}傷害，攻擊動畫更迅速", {}, comps, RULES)
        self.assertIn("攻擊動畫更迅速{20%:Accelerate}", r.text)
        acc = next(x for x in parse(r.text).components if x["SkillComponentID"] == "Accelerate")
        self.assertEqual(acc.get("EffectValue"), .2)


if __name__ == "__main__":
    unittest.main()
