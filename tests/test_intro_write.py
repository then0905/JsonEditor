"""HLO 擴充：從資料寫出說明（反查詞庫、組句、組回驗證）。

用法：  .venv/Scripts/python.exe tests/test_intro_write.py
"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
sys.path.insert(0, os.path.join(os.path.dirname(HERE), "plugins"))  # 擴充資料夾
sys.path.insert(0, HERE)

from hlo_skill_intro.intro_rules import rules_from_tables  # noqa: E402
from hlo_skill_intro import intro_write as iw  # noqa: E402


def W(word, kind, value="", extra=""):
    return {"Word": word, "Kind": kind, "Value": value, "Extra": extra}


def RS(words, combos=(), fills=()):
    rules, errs = rules_from_tables(list(words), list(combos), list(fills))
    assert errs == [], errs
    return rules


def _order(rules, word):
    return next(w.order for w in rules.words if w.word == word)


def test_word_usage_counts_tokens():
    rules = RS([W("提升", "動作"), W("提高", "動作"), W("攻擊", "名詞"), W("防禦", "名詞"), W("速度", "名詞")])
    usage = iw.word_usage(["提升攻擊", "提升防禦", "提高速度"], rules)
    assert usage[_order(rules, "提升")] == 2
    assert usage[_order(rules, "提高")] == 1


def CB(cid, needs, comp, status="", once=True):
    return {"ComboID": cid, "Needs": needs, "Component": comp, "Status": status, "OncePerClause": once}


def test_candidates_effect_word():
    rules = RS([W("緩速", "效果", "Debuff:SpeedSlow"), W("暈眩", "效果", "CrowdControl:Stun")])
    got = iw.candidates({"SkillComponentID": "Debuff", "InfluenceStatus": "SpeedSlow"}, rules, {}, {})
    assert "緩速" in got and "暈眩" not in got, got


def test_candidates_combo_fills_needs():
    rules = RS([W("提升", "動作"), W("提高", "動作"), W("近距離物理攻擊", "屬性", "MeleeATK"),
                W("魔法攻擊", "屬性", "MageATK")],
               [CB("增益", "提升|提高;@屬性", "PassiveBuff", "@屬性", once=False)])
    usage = {_order(rules, "提高"): 5, _order(rules, "提升"): 2}
    got = iw.candidates({"SkillComponentID": "PassiveBuff", "InfluenceStatus": "MeleeATK"}, rules, {}, usage)
    assert got[:2] == ["提高近距離物理攻擊", "提升近距離物理攻擊"], got
    assert not any("魔法" in g for g in got), got


def test_candidates_extra_must_match():
    rules = RS([W("重擊時", "效果", "EventTrigger", "ConditionOR+=HeavyDamage_true"),
                W("戰鬥狀態中", "效果", "EventTrigger", "ConditionOR+=InCombatStatus_True")])
    got = iw.candidates({"SkillComponentID": "EventTrigger", "ConditionOR": "InCombatStatus_True"}, rules, {}, {})
    assert got == ["戰鬥狀態中"], got


def test_candidates_skill_slot_uses_name():
    rules = RS([W("消耗所有{技能}", "效果", "Utility:Consume", "Bonus={技能}")])
    master = {iw.SKILLS_KEY: {"雷擊": {"Mage_3"}, "火球": {"Mage_4"}}}
    got = iw.candidates({"SkillComponentID": "Utility", "InfluenceStatus": "Consume", "Bonus": "Mage_3"},
                        rules, master, {})
    assert got == ["消耗所有雷擊"], got


def test_candidates_job_word():
    rules = RS([W("提升", "動作"),
                W("攻擊力", "依職業", "MeleeATK=MeleeATK；RemoteATK=RemoteATK")],
               [CB("增益", "提升;@屬性", "PassiveBuff", "@屬性", once=False)])
    master = {iw.ATTACK_KEY: "MeleeATK"}
    got = iw.candidates({"SkillComponentID": "PassiveBuff", "InfluenceStatus": "MeleeATK"}, rules, master, {})
    assert "提升攻擊力" in got, got
    got2 = iw.candidates({"SkillComponentID": "PassiveBuff", "InfluenceStatus": "RemoteATK"}, rules, master, {})
    assert "提升攻擊力" not in got2, got2


def test_candidates_reverse_skill_rule():
    """整招規則「主動技能 PassiveBuff→ContinuanceBuff」：資料是 ContinuanceBuff 時，照 PassiveBuff 的寫法找。"""
    rules, errs = rules_from_tables([W("提升", "動作"), W("近距離物理攻擊", "屬性", "MeleeATK")],
                                    [CB("增益", "提升;@屬性", "PassiveBuff", "@屬性", once=False)], [],
                                    [{"Field": "Characteristic", "Value": "true", "Replace": "PassiveBuff>ContinuanceBuff"}])
    assert errs == [], errs
    comp = {"SkillComponentID": "ContinuanceBuff", "InfluenceStatus": "MeleeATK"}
    assert "提升近距離物理攻擊" in iw.candidates(comp, rules, {"Characteristic": True}, {})
    assert iw.candidates(comp, rules, {"Characteristic": False}, {}) == []


def test_candidates_pinned_word_first():
    """同一種組件有好幾個詞：Extra 釘住資料欄位（Bonus＝哪一招）的詞排前面，
    不讓沒釘欄位的詞（「祭司授權的治癒術」）寫進別招的說明。"""
    rules = RS([W("祭司授權的治癒術", "效果", "EnhanceSkill"), W("強化{技能}", "效果", "EnhanceSkill", "Bonus={技能}")])
    master = {iw.SKILLS_KEY: {"突刺": {"Rogue_1"}}}
    usage = {_order(rules, "祭司授權的治癒術"): 9}
    got = iw.candidates({"SkillComponentID": "EnhanceSkill", "Bonus": "Rogue_1"}, rules, master, usage)
    assert got[0] == "強化突刺", got


# ── Task 3：整招寫出說明 ────────────────────────────────────────────────
def F(comp, addtype, field, unit, pos):
    return {"Component": comp, "AddType": addtype, "Field": field, "Unit": unit, "Position": pos}


BASE_WORDS = [W("造成", "動作"), W("提升", "動作"), W("降低", "動作"), W("傷害", "名詞"),
              W("近距離物理攻擊", "屬性", "MeleeATK"), W("一個敵對目標", "目標", "1"),
              W("裝備重盾時", "條件", "EquipWeapon_HeavyShield", "_Scope=Equipment"),
              W("最多{N}次", "多段"), W("{N}秒", "秒"), W("{x}%", "百分比"),
              W("緩速", "效果", "Debuff:SpeedSlow")]
BASE_COMBOS = [CB("傷害", "造成;傷害", "Damage"), CB("增益", "提升;@屬性", "PassiveBuff", "@屬性", once=False)]
BASE_FILLS = [F("Damage", "*", "EffectValue", "%", "名稱前"),
              F("PassiveBuff", "Rate", "EffectValue", "%", "名稱前"),
              F("PassiveBuff", "*", "EffectDurationTime", "秒", "句尾"),
              F("Debuff", "Rate", "EffectValue", "%", "名稱前"),
              F("Debuff", "*", "EffectDurationTime", "秒", "句尾")]


def BASE():
    return RS(BASE_WORDS, BASE_COMBOS, BASE_FILLS)


def C(cid, **kw):
    return {"SkillComponentID": cid, **kw}


def rows(*comps):
    return list(enumerate(comps))


def _ok(master, comp_rows, text, rules):
    from hlo_skill_intro.intro_apply import reconcile
    rep = reconcile([(0, dict(master), comp_rows, text)], rules)[0]
    assert rep.status == "ok", (text, rep.unmatched, rep.missing, rep.extra, rep.value_diffs)


def test_write_damage_and_buff():
    rules = BASE()
    cr = rows(C("Damage", EffectValue=1.25),
              C("PassiveBuff", InfluenceStatus="MeleeATK", AddType="Rate", EffectValue=0.1, EffectDurationTime=5))
    r = iw.write_from_data({}, cr, rules, {}, {})
    assert r.unwritten == [], r.unwritten
    for ph in ("{125%:Damage}", "{10%:PassiveBuff}", "{5秒:PassiveBuff}"):
        assert ph in r.text, r.text
    assert r.text.index("Damage") < r.text.index("PassiveBuff"), r.text
    _ok({}, cr, r.text, rules)


def test_write_zero_value_shows_zero():
    r = iw.write_from_data({}, rows(C("Damage", EffectValue="")), BASE(), {}, {})
    assert "{0%:Damage}" in r.text, r.text


def test_write_target_and_condition_prefix():
    rules = BASE()
    cr = rows(C("Damage", EffectValue=1.1, TargetCount=1, ConditionOR="EquipWeapon_HeavyShield"))
    r = iw.write_from_data({}, cr, rules, {}, {})
    assert r.text.startswith("裝備重盾時，"), r.text
    assert "一個敵對目標" in r.text and r.text.index("一個敵對目標") < r.text.index("造成"), r.text
    _ok({}, cr, r.text, rules)


def test_write_multi_hit():
    rules = BASE()
    cr = rows(C("Damage", EffectValue=1.0), C("MultipleDamage", EffectValue=1.0), C("MultipleDamage", EffectValue=1.0))
    r = iw.write_from_data({}, cr, rules, {}, {})
    assert "最多{3次:組件數.Damage+MultipleDamage}" in r.text, r.text
    assert r.unwritten == [], r.unwritten


def test_write_unknown_component_listed():
    rules = BASE()
    cr = rows(C("Damage", EffectValue=1.0), C("Utility", InfluenceStatus="Record"))
    r = iw.write_from_data({}, cr, rules, {}, {})
    assert len(r.unwritten) == 1 and "Utility(Record)" in r.unwritten[0], r.unwritten
    assert "{100%:Damage}" in r.text and "Record" not in r.text, r.text


def test_write_picks_first_roundtrip_candidate():
    words = [W("降低", "動作"), W("移動速度", "屬性", "SpeedSlow"), W("緩速", "效果", "Debuff:SpeedSlow")]
    combos = [CB("減益", "降低;@屬性", "PassiveBuff", "@屬性"), CB("緩速", "降低;@屬性", "Debuff", "@屬性")]
    rules = RS(words, combos, BASE_FILLS)
    usage = {_order(rules, "降低"): 9, _order(rules, "移動速度"): 9}
    comp = C("Debuff", InfluenceStatus="SpeedSlow", AddType="Rate", EffectValue=0.15)
    assert iw.candidates(comp, rules, {}, usage)[0] == "降低移動速度"     # 第一個候選組回會變成 PassiveBuff
    r = iw.write_from_data({}, rows(comp), rules, {}, usage)
    assert "緩速" in r.text and r.unwritten == [], (r.text, r.unwritten)


def test_write_trigger_joins_next_effect():
    """觸發詞要接著它觸發的效果寫（單獨一句組不回來）。"""
    words = BASE_WORDS + [W("戰鬥狀態中", "效果", "EventTrigger", "ConditionOR+=InCombatStatus_True"),
                          W("{N}點", "點數")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS + [F("PassiveBuff", "Value", "EffectValue", "點", "名稱前")])
    cr = rows(C("EventTrigger", ConditionOR="InCombatStatus_True"),
              C("PassiveBuff", InfluenceStatus="MeleeATK", AddType="Value", EffectValue=10))
    r = iw.write_from_data({}, cr, rules, {}, {})
    assert r.unwritten == [], (r.text, r.unwritten)
    assert r.text.startswith("戰鬥狀態中"), r.text
    _ok({}, cr, r.text, rules)


def test_write_stack_word_reverses_arrow():
    """「最多疊加N次」把增益換成 AdditiveBuff：資料是 AdditiveBuff 時照增益寫、句尾加疊加詞（N＝Bonus）。"""
    words = BASE_WORDS + [W("最多疊加{N}次", "疊加", "PassiveBuff>AdditiveBuff", "_NumberTo=Bonus")]
    fills = BASE_FILLS + [F("AdditiveBuff", "Rate", "EffectValue", "%", "名稱前"),
                          F("AdditiveBuff", "*", "EffectDurationTime", "秒", "句尾")]
    rules = RS(words, BASE_COMBOS, fills)
    cr = rows(C("AdditiveBuff", InfluenceStatus="MeleeATK", AddType="Rate", EffectValue=0.1, EffectDurationTime=5,
                Bonus=3))
    r = iw.write_from_data({}, cr, rules, {}, {})
    assert r.unwritten == [], (r.text, r.unwritten)
    assert "最多疊加{3:AdditiveBuff.Bonus}次" in r.text or "最多疊加3次" in r.text, r.text
    _ok({}, cr, r.text, rules)


def test_write_whole_skill_condition_from_inert_row():
    """第一列是沒屬性的空增益、只放裝備條件（整招的條件）：寫在說明句首。"""
    rules = RS(BASE_WORDS + [W("{N}點", "點數")], BASE_COMBOS,
               BASE_FILLS + [F("PassiveBuff", "Value", "EffectValue", "點", "名稱前")])
    cr = rows(C("PassiveBuff", EffectValue=0, ConditionOR="EquipWeapon_HeavyShield"),
              C("PassiveBuff", InfluenceStatus="MeleeATK", AddType="Value", EffectValue=10))
    r = iw.write_from_data({}, cr, rules, {}, {})
    assert r.text.startswith("裝備重盾時，") and r.unwritten == [], (r.text, r.unwritten)
    _ok({}, cr, r.text, rules)


def test_write_skill_field_lead():
    """技能欄位詞（吟唱{N}秒 → ChantTime）：母列有值就寫在最前面。"""
    rules = RS(BASE_WORDS + [W("吟唱{N}秒", "技能欄位", "ChantTime")], BASE_COMBOS, BASE_FILLS)
    master = {"ChantTime": 1.5}
    cr = rows(C("Damage", EffectValue=1.1))
    r = iw.write_from_data(master, cr, rules, {}, {})
    assert r.text.startswith("吟唱{1.5秒:技能.ChantTime}，"), r.text
    _ok(master, cr, r.text, rules)


def test_write_target_after_time_prefix():
    """「N秒內，」這種寫在效果前面的詞：目標詞放在它後面（「180秒內，對隊友與自身提升…」）。"""
    words = BASE_WORDS + [W("{N}秒內", "秒內", "PassiveBuff>ContinuanceBuff"), W("{N}點", "點數"),
                          W("隊友與自身", "目標", "-1")]
    fills = BASE_FILLS + [F("ContinuanceBuff", "Value", "EffectValue", "點", "名稱前")]
    rules = RS(words, BASE_COMBOS, fills)
    cr = rows(C("ContinuanceBuff", InfluenceStatus="MeleeATK", AddType="Value", EffectValue=10, EffectDurationTime=180,
                TargetCount=-1))
    r = iw.write_from_data({}, cr, rules, {}, {})
    assert "秒:ContinuanceBuff}內，對隊友與自身提升" in r.text, r.text
    _ok({}, cr, r.text, rules)


def test_write_merges_same_action():
    """兩個增益都用「提升」：合成「提升A、B」，不寫兩次提升。"""
    rules = RS(BASE_WORDS + [W("近距離命中", "屬性", "MeleeHit"), W("{N}點", "點數")], BASE_COMBOS,
               BASE_FILLS + [F("PassiveBuff", "Value", "EffectValue", "點", "名稱前")])
    cr = rows(C("PassiveBuff", InfluenceStatus="MeleeATK", AddType="Value", EffectValue=3),
              C("PassiveBuff", InfluenceStatus="MeleeHit", AddType="Value", EffectValue=6))
    r = iw.write_from_data({}, cr, rules, {}, {})
    assert r.text.count("提升") == 1 and "、" in r.text, r.text
    _ok({}, cr, r.text, rules)


def test_condition_comma_follows_human_usage():
    """條件詞後面要不要逗號：照人寫的說明裡這個詞後面多半有沒有逗號（「30%機率暈眩」不加）。"""
    words = BASE_WORDS + [W("{x}%機率", "條件", "Random_{x}", "_Scope=Effect"), W("暈眩", "效果", "CrowdControl:Stun")]
    fills = BASE_FILLS + [{"Component": "*", "AddType": "*", "Field": "ConditionOR.Random", "Unit": "%",
                           "Position": "指定字前", "Anchor": "機率"}]
    rules = RS(words, BASE_COMBOS, fills)
    usage = iw.word_usage(["有30%機率暈眩", "20%機率擊退"], rules)
    cr = rows(C("CrowdControl", InfluenceStatus="Stun", ConditionOR="Random_0.3"))
    r = iw.write_from_data({}, cr, rules, {}, usage)
    assert "機率暈眩" in r.text and r.unwritten == [], (r.text, r.unwritten)
    _ok({}, cr, r.text, rules)


def test_condition_comma_ignores_story_followers():
    """詞後面接的是故事字（「重盾的裝備時」的「的」）不算「不加逗號」；只有緊接著別的詞才算。"""
    rules = RS(BASE_WORDS + [W("{N}點", "點數")], BASE_COMBOS, BASE_FILLS + [F("PassiveBuff", "Value", "EffectValue", "點", "名稱前")])
    usage = iw.word_usage(["裝備重盾時的架勢", "裝備重盾時的氣勢"], rules)
    cr = rows(C("PassiveBuff", InfluenceStatus="MeleeATK", AddType="Value", EffectValue=3, ConditionOR="EquipWeapon_HeavyShield"))
    r = iw.write_from_data({}, cr, rules, {}, usage)
    assert r.text.startswith("裝備重盾時，"), r.text


def test_write_merges_after_condition():
    """第一句有條件：「裝備重盾時，提升A」＋「提升B」→「裝備重盾時，提升A、B」。"""
    rules = RS(BASE_WORDS + [W("近距離命中", "屬性", "MeleeHit"), W("{N}點", "點數")], BASE_COMBOS,
               BASE_FILLS + [F("PassiveBuff", "Value", "EffectValue", "點", "名稱前")])
    cond = "EquipWeapon_HeavyShield"
    cr = rows(C("PassiveBuff", InfluenceStatus="MeleeATK", AddType="Value", EffectValue=3, ConditionOR=cond),
              C("PassiveBuff", InfluenceStatus="MeleeHit", AddType="Value", EffectValue=6, ConditionOR=cond))
    r = iw.write_from_data({}, cr, rules, {}, {})
    assert r.text.startswith("裝備重盾時，") and r.text.count("提升") == 1, r.text
    _ok({}, cr, r.text, rules)


def test_condition_prefers_word_covering_more():
    """「單手劍＋槌」兩個條件：用一個詞就蓋完的「使用單手近距離武器時」，不先挑只蓋一半的常用詞而寫不全。"""
    words = BASE_WORDS + [W("裝備單手劍時", "條件", "EquipWeapon_OneHandedSword"),
                          W("使用單手近距離武器時", "條件", "EquipWeapon_OneHandedSword,EquipWeapon_Hammer"),
                          W("{N}點", "點數")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS + [F("PassiveBuff", "Value", "EffectValue", "點", "名稱前")])
    usage = {_order(rules, "裝備單手劍時"): 9}
    cr = rows(C("PassiveBuff", InfluenceStatus="MeleeATK", AddType="Value", EffectValue=3,
                ConditionOR="EquipWeapon_OneHandedSword, EquipWeapon_Hammer"))
    r = iw.write_from_data({}, cr, rules, {}, usage)
    assert r.text.startswith("使用單手近距離武器時"), r.text


# ── Task 4：兩邊都有時在句尾補效果句 ───────────────────────────────────
STORY = "揮出巨大的雙手劍，造成{125%:Damage}傷害"


def _slow_rows():
    return rows(C("Damage", EffectValue=1.25),
                C("Debuff", InfluenceStatus="SpeedSlow", AddType="Rate", EffectValue=0.15, EffectDurationTime=3))


def test_append_keeps_story_text():
    rules = BASE()
    r = iw.append_missing(STORY, {}, _slow_rows(), rules, {}, {})
    assert r.text.startswith(STORY + "。"), r.text
    assert "緩速" in r.text[len(STORY):] and len(r.added) == 1 and r.unwritten == [], r
    _ok({}, _slow_rows(), r.text, rules)


def test_append_twice_is_noop():
    rules = BASE()
    once = iw.append_missing(STORY, {}, _slow_rows(), rules, {}, {})
    again = iw.append_missing(once.text, {}, _slow_rows(), rules, {}, {})
    assert again.text == once.text and again.added == [], again


def test_append_skips_inert_rows():
    r = iw.append_missing(STORY, {}, rows(C("PassiveBuff", EffectValue=0), C("Damage", EffectValue=1.25)), BASE(), {}, {})
    assert r.text == STORY and r.added == [], r


def test_append_story_text_unchanged():
    """去掉佔位符後，原文那一段一字不差（只能在後面加）。"""
    from hlo_skill_intro.intro_placeholders import strip
    r = iw.append_missing(STORY, {}, _slow_rows(), BASE(), {}, {})
    assert strip(r.text)[0].startswith(strip(STORY)[0]), r.text


def test_append_unknown_listed():
    r = iw.append_missing(STORY, {}, rows(C("Damage", EffectValue=1.25), C("Utility", InfluenceStatus="Record")),
                          BASE(), {}, {})
    assert r.text == STORY and len(r.unwritten) == 1 and "Utility(Record)" in r.unwritten[0], r


def test_append_after_comma_no_period():
    for tail in ("，", "、", "：", "；"):
        r = iw.append_missing(STORY + tail, {}, _slow_rows(), BASE(), {}, {})
        assert r.text.startswith(STORY + tail) and not r.text.startswith(STORY + tail + "。"), r.text
        assert "緩速" in r.text[len(STORY) + 1:], r.text


# ── 逐欄位：資料有填、人寫過的欄位，寫出的說明一定要寫到 ─────────────────
def test_learn_required_fields_from_human_texts():
    """資料有填時，人寫的說明幾乎每次都寫到的欄位才要求（強化哪一招：每次都寫；目標數：常常不寫）。"""
    rules = RS([W("強化{技能}", "效果", "EnhanceSkill", "Bonus={技能}"), W("造成", "動作"), W("傷害", "名詞"),
                W("一個敵對目標", "目標", "1")],
               [CB("傷害", "造成;傷害", "Damage")])
    cat = {"Sword": {"突刺": {"Rogue_1"}}}
    m = {"Job": "Sword", "__pk__": "X"}
    items = [(0, m, rows(C("EnhanceSkill", Bonus="Rogue_1")), "強化突刺"),
             (1, m, rows(C("Damage", TargetCount=1)), "造成傷害"),
             (2, m, rows(C("Damage", TargetCount=1)), "對一個敵對目標造成傷害")]
    req = iw.learn_required(items, rules, cat)
    assert ("EnhanceSkill", "Bonus") in req and ("Damage", "TargetCount") not in req, req

def test_write_rejects_word_that_drops_required_field():
    """詞庫只有「祭司授權的治癒術」（沒寫強化哪一招）：資料強化 Rogue_1 → 寫不出，不能亂寫。"""
    rules = RS([W("祭司授權的治癒術", "效果", "EnhanceSkill")])
    master = {iw.SKILLS_KEY: {"突刺": {"Rogue_1"}}}
    r = iw.write_from_data(master, rows(C("EnhanceSkill", Bonus="Rogue_1")), rules, {}, {},
                           required={("EnhanceSkill", "Bonus")})
    assert "祭司" not in r.text and len(r.unwritten) == 1, r


def test_write_uses_word_that_keeps_required_field():
    rules = RS([W("祭司授權的治癒術", "效果", "EnhanceSkill"), W("強化{技能}", "效果", "EnhanceSkill", "Bonus={技能}")])
    master = {iw.SKILLS_KEY: {"突刺": {"Rogue_1"}}}
    usage = {_order(rules, "祭司授權的治癒術"): 9}
    r = iw.write_from_data(master, rows(C("EnhanceSkill", Bonus="Rogue_1")), rules, {}, usage,
                           required={("EnhanceSkill", "Bonus")})
    assert r.text == "強化突刺" and r.unwritten == [], r


def _window_rules():
    words = BASE_WORDS + [W("{N}秒內", "秒內", "PassiveBuff>ContinuanceBuff"),
                          W("任何遠距離物理攻擊", "效果", "EventTrigger", "ConditionOR+=OnHit_RemoteDamage"),
                          W("裝備弩", "條件", "EquipWeapon_Crossbow", "_Scope=Equipment")]
    return RS(words, BASE_COMBOS, BASE_FILLS)


def test_write_time_window_before_trigger():
    """時間框（只有秒數的持續增益）：寫成「180秒內，」接觸發句。"""
    rules, m = _window_rules(), {"Characteristic": "True"}
    cr = rows(C("ContinuanceBuff", EffectDurationTime=180),
              C("EventTrigger", ConditionOR="OnHit_RemoteDamage"),
              C("Debuff", InfluenceStatus="SpeedSlow", AddType="Rate", EffectValue=0.15, EffectDurationTime=3))
    r = iw.write_from_data(m, cr, rules, {}, {})
    assert r.unwritten == [] and r.text.startswith("{180秒:ContinuanceBuff}內"), r
    _ok(m, cr, r.text, rules)


def test_write_always_on_window_needs_no_words():
    """時效 -1 的時間框：觸發句寫在最前面，讀回就有，不算寫不出。"""
    rules, m = _window_rules(), {"Characteristic": "True"}
    cr = rows(C("ContinuanceBuff", EffectDurationTime=-1),
              C("EventTrigger", ConditionOR="OnHit_RemoteDamage"),
              C("Debuff", InfluenceStatus="SpeedSlow", AddType="Rate", EffectValue=0.15, EffectDurationTime=3))
    r = iw.write_from_data(m, cr, rules, {}, {})
    assert r.unwritten == [] and r.text.startswith("任何遠距離物理攻擊"), r
    _ok(m, cr, r.text, rules)


def test_trigger_word_matches_condition_and():
    """觸發條件放在 ConditionAND（裝備弩＋遠距離命中）也要找得到觸發詞。"""
    rules, m = _window_rules(), {}
    cr = rows(C("EventTrigger", ConditionAND="EquipWeapon_Crossbow, OnHit_RemoteDamage"),
              C("Debuff", InfluenceStatus="SpeedSlow", AddType="Rate", EffectValue=0.15, EffectDurationTime=3,
                ConditionOR="EquipWeapon_Crossbow"))
    r = iw.write_from_data(m, cr, rules, {}, {})
    assert r.unwritten == [] and "裝備弩" in r.text and "任何遠距離物理攻擊" in r.text, r
    _ok(m, cr, r.text, rules)


def test_write_time_window_even_if_bare_word_exists():
    """詞庫有只寫「持續增益」的詞（再提升）：時間框列也要試「N秒內」接觸發句。"""
    words = BASE_WORDS + [W("{N}秒內", "秒內", "PassiveBuff>ContinuanceBuff"), W("再提升", "效果", "ContinuanceBuff"),
                          W("任何遠距離物理攻擊", "效果", "EventTrigger", "ConditionOR+=OnHit_RemoteDamage")]
    rules, m = RS(words, BASE_COMBOS, BASE_FILLS), {"Characteristic": "True"}
    cr = rows(C("ContinuanceBuff", EffectDurationTime=180),
              C("EventTrigger", ConditionOR="OnHit_RemoteDamage"),
              C("Debuff", InfluenceStatus="SpeedSlow", AddType="Rate", EffectValue=0.15, EffectDurationTime=3))
    r = iw.write_from_data(m, cr, rules, {}, {}, required={("ContinuanceBuff", "EffectDurationTime")})
    assert r.unwritten == [] and r.text.startswith("{180秒:ContinuanceBuff}內"), r


def test_write_bonus_item_with_on_damage_word():
    """傷害的 Bonus（IgnoreDEF_0.2）：找標明負責這項的詞（此傷害無視目標{x}%的防禦力）接在傷害句後面。"""
    words = BASE_WORDS + [W("此傷害無視目標{x}%的防禦力", "效果", "Damage", "_OnDamage=IgnoreDEF_{x}")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS)
    cr = rows(C("Damage", EffectValue=1.75, Bonus="IgnoreDEF_0.2"))
    r = iw.write_from_data({}, cr, rules, {}, {}, required={("Damage", "Bonus")})
    assert r.unwritten == [] and "無視目標" in r.text, r
    _ok({}, cr, r.text, rules)


def test_write_main_hand_condition_with_weapon_word():
    """主手條件（EquipRight_X）：有副手列時，「裝備X時」讀回就是主手，所以可以用它寫。"""
    words = BASE_WORDS + [W("裝備單手劍時", "條件", "EquipWeapon_OneHandedSword", "_Scope=Equipment"),
                          W("裝備第二把", "條件", "EquipLeft_OneHandedSword", "_Scope=Equipment"),
                          W("{N}點", "點數")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS + [F("PassiveBuff", "Value", "EffectValue", "點", "名稱前")])
    cr = rows(C("PassiveBuff", InfluenceStatus="MeleeATK", AddType="Value", EffectValue=8, ConditionOR="EquipRight_OneHandedSword"),
              C("PassiveBuff", InfluenceStatus="MeleeATK", AddType="Value", EffectValue=4, ConditionOR="EquipLeft_OneHandedSword"))
    r = iw.write_from_data({}, cr, rules, {}, {}, required={("PassiveBuff", "ConditionOR")})
    assert r.unwritten == [] and r.text.startswith("裝備單手劍時"), r
    _ok({}, cr, r.text, rules)


def test_cond_word_respects_only_components():
    """條件詞標了只用在哪些組件（_Only＝Damage）：增益列不能用它，要用一般的「裝備弩時」。"""
    words = BASE_WORDS + [W("(僅限使用弩)", "條件", "EquipWeapon_Crossbow", "_Scope=Equipment,_Only=Damage|CrowdControl"),
                          W("裝備弩時", "條件", "EquipWeapon_Crossbow", "_Scope=Equipment"), W("{N}點", "點數")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS + [F("PassiveBuff", "Value", "EffectValue", "點", "名稱前")])
    usage = {id(words[-3]): 50}
    row = C("PassiveBuff", InfluenceStatus="MeleeATK", AddType="Value", EffectValue=5, ConditionOR="EquipWeapon_Crossbow")
    assert iw._cond_prefix(row, None, rules, usage)[0] == "裝備弩時"


def test_cond_prefix_writes_condition_and():
    """一般列的 ConditionAND（主手＋副手都是單手劍）：用標了 _Join＝AND 的條件詞寫在句首。"""
    words = BASE_WORDS + [W("裝備兩把單手劍時", "條件", "EquipRight_OneHandedSword,EquipLeft_OneHandedSword",
                            "_Scope=Equipment,_Join=AND")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS)
    row = C("PassiveBuff", InfluenceStatus="MeleeATK", AddType="Rate", EffectValue=0.1,
            ConditionAND="EquipRight_OneHandedSword, EquipLeft_OneHandedSword")
    assert iw._cond_prefix(row, None, rules, {})[0] == "裝備兩把單手劍時"


def test_tails_offer_each_word_that_covers_bonus():
    """同一項 Bonus 有好幾個詞寫得出來（增加{x}%此傷害／之後每一段是前一段的{x}%）：每個都要能試。"""
    words = BASE_WORDS + [W("增加{x}%此傷害", "效果", "Damage", "_Bonus=RatioPrev_{x}"),
                          W("之後每一段是前一段的{x}%", "效果", "Damage", "_OnDamage=RatioPrev_{x},_Hosts=MultipleDamage")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS)
    tails = iw._tails(C("MultipleDamage", Bonus="RatioPrev_1.1"), rules, {})
    assert "之後每一段是前一段的110%" in tails and "增加110%此傷害" in tails, tails


def test_body_without_tail_is_kept_near_front():
    """效果詞自己就寫了 Bonus（兩倍傷害）：不加尾巴的寫法也要排在前面試到。"""
    words = BASE_WORDS + [W("增加{x}%此傷害", "效果", "Damage", "_Bonus=RatioPrev_{x}")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS)
    out = iw._with_tails(["a", "b", "c", "d"], C("Damage", Bonus="RatioPrev_1"), rules, {})
    assert out.index("a") < 4, out


def test_failed_row_retried_after_later_rows_written():
    """前面的列要等後面的列寫了才讀得對（主手要等「裝備第二把」出現）：最後再插回去試一次。"""
    words = BASE_WORDS + [W("裝備單手劍時", "條件", "EquipWeapon_OneHandedSword", "_Scope=Equipment"),
                          W("裝備第二把", "條件", "EquipLeft_OneHandedSword", "_Scope=Equipment"),
                          W("攻擊速度", "屬性", "AS"), W("{N}點", "點數")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS + [F("PassiveBuff", "Value", "EffectValue", "點", "名稱前")])
    cr = rows(C("PassiveBuff", InfluenceStatus="MeleeATK", AddType="Value", EffectValue=8, ConditionOR="EquipRight_OneHandedSword"),
              C("PassiveBuff", InfluenceStatus="AS", AddType="Value", EffectValue=0.1, ConditionOR="EquipRight_OneHandedSword"),
              C("PassiveBuff", InfluenceStatus="MeleeATK", AddType="Value", EffectValue=4, ConditionOR="EquipLeft_OneHandedSword"))
    r = iw.write_from_data({}, cr, rules, {}, {}, required={("PassiveBuff", "ConditionOR")})
    assert r.unwritten == [], r
    _ok({}, cr, r.text, rules)


def test_word_with_different_extra_tried_last():
    """詞的 Extra 和資料不完全一樣（仇恨值的目標數 -4、資料 1）：不直接丟，排在後面試，讀回對得上就用。"""
    words = BASE_WORDS + [W("仇恨值", "效果", "Utility:Threat", "TargetCount=-4"), W("{N}點", "點數")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS + [F("Utility", "*", "EffectValue", "點", "名稱前")])
    cr = rows(C("Utility", InfluenceStatus="Threat", AddType="Value", EffectValue=35))
    assert "仇恨值" in iw._ranked(cr[0][1], rules, {}, {})


def test_negative_value_prefers_lowering_action():
    """EffectValue 是負數：讀說明時當「降低」的動作詞排前面。"""
    rules = RS(BASE_WORDS, BASE_COMBOS + [CB("減益", "降低;@屬性", "PassiveBuff", "@屬性", once=False)], BASE_FILLS)
    out = iw._ranked(C("PassiveBuff", InfluenceStatus="MeleeATK", AddType="Value", EffectValue=-1), rules, {}, {})
    assert out[0].startswith("降低"), out


def test_job_stat_word_any_mapping():
    """依職業的詞（命中值：近距離→MeleeHit、隊伍→Hit）：資料是 Hit 也能用。"""
    words = BASE_WORDS + [W("命中值", "依職業", "MeleeATK=MeleeHit；隊伍=Hit")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS)
    out = iw._ranked(C("PassiveBuff", InfluenceStatus="Hit", AddType="Value", EffectValue=4), rules, {}, {})
    assert any("命中值" in t for t in out), out


def test_two_component_word_writes_both_rows():
    """一個詞代表兩個組件（其中{x}%改由自身承受＝TransferDmg＋BeTransferDmg）：一次寫兩列。"""
    words = BASE_WORDS + [W("其中{x}%改由自身承受", "效果", "PassiveBuff:TransferDmg+PassiveBuff:BeTransferDmg",
                            "_NumberTo=EffectValue")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS)
    cr = rows(C("PassiveBuff", InfluenceStatus="TransferDmg", EffectValue=0.25),
              C("PassiveBuff", InfluenceStatus="BeTransferDmg"))
    r = iw.write_from_data({}, cr, rules, {}, {})
    assert r.unwritten == [] and "改由自身承受" in r.text, r


def test_write_resolves_skill_word_from_catalog():
    """詞裡的 {技能}（消耗所有{技能}）：寫說明時自己從同職業名單找名稱，母列不必先放名單。"""
    words = BASE_WORDS + [W("消耗所有{技能}", "效果", "Utility:RemoveAdditive", "Bonus={技能}")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS)
    cat = {"Berserker": {"怒氣": {"Berserker_6"}}}
    m = {"Job": "Berserker"}
    cr = rows(C("Utility", InfluenceStatus="RemoveAdditive", Bonus="Berserker_6"))
    r = iw.write_from_data(m, cr, rules, cat, {})
    assert r.unwritten == [] and r.text == "消耗所有怒氣", r


def test_required_learned_per_status():
    """同組件不同狀態寫法不同：一般負面狀態寫數值，「只看得見自己」從來不寫 → 這個狀態不要求數值。"""
    from hlo_skill_intro.intro_apply import is_required
    words = BASE_WORDS + [W("對方只看得見自己", "效果", "Debuff:Blackout")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS)
    slow = rows(C("Debuff", InfluenceStatus="SpeedSlow", AddType="Rate", EffectValue=0.15))
    black = rows(C("Debuff", InfluenceStatus="Blackout", AddType="Value", EffectValue=12))
    items = [(i, {}, slow, "15%緩速") for i in range(9)] + [(9, {}, black, "對方只看得見自己")]
    req = iw.learn_required(items, rules, {})
    assert is_required(req, "Debuff", "SpeedSlow", "EffectValue")
    assert not is_required(req, "Debuff", "Blackout", "EffectValue")
    assert is_required(req, "Debuff", "Poisoned", "EffectValue")      # 沒看過的狀態照組件整體


def test_percent_point_status_not_multiplied():
    """數值寫法標「百分點」的狀態（資料 15＝15%）：詞裡的 {x}% 寫 15，不是 1500。"""
    words = BASE_WORDS + [W("使其受到的負面狀態效果降低{x}%", "效果", "PassiveBuff:DisorderResistance", "_NumberTo=EffectValue")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS + [{**F("PassiveBuff", "*", "EffectValue", "百分點", "名稱前"),
                                                  "Status": "DisorderResistance"}])
    out = iw._ranked(C("PassiveBuff", InfluenceStatus="DisorderResistance", AddType="Value", EffectValue=15), rules, {}, {})
    assert "使其受到的負面狀態效果降低15%" in out, out


def test_other_target_word_tried_when_later_rows_fail():
    """最常用的目標詞讓後面的列讀不對（敵方目標不會被「使其」繼承）：換別的目標詞整招再寫一次。"""
    words = BASE_WORDS + [W("一名友軍", "目標", "1"), W("解除負面狀態", "效果", "Utility:RemoveAllCC"),
                          W("使其緩速", "效果", "Debuff:SpeedSlow")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS)
    cr = rows(C("Utility", InfluenceStatus="RemoveAllCC", TargetCount=1),
              C("Debuff", InfluenceStatus="SpeedSlow", TargetCount=1, EffectReceive=-2))
    usage = {_order(rules, "一個敵對目標"): 50}
    calls = []
    real = iw._write

    def spy(*a, **k):
        calls.append(k.get("prefer"))
        return real(*a, **k)
    iw._write = spy
    try:
        iw.write_from_data({}, cr, rules, {}, usage, required={("Debuff", "EffectReceive")})   # 一定寫不完整
    finally:
        iw._write = real
    assert "一名友軍" in calls, calls


def test_tail_word_alone_is_a_candidate():
    """「增加{x}%此傷害」自己就是一個傷害組件：不接「造成傷害」也要能單獨試。"""
    words = BASE_WORDS + [W("增加{x}%此傷害", "效果", "Damage", "_Bonus=RatioPrev_{x}")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS)
    out = iw._with_tails(["造成傷害"], C("Damage", Bonus="RatioPrev_0.5"), rules, {})
    assert "增加50%此傷害" in out, out


def test_cond_last_puts_plain_sentence_first():
    """條件往後排的版本：不帶條件的寫法先試。"""
    rules = BASE()
    cr = rows(C("Damage", EffectValue=1.2, ConditionOR="EquipWeapon_HeavyShield"))
    assert iw._sentences(0, cr, None, rules, {}, {}, "")[0].startswith("裝備重盾時")
    assert iw._sentences(0, cr, None, rules, {}, {}, "", cond_last=True)[0] == "造成傷害"


def test_write_upgrade_skill_with_target_name():
    """升級別招（UpgradeSkill，Bonus＝Sword_1, Damage, 0）：寫「升級{招名}，」接當成原組件（傷害）的句子。"""
    words = BASE_WORDS + [W("升級", "更換", "Damage>UpgradeSkill")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS + [F("UpgradeSkill", "*", "EffectValue", "%", "名稱前")])
    cat = {"Sword": {"砍擊": {"Sword_1"}, "升級砍擊": {"Sword_2"}}}
    m = {"Job": "Sword"}
    cr = rows(C("UpgradeSkill", EffectValue=1.3, Bonus="Sword_1, Damage, 0"))
    r = iw.write_from_data(m, cr, rules, cat, {})
    assert r.unwritten == [] and r.text.startswith("升級砍擊"), r


def test_write_block_chance_trigger():
    """觸發條件 Block_0.35（讀說明時「當格擋時」＋「35%機率」合成的）：拆回去寫。"""
    words = BASE_WORDS + [W("當格擋時", "效果", "EventTrigger", "ConditionOR+=OnBlock"),
                          W("{x}%機率", "條件", "Random_{x}", "_Scope=Effect")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS)
    cr = rows(C("EventTrigger", ConditionOR="Block_0.35"), C("Damage", EffectValue=1))
    r = iw.write_from_data({}, cr, rules, {}, {})
    assert r.unwritten == [] and r.text.startswith("當格擋時"), r
    _ok({}, cr, r.text, rules)


def test_requires_word_gets_ignored_word_prefix():
    """詞要求前文有「擊中」（_Requires）：用詞庫裡含這個字的忽略詞（每擊中一名目標）寫在前面。"""
    words = BASE_WORDS + [W("減少{N}秒冷卻時間", "效果", "PassiveBuff:HitReduceSec",
                            "AddType=Value,_NumberTo=EffectValue,_Requires=擊中"),
                          W("每擊中一名目標", "忽略")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS)
    cr = rows(C("PassiveBuff", InfluenceStatus="HitReduceSec", AddType="Value", EffectValue=0.5))
    r = iw.write_from_data({}, cr, rules, {}, {})
    assert r.unwritten == [] and r.text.startswith("每擊中一名目標"), r


def test_requires_word_gets_required_text_prefix():
    """詞要求前文有「陷阱」、詞庫又沒有含這個字的忽略詞：直接把要求的字寫在前面（陷阱最多安裝10個）。"""
    words = BASE_WORDS + [W("最多安裝{N}個", "效果", "PassiveBuff:TrapLimit",
                            "AddType=Value,_NumberTo=EffectValue,_Requires=陷阱")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS)
    cr = rows(C("PassiveBuff", InfluenceStatus="TrapLimit", AddType="Value", EffectValue=10))
    r = iw.write_from_data({}, cr, rules, {}, {})
    assert r.unwritten == [] and r.text.startswith("陷阱最多安裝"), r


def test_window_word_also_tried_without_comma():
    """「10秒內，無須吟唱」逗號會讓「無須吟唱」單獨成句（待確認句型擋下）：也試「10秒內無須吟唱」。"""
    words = BASE_WORDS + [W("{N}秒內", "秒內", "PassiveBuff>ContinuanceBuff"),
                          W("無須吟唱", "效果", "PassiveBuff:ChantReduce", "AddType=Value,EffectValue=1")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS)
    out = iw.candidates(C("ContinuanceBuff", InfluenceStatus="ChantReduce", AddType="Value", EffectValue=1,
                          EffectDurationTime=10), rules, {}, {})
    assert "10秒內無須吟唱" in out and "10秒內，無須吟唱" in out, out


def test_window_word_skipped_for_negative_duration():
    """持續時間 -1（一直有效）不是「1秒內」：不產生秒內的寫法。"""
    words = BASE_WORDS + [W("{N}秒內", "秒內", "PassiveBuff>ContinuanceBuff")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS)
    out = iw.candidates(C("ContinuanceBuff", InfluenceStatus="MeleeATK", AddType="Value", EffectValue=4,
                          EffectDurationTime=-1), rules, {}, {})
    assert not any("秒內" in t for t in out), out


def test_write_zone_buff_as_buff_on_area():
    """區域內詞（在{區域}上 → Utility）：Utility 列寫成「在{前面區域}上」＋增益句（Prophet_4）。"""
    words = BASE_WORDS + [W("留下痕跡", "效果", "PersistentZone", "TargetCount=0,_Area=痕跡"),
                          W("在{區域}上", "區域內", "Utility")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS + [F("PersistentZone", "*", "EffectDurationTime", "秒", "句尾")])
    cr = rows(C("PersistentZone", TargetCount=0, EffectDurationTime=3),
              C("Utility", InfluenceStatus="MeleeATK", AddType="Rate", EffectValue=0.1))
    r = iw.write_from_data({}, cr, rules, {}, {})
    assert r.unwritten == [] and "在痕跡上提升" in r.text, r
    _ok({}, cr, r.text, rules)


def test_zone_row_prefers_named_area_word():
    """後面有區域內的列時，區域列先用帶區域名稱的詞（留下痕跡），「在痕跡上」才讀得回來。"""
    words = BASE_WORDS + [W("對指定區域射出", "效果", "PersistentZone", "TargetCount=0"),
                          W("留下痕跡", "效果", "PersistentZone", "TargetCount=0,_Area=痕跡"),
                          W("在{區域}上", "區域內", "Utility")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS + [F("PersistentZone", "*", "EffectDurationTime", "秒", "句尾")])
    cr = rows(C("PersistentZone", TargetCount=0, EffectDurationTime=3),
              C("Utility", InfluenceStatus="MeleeATK", AddType="Rate", EffectValue=0.1))
    r = iw.write_from_data({}, cr, rules, {}, {})
    assert r.unwritten == [] and "留下痕跡" in r.text and "在痕跡上" in r.text, r


def test_cond_word_number_to_field():
    """條件詞的數字寫進欄位（_To=EffectValue，重傷門檻 50%）：觸發列的 EffectValue 用這個詞寫在前面（Prophet_9）。"""
    words = BASE_WORDS + [W("隊友受到重傷", "效果", "EventTrigger", "ConditionOR+=HeavyDamage_true"),
                          W("傷害量大於其最大生命值{x}%", "條件", "HeavyDamage_true", "_Scope=Effect,_To=EffectValue")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS)
    cr = rows(C("EventTrigger", ConditionOR="HeavyDamage_true", EffectValue=0.5), C("Damage", EffectValue=1))
    r = iw.write_from_data({}, cr, rules, {}, {})
    assert r.unwritten == [] and "傷害量大於其最大生命值" in r.text and "50%" in r.text, r
    _ok({}, cr, r.text, rules)


def test_cast_trigger_duration_written_as_window():
    """施放時掛到對象身上的觸發（EffectReceive≠0）有秒數：寫「N秒內，」在觸發前面，觸發和效果一起持續（Prophet_9）。"""
    words = BASE_WORDS + [W("{N}秒內", "秒內", "PassiveBuff>ContinuanceBuff"),
                          W("隊友受到重傷", "效果", "EventTrigger", "ConditionOR+=HeavyDamage_true,EffectReceive=-2")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS)
    m = {"Characteristic": "True"}
    cr = rows(C("EventTrigger", ConditionOR="HeavyDamage_true", EffectReceive=-2, EffectDurationTime=60),
              C("Damage", EffectValue=1, EffectDurationTime=60))
    r = iw.write_from_data(m, cr, rules, {}, {})
    assert r.unwritten == [] and r.text.startswith("{60秒:"), r


def test_target_word_learned_per_receive():
    """目標詞只有人數、沒有敵我：從人寫的說明學「作用對象＝隊友（-2）的列用哪些目標詞」，寫的時候先用那些。"""
    words = BASE_WORDS + [W("一名敵方目標", "目標", "1"), W("一個隊友", "目標", "1")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS)
    m = {"__pk__": "X"}
    items = [(0, m, rows(C("Damage", EffectValue=1, TargetCount=1, EffectReceive=-1)), "對一名敵方目標造成100%傷害"),
             (1, m, rows(C("Damage", EffectValue=1, TargetCount=1, EffectReceive=-1)), "對一名敵方目標造成100%傷害"),
             (2, m, rows(C("PassiveBuff", InfluenceStatus="MeleeATK", AddType="Rate", EffectValue=0.1,
                           TargetCount=1, EffectReceive=-2)), "對一個隊友提升10%近距離物理攻擊")]
    req = iw.learn_required(items, rules, {})
    usage = iw.word_usage([t for *_x, t in items], rules)
    cr = rows(C("PassiveBuff", InfluenceStatus="MeleeATK", AddType="Rate", EffectValue=0.1, TargetCount=1, EffectReceive=-2))
    r = iw.write_from_data({}, cr, rules, {}, usage, required=req)
    assert "一個隊友" in r.text, r


def test_no_target_word_where_humans_never_write_one():
    """人寫的說明裡，觸發列有目標數卻從來不寫目標詞：寫的時候先試不寫目標詞。"""
    words = BASE_WORDS + [W("一個隊友", "目標", "1"),
                          W("隊友受到重傷", "效果", "EventTrigger", "ConditionOR+=HeavyDamage_true,EffectReceive=-2")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS)
    m = {"__pk__": "X"}
    trig = C("EventTrigger", ConditionOR="HeavyDamage_true", EffectReceive=-2, TargetCount=1)
    items = [(0, m, rows(trig, C("Damage", EffectValue=1)), "隊友受到重傷，造成100%傷害")]
    req = iw.learn_required(items, rules, {})
    r = iw.write_from_data({}, rows(trig, C("Damage", EffectValue=1)), rules, {}, {}, required=req)
    assert r.unwritten == [] and r.text.startswith("隊友受到重傷"), r


def test_target_word_passed_to_trigger_payload():
    """觸發列不寫目標詞時，目標數在被觸發的那列：目標詞寫在那一句（隊友受到重傷，對一個隊友造成…）。"""
    words = BASE_WORDS + [W("一個隊友", "目標", "1"),
                          W("隊友受到重傷", "效果", "EventTrigger", "ConditionOR+=HeavyDamage_true,EffectReceive=-2")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS)
    m = {"__pk__": "X"}
    trig = C("EventTrigger", ConditionOR="HeavyDamage_true", EffectReceive=-2, TargetCount=1)
    items = [(0, m, rows(trig, C("Damage", EffectValue=1)), "隊友受到重傷，造成100%傷害")]
    req = iw.learn_required(items, rules, {})
    req.add(("Damage", "TargetCount"))
    r = iw.write_from_data({}, rows(trig, C("Damage", EffectValue=1, TargetCount=1)), rules, {}, {}, required=req)
    assert r.unwritten == [] and r.text.startswith("隊友受到重傷，對一個"), r


def test_duration_without_fill_written_as_inline_window():
    """組件有持續秒數、數值寫法表沒有它的秒數寫法：效果句前面寫「在N秒內」（同一句，Swashbuckler_12）。"""
    words = BASE_WORDS + [W("{N}秒內", "秒內", "PassiveBuff>ContinuanceBuff"),
                          W("指令出現的技能會增加", "效果", "ComboSystem", "_Slot=會增加"),
                          W("會出現指令", "效果", "EventTrigger", "ConditionOR+=OnCastSkill_Attack")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS + [F("ComboSystem", "*", "EffectValue", "%", "名稱前")])
    cr = rows(C("EventTrigger", ConditionOR="OnCastSkill_Attack"), C("ComboSystem", EffectValue=0.3, EffectDurationTime=1.5))
    r = iw.write_from_data({}, cr, rules, {}, {}, required={("ComboSystem", "EffectDurationTime")})
    assert r.unwritten == [] and "{1.5秒:ComboSystem}內" in r.text, r
    _ok({}, cr, r.text, rules)


def test_bonus_number_word_not_used_as_main_word():
    """詞的數字標明寫進 Bonus 的某一項（_OnDamage=Interval_{N}）：不能拿 EffectValue 填它、當主要效果詞。"""
    words = BASE_WORDS + [W("指令出現的技能會增加", "效果", "ComboSystem", "_Slot=會增加"),
                          W("每次指令結束後{N}秒內使用技能不會再出現指令", "效果", "ComboSystem",
                            "_OnDamage=Interval_{N},_Hosts=ComboSystem")]
    rules = RS(words, BASE_COMBOS, BASE_FILLS + [F("ComboSystem", "*", "EffectValue", "%", "名稱前")])
    out = iw.candidates(C("ComboSystem", EffectValue=0.3, Bonus="Interval_3"), rules, {}, {})
    assert not any("0.3秒" in t for t in out), out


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
