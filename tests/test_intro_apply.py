"""HLO 擴充：只補不蓋的套用＋對帳（manager / pandas，無 Qt）。

用法：  .venv/Scripts/python.exe tests/test_intro_apply.py
"""
import json
import os
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "plugins"))  # 擴充資料夾

from json_data_manager import JsonDataManager  # noqa: E402
from hlo_skill_intro.intro_rules import Composed  # noqa: E402
from hlo_skill_intro.intro_apply import (  # noqa: E402
    plan_apply, apply_plan, same_value, norm_cell, skill_shape)

SUB = "SkillData.SkillOperationDataList"


def comp(sid, cid, **kw):
    row = {"SkillID": sid, "SkillComponentID": cid, "EffectValue": 0.0, "TargetCount": 0,
           "InfluenceStatus": "", "ConditionOR": [], "EffectDurationTime": 0.0}
    row.update(kw)
    return row


def skill(sid, comps, intro_key=None, **kw):
    row = {"SkillID": sid, "Job": kw.pop("Job", "Sword"), "Name": f"TM_{sid}_Name",
           "Intro": intro_key if intro_key is not None else f"TM_{sid}_Intro",
           "Type": "", "Distance": 1, "SkillOperationDataList": comps}
    row.update(kw)
    return row


def _tref(path):
    return {"type": "text_ref", "text_ref": {"json_path": path, "key_col": "TextID",
                                             "val_col": "TextContent"}}


def make_env(skills, texts):
    tmp = tempfile.mkdtemp(prefix="intro_")
    sp, tp = os.path.join(tmp, "SkillData.json"), os.path.join(tmp, "SkillText.json")
    with open(sp, "w", encoding="utf-8") as f:
        json.dump(skills, f, ensure_ascii=False)
    with open(tp, "w", encoding="utf-8") as f:
        json.dump([{"TextID": k, "TextContent": v} for k, v in texts.items()], f, ensure_ascii=False)
    mgr = JsonDataManager(config_path=os.path.join(tmp, "config.json"))
    mgr.load_json(sp)
    cfg = mgr.config.setdefault("SkillData", {})
    cfg["primary_key"] = "SkillID"
    cols = cfg.setdefault("columns", {})
    cols["Name"] = _tref("SkillText.json")
    cols["Intro"] = _tref("SkillText.json")
    mgr.save_config()
    return mgr


def rows_of(mgr, sid):
    df = mgr.sub_tables[SUB]
    sel = df[df["SkillID"].astype(str) == sid]
    return [(int(i), dict(r)) for i, r in sel.iterrows()]


def master_of(mgr, sid):
    df = mgr.tables["SkillData"]
    i = df.index[df["SkillID"].astype(str) == sid][0]
    return int(i), dict(df.loc[i])


def cols(mgr):
    return set(mgr.tables["SkillData"].columns), set(mgr.sub_tables[SUB].columns)


def test_plan_fills_blank_keeps_filled():
    mgr = make_env([skill("A", [comp("A", "Damage")])], {})
    _, m = master_of(mgr, "A")
    c = Composed(skill_fields={"Type": "Circle", "Distance": 3})
    p = plan_apply(m, rows_of(mgr, "A"), c, *cols(mgr))
    by = {ch.field: ch for ch in p.skill}
    assert by["Type"].checked and by["Type"].old == "" and by["Type"].new == "Circle"
    assert not by["Distance"].checked and by["Distance"].old == "1" and by["Distance"].new == "3"
    assert p.errors == []


def test_pairs_same_components_in_order():
    mgr = make_env([skill("A", [comp("A", "Damage"), comp("A", "MultipleDamage"),
                                comp("A", "MultipleDamage")])], {})
    rows = rows_of(mgr, "A")
    c = Composed(components=[{"SkillComponentID": "Damage"}, {"SkillComponentID": "MultipleDamage"},
                             {"SkillComponentID": "MultipleDamage"},
                             {"SkillComponentID": "Debuff", "InfluenceStatus": "Bleeding"}],
                 origins=["d", "m", "m", "b"])
    p = plan_apply(master_of(mgr, "A")[1], rows, c, *cols(mgr))
    assert [cp.row_idx for cp in p.comps] == [rows[0][0], rows[1][0], rows[2][0], None]
    assert p.comps[3].comp_id == "Debuff" and p.comps[3].origin == "b"
    assert {ch.field for ch in p.comps[3].changes} == {"InfluenceStatus"}


def test_list_field_appends_without_duplicates():
    mgr = make_env([skill("A", [comp("A", "PassiveBuff", ConditionOR=["EquipWeapon_A"])]),
                    skill("B", [comp("B", "PassiveBuff", ConditionOR=["EquipWeapon_A", "EquipWeapon_B"])])], {})
    c = Composed(components=[{"SkillComponentID": "PassiveBuff",
                              "ConditionOR": ["EquipWeapon_A", "EquipWeapon_B"]}], origins=["x"])
    pa = plan_apply(master_of(mgr, "A")[1], rows_of(mgr, "A"), c, *cols(mgr))
    ch = pa.comps[0].changes[0]
    assert (ch.field, ch.old, ch.new, ch.checked) == ("ConditionOR", "EquipWeapon_A",
                                                      "EquipWeapon_A, EquipWeapon_B", True)
    pb = plan_apply(master_of(mgr, "B")[1], rows_of(mgr, "B"), c, *cols(mgr))
    assert all(not cp.changes for cp in pb.comps)


def test_pairing_prefers_specific_status_first():
    from hlo_skill_intro.intro_apply import pair_components
    rows = [(0, {"SkillComponentID": "PassiveBuff", "InfluenceStatus": "MeleeATK"}),
            (1, {"SkillComponentID": "PassiveBuff", "InfluenceStatus": "DEF"})]
    comps = [{"SkillComponentID": "PassiveBuff"},
             {"SkillComponentID": "PassiveBuff", "InfluenceStatus": "MeleeATK"}]
    assert pair_components(comps, rows) == [1, 0]


def test_new_component_row_uses_type_defaults():
    from json_data_manager import default_for_type
    mgr = make_env([skill("A", [comp("A", "Damage")])], {})
    sub_cfg = mgr.config["SkillData"].setdefault("sub_tables", {}).setdefault("SkillOperationDataList", {})
    sub_cfg.setdefault("columns", {})["EffectValue"] = {"type": "float"}
    c = Composed(components=[{"SkillComponentID": "Debuff", "InfluenceStatus": "Bleeding"}], origins=["b"])
    p = plan_apply(master_of(mgr, "A")[1], rows_of(mgr, "A"), c, *cols(mgr))
    apply_plan(mgr, "SkillData", "A", p)
    new = rows_of(mgr, "A")[-1][1]
    assert new["SkillComponentID"] == "Debuff" and new["EffectValue"] == default_for_type("float")


def test_same_value_numeric_and_list():
    assert same_value("2", 2.0) and same_value("0.15", 0.15) and not same_value("1", "2")
    assert same_value("A, B", ["B", "A"])
    assert norm_cell(None) == "" and norm_cell(2.0) == "2" and norm_cell(["a", "b"]) == "a, b"


def test_unknown_field_goes_to_errors():
    mgr = make_env([skill("A", []), skill("B", [comp("B", "Damage")])], {})
    c = Composed(components=[{"SkillComponentID": "Damage", "NoSuchCol": 1, "TargetCount": 3}],
                 origins=["x"])
    p = plan_apply(master_of(mgr, "A")[1], [], c, *cols(mgr))
    assert len(p.errors) == 1 and "NoSuchCol" in p.errors[0]
    assert {ch.field for ch in p.comps[0].changes} == {"TargetCount"}


def test_apply_writes_and_inserts_after_skill_rows():
    mgr = make_env([skill("A", [comp("A", "Damage", TargetCount=1)]),
                    skill("B", [comp("B", "Damage")])], {})
    c = Composed(skill_fields={"Type": "Target", "Distance": 3},
                 components=[{"SkillComponentID": "Damage", "TargetCount": 3},
                             {"SkillComponentID": "CrowdControl", "InfluenceStatus": "Stun",
                              "EffectDurationTime": 1}], origins=["d", "cc"])
    p = plan_apply(master_of(mgr, "A")[1], rows_of(mgr, "A"), c, *cols(mgr))
    p.comps[0].changes[0].checked = True          # TargetCount 1→3：使用者勾起
    before = len(mgr.sub_tables[SUB])
    n_cells, n_new = apply_plan(mgr, "SkillData", "A", p)
    assert (n_cells, n_new) == (2, 1)             # Type + TargetCount；Distance 未勾
    _, m = master_of(mgr, "A")
    assert norm_cell(m["Type"]) == "Target" and norm_cell(m["Distance"]) == "1"
    rows = rows_of(mgr, "A")
    assert [r["SkillComponentID"] for _, r in rows] == ["Damage", "CrowdControl"]
    assert norm_cell(rows[0][1]["TargetCount"]) == "3"
    assert norm_cell(rows[1][1]["EffectDurationTime"]) == "1"
    assert rows[1][0] == rows[0][0] + 1           # 插在 A 最後一列之後、B 之前
    assert len(mgr.sub_tables[SUB]) == before + 1 and mgr.dirty is True


def test_skill_shape():
    mgr = make_env([skill("A", [comp("A", "Damage")])], {})
    assert skill_shape(mgr, "SkillData") == ("SkillID", "SkillOperationDataList", "SkillID")
    mgr.config["SkillData"]["columns"]["Intro"] = {"type": "string"}
    assert skill_shape(mgr, "SkillData") is None


from hlo_skill_intro.intro_rules import rules_from_tables, WORDS_TABLE, COMBOS_TABLE  # noqa: E402
from hlo_skill_intro.intro_apply import collect_skills, reconcile, unmatched_ranking  # noqa: E402


def W(word, kind, value="", extra=""):
    return {"Word": word, "Kind": kind, "Value": value, "Extra": extra}


RULES = {
    WORDS_TABLE: [W("造成", "動作"), W("傷害", "名詞"), W("緩速", "效果", "Debuff:SpeedSlow"),
                  W("最多{N}名", "目標"), W("{x}%", "百分比"), W("{N}秒", "秒"), W("持續{N}秒", "秒"),
                  W("吟唱{N}秒", "技能欄位", "ChantTime")],
    COMBOS_TABLE: [{"ComboID": "傷害", "Needs": "造成;傷害", "Component": "Damage",
                    "OncePerClause": True}],
}


def _reports(skills, texts):
    mgr = make_env(skills, texts)
    rules, errs = rules_from_tables(RULES[WORDS_TABLE], RULES[COMBOS_TABLE])
    assert errs == []
    items = collect_skills(mgr, "SkillData", lambda k: texts.get(k, ""))
    return {r.skill_id: r for r in reconcile(items, rules)}


def test_reconcile_statuses():
    rep = _reports(
        [skill("A", [comp("A", "Damage")]),
         skill("B", [comp("B", "Damage"), comp("B", "Utility", InfluenceStatus="RemoveAllCC")]),
         skill("C", [comp("C", "Damage")], Job="Mage")],
        {"TM_A_Intro": "造成傷害", "TM_B_Intro": "造成傷害，緩速", "TM_C_Intro": "造成一隻狼"})
    assert rep["A"].status == "ok"
    assert rep["B"].status == "partial"
    assert rep["B"].missing == [("Debuff", "SpeedSlow")]
    assert rep["B"].extra == [("Utility", "RemoveAllCC")]
    assert rep["C"].status == "none" and rep["C"].unmatched == ["造成一隻狼"] and rep["C"].job == "Mage"
    assert rep["C"].intro == "造成一隻狼" and isinstance(rep["C"].row_idx, int)


def test_value_diff_only_for_rule_fields():
    rep = _reports([skill("A", [comp("A", "Damage", TargetCount=3, EffectValue=1.5)])],
                   {"TM_A_Intro": "對最多五名造成傷害"})
    assert rep["A"].value_diffs == [("Damage", "TargetCount", "5", "3")]
    assert rep["A"].status == "partial"


def test_reconcile_empty_skill_is_its_own_status():
    rep = _reports([skill("A", [comp("A", "Damage")]), skill("E", [])],
                   {"TM_A_Intro": "造成傷害", "TM_E_Intro": "造成傷害，造成一隻狼"})
    assert rep["E"].status == "empty"
    assert rep["E"].missing == [("Damage", "")] and rep["E"].unmatched == ["造成一隻狼"]


def _rep_with(words, combos, skills, texts):
    mgr = make_env(skills, texts)
    rules, errs = rules_from_tables(RULES[WORDS_TABLE] + words, combos + RULES[COMBOS_TABLE])
    assert errs == [], errs
    return {r.skill_id: r for r in reconcile(collect_skills(mgr, "SkillData", lambda k: texts.get(k, "")), rules)}


def test_reconcile_skips_rule_default_values():
    rep = _rep_with([W("仇恨值", "效果", "Utility:Threat", "TargetCount=-4"), W("一個敵對目標", "目標", "1")], [],
                    [skill("A", [comp("A", "Damage", TargetCount=1),
                                 comp("A", "Utility", InfluenceStatus="Threat", TargetCount=1)])],
                    {"TM_A_Intro": "對一個敵對目標造成傷害，提高仇恨值"})
    assert rep["A"].value_diffs == [] and rep["A"].status == "ok"


def test_reconcile_condition_ok_when_number_present_anywhere():
    words = [W("{x}%機率", "條件", "Random_{x}", "_Scope=Effect"), W("刺擊", "效果", "InheritDamage")]
    skills = [skill("A", [comp("A", "EventTrigger", ConditionOR=["Block_0.35"]), comp("A", "InheritDamage")]),
              skill("B", [comp("B", "EventTrigger"), comp("B", "InheritDamage")])]
    rep = _rep_with(words, [], skills, {"TM_A_Intro": "有35%機率造成刺擊", "TM_B_Intro": "有35%機率造成刺擊"})
    assert rep["A"].value_diffs == []
    assert [d[1:3] for d in rep["B"].value_diffs] == [("ConditionOR", "Random_0.35")]


def test_plan_does_not_suggest_overwriting_rule_defaults():
    from hlo_skill_intro.intro_rules import compose
    mgr = make_env([skill("A", [comp("A", "Utility", InfluenceStatus="Threat", TargetCount=1)])], {})
    rules, _ = rules_from_tables(RULES[WORDS_TABLE] + [W("仇恨值", "效果", "Utility:Threat", "TargetCount=-4")],
                                 RULES[COMBOS_TABLE])
    _, m = master_of(mgr, "A")
    p = plan_apply(m, rows_of(mgr, "A"), compose("提高仇恨值", rules), *cols(mgr))
    assert all(ch.field != "TargetCount" for cp in p.comps for ch in cp.changes)
    mgr2 = make_env([skill("B", [comp("B", "Utility", InfluenceStatus="Threat", TargetCount=0)])], {})
    _, m2 = master_of(mgr2, "B")
    p2 = plan_apply(m2, rows_of(mgr2, "B"), compose("提高仇恨值", rules), *cols(mgr2))
    assert [(ch.field, ch.new) for cp in p2.comps for ch in cp.changes] == [("TargetCount", "-4")]   # 空白才補


def test_reconcile_narrative_listed_but_not_a_mismatch():
    rep = _reports([skill("A", [comp("A", "Damage")])], {"TM_A_Intro": "揮出武器，造成傷害"})
    assert rep["A"].status == "ok" and rep["A"].unmatched == [] and rep["A"].narrative == ["揮出武器"]


def test_unmatched_ranking():
    rep = _reports([skill("A", [comp("A", "Damage")]), skill("B", [comp("B", "Damage")])],
                   {"TM_A_Intro": "造成傷害，造成一隻狼", "TM_B_Intro": "造成一隻狼，造成吸血"})
    assert unmatched_ranking(list(rep.values())) == [("造成一隻狼", 2), ("造成吸血", 1)]


from hlo_skill_intro.intro_rules import compose  # noqa: E402
from hlo_skill_intro.intro_apply import convert_intro, skill_data  # noqa: E402


def _plan_for(mgr, sid, text):
    rules, _ = rules_from_tables(RULES[WORDS_TABLE], RULES[COMBOS_TABLE])
    _, m = master_of(mgr, sid)
    rows = rows_of(mgr, sid)
    return plan_apply(m, rows, compose(text, rules), *cols(mgr)), rows


def test_plan_lists_numbers_to_convert():
    mgr = make_env([skill("A", [comp("A", "Damage")])], {})
    p, _rows = _plan_for(mgr, "A", "造成傷害，並緩速15%，持續2.5秒")
    assert [(n.display, n.comp, n.field, n.checked) for n in p.intro] == [
        ("15%", 1, "EffectValue", True), ("2.5秒", 1, "EffectDurationTime", True)]
    before = p.count()
    p.intro[0].checked = False
    assert p.count() == before - 1


def test_convert_intro_uses_final_component_order():
    mgr = make_env([skill("A", [comp("A", "Damage")], ChantTime=0.0)], {})
    text = "最多五名造成傷害，並緩速15%，持續2.5秒，吟唱2秒"
    p, rows = _plan_for(mgr, "A", text)
    assert convert_intro(text, p, rows) == (
        "最多{五名:Damage}造成傷害，並緩速{15%:Debuff}，持續{2.5秒:Debuff}，吟唱{2秒:技能.ChantTime}")


def test_convert_intro_skips_unchecked_new_component_and_unchecked_numbers():
    mgr = make_env([skill("A", [comp("A", "Damage")])], {})
    text = "最多五名造成傷害，並緩速15%，持續2.5秒"
    p, rows = _plan_for(mgr, "A", text)
    next(cp for cp in p.comps if cp.comp_id == "Debuff").checked = False
    p.intro[0].checked = False                 # 五名
    assert convert_intro(text, p, rows) == text


def test_convert_intro_numbers_second_same_component():
    mgr = make_env([skill("A", [comp("A", "Debuff", InfluenceStatus="Bleeding"),
                                comp("A", "Debuff", InfluenceStatus="SpeedSlow")])], {})
    p, rows = _plan_for(mgr, "A", "緩速15%")
    assert convert_intro("緩速15%", p, rows) == "緩速{15%:Debuff#2}"


def test_convert_intro_keeps_existing_placeholders():
    mgr = make_env([skill("A", [comp("A", "Debuff", InfluenceStatus="SpeedSlow")])], {})
    raw = "緩速{15%:Debuff}，持續2.5秒"
    p, rows = _plan_for(mgr, "A", raw)
    assert convert_intro(raw, p, rows) == "緩速{15%:Debuff}，持續{2.5秒:Debuff}"


def test_skill_data_returns_master_and_components_in_order():
    mgr = make_env([skill("A", [comp("A", "Damage"), comp("A", "Debuff")], ChantTime=2),
                    skill("B", [comp("B", "Health")])], {})
    master, comps = skill_data(mgr, "SkillData", "A")
    assert master["SkillID"] == "A" and [c["SkillComponentID"] for c in comps] == ["Damage", "Debuff"]
    assert skill_data(mgr, "SkillData", "Z") == (None, [])



def test_job_attack_types_from_addition_mode():
    from hlo_skill_intro.intro_apply import job_attack_types
    rows = [{"Job": "Knight", "AdditionMode": "MeleeATK"}, {"Job": "Knight", "AdditionMode": ""},
            {"Job": "Knight", "AdditionMode": None}, {"Job": "Archer", "AdditionMode": "RemoteATK"},
            {"Job": "Battlemage", "AdditionMode": "MeleeATK"}, {"Job": "Battlemage", "AdditionMode": "MageATK"},
            {"Job": "Scythe", "AdditionMode": "MeleeATK、RemoteATK"}, {"Job": "Empty", "AdditionMode": ""}]
    assert job_attack_types(rows) == {"Knight": "MeleeATK", "Archer": "RemoteATK", "Battlemage": "MageATK、MeleeATK",
                                      "Scythe": "MeleeATK、RemoteATK", "Empty": ""}


def test_reconcile_ignores_empty_passive_before_trigger():
    # 遊戲只套用觸發前「有屬性」的被動增益（PassiveSkillManager.LearnPassive）；
    # 觸發前一列沒屬性、沒數值的 PassiveBuff 沒有作用，說明不用寫、比對也不算多出來（Berserker_16、Praetorian_12）
    words = [W("當格擋時", "效果", "EventTrigger", "ConditionOR+=OnBlock"), W("刺擊", "效果", "InheritDamage")]
    skills = [skill("A", [comp("A", "PassiveBuff"), comp("A", "EventTrigger", ConditionOR=["OnBlock"]),
                          comp("A", "InheritDamage")]),
              skill("B", [comp("B", "PassiveBuff", InfluenceStatus="DEF", EffectValue=10),
                          comp("B", "EventTrigger", ConditionOR=["OnBlock"]), comp("B", "InheritDamage")])]
    rep = _rep_with(words, [], skills, {"TM_A_Intro": "當格擋時，造成刺擊", "TM_B_Intro": "當格擋時，造成刺擊"})
    assert rep["A"].extra == [] and rep["A"].status == "ok"
    assert rep["B"].extra == [("PassiveBuff", "DEF")]          # 有屬性的照樣要說明寫出來


_REAL = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                     "plugins", "hlo_skill_intro", "SkillIntroRules.json")


def _real_compose(text, **master):
    from hlo_skill_intro.intro_rules import load_rules
    from hlo_skill_intro.intro_apply import compose_skill
    rules, errs = load_rules(_REAL)
    assert not errs, errs
    m = {"SkillID": "X_1", "Job": "Sword", **master}
    return compose_skill(text, rules, m, None)


def test_main_damage_takes_skill_damage_when_text_has_no_number():
    c = _real_compose("對目標造成物理傷害", Damage=1.3)
    hit = next(i for i, x in enumerate(c.components) if x["SkillComponentID"] == "Damage")
    assert c.components[hit]["EffectValue"] == 1.3
    assert (hit, "EffectValue") in c.assumed            # 不是說明寫的，既有資料有值就不蓋


def test_main_damage_keeps_number_written_in_text():
    c = _real_compose("對目標造成135%物理傷害", Damage=1.3)
    hit = next(x for x in c.components if x["SkillComponentID"] == "Damage")
    assert abs(hit["EffectValue"] - 1.35) < 1e-9


def test_main_damage_left_blank_when_skill_damage_zero():
    c = _real_compose("對目標造成物理傷害", Damage=0)
    hit = next(x for x in c.components if x["SkillComponentID"] == "Damage")
    assert "EffectValue" not in hit


def test_skill_damage_does_not_overwrite_existing_row():
    mgr = make_env([skill("A", [comp("A", "Damage", EffectValue=1.1)], Damage=2.3)], {})
    _, m = master_of(mgr, "A")
    p = plan_apply(m, rows_of(mgr, "A"), _real_compose("對目標造成物理傷害", Damage=2.3), *cols(mgr))
    assert all(ch.field != "EffectValue" for cp in p.comps for ch in cp.changes)


def test_hit_reduce_own_cooldown_like_praetorian_8():
    c = _real_compose("對周圍目標最多10名造成物理傷害，每擊中一名目標減少此技能1秒的冷卻時間", Damage=2.2,
                      Characteristic="True")          # 主動技：遊戲只讀這招自己的 PassiveBuff
    got = [x for x in c.components if x.get("InfluenceStatus") == "HitReduceSec"]
    assert len(got) == 1 and got[0]["SkillComponentID"] == "PassiveBuff"
    assert got[0]["EffectValue"] == 1 and got[0]["AddType"] == "Value"
    assert not any("減少此技能" in u[2] for u in c.unmatched)


def test_per_stack_damage_with_max_like_magister_12():
    c = _real_compose("每層增加25%傷害最多4層")
    got = [x for x in c.components if x["SkillComponentID"] == "AdditiveBuff"]
    assert len(got) == 1 and got[0]["InfluenceStatus"] == "IncreaseDmg"
    assert abs(got[0]["EffectValue"] - 0.25) < 1e-9 and got[0]["AddType"] == "Rate"
    assert str(got[0]["Bonus"]) in ("4", "4.0")
    assert c.unmatched == []


def _comps(c, cid, status=None):
    return [x for x in c.components if x["SkillComponentID"] == cid
            and (status is None or x.get("InfluenceStatus") == status)]


def _unread(c, word):
    return [u for u in c.unmatched if word in u[2]]


def test_smoke_soldier_summon_like_smokescout_3():
    # 2026-12-21 使用者定：召喚物用 Summon，InfluenceStatus 寫召喚對象、秒數是存在時間、Bonus 是上限
    c = _real_compose("使用菸斗吐出的煙霧，製作一個可受操作的煙兵，每個煙兵存在時間為5秒。"
                      "每過冷卻時間可以儲存一個煙兵，上限為5個", Characteristic="True")
    got = _comps(c, "Summon", "SmokeSoldier")
    assert len(got) == 1, c.components
    assert got[0]["EffectDurationTime"] == 5
    assert str(got[0]["Bonus"]) in ("5", "5.0")
    assert not _unread(c, "煙兵"), c.unmatched


def test_summon_without_time_limit_like_smokescout_10():
    c = _real_compose("召喚一個沒有存在時間限制的煙兵，不可對其進行任何操作，但是可以獲得其一定範圍內的視野，"
                      "此煙兵受到任何攻擊後直接消失。", Characteristic="True")
    got = _comps(c, "Summon", "SmokeSoldier")
    assert len(got) == 1 and got[0]["EffectDurationTime"] == -1, c.components


def test_needs_smoke_soldier_like_smokescout_11():
    c = _real_compose("有存在在戰場上的煙兵才可以使用，對指定的煙兵進行爆炸操作，"
                      "造成煙兵周為小範圍內的敵方目標最多3名傷害。", Characteristic="True", Damage=1.2)
    hit = _comps(c, "Damage")[0]
    assert "HasSummon_SmokeSoldier" in hit.get("ConditionOR", []), hit


def test_needs_beast_like_beasttamer():
    for name, code in (("厄俄斯", "Eos"), ("黑卡蒂", "Hecate"), ("雷亞", "Rhea"),
                       ("塞勒涅", "Selene"), ("諾托斯", "Notos")):
        c = _real_compose(f"召喚{name}才可以使用。對目標進行任何攻擊時，有一定的機率造成暈眩持續0.5秒",
                          Characteristic="True")
        cc = _comps(c, "CrowdControl", "Stun")
        assert cc and f"HasSummon_{code}" in cc[0].get("ConditionOR", []), (name, c.components)
        assert not _unread(c, "召喚"), (name, c.unmatched)


def test_mine_limit_like_hunter_14():
    # 地雷照陷阱寫（PlaceTrap 那一套）：Hunter_14「可以安裝持有的陷阱，最多安裝10個」
    c = _real_compose("可以安裝持有的地雷，最多安裝10個", Characteristic="False")
    got = _comps(c, "PassiveBuff", "TrapLimit")
    assert len(got) == 1 and got[0]["EffectValue"] == 10, c.components
    assert c.unmatched == [], c.unmatched


def test_mine_dismantle_like_hunter_15():
    c = _real_compose("拆除自己安裝並未觸發、以及偵測到的地雷", Characteristic="True")
    assert _comps(c, "Utility", "Dismantle"), c.components
    assert c.unmatched == [], c.unmatched


def test_mine_place_is_trap():
    c = _real_compose("對指定區域埋藏推疊的地雷3個，當有目標觸發地雷時，造成3次爆炸傷害。", Characteristic="True")
    assert _comps(c, "PlaceTrap"), c.components
    assert not _unread(c, "地雷"), c.unmatched


def test_curse_mark_spreads_like_voodoo_3():
    # 2026-12-21 使用者定：增傷疊在被詛咒的目標身上；詛咒技能打中才觸發；擴散用 Utility:Spread
    c = _real_compose("施放任何詛咒類型的技能對目標造成傷害時，附上此負面狀態，當接收下次的詛咒傷害時每層增加25%傷害最多4層，"
                      "並向一定距離內的最多2名敵方單位擴散1層此狀態（若數量眾多以生命最高的敵方玩家單位優先）",
                      Characteristic="False", Job="Voodoo")
    trig = _comps(c, "EventTrigger")
    assert trig and "OnHit_Curse" in trig[0].get("ConditionOR", []), c.components
    mark = _comps(c, "AdditiveBuff")
    assert len(mark) == 1, c.components
    m = mark[0]
    assert m["InfluenceStatus"] == "Branded" and m["EffectReceive"] == -1 and m["TargetCount"] == 1, m
    assert abs(m["EffectValue"] - 0.25) < 1e-9 and m["AddType"] == "Rate" and str(m["Bonus"]) in ("4", "4.0"), m
    sp = _comps(c, "Utility", "Spread")
    assert len(sp) == 1, c.components
    assert sp[0]["TargetCount"] == 2 and sp[0]["EffectValue"] == 1 and sp[0]["Bonus"] == "HighestHp", sp[0]
    assert c.unmatched == [], c.unmatched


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

