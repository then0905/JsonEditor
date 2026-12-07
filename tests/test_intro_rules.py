"""HLO 擴充：技能說明規則引擎（無 Qt）。

用法：  .venv/Scripts/python.exe tests/test_intro_rules.py
"""
import os
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from plugins.hlo.intro_rules import parse_number, rules_from_rows, load_rules, find_matches  # noqa: E402


def R(rid, pat, acts, pri=None):
    return {"RuleID": rid, "Category": "", "Pattern": pat, "Priority": pri, "Note": "",
            "Actions": [dict(zip(("Kind", "Target", "Field", "Value"), a)) for a in acts]}


def test_parse_number():
    assert parse_number("3") == 3 and parse_number("2.5") == 2.5
    assert parse_number("三") == 3 and parse_number("兩") == 2 and parse_number("十") == 10
    assert parse_number("十五") == 15 and parse_number("二十") == 20 and parse_number("二十五") == 25
    assert parse_number("abc") is None


def test_placeholder_and_percent():
    rules, errs = rules_from_rows([R("a", "緩速{x}%", [("新增組件", "本規則組件", "", "Debuff")]),
                                   R("b", "最多{N}名", [("設定欄位", "全部組件", "TargetCount", "{N}")])])
    assert errs == []
    ms = find_matches("最多五名，緩速15%", rules)
    assert [(m.rule.rule_id, m.values) for m in ms] == [("b", {"N": 5}), ("a", {"x": 0.15})]


def test_longer_rule_wins_and_no_double_count():
    rules, _ = rules_from_rows([R("s", "暈眩", [("新增組件", "本規則組件", "", "CrowdControl")]),
                                R("l", "附帶{秒}秒暈眩", [("新增組件", "本規則組件", "", "CrowdControl")])])
    ms = find_matches("並附帶1秒暈眩", rules)
    assert [m.rule.rule_id for m in ms] == ["l"] and ms[0].values == {"秒": 1}


def test_priority_beats_length():
    rules, _ = rules_from_rows([R("long", "神聖屬性的砍擊", [("新增組件", "本規則組件", "", "Damage")]),
                                R("hi", "神聖屬性", [("新增組件", "本規則組件", "", "ElementDamage")], pri=10)])
    assert [m.rule.rule_id for m in find_matches("神聖屬性的砍擊", rules)] == ["hi"]


def test_same_rule_matches_twice():
    rules, _ = rules_from_rows([R("d", "持續{秒}秒", [("設定欄位", "全部組件", "EffectDurationTime", "{秒}")])])
    assert [m.values["秒"] for m in find_matches("持續2秒，再持續3秒", rules)] == [2, 3]


def test_bad_rules_reported_others_work():
    rules, errs = rules_from_rows([
        R("ok", "暈眩", [("新增組件", "本規則組件", "", "CrowdControl")]),
        R("noadd", "出血", [("設定欄位", "本規則組件", "InfluenceStatus", "Bleeding")]),
        R("kind", "緩速", [("刪除組件", "本規則組件", "", "")]),
        R("tgt", "冰凍", [("新增組件", "某處", "", "CrowdControl")]),
        R("dup", "{a}到{a}", [("設定欄位", "技能", "X", "{a}")]),
        R("sym", "(按住)+", [("新增組件", "本規則組件", "", "Channeled")]),
    ])
    assert {r.rule_id for r in rules} == {"ok", "sym"}
    assert len(errs) == 4
    assert {t for t in ("noadd", "kind", "tgt", "dup") if any(t in e for e in errs)} == {"noadd", "kind", "tgt", "dup"}
    assert [m.rule.rule_id for m in find_matches("(按住)+", rules)] == ["sym"]


def test_load_rules_bad_json():
    p = os.path.join(tempfile.mkdtemp(), "r.json")
    with open(p, "w", encoding="utf-8") as f:
        f.write("{壞")
    rules, errs = load_rules(p)
    assert rules == [] and len(errs) == 1
    assert load_rules(p + ".none")[1]      # 找不到檔 → 有錯誤訊息


from plugins.hlo.intro_rules import compose, segments  # noqa: E402

BASE = [
    R("tgt", "最多{N}名", [("設定欄位", "全部組件", "TargetCount", "{N}")]),
    R("dmg", "造成", [("新增組件", "本規則組件", "", "Damage"), ("設定欄位", "全部組件", "EffectReceive", "-1")]),
    R("slow", "緩速命中目標移動速度{x}%", [("新增組件", "本規則組件", "", "Debuff"),
                                     ("設定欄位", "本規則組件", "InfluenceStatus", "SpeedSlow"),
                                     ("設定欄位", "本規則組件", "EffectValue", "{x}")]),
    R("dur", "持續{秒}秒", [("設定欄位", "全部組件", "EffectDurationTime", "{秒}")]),
    R("shield", "裝備盾牌", [("加入清單", "第一個組件", "ConditionOR", "EquipWeapon_HeavyShield")]),
    R("jump", "跳躍至指定地點", [("新增組件", "本規則組件", "", "Lunge"), ("設定欄位", "技能", "Type", "Circle")]),
]


def test_compose_order_targets_values():
    rules, _ = rules_from_rows(BASE)
    c = compose("跳躍至指定地點，並對最多五名造成傷害，並緩速命中目標移動速度15%，持續2.5秒", rules)
    assert [x["SkillComponentID"] for x in c.components] == ["Lunge", "Damage", "Debuff"]
    assert c.origins == ["jump", "dmg", "slow"]
    assert all(x["TargetCount"] == 5 for x in c.components)
    assert c.components[2]["EffectValue"] == 0.15 and c.components[2]["InfluenceStatus"] == "SpeedSlow"
    assert all(x["EffectDurationTime"] == 2.5 for x in c.components)
    assert c.skill_fields == {"Type": "Circle"}


def test_compose_list_field_on_first_component():
    rules, _ = rules_from_rows(BASE)
    c = compose("裝備盾牌才可以使用，對最多一名造成傷害", rules)
    assert c.components[0]["ConditionOR"] == ["EquipWeapon_HeavyShield"]


def test_segments_and_unmatched():
    assert [s[2] for s in segments("對一個敵對目標，並附帶暈眩。 ")] == ["對一個敵對目標", "附帶暈眩"]
    rules, _ = rules_from_rows(BASE)
    c = compose("造成傷害，召喚一隻狼", rules)
    assert [u[2] for u in c.unmatched] == ["召喚一隻狼"]


def test_wildcard_skips_adjectives_not_punctuation():
    rules, errs = rules_from_rows([R("d", "造成*傷害", [("新增組件", "本規則組件", "", "Damage")])])
    assert errs == []
    assert [m.rule.rule_id for m in find_matches("造成較高的傷害", rules)] == ["d"]
    assert [m.rule.rule_id for m in find_matches("造成傷害", rules)] == ["d"]
    assert find_matches("造成暈眩，再受到傷害", rules) == []      # 不跨標點


def test_wildcard_blocked_by_taken_text():
    rules, _ = rules_from_rows([
        R("d", "造成*傷害", [("新增組件", "本規則組件", "", "Damage")]),
        R("fire", "火屬性", [("新增組件", "本規則組件", "", "ElementDamage"),
                          ("設定欄位", "本規則組件", "InfluenceStatus", "FireDamage")], pri=10)])
    c = compose("造成火屬性傷害", rules)
    assert [x["SkillComponentID"] for x in c.components] == ["ElementDamage"]


def test_replace_component_kind():
    rules, errs = rules_from_rows([
        R("atk", "提升攻擊力", [("新增組件", "本規則組件", "", "PassiveBuff"),
                             ("設定欄位", "本規則組件", "InfluenceStatus", "MeleeATK")]),
        R("dmg", "造成傷害", [("新增組件", "本規則組件", "", "Damage")]),
        R("buff", "{秒}秒內", [("更換組件", "全部組件", "PassiveBuff", "ContinuanceBuff"),
                             ("設定欄位", "全部組件", "EffectDurationTime", "{秒}")]),
    ])
    assert errs == []
    c = compose("180秒內，提升攻擊力，造成傷害", rules)
    assert [x["SkillComponentID"] for x in c.components] == ["ContinuanceBuff", "Damage"]
    assert c.components[0]["InfluenceStatus"] == "MeleeATK"
    rules2, _ = rules_from_rows([
        R("atk", "攻擊力", [("新增組件", "本規則組件", "", "PassiveBuff"),
                         ("設定欄位", "本規則組件", "InfluenceStatus", "MeleeATK")]),
        R("crt", "暴擊率", [("新增組件", "本規則組件", "", "PassiveBuff"),
                         ("設定欄位", "本規則組件", "InfluenceStatus", "Crt")]),
        R("bow", "裝備弓時", [("更換組件", "全部組件", "PassiveBuff(MeleeATK)", "PassiveBuff(RemoteATK)")]),
    ])
    c2 = compose("裝備弓時，提升攻擊力、暴擊率", rules2)
    assert [(x["SkillComponentID"], x["InfluenceStatus"]) for x in c2.components] == \
        [("PassiveBuff", "RemoteATK"), ("PassiveBuff", "Crt")]
    bad, errs = rules_from_rows([R("x", "某", [("更換組件", "本規則組件", "A", "B")])])
    assert bad == [] and len(errs) == 1


def test_segments_do_not_split_inside_brackets():
    assert [s[2] for s in segments("裝備單手武器(槌、劍)時，提升攻擊力")] == ["裝備單手武器(槌、劍)時", "提升攻擊力"]
    assert [s[2] for s in segments("吟唱5秒（無法縮減，也無法減免），造成傷害")] == \
        ["吟唱5秒（無法縮減，也無法減免）", "造成傷害"]


def test_needs_rewrite_category_is_reported_as_unmatched():
    rows = [R("as", "攻擊速度", [("新增組件", "本規則組件", "", "PassiveBuff"),
                               ("設定欄位", "本規則組件", "InfluenceStatus", "AS")]),
            R("vague", "攻擊力", [])]
    rows[1]["Category"] = "要改寫"
    rules, errs = rules_from_rows(rows)
    assert errs == []
    c = compose("提升攻擊力以及攻擊速度", rules)
    assert [x["InfluenceStatus"] for x in c.components] == ["AS"]
    assert [u[2] for u in c.unmatched] == ["攻擊力"]
    assert [m.rule.rule_id for m in c.matches] == ["as"]


def test_component_own_value_beats_all_components():
    rules, _ = rules_from_rows([
        R("heal", "回復*生命值", [("新增組件", "本規則組件", "", "Health")]),
        R("threat", "仇恨值", [("新增組件", "本規則組件", "", "Utility"),
                            ("設定欄位", "本規則組件", "TargetCount", "-4")]),
        R("one", "一名友軍", [("設定欄位", "全部組件", "TargetCount", "1")]),
    ])
    c = compose("對一名友軍回復生命值，小量提升怪物的仇恨值", rules)
    assert [(x["SkillComponentID"], x["TargetCount"]) for x in c.components] == \
        [("Health", "1"), ("Utility", "-4")]


def test_previous_component_target():
    rules, errs = rules_from_rows([
        R("dmg", "造成傷害", [("新增組件", "本規則組件", "", "Damage")]),
        R("slow", "緩速", [("新增組件", "本規則組件", "", "Debuff")]),
        R("dur", "持續{秒}秒", [("設定欄位", "前一個組件", "EffectDurationTime", "{秒}")]),
    ])
    assert errs == []
    c = compose("造成傷害，並緩速，持續2.5秒", rules)
    assert "EffectDurationTime" not in c.components[0]
    assert c.components[1]["EffectDurationTime"] == 2.5
    assert compose("持續3秒", rules).components == []      # 前面沒有組件 → 略過


def test_malformed_chinese_number_does_not_crash():
    assert parse_number("十十") is None and parse_number("二十十") is None
    rules, _ = rules_from_rows([R("p", "提升{n}點", [("設定欄位", "技能", "X", "{n}")])])
    assert compose("提升十十點", rules).skill_fields == {}


def test_wildcard_at_pattern_edges_rejected():
    rules, errs = rules_from_rows([R("a", "*傷害", []), R("b", "傷害*", []), R("c", "*", [])])
    assert rules == [] and len(errs) == 3


def test_keywords_any_distance_in_same_sentence():
    rules, errs = rules_from_rows([
        R("heal", "回復…生命值", [("新增組件", "本規則組件", "", "Health")]),
        R("one", "一名友軍", [("設定欄位", "全部組件", "TargetCount", "1")]),
    ])
    assert errs == []
    text = "回復一名在戰場上奮戰已久的友軍的小量生命值"           # 中間隔很多字也算
    assert [x["SkillComponentID"] for x in compose(text, rules).components] == ["Health"]
    c = compose("回復一名友軍的小量生命值", rules)
    assert [(x["SkillComponentID"], x.get("TargetCount")) for x in c.components] == [("Health", "1")]
    assert c.unmatched == []
    m = next(x for x in c.matches if x.rule.rule_id == "heal")
    assert m.spans == [(0, 2), (9, 12)]                      # 只佔用關鍵字本身


def test_keywords_do_not_cross_sentence_or_taken_text():
    rules, _ = rules_from_rows([
        R("heal", "回復…生命值", [("新增組件", "本規則組件", "", "Health")]),
        R("dmg", "造成…傷害", [("新增組件", "本規則組件", "", "Damage")]),
        R("fire", "火屬性", [("新增組件", "本規則組件", "", "ElementDamage")], pri=10),
    ])
    assert compose("回復速度提升，並降低生命值", rules).components == []
    assert [x["SkillComponentID"] for x in compose("造成火屬性傷害", rules).components] == ["ElementDamage"]


def test_keywords_gap_may_contain_modifiers():
    rules, _ = rules_from_rows([
        R("heal", "回復…生命值", [("新增組件", "本規則組件", "", "Health")]),
        R("party", "自身及隊友", [("設定欄位", "全部組件", "TargetCount", "-1")]),
        R("dmg", "造成…傷害", [("新增組件", "本規則組件", "", "Damage")]),
        R("max", "最多{N}名", [("設定欄位", "全部組件", "TargetCount", "{N}")]),
    ])
    c = compose("回復自身及隊友的生命值", rules)
    assert [(x["SkillComponentID"], x.get("TargetCount")) for x in c.components] == [("Health", "-1")]
    c = compose("造成周圍最多3名敵人物理傷害", rules)
    assert [(x["SkillComponentID"], x.get("TargetCount")) for x in c.components] == [("Damage", 3)]


def test_keywords_order_matters():
    rules, _ = rules_from_rows([R("heal", "回復…生命值", [("新增組件", "本規則組件", "", "Health")])])
    assert compose("生命值會回復", rules).components == []


def test_contiguous_phrase_beats_keywords_of_same_length():
    rules, _ = rules_from_rows([
        R("kw", "使用…砍擊", [("新增組件", "本規則組件", "", "Damage")]),
        R("hi", "傷害較高", [("新增組件", "本規則組件", "", "Damage")]),
    ])
    c = compose("對一個敵對目標使用傷害較高的砍擊", rules)
    assert [m.rule.rule_id for m in c.matches] == ["hi"] and len(c.components) == 1


def test_placeholder_names_do_not_change_order():
    a, _ = rules_from_rows([R("x", "持續{秒數很長的名字}秒", []), R("y", "持續五秒鐘", [])])
    assert [r.rule_id for r in a] == ["y", "x"]          # 實際字數 4 < 5，名稱長短不影響


def test_keyword_separator_misuse_rejected():
    rules, errs = rules_from_rows([R("a", "…生命值", []), R("b", "回復…", []), R("c", "回復……生命值", [])])
    assert rules == [] and len(errs) == 3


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
