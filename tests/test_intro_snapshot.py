"""HLO 擴充：同步快照（上次一鍵時的資料值）、數字方向、佔位符重新對位。

用法：  .venv/Scripts/python.exe tests/test_intro_snapshot.py
"""
import os
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
sys.path.insert(0, os.path.join(os.path.dirname(HERE), "plugins"))  # 擴充資料夾
sys.path.insert(0, HERE)

from hlo_skill_intro.intro_rules import rules_from_tables  # noqa: E402
from hlo_skill_intro import intro_snapshot as sn  # noqa: E402


def W(word, kind, value="", extra=""):
    return {"Word": word, "Kind": kind, "Value": value, "Extra": extra}


def RS():
    rules, errs = rules_from_tables(
        [W("提升", "動作"), W("近距離物理攻擊", "屬性", "MeleeATK"), W("近距離命中", "屬性", "MeleeHit"),
         W("持續{N}秒", "秒"), W("{N}秒", "秒"), W("{N}點", "點數"), W("{x}%", "百分比"),
         W("造成", "動作"), W("傷害", "名詞")],
        [{"ComboID": "增益", "Needs": "提升;@屬性", "Component": "PassiveBuff", "Status": "@屬性"},
         {"ComboID": "傷害", "Needs": "造成;傷害", "Component": "Damage", "OncePerClause": True}], [])
    assert errs == [], errs
    return rules


def C(cid, **kw):
    return {"SkillComponentID": cid, **kw}


def test_direction_rules():
    assert sn.direction(1.3, 1.25, 1.25, True) == "to_data"
    assert sn.direction(1.25, 1.3, 1.25, True) == "to_text"
    assert sn.direction(1.3, 1.4, 1.25, True) == "ask"
    assert sn.direction(1.3, 1.4, None, True) == "ask"
    assert sn.direction(1.25, 1.25, 9, True) == "same"
    assert sn.direction(1.25, 1.25, None, True) == "same"


def test_percent_rounding():
    assert sn.same_number(0.1, 0.10001, True)
    assert not sn.same_number(0.1, 0.11, True)
    assert sn.same_number(-0.25, 0.25, False)          # 說明顯示絕對值，增減由「提升／降低」表達


def test_number_diff_to_text_and_to_data():
    rules = RS()
    rows = [(0, C("Damage", EffectValue=1.3))]
    d = sn.number_diffs("造成{125%:Damage}傷害", {}, rows, {"Damage": (1.25, "Damage", "")}, rules)
    assert [(x.ref, x.direction) for x in d] == [("Damage", "to_text")], d
    d = sn.number_diffs("造成{130%:Damage}傷害", {}, [(0, C("Damage", EffectValue=1.25))],
                        {"Damage": (1.25, "Damage", "")}, rules)
    assert [(x.ref, x.direction, x.rows) for x in d] == [("Damage", "to_data", [(0, "EffectValue")])], d


def test_shared_number_updates_all_rows():
    rules = RS()
    rows = [(0, C("PassiveBuff", InfluenceStatus="MeleeATK", AddType="Value", EffectValue=3, EffectDurationTime=3)),
            (1, C("PassiveBuff", InfluenceStatus="MeleeHit", AddType="Value", EffectValue=6, EffectDurationTime=3))]
    raw = "提升{3點:PassiveBuff}近距離物理攻擊、{6點:PassiveBuff#2}近距離命中，持續{4秒:PassiveBuff}"
    snap = {"PassiveBuff": (3, "PassiveBuff", "MeleeATK")}
    d = [x for x in sn.number_diffs(raw, {}, rows, snap, rules) if x.direction != "same"]
    assert len(d) == 1 and d[0].direction == "to_data", d
    assert sorted(d[0].rows) == [(0, "EffectDurationTime"), (1, "EffectDurationTime")], d


def test_snapshot_roundtrip_file():
    path = os.path.join(tempfile.mkdtemp(), "snap.json")
    st = sn.SnapshotStore(path)
    st.put("D:/x/SkillData.json", "Mage_1", {"Damage": (1.25, "Damage", ""), "Debuff#2": (3, "Debuff", "Stun")})
    st.save()
    again = sn.SnapshotStore(path)
    assert again.get("D:/x/SkillData.json", "Mage_1") == {"Damage": (1.25, "Damage", ""), "Debuff#2": (3, "Debuff", "Stun")}
    assert again.get("D:/x/SkillData.json", "Mage_2") == {}


def test_snapshot_entries_record_value_and_target():
    rows = [(0, C("Damage", EffectValue=1.25)), (3, C("Debuff", InfluenceStatus="SpeedSlow", EffectDurationTime=2)),
            (5, C("Debuff", InfluenceStatus="Stun", EffectDurationTime=1))]
    e = sn.snapshot_entries("造成{125%:Damage}傷害，暈眩{1秒:Debuff#2}，吟唱{2秒:技能.ChantTime}", {"ChantTime": 2}, rows)
    assert e == {"Damage": (1.25, "Damage", ""), "Debuff#2": (1, "Debuff", "Stun"), "技能.ChantTime": (2, "", "")}, e


# ── Task 6：佔位符重新對位 ─────────────────────────────────────────────
SNAP_STUN = {"Debuff#2": (1, "Debuff", "Stun")}


def test_remap_after_insert():
    comps = [C("Debuff", InfluenceStatus="SpeedSlow"), C("Debuff", InfluenceStatus="Bleeding"),
             C("Debuff", InfluenceStatus="Stun", EffectDurationTime=1)]
    r = sn.remap_refs("暈眩{1秒:Debuff#2}", comps, SNAP_STUN)
    assert r.text == "暈眩{1秒:Debuff#3}" and r.changed == [("Debuff#2", "Debuff#3")] and r.broken == [], r


def test_remap_ambiguous_is_broken():
    comps = [C("Debuff", InfluenceStatus="SpeedSlow"), C("Debuff", InfluenceStatus="Bleeding"),
             C("Debuff", InfluenceStatus="Stun"), C("Debuff", InfluenceStatus="Stun")]
    r = sn.remap_refs("暈眩{1秒:Debuff#2}", comps, SNAP_STUN)
    assert r.text == "暈眩{1秒:Debuff#2}" and r.changed == [] and r.broken == ["Debuff#2"], r


def test_remap_no_snapshot_keeps_text():
    comps = [C("Debuff", InfluenceStatus="SpeedSlow"), C("Debuff", InfluenceStatus="Bleeding")]
    r = sn.remap_refs("暈眩{1秒:Debuff#2}", comps, {})
    assert r.text == "暈眩{1秒:Debuff#2}" and r.changed == [] and r.broken == [], r


def test_remap_twice_is_noop():
    comps = [C("Debuff", InfluenceStatus="SpeedSlow"), C("Debuff", InfluenceStatus="Bleeding"),
             C("Debuff", InfluenceStatus="Stun", EffectDurationTime=1)]
    once = sn.remap_refs("暈眩{1秒:Debuff#2}", comps, SNAP_STUN)
    again = sn.remap_refs(once.text, comps, SNAP_STUN)
    assert again.text == once.text and again.changed == [], again


def test_remap_keeps_explicit_field():
    comps = [C("Damage"), C("Debuff", InfluenceStatus="SpeedSlow"), C("Debuff", InfluenceStatus="Stun", Bonus=3)]
    snap = {"Debuff.Bonus": (3, "Debuff", "Stun")}
    r = sn.remap_refs("疊{3:Debuff.Bonus}層", comps, snap)
    assert r.text == "疊{3:Debuff#2.Bonus}層", r


def test_rename_refs_is_simultaneous():
    from hlo_skill_intro.intro_snapshot import rename_refs
    old = {"Debuff": (3, "Debuff", "Burn"), "Debuff#2": (5, "Debuff", "SpeedSlow"), "Damage": (1.2, "Damage", "")}
    new = rename_refs(old, [("Debuff", "Debuff#2"), ("Debuff#2", "Debuff#3")])
    assert new == {"Debuff#2": (3, "Debuff", "Burn"), "Debuff#3": (5, "Debuff", "SpeedSlow"), "Damage": (1.2, "Damage", "")}


def test_corrupt_snapshot_file_is_empty_with_error():
    import tempfile
    p = os.path.join(tempfile.mkdtemp(), "s.json")
    with open(p, "w", encoding="utf-8") as f:
        f.write("{壞掉")
    st = sn.SnapshotStore(p)
    assert st.get("x", "A") == {} and st.error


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
