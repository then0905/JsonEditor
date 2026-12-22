"""HLO 擴充：說明數值佔位符 {顯示文字:參照}（無 Qt）。

用法：  .venv/Scripts/python.exe tests/test_intro_placeholders.py
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "plugins"))  # 擴充資料夾

from hlo_skill_intro.intro_placeholders import (  # noqa: E402
    parse_ref, strip, format_display, resolve, sync_text, make_ref, insert)


def C(cid, **kw):
    return {"SkillComponentID": cid, **kw}


COMPS = [C("Damage", EffectValue="1.35", TargetCount="5"),
         C("Debuff", EffectValue="0.15", EffectDurationTime="2.5", InfluenceStatus="SpeedSlow"),
         C("Damage", EffectValue=0.8)]
MASTER = {"ChantTime": "2"}


def test_parse_ref_defaults_field_by_unit():
    r = parse_ref("Damage", "135%")
    assert (r.target, r.index, r.field, r.is_skill) == ("Damage", 1, "EffectValue", False)
    assert parse_ref("Debuff", "2.5秒").field == "EffectDurationTime"
    assert parse_ref("Damage", "五名").field == "TargetCount"
    r = parse_ref("Damage#2.Bonus", "3秒")
    assert (r.index, r.field) == (2, "Bonus")
    r = parse_ref("技能.ChantTime", "2秒")
    assert r.is_skill and r.field == "ChantTime"
    assert parse_ref("Damage", "很多") is None          # 沒單位又沒指定欄位
    assert parse_ref("壞 掉", "1%") is None


def test_strip_gives_plain_text_and_spans():
    raw = "造成{135%:Damage}傷害，緩速{15%:Debuff}"
    plain, phs = strip(raw)
    assert plain == "造成135%傷害，緩速15%"
    assert [(p.display, p.ref) for p in phs] == [("135%", "Damage"), ("15%", "Debuff")]
    assert plain[phs[1].plain_start:phs[1].plain_end] == "15%"
    assert raw[phs[1].raw_start:phs[1].raw_end] == "{15%:Debuff}"


def test_format_display_scales_percent_and_keeps_unit():
    assert format_display("135%", 1.5) == "150%"
    assert format_display("2.5秒", 3) == "3秒"
    assert format_display("五名", 5) == "5名"
    assert format_display("15%", 0.125) == "12.5%"


def test_negative_values_display_as_absolute():
    assert format_display("0.25點", -0.25) == "0.25點"
    assert format_display("10%", -0.3) == "30%"
    comps = [C("PassiveBuff", EffectValue="-0.25")]
    assert sync_text("降低{0.25點:PassiveBuff}攻擊速度", {}, comps).changes == []      # 數值一樣，不算過期
    comps = [C("PassiveBuff", EffectValue="-0.3")]
    assert sync_text("降低{0.25點:PassiveBuff}攻擊速度", {}, comps).text == "降低{0.3點:PassiveBuff}攻擊速度"


def test_resolve_by_index_and_skill_field():
    assert resolve(parse_ref("Damage", "135%"), MASTER, COMPS) == 1.35
    assert resolve(parse_ref("Damage#2", "80%"), MASTER, COMPS) == 0.8
    assert resolve(parse_ref("Debuff", "2.5秒"), MASTER, COMPS) == 2.5
    assert resolve(parse_ref("技能.ChantTime", "2秒"), MASTER, COMPS) == 2
    assert resolve(parse_ref("Damage#3", "1%"), MASTER, COMPS) is None
    assert resolve(parse_ref("Health", "1%"), MASTER, COMPS) is None


def test_sync_updates_only_changed_numbers():
    raw = "最多{五名:Damage}造成{100%:Damage}傷害，緩速{15%:Debuff}，持續{2秒:Debuff}"
    res = sync_text(raw, MASTER, COMPS)
    assert res.text == "最多{五名:Damage}造成{135%:Damage}傷害，緩速{15%:Debuff}，持續{2.5秒:Debuff}"
    assert res.changes == [("100%", "135%"), ("2秒", "2.5秒")]      # 五名＝5 一樣，不改寫成 5名
    assert res.errors == []


def test_sync_reports_unresolvable_and_keeps_text():
    raw = "回復{30%:Health}生命值"
    res = sync_text(raw, MASTER, COMPS)
    assert res.text == raw and res.changes == []
    assert len(res.errors) == 1 and "Health" in res.errors[0]


def test_make_ref_adds_index_and_field_only_when_needed():
    assert make_ref("Damage", 1, "EffectValue", "135%") == "Damage"
    assert make_ref("Damage", 2, "EffectValue", "80%") == "Damage#2"
    assert make_ref("Damage", 1, "Bonus", "3秒") == "Damage.Bonus"
    assert make_ref(None, 0, "ChantTime", "2秒") == "技能.ChantTime"


def test_insert_wraps_plain_numbers_and_skips_existing():
    raw = "造成{135%:Damage}傷害，緩速15%，持續2.5秒"
    plain, _ = strip(raw)
    a = plain.index("15%")
    b = plain.index("2.5秒")
    c = plain.index("135%")
    out = insert(raw, [(a, a + 3, "Debuff"), (b, b + 4, "Debuff"), (c, c + 4, "Damage")])
    assert out == "造成{135%:Damage}傷害，緩速{15%:Debuff}，持續{2.5秒:Debuff}"



def test_keyed_value_inside_list_field():
    """條件、Bonus 裡「代碼_數字」的數字：{30%:Debuff.ConditionOR.Random}、{1秒:ComboSystem.Bonus.CDRefund}。"""
    r = parse_ref("Debuff#2.ConditionOR.Random", "30%")
    assert (r.target, r.index, r.field, r.key) == ("Debuff", 2, "ConditionOR", "Random")
    assert parse_ref("Damage.Bonus", "3秒").key == ""
    comps = [C("Debuff", ConditionOR=["EquipWeapon_Bow", "Random_0.3"]),
             C("ComboSystem", Bonus="CDRefund_1,Interval_3"),
             C("Damage", Bonus="PerStack_Poisoned_0.2")]
    assert resolve(parse_ref("Debuff.ConditionOR.Random", "30%"), {}, comps) == 0.3
    assert resolve(parse_ref("ComboSystem.Bonus.Interval", "3秒"), {}, comps) == 3
    assert resolve(parse_ref("Damage.Bonus.PerStack_Poisoned", "20%"), {}, comps) == 0.2
    assert resolve(parse_ref("ComboSystem.Bonus.Missing", "3秒"), {}, comps) is None
    assert make_ref("Debuff", 2, "ConditionOR", "30%", "Random") == "Debuff#2.ConditionOR.Random"
    res = sync_text("有{25%:Debuff.ConditionOR.Random}機率", {}, comps)
    assert res.text == "有{30%:Debuff.ConditionOR.Random}機率", res.text

def test_skill_list_field_by_code():
    """「(消耗{3支:技能.ExtraCostList.Arrow}箭)」：技能的清單欄位裡，有值等於代碼（Arrow）那一筆的數字（CostQty）。"""
    r = parse_ref("技能.ExtraCostList.Arrow", "3支")
    assert r.is_skill and (r.field, r.key) == ("ExtraCostList", "Arrow"), r
    master = {"ExtraCostList": [{"SkillID": "Archer_2", "CostType": "Arrow", "CostID": "Arrow", "CostQty": "3"}]}
    assert resolve(r, master, []) == 3
    assert resolve(parse_ref("技能.ExtraCostList.Mana", "3支"), master, []) is None     # 沒有這種消耗
    assert resolve(r, {}, []) is None
    res = sync_text("(消耗{1支:技能.ExtraCostList.Arrow}箭)", master, [])
    assert res.text == "(消耗{3支:技能.ExtraCostList.Arrow}箭)" and not res.errors, res


def test_component_count_ref():
    """「最多{3次:組件數.Damage+MultipleDamage}」：這招有幾個指定組件（Warrior_3：1 個 Damage＋2 個 MultipleDamage＝3 次）。"""
    r = parse_ref("組件數.Damage+MultipleDamage", "3次")
    assert r is not None and r.count_of == ("Damage", "MultipleDamage") and not r.is_skill and not r.is_external, r
    comps = [{"SkillComponentID": "Damage"}, {"SkillComponentID": "MultipleDamage"},
             {"SkillComponentID": "MultipleDamage"}, {"SkillComponentID": "Debuff"}]
    assert resolve(r, {}, comps) == 3
    assert resolve(r, {}, comps + [{"SkillComponentID": "MultipleDamage"}]) == 4     # 多加一段 → 4 次
    assert resolve(r, {}, [{"SkillComponentID": "Debuff"}]) is None                  # 一個都沒有：對不到
    res = sync_text("最多{3次:組件數.Damage+MultipleDamage}", {}, comps[:2])
    assert res.text == "最多{2次:組件數.Damage+MultipleDamage}" and not res.errors, res
    assert parse_ref("組件數.", "3次") is None and parse_ref("組件數.Damage+", "3次") is None


def test_external_ref_reads_other_table():
    """{1.5秒:設定.TrapInstallTime}：數字來自 GameSetting 這類別的表（外部數值表設定前綴）。"""
    r = parse_ref("設定.TrapInstallTime", "1.5秒")
    assert r.is_external and r.target == "設定" and r.field == "TrapInstallTime", r
    look = {("設定", "TrapInstallTime"): 2.0}.get
    ext = lambda prefix, key: look((prefix, key))
    raw = "安裝陷阱，{1.5秒:設定.TrapInstallTime}後安裝完畢"
    res = sync_text(raw, {}, [], ext)
    assert res.text == "安裝陷阱，{2秒:設定.TrapInstallTime}後安裝完畢", res.text
    assert sync_text(raw, {}, []).errors                     # 沒給外部數值：對不到，不動
    assert parse_ref("技能.ChantTime", "2秒").is_skill


def test_highlight_spans_mark_display_and_reference_parts():
    from hlo_skill_intro.intro_placeholders import highlight_spans, DISPLAY_COLOR, REF_COLOR
    text = "造成{150%:Damage}傷害，{5名:Damage}"
    assert highlight_spans(text) == [(2, 1, REF_COLOR), (3, 4, DISPLAY_COLOR), (7, 8, REF_COLOR),
                                     (18, 1, REF_COLOR), (19, 2, DISPLAY_COLOR), (21, 8, REF_COLOR)], highlight_spans(text)
    assert highlight_spans("沒有連動數字{不完整") == []
    assert DISPLAY_COLOR != REF_COLOR


def test_plugin_registers_highlight_only_on_skill_tables():
    import hlo_skill_intro as pkg

    class API:
        def __init__(self):
            self.hl = []
        def add_action(self, *a, **k):
            pass
        def on_cell_changed(self, fn):
            pass
        def add_text_highlight(self, fn, when=None):
            self.hl.append((fn, when))

    api = API(); pkg.register(api)
    assert len(api.hl) == 1 and api.hl[0][1] is pkg._is_skill_table
    assert api.hl[0][0]("{2秒:Debuff}")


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
