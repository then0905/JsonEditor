"""HLO 擴充：改 Data 自動同步說明裡的 {顯示:參照}（manager，無 Qt）。

用法：  .venv/Scripts/python.exe tests/test_intro_sync.py
"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "plugins"))  # 擴充資料夾
sys.path.insert(0, HERE)

from json_data_manager import JsonDataManager  # noqa: E402
from text_store import TextStore, norm_path  # noqa: E402
from test_intro_apply import make_env, skill, comp, SUB  # noqa: E402
from hlo_skill_intro import intro_sync  # noqa: E402


def env(skills, texts):
    mgr = make_env(skills, texts)
    tp = os.path.join(os.path.dirname(mgr.json_path), "SkillText.json")
    tm = JsonDataManager(config_path=mgr.config_path)
    tm.load_json(tp)
    store = TextStore(lambda p: tm if norm_path(p) == norm_path(tp) else None, lambda p: None)
    mgr.hooks["text_store"] = store
    mgr.hooks["cell_changed"] = [intro_sync.on_cell_changed]   # 編輯器裡由插件主機轉發
    return mgr, tm


def text_of(tm, key):
    df = tm.tables["SkillText"]
    return str(df.loc[df["TextID"] == key, "TextContent"].iloc[0])


def sub_idx(mgr, sid, n=0):
    df = mgr.sub_tables[SUB]
    return list(df.index[df["SkillID"].astype(str) == sid])[n]


def master_idx(mgr, sid):
    df = mgr.tables["SkillData"]
    return df.index[df["SkillID"].astype(str) == sid][0]


SKILLS = [skill("A", [comp("A", "Damage", EffectValue=1.35),
                      comp("A", "Debuff", EffectValue=0.15, EffectDurationTime=2.5)], ChantTime=2),
          skill("B", [comp("B", "Damage", EffectValue=1.0)])]
TEXTS = {"TM_A_Intro": "造成{135%:Damage}傷害，緩速{15%:Debuff}，持續{2.5秒:Debuff}，吟唱{2秒:技能.ChantTime}",
         "TM_B_Intro": "造成100%傷害"}


def test_editing_effect_value_updates_intro():
    mgr, tm = env(SKILLS, TEXTS)
    mgr.update_cell(SUB, sub_idx(mgr, "A", 0), "EffectValue", "1.5")
    assert text_of(tm, "TM_A_Intro").startswith("造成{150%:Damage}傷害，緩速{15%:Debuff}")
    mgr.update_cell(SUB, sub_idx(mgr, "A", 1), "EffectDurationTime", "3")
    assert "持續{3秒:Debuff}" in text_of(tm, "TM_A_Intro") and tm.dirty


def test_editing_cost_sub_table_updates_intro():
    """技能的其他子表（ExtraCostList）也接進技能資料：改箭矢數量，說明的「消耗N支箭」跟著變。"""
    skills = [skill("C", [comp("C", "Damage", EffectValue=1.0)],
                    ExtraCostList=[{"CostType": "Arrow", "CostID": "Arrow", "CostQty": 1}])]
    mgr, tm = env(skills, {"TM_C_Intro": "造成{100%:Damage}傷害(消耗{1支:技能.ExtraCostList.Arrow}箭)"})
    cost = "SkillData.ExtraCostList"
    assert cost in mgr.sub_tables, list(mgr.sub_tables)
    mgr.update_cell(cost, mgr.sub_tables[cost].index[0], "CostQty", "3")
    assert text_of(tm, "TM_C_Intro").endswith("(消耗{3支:技能.ExtraCostList.Arrow}箭)"), text_of(tm, "TM_C_Intro")


def test_editing_skill_field_updates_intro():
    mgr, tm = env(SKILLS, TEXTS)
    mgr.update_cell("SkillData", master_idx(mgr, "A"), "ChantTime", "1.5")
    assert text_of(tm, "TM_A_Intro").endswith("吟唱{1.5秒:技能.ChantTime}")


def test_plain_intro_and_other_columns_untouched():
    mgr, tm = env(SKILLS, TEXTS)
    mgr.update_cell(SUB, sub_idx(mgr, "B", 0), "EffectValue", "2")
    assert text_of(tm, "TM_B_Intro") == "造成100%傷害" and not tm.dirty
    mgr.update_cell(SUB, sub_idx(mgr, "A", 0), "TargetCount", "3")
    assert not tm.dirty                       # 說明沒寫目標數佔位符 → 不用寫回


def test_hook_errors_are_swallowed():
    mgr, tm = env(SKILLS, TEXTS)

    def boom(*_a):
        raise RuntimeError("測試")
    mgr.hooks["cell_changed"].insert(0, boom)
    mgr.update_cell(SUB, sub_idx(mgr, "A", 0), "EffectValue", "1.6")     # 不可往外拋
    assert "{160%:Damage}" in text_of(tm, "TM_A_Intro")


def test_sync_all_lists_and_fixes_stale_numbers():
    texts = dict(TEXTS, TM_B_Intro="造成{90%:Damage}傷害")
    mgr, tm = env(SKILLS, texts)
    stale = intro_sync.stale_skills(mgr, "SkillData")
    assert [(s.skill_id, s.result.changes) for s in stale] == [("B", [("90%", "100%")])]
    assert intro_sync.sync_all(mgr, "SkillData") == 1
    assert text_of(tm, "TM_B_Intro") == "造成{100%:Damage}傷害"
    assert intro_sync.stale_skills(mgr, "SkillData") == []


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
