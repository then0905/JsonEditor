"""新增資料列的型別預設值測試（int→0 / float→0.0 / bool→false，其餘空白）。

用法：  QT_QPA_PLATFORM=offscreen .venv/Scripts/python.exe tests/test_new_row_defaults.py
"""
import json
import os
import sys
import tempfile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from PySide6.QtWidgets import QApplication

app = QApplication.instance() or QApplication([])

import main as M
from json_data_manager import JsonDataManager, default_for_type, new_row_defaults

SKILLS = [
    {"SkillID": "S1", "Type": "Active", "Name": "火球",
     "Power": 10, "Rate": 1.5, "IsPassive": False, "Tags": ["fire"],
     "Operation": [{"SkillID": "S1", "SkillComponent": "Damage",
                    "EffectValue": 10, "Chance": 0.5, "IsStack": True,
                    "Note": "x"}]},
]

MASTER_TYPES = {
    "SkillID": "string", "Type": "enum", "Name": "string",
    "Power": "int", "Rate": "float", "IsPassive": "bool", "Tags": "array",
}
SUB_TYPES = {
    "SkillID": "string", "SkillComponent": "enum", "EffectValue": "int",
    "Chance": "float", "IsStack": "bool", "Note": "text_ref",
}


def make_editor():
    tmp = tempfile.mkdtemp(prefix="defaults_")
    jpath = os.path.join(tmp, "SkillData.json")
    with open(jpath, "w", encoding="utf-8") as f:
        json.dump(SKILLS, f, ensure_ascii=False)
    mgr = JsonDataManager(config_path=os.path.join(tmp, "config.json"))
    mgr.load_json(jpath)
    cfg = mgr.config["SkillData"]
    cfg["primary_key"] = "SkillID"
    cfg["classification_key"] = "Type"
    cfg["columns"] = {c: {"type": t} for c, t in MASTER_TYPES.items()}
    cfg.setdefault("sub_tables", {}).setdefault("Operation", {})["columns"] = \
        {c: {"type": t} for c, t in SUB_TYPES.items()}
    ed = M.TableEditor("SkillData", mgr)
    return ed, mgr, jpath


def test_default_for_type():
    assert default_for_type("int") == "0"
    assert default_for_type("float") == "0.0"
    assert default_for_type("bool") == "false"
    for t in ("string", "enum", "text_ref", "array", "", None, "unknown"):
        assert default_for_type(t) == "", t
    # 缺型別設定 / 設定值不是 dict → 一律當 string
    row = new_row_defaults(["a", "b", "c"], {"a": {"type": "int"}, "b": None})
    assert row == {"a": "0", "b": "", "c": ""}, row
    print("  PASS  test_default_for_type")


def test_add_master_item_defaults():
    ed, mgr, _ = make_editor()
    ed.current_cls_val = "Active"
    ed._load_cls_list(); ed._load_item_list()
    M.QInputDialog.getText = staticmethod(lambda *a, **k: ("S9", True))
    ed.add_master_item()

    df = mgr.tables["SkillData"]
    row = df[df["SkillID"].astype(str) == "S9"].iloc[0]
    assert row["Power"] == "0",      row["Power"]
    assert row["Rate"] == "0.0",     row["Rate"]
    assert row["IsPassive"] == "false", row["IsPassive"]
    assert row["Name"] == "" and row["Tags"] == ""   # string / array 維持空白
    assert row["Type"] == "Active" and row["SkillID"] == "S9"  # 分類/PK 不被覆蓋
    print("  PASS  test_add_master_item_defaults")


def test_add_classification_defaults():
    ed, mgr, _ = make_editor()
    vals = iter([("Passive", True), ("S8", True)])
    M.QInputDialog.getText = staticmethod(lambda *a, **k: next(vals))
    ed.add_classification()

    df = mgr.tables["SkillData"]
    row = df[df["SkillID"].astype(str) == "S8"].iloc[0]
    assert row["Type"] == "Passive"
    assert (row["Power"], row["Rate"], row["IsPassive"]) == ("0", "0.0", "false")
    assert row["Name"] == ""
    print("  PASS  test_add_classification_defaults")


def test_add_sub_item_defaults():
    ed, mgr, _ = make_editor()
    ed.current_cls_val = "Active"
    ed._load_cls_list(); ed._load_item_list()
    ed._load_editor(mgr.tables["SkillData"].index[0])
    ed._select_sub_tab("Operation")
    ed.add_sub_item()

    sdf = mgr.sub_tables["SkillData.Operation"]
    assert len(sdf) == 2, len(sdf)
    row = sdf.iloc[1]
    assert row["SkillID"] == "S1"                      # FK 仍被填上
    assert row["EffectValue"] == "0"
    assert row["Chance"] == "0.0"
    assert row["IsStack"] == "false"
    assert row["SkillComponent"] == "" and row["Note"] == ""
    print("  PASS  test_add_sub_item_defaults")


def test_saved_json_types():
    """存檔後 bool 是真的 false，不是會炸 GameData.Init 的空字串。"""
    ed, mgr, jpath = make_editor()
    ed.current_cls_val = "Active"
    ed._load_cls_list(); ed._load_item_list()
    ed._load_editor(mgr.tables["SkillData"].index[0])
    ed._select_sub_tab("Operation")
    ed.add_sub_item()
    M.QInputDialog.getText = staticmethod(lambda *a, **k: ("S9", True))
    ed.add_master_item()
    mgr.save_json()   # 無回傳值，失敗會 raise

    with open(jpath, encoding="utf-8") as f:
        data = json.load(f)
    new = [r for r in data if r["SkillID"] == "S9"][0]
    assert new["Power"] == 0 and isinstance(new["Power"], int), new["Power"]
    assert new["Rate"] == 0.0 and isinstance(new["Rate"], float), new["Rate"]
    assert new["IsPassive"] is False, repr(new["IsPassive"])
    assert new["Name"] == "" and new["Tags"] == []
    sub = [r for r in data if r["SkillID"] == "S1"][0]["Operation"][1]
    assert sub["IsStack"] is False, repr(sub["IsStack"])
    assert sub["EffectValue"] == 0 and sub["Chance"] == 0.0
    print("  PASS  test_saved_json_types")


if __name__ == "__main__":
    tests = (test_default_for_type, test_add_master_item_defaults,
             test_add_classification_defaults, test_add_sub_item_defaults,
             test_saved_json_types)
    failed = 0
    for fn in tests:
        try:
            fn()
        except Exception as e:
            failed += 1
            import traceback
            print(f"  FAIL  {fn.__name__}: {e}")
            traceback.print_exc()
    print(f"\n{len(tests) - failed}/{len(tests)} passed")
    sys.exit(1 if failed else 0)
