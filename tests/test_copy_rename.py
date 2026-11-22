"""複製換 ID 規則測試（純 python，免 Qt）。

用法：  .venv/Scripts/python.exe tests/test_copy_rename.py
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from copy_rename import plan_changes, text_plans, increment_id

ITEM_COLS = {
    "CodeID": {"type": "string"},
    "Lv": {"type": "int"},
    "Name": {"type": "text_ref", "text_ref": {"json_path": "ItemText.json",
                                              "key_col": "TextID", "val_col": "TextContent"}},
    "Intro": {"type": "text_ref", "text_ref": {"json_path": "ItemText.json"}},
    "Type": {"type": "text_ref", "text_ref": {"json_path": "CommonText.json"}},
    "FileName": {"type": "string"},
    "Stackability": {"type": "bool"},
}
ROW = {"CodeID": "Potion_Hp_01", "Lv": "1", "Name": "TM_Potion_Hp_01_Name",
       "Intro": "TM_Potion_Hp_01_Intro", "Type": "TM_Potion",
       "FileName": "Potion_Hp_01", "Stackability": "true", "Path": "UI/Item"}
SUB = {"ItemEffectDataList": [
    {"CodeID": "Potion_Hp_01", "ItemComponentID": "Restoration", "Note": "for Potion_Hp_01"}]}


def _plan(row=ROW, sub=SUB, old="Potion_Hp_01", new="Potion_Hp_05", cols=ITEM_COLS):
    return plan_changes(row, sub, old, new, cols, {"ItemEffectDataList": {}},
                        {"CodeID"}, {"ItemEffectDataList": {"CodeID"}})


def test_master_fields_replaced():
    ch = {(c.scope, c.col): c for c in _plan()}
    assert ch[("", "Name")].new == "TM_Potion_Hp_05_Name"
    assert ch[("", "Intro")].new == "TM_Potion_Hp_05_Intro"
    assert ch[("", "FileName")].new == "Potion_Hp_05"
    assert ("", "Type") not in ch          # 共用文字不換
    assert ("", "CodeID") not in ch        # 主鍵另外處理
    assert ("", "Path") not in ch


def test_sub_rows_skip_fk():
    subs = [c for c in _plan() if c.scope == "ItemEffectDataList"]
    assert [(c.row, c.col, c.new) for c in subs] == [(0, "Note", "for Potion_Hp_05")]


def test_whole_word_only():
    row = {"CodeID": "Booty_1", "Name": "TM_Booty_10_Name", "FileName": "Booty_1"}
    ch = plan_changes(row, {}, "Booty_1", "Booty_2", {}, {}, {"CodeID"}, {})
    assert [(c.col, c.new) for c in ch] == [("FileName", "Booty_2")]


def test_numeric_columns_skipped():
    row = {"Lv": "5", "Exp": "5", "Label": "Lv_5"}
    cols = {"Lv": {"type": "int"}, "Exp": {"type": "float"}}
    ch = plan_changes(row, {}, "5", "6", cols, {}, {"Lv"}, {})
    assert [(c.col, c.new) for c in ch] == [("Label", "Lv_6")]


def test_non_string_values_ignored():
    row = {"A": None, "B": 3, "C": "x_Potion_Hp_01"}
    ch = plan_changes(row, {}, "Potion_Hp_01", "P2", {}, {}, set(), {})
    assert [(c.col, c.new) for c in ch] == [("C", "x_P2")]


def test_text_plans_only_text_ref():
    tps = text_plans(_plan())
    got = sorted((t.path, t.key_col, t.val_col, t.src_key, t.new_key) for t in tps)
    assert got == [
        ("ItemText.json", "TextID", "TextContent", "TM_Potion_Hp_01_Intro", "TM_Potion_Hp_05_Intro"),
        ("ItemText.json", "TextID", "TextContent", "TM_Potion_Hp_01_Name", "TM_Potion_Hp_05_Name"),
    ]


def test_text_ref_without_path_has_no_plan():
    cols = {"Name": {"type": "text_ref", "text_ref": {}}}
    ch = plan_changes({"Name": "TM_A_Name"}, {}, "A", "B", cols, {}, set(), {})
    assert len(ch) == 1 and text_plans(ch) == []


def test_increment_id():
    assert increment_id("Sword_01", set()) == "Sword_02"
    assert increment_id("Booty_009", set()) == "Booty_010"
    assert increment_id("A_99", set()) == "A_100"
    assert increment_id("Sword_01", {"Sword_02", "Sword_03"}) == "Sword_04"
    assert increment_id("Revive", set()) is None
    assert increment_id("S9", set()) == "S10"


if __name__ == "__main__":
    fns = [v for k, v in dict(globals()).items() if k.startswith("test_") and callable(v)]
    for f in fns:
        f()
        print("PASS", f.__name__)
    print(f"ALL {len(fns)} PASSED")
