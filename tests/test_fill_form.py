"""對照補齊表單的純邏輯（欄位分類、規則↔格子、格子錯誤），無 Qt。

用法：  .venv/Scripts/python.exe tests/test_fill_form.py
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from fill_form import (KIND_PK, KIND_TEXT, KIND_SHARED, KIND_VALUE,  # noqa: E402
                       column_kinds, rule_to_cells, cells_to_rule, cell_errors,
                       kept_field_patterns)

COLS = ["CodeID", "Name", "Type", "Intro", "FileName", "Price"]
TEXT = {"Name", "Type", "Intro"}
BASE = {"CodeID": "Book_S1", "Name": "TM_Book_S1_Name", "Type": "TM_SkillBook",
        "Intro": "", "FileName": "Book_S1", "Price": 15}


def test_column_kinds_by_base():
    k = column_kinds(COLS, "CodeID", BASE, TEXT)
    assert k == {"CodeID": KIND_PK, "Name": KIND_TEXT, "Type": KIND_SHARED,
                 "Intro": KIND_SHARED, "FileName": KIND_VALUE, "Price": KIND_VALUE}, k
    # 整字比對：Book_S10 不算含 Book_S1
    k2 = column_kinds(COLS, "CodeID", dict(BASE, Name="TM_Book_S10_Name"), TEXT)
    assert k2["Name"] == KIND_SHARED


def test_column_kinds_without_base():
    k = column_kinds(COLS, "CodeID", None, TEXT)
    assert k["Name"] == KIND_TEXT and k["Type"] == KIND_TEXT and k["Price"] == KIND_VALUE


def test_rule_to_cells_maps_old_rule():
    k = column_kinds(COLS, "CodeID", BASE, TEXT)
    rule = {"id_pattern": "Book_{SkillID}",
            "text_patterns": {"Name": "{Name}之書", "Type": "TM_Item"},      # Type 是共用 → 忽略
            "field_patterns": {"FileName": "Book", "Price": "20"}}
    cells = rule_to_cells(rule, k)
    assert cells == {"CodeID": "Book_{SkillID}", "Name": "{Name}之書",
                     "FileName": "Book", "Price": "20"}, cells


def test_cells_to_rule_skips_blank_and_shared():
    k = column_kinds(COLS, "CodeID", BASE, TEXT)
    cells = {"CodeID": " Book_{SkillID} ", "Name": "{Name}之書", "Type": "亂填",
             "Intro": "", "FileName": "Book", "Price": "   "}
    idp, tp, fp = cells_to_rule(cells, k)
    assert idp == "Book_{SkillID}"
    assert tp == {"Name": "{Name}之書"}
    assert fp == {"FileName": "Book"}


def test_cell_errors():
    errs = cell_errors({"CodeID": "Book_{SkillID}", "Name": "{Nope}之書", "Price": "{Job}{X}"},
                       {"SkillID", "Job", "Name"})
    assert errs == {"Name": "來源沒有 Nope 欄位", "Price": "來源沒有 X 欄位"}, errs
    assert cell_errors({"Name": "{Nope}"}, set()) == {}           # 還沒選來源 → 不判


def test_column_kinds_with_source_id():
    base = dict(BASE, CodeID="SkillBook_Sword_1", Name="TM_Sword_1_Name")
    assert column_kinds(COLS, "CodeID", base, TEXT)["Name"] == KIND_SHARED
    k = column_kinds(COLS, "CodeID", base, TEXT, extra_ids=["Sword_1"])
    assert k["Name"] == KIND_TEXT                      # 底稿反推出的來源 ID 也會被換 → 每筆自己的文字


def test_kept_field_patterns():
    k = column_kinds(COLS, "CodeID", BASE, TEXT)
    rule = {"field_patterns": {"Name": "TM_Fixed", "FileName": "Book", "Ghost": "x"}}
    assert kept_field_patterns(rule, k) == {"Name": "TM_Fixed", "Ghost": "x"}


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
