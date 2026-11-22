"""條件過濾 UI（TableEditor.add_condition / 標籤 / 計數），offscreen Qt。

用法：  QT_QPA_PLATFORM=offscreen .venv/Scripts/python.exe tests/test_filter_ui.py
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
from json_data_manager import JsonDataManager

ROWS = [
    {"CodeID": "Book_1", "Grp": "G1", "Type": "SkillBook", "Tags": "a,b", "Price": 15},
    {"CodeID": "Book_2", "Grp": "G1", "Type": "SkillBook", "Tags": "b", "Price": 15},
    {"CodeID": "Pot_1", "Grp": "G2", "Type": "Potion", "Tags": "", "Price": 5},
    {"CodeID": "Pot_2", "Grp": "G2", "Type": "Potion", "Tags": "a", "Price": 6},
]


def make():
    tmp = tempfile.mkdtemp(prefix="flt_")
    p = os.path.join(tmp, "Item.json")
    with open(p, "w", encoding="utf-8") as f:
        json.dump(ROWS, f)
    mgr = JsonDataManager(config_path=os.path.join(tmp, "config.json"))
    mgr.load_json(p)
    cfg = mgr.config.setdefault("Item", {})
    cfg["primary_key"] = "CodeID"; cfg["classification_key"] = "Grp"
    ed = M.TableEditor("Item", mgr)
    ed.reload_after_config()
    ed.current_cls_val = M._ALL_GROUPS
    ed._load_cls_list(); ed._load_item_list()
    return ed


def _cards(ed):
    return [str(ed.df.at[ed._card_list.item(i).data(M.Qt.UserRole), "CodeID"])
            for i in range(ed._card_list.count())]


def test_filter_chip_limits_cards_and_count():
    ed = make()
    ed.add_condition("Type", "SkillBook")
    assert _cards(ed) == ["Book_1", "Book_2"]
    assert ed._count_lbl.text() == "顯示 2／4"
    assert not ed._chip_bar.isHidden()
    ed.add_condition("Tags", "a")                         # 陣列欄：包含
    assert _cards(ed) == ["Book_1"]
    print("  PASS  test_filter_chip_limits_cards_and_count")


def test_filter_with_search_and_class():
    ed = make()
    ed.add_condition("Tags", "a")
    assert _cards(ed) == ["Book_1", "Pot_2"]
    ed._filter_edit.setText("Pot")
    assert _cards(ed) == ["Pot_2"]
    ed._filter_edit.setText("")
    ed.current_cls_val = "G1"; ed._load_item_list()
    assert _cards(ed) == ["Book_1"]
    print("  PASS  test_filter_with_search_and_class")


def test_filtered_out_selection_clears_form():
    ed = make()
    idx = ed.df.index[ed.df["CodeID"] == "Pot_1"][0]
    ed._load_editor(idx)
    ed.add_condition("Type", "SkillBook")
    assert ed.current_master_idx is None
    assert ed._panel_hdr.text() == "— 請選擇項目 —"
    assert ed._field_panel is None or ed._field_panel.isHidden()
    ed._load_editor(ed.df.index[ed.df["CodeID"] == "Book_1"][0])
    assert ed._field_panel is not None and not ed._field_panel.isHidden()
    print("  PASS  test_filtered_out_selection_clears_form")


def test_remove_chip_restores():
    ed = make()
    ed.add_condition("Type", "Potion")
    ed.add_condition("Price", "5")
    assert _cards(ed) == ["Pot_1"]
    ed.remove_condition(0)
    assert _cards(ed) == ["Pot_1"] and ed._conds == [("Price", "5", False)]
    ed.remove_condition(0)
    assert _cards(ed) == ["Book_1", "Book_2", "Pot_1", "Pot_2"]
    assert ed._chip_bar.isHidden()
    print("  PASS  test_remove_chip_restores")


def test_value_choices_show_counts():
    ed = make()
    ch = ed.condition_choices("Tags")
    assert [v for v, _n, _d in ch] == ["a", "b"] and ch[0][1] == 2
    assert ed._is_array_col("Tags") and not ed._is_array_col("Type")
    print("  PASS  test_value_choices_show_counts")


if __name__ == "__main__":
    tests = [v for k, v in dict(globals()).items() if k.startswith("test_") and callable(v)]
    failed = 0
    for fn in tests:
        try:
            fn()
        except Exception as e:
            failed += 1
            import traceback
            print(f"  FAIL  {fn.__name__}: {e!r}"); traceback.print_exc()
    print(f"\n{len(tests) - failed}/{len(tests)} passed")
    sys.exit(1 if failed else 0)
