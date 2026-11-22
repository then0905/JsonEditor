"""卡片多選一起改（批次模式），offscreen Qt。

用法：  QT_QPA_PLATFORM=offscreen .venv/Scripts/python.exe tests/test_multi_edit_ui.py
"""
import json
import os
import sys
import tempfile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from PySide6.QtCore import QEvent
from PySide6.QtGui import QFocusEvent
from PySide6.QtWidgets import QApplication

app = QApplication.instance() or QApplication([])

import main as M
from json_data_manager import JsonDataManager

ROWS = [
    {"CodeID": "B1", "Grp": "G", "Lv": 1, "Name": "TM_B1_Name", "Price": 15, "Note": "x"},
    {"CodeID": "B2", "Grp": "G", "Lv": 1, "Name": "TM_B2_Name", "Price": 16, "Note": "x"},
    {"CodeID": "B3", "Grp": "G", "Lv": 1, "Name": "TM_B3_Name", "Price": 17, "Note": "y"},
    {"CodeID": "P1", "Grp": "G", "Lv": 2, "Name": "TM_P1_Name", "Price": 5, "Note": "z"},
]


def make():
    tmp = tempfile.mkdtemp(prefix="multi_")
    p = os.path.join(tmp, "Item.json")
    with open(p, "w", encoding="utf-8") as f:
        json.dump(ROWS, f)
    with open(os.path.join(tmp, "ItemText.json"), "w", encoding="utf-8") as f:
        json.dump([{"TextID": "TM_B1_Name", "TextContent": "一"}], f, ensure_ascii=False)
    mgr = JsonDataManager(config_path=os.path.join(tmp, "config.json"))
    mgr.load_json(p)
    cfg = mgr.config.setdefault("Item", {})
    cfg["primary_key"] = "CodeID"; cfg["classification_key"] = "Grp"
    cols = cfg.setdefault("columns", {})
    cols["Lv"] = {"type": "int"}; cols["Price"] = {"type": "int"}
    cols["Note"] = {"type": "string"}; cols["CodeID"] = {"type": "string"}
    cols["Name"] = {"type": "text_ref", "text_ref": {"json_path": "ItemText.json",
                                                     "key_col": "TextID", "val_col": "TextContent"}}
    ed = M.TableEditor("Item", mgr)
    ed.reload_after_config()
    ed.current_cls_val = M._ALL_GROUPS
    ed._load_cls_list(); ed._load_item_list()
    return ed, mgr


def select(ed, pks):
    lw = ed._card_list
    lw.clearSelection()
    first = None
    for i in range(lw.count()):
        it = lw.item(i)
        if str(ed.df.at[it.data(M.Qt.UserRole), "CodeID"]) in pks:
            if first is None:
                first = it
                lw.setCurrentItem(it)
            it.setSelected(True)
    app.processEvents()


def focus_out(w):
    QApplication.sendEvent(w, QFocusEvent(QEvent.FocusOut))


def col_vals(mgr, col):
    return [str(v) for v in mgr.tables["Item"][col]]


def test_multi_shows_common_and_mixed():
    ed, mgr = make()
    select(ed, {"B1", "B2", "B3"})
    fp = ed._field_panel
    assert ed._multi_idxs is not None and len(ed._multi_idxs) == 3
    assert ed._panel_hdr.text() == "已選 3 筆"
    assert fp._widgets["Lv"].text() == "1"
    assert fp._widgets["Price"].text() == "" and fp._widgets["Price"].placeholderText() == "（多個值）"
    assert fp._widgets["Note"].toPlainText() == "" and fp._widgets["Note"].placeholderText() == "（多個值）"
    print("  PASS  test_multi_shows_common_and_mixed")


def test_multi_commit_updates_all_selected():
    ed, mgr = make()
    M.TableEditor.multi_confirm = staticmethod(lambda parent, n, col, val: True)
    try:
        select(ed, {"B1", "B2", "B3"})
        w = ed._field_panel._widgets["Price"]
        w.setText("20")
        assert col_vals(mgr, "Price")[:3] == ["15", "16", "17"]      # 打字中不寫入
        focus_out(w)
        assert col_vals(mgr, "Price") == ["20", "20", "20", "5"]
        assert mgr.dirty
        assert ed._multi_idxs is not None and len(ed._card_list.selectedItems()) == 3
    finally:
        M.TableEditor.multi_confirm = None
    print("  PASS  test_multi_commit_updates_all_selected")


def test_multi_commit_cancel_keeps_data():
    ed, mgr = make()
    M.TableEditor.multi_confirm = staticmethod(lambda parent, n, col, val: False)
    try:
        select(ed, {"B1", "B2"})
        w = ed._field_panel._widgets["Note"]
        w.setPlainText("新")
        focus_out(w)
        assert col_vals(mgr, "Note") == ["x", "x", "y", "z"]
        assert w.toPlainText() == "x"                           # 顯示還原
    finally:
        M.TableEditor.multi_confirm = None
    print("  PASS  test_multi_commit_cancel_keeps_data")


def test_multi_pk_and_textbox_readonly():
    ed, mgr = make()
    select(ed, {"B1", "B2"})
    fp = ed._field_panel
    assert fp._widgets["CodeID"].isReadOnly()
    assert fp._ref_boxes["Name"].isReadOnly()
    select(ed, {"B1"})                                         # 回到單筆：恢復可編輯
    assert ed._multi_idxs is None
    assert not fp._widgets["CodeID"].isReadOnly()
    assert ed._panel_hdr.text() == "B1"
    print("  PASS  test_multi_pk_and_textbox_readonly")


def test_selection_change_before_commit_does_not_write():
    ed, mgr = make()
    M.TableEditor.multi_confirm = staticmethod(lambda parent, n, col, val: True)
    try:
        select(ed, {"B1", "B2", "B3"})
        w = ed._field_panel._widgets["Price"]
        w.setText("99")
        select(ed, {"P1", "B1"})                               # 還沒確認就換選取
        focus_out(ed._field_panel._widgets["Price"])
        assert col_vals(mgr, "Price") == ["15", "16", "17", "5"]
    finally:
        M.TableEditor.multi_confirm = None
    print("  PASS  test_selection_change_before_commit_does_not_write")


def test_multi_delete_removes_all_selected():
    ed, mgr = make()
    M.TableEditor.multi_confirm = staticmethod(lambda parent, n, col, val: True)
    try:
        select(ed, {"B1", "B3"})
        ed.delete_master_item()
        assert list(mgr.tables["Item"]["CodeID"]) == ["B2", "P1"]
    finally:
        M.TableEditor.multi_confirm = None
    print("  PASS  test_multi_delete_removes_all_selected")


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
