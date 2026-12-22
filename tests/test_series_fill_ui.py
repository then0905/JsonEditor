"""照規律填一整欄：對話框與套用（offscreen Qt，實際建構 TableEditor）。

用法：  QT_QPA_PLATFORM=offscreen .venv/Scripts/python.exe tests/test_series_fill_ui.py
"""
import json
import os
import sys
import tempfile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from PySide6.QtCore import QItemSelectionModel
from PySide6.QtGui import QAction
from PySide6.QtWidgets import QApplication

app = QApplication.instance() or QApplication([])

import main as M
from json_data_manager import JsonDataManager
from validation import new_rule

FULL = "Gear.Steps"


def _gear(gid, n, kind="A"):
    return {"GearID": gid, "Name": gid,
            "Steps": [{"GearID": gid, "Lv": i + 1, "DEF": i + 1, "Rate": 90.0, "Kind": kind, "Memo": f"第{i + 1}級"}
                      for i in range(n)]}


def make_editor(data=None):
    tmp = tempfile.mkdtemp(prefix="sfui_")
    path = os.path.join(tmp, "Gear.json")
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data or [_gear("G1", 4), _gear("G2", 3)], f, ensure_ascii=False)
    mgr = JsonDataManager(config_path=os.path.join(tmp, "config.json"))
    mgr.load_json(path)
    cols = mgr.config["Gear"]["sub_tables"]["Steps"].setdefault("columns", {})
    cols["Lv"] = {"type": "int"}
    cols["Rate"] = {"type": "float"}
    cols["Kind"] = {"type": "enum", "options": ["A", "B"]}
    cols["Memo"] = {"type": "string"}
    ed = M.TableEditor("Gear", mgr)
    ed.current_cls_val = M._ALL_GROUPS
    ed._load_cls_list(); ed._load_item_list(); ed._load_editor(0)
    return ed, mgr


def _sub(mgr, gid, col):
    df = mgr.sub_tables[FULL]
    return [df.at[i, col] for i in df.index if str(df.at[i, "GearID"]) == gid]


def _select_rows(ed, rows):
    view = ed._current_sub_panel()._view
    sm = view.selectionModel()
    sm.clearSelection()
    for r in rows:
        sm.select(view.model().index(r, 0), QItemSelectionModel.Select | QItemSelectionModel.Rows)


def test_targets_whole_item_when_fewer_than_two_selected():
    ed, mgr = make_editor()
    t = ed.series_fill_targets()
    assert t.full == FULL and len(t.rows) == 4 and "全部 4 列" in t.scope, t
    _select_rows(ed, [2])                      # 只選一列也算「沒有多選」
    assert len(ed.series_fill_targets().rows) == 4


def test_targets_selected_rows_only():
    ed, mgr = make_editor()
    _select_rows(ed, [1, 2])
    t = ed.series_fill_targets()
    assert len(t.rows) == 2 and "選取的 2 列" in t.scope
    assert [mgr.sub_tables[FULL].at[i, "Lv"] for i in t.rows] in (["2", "3"], [2, 3])


def test_dialog_lists_only_number_columns():
    ed, mgr = make_editor()
    dlg = M.SeriesFillDialog(ed, ed.series_fill_targets())
    cols = [dlg.col_box.itemText(i) for i in range(dlg.col_box.count())]
    assert cols == ["Lv", "DEF", "Rate"], cols       # 外鍵、enum、文字欄不列


def test_dialog_prefills_from_current_values_and_previews():
    ed, mgr = make_editor()
    dlg = M.SeriesFillDialog(ed, ed.series_fill_targets(), col="DEF")
    assert dlg.col_box.currentText() == "DEF"
    assert (dlg.start_edit.text(), dlg.step_edit.text(), dlg.op_box.currentData()) == ("1", "1", "add")
    assert dlg.changed_count() == 0 and not dlg.apply_btn.isEnabled()     # 跟現在一樣 → 沒有要改的
    dlg.start_edit.setText("5"); dlg.step_edit.setText("2")
    assert [p.new for p in dlg.pairs()] == [5, 7, 9, 11]
    assert dlg.changed_count() == 4 and dlg.apply_btn.isEnabled() and "4" in dlg.apply_btn.text()
    assert dlg.table.rowCount() == 4
    assert (dlg.table.item(1, 1).text(), dlg.table.item(1, 2).text()) == ("2", "7")


def test_dialog_multiply():
    ed, mgr = make_editor()
    dlg = M.SeriesFillDialog(ed, ed.series_fill_targets(), col="Rate")
    dlg.start_edit.setText("90"); dlg.step_edit.setText("0.5")
    dlg.op_box.setCurrentIndex(dlg.op_box.findData("mul")); dlg.dec_box.setValue(1)
    assert [p.new for p in dlg.pairs()] == [90.0, 45.0, 22.5, 11.3]


def test_dialog_bad_number_blocks_apply_and_says_why():
    ed, mgr = make_editor()
    dlg = M.SeriesFillDialog(ed, ed.series_fill_targets(), col="DEF")
    dlg.start_edit.setText("abc")
    assert not dlg.apply_btn.isEnabled() and "起始值" in dlg.error_lbl.text()
    assert dlg.apply_btn.text() == "先修正紅字"
    dlg.start_edit.setText("3"); dlg.step_edit.setText("")
    assert not dlg.apply_btn.isEnabled() and dlg.error_lbl.text()
    dlg.step_edit.setText("1")
    assert dlg.apply_btn.isEnabled() and dlg.error_lbl.text() == ""


def test_dialog_int_column_forces_zero_decimals():
    ed, mgr = make_editor()
    dlg = M.SeriesFillDialog(ed, ed.series_fill_targets(), col="Rate")
    dlg.dec_box.setValue(2)
    dlg.col_box.setCurrentText("Lv")
    assert dlg.dec_box.value() == 0 and not dlg.dec_box.isEnabled()
    assert "整數" in dlg.hint_lbl.text()                                # 直接寫在畫面上，不藏在提示裡
    dlg.col_box.setCurrentText("DEF")
    assert dlg.hint_lbl.text() == ""
    dlg.col_box.setCurrentText("Lv")
    dlg.col_box.setCurrentText("Rate")
    assert dlg.dec_box.isEnabled()


def test_apply_writes_only_target_rows_and_marks_dirty():
    ed, mgr = make_editor()
    t = ed.series_fill_targets()
    mgr.dirty = False; mgr.dirty_cells.clear()
    heard = []
    mgr.hooks.setdefault("cell_changed", []).append(lambda m, tb, r, c, v: heard.append((tb, r, c, v)))
    n = ed.apply_series_fill(t.full, "DEF", t.rows, [1, 7, 9, 4])       # 第 1、4 列和現在一樣
    assert n == 2
    assert [str(v) for v in _sub(mgr, "G1", "DEF")] == ["1", "7", "9", "4"]          # 沒設型別的欄照舊存成文字
    assert [str(v) for v in _sub(mgr, "G2", "DEF")] == ["1", "2", "3"]              # 別筆不動
    assert mgr.dirty and {(tb, c) for tb, _r, c in mgr.dirty_cells} == {(FULL, "DEF")}
    assert len(mgr.dirty_cells) == 2 and [str(h[3]) for h in heard] == ["7", "9"]             # 擴充收到通知、沒變的不重寫
    model = ed._current_sub_panel()._model                                           # 畫面同步
    c = list(model.df.columns).index("DEF")
    assert [model.data(model.index(r, c)) for r in range(model.rowCount())] == ["1", "7", "9", "4"]


def test_apply_runs_validation():
    ed, mgr = make_editor()
    rule = new_rule(scope="Steps")
    rule.update(name="DEF 不能超過 8", then=[{"field": "DEF", "op": "le", "value": "8"}])
    mgr.config["Gear"]["validations"] = [rule]
    mgr.validator.reload()
    t = ed.series_fill_targets()
    assert not any(mgr.validator.cell_rules(FULL, i, "DEF") for i in t.rows)
    ed.apply_series_fill(t.full, "DEF", t.rows, [5, 7, 9, 11])
    assert [bool(mgr.validator.cell_rules(FULL, i, "DEF")) for i in t.rows] == [False, False, True, True]


def test_locked_cells_are_skipped():
    """欄位綁定判定「這一列用不到這欄」的格子是鎖住的，填值要跳過。"""
    g = _gear("G1", 4)
    g["Steps"][1]["Kind"] = "B"; g["Steps"][3]["Kind"] = "B"
    ed, mgr = make_editor([g])
    mgr.config["Gear"]["field_bindings"] = {"Steps": {"enabled": True, "driver": "Kind",
                                                       "groups": {"A": ["DEF"], "B": []}}}
    ed._refresh_sub_tables()
    t = ed.series_fill_targets()
    dlg = M.SeriesFillDialog(ed, t, col="DEF")
    dlg.start_edit.setText("10"); dlg.step_edit.setText("10")
    assert dlg.locked_rows() == [1, 3]
    assert [p.new for p in dlg.pairs()] == [10, 20]                    # 只算沒鎖的列，數列不跳號
    assert dlg.changed_count() == 2 and "略過" in dlg.table.item(1, 2).text()
    rows, values = dlg.result()
    ed.apply_series_fill(t.full, "DEF", rows, values)
    assert [str(v) for v in _sub(mgr, "G1", "DEF")] == ["10", "2", "20", "4"]


def test_menu_entry_and_end_to_end():
    ed, mgr = make_editor()
    acts = [a for a in ed.findChildren(QAction) if a.text() == "照規律填值…"]
    assert len(acts) == 1
    seen = []

    def confirm(dlg):
        seen.append(dlg)
        dlg.col_box.setCurrentText("Rate")
        dlg.start_edit.setText("90"); dlg.step_edit.setText("-5"); dlg.dec_box.setValue(1)
        return True

    M.TableEditor.series_fill_confirm = confirm
    try:
        acts[0].trigger()
    finally:
        M.TableEditor.series_fill_confirm = None
    assert len(seen) == 1
    assert _sub(mgr, "G1", "Rate") == ["90.0", 85.0, 80.0, 75.0] or \
        [float(v) for v in _sub(mgr, "G1", "Rate")] == [90.0, 85.0, 80.0, 75.0]


def test_context_menu_signal_opens_with_that_column():
    ed, mgr = make_editor()
    seen = []
    M.TableEditor.series_fill_confirm = lambda dlg: seen.append(dlg.col_box.currentText()) or False
    try:
        ed._current_sub_panel().series_fill_requested.emit("Rate")
    finally:
        M.TableEditor.series_fill_confirm = None
    assert seen == ["Rate"]
    assert [float(v) for v in _sub(mgr, "G1", "Rate")] == [90.0] * 4   # 取消 → 不動


def test_no_number_column_or_no_rows_says_so():
    ed, mgr = make_editor([{"GearID": "G1", "Name": "x", "Steps": [{"GearID": "G1", "Memo": "a"}]}])
    msgs = []
    ed.status_message.connect(lambda m, c: msgs.append(m))
    M.TableEditor.series_fill_confirm = lambda dlg: (_ for _ in ()).throw(AssertionError("不該開視窗"))
    try:
        ed.open_series_fill()
    finally:
        M.TableEditor.series_fill_confirm = None
    assert msgs and "數字" in msgs[-1]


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
        finally:
            M.TableEditor.series_fill_confirm = None
    print(f"\n{len(tests) - failed}/{len(tests)} passed")
    sys.exit(1 if failed else 0)
