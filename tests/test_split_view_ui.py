"""分割視窗（offscreen Qt）。

用法：  QT_QPA_PLATFORM=offscreen .venv/Scripts/python.exe tests/test_split_view_ui.py
"""
import os
import sys

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from test_copy_rename_ui import Env, M, app  # noqa: E402
from PySide6.QtWidgets import QApplication
from json_data_manager import JsonDataManager


def make_app(files=("item", "itext", "ctext")):
    env = Env()
    os.chdir(env.tmp)
    win = M.App()
    win.resize(1400, 800)
    docs = []
    for k in files:
        m = JsonDataManager(shared=win._shared)
        m.load_json(getattr(env, k))
        win._add_document(m)
        QApplication.processEvents()
        docs.append(win._docs[-1])
    return env, win, docs


def _close(win):
    for d in win._docs:
        d.manager.dirty = False
    win.close()


def _names(win):
    return [win._file_bar.tabText(i) for i in range(win._file_bar.count())]


def test_split_right_shows_other_doc():
    env, win, (item, itext, ctext) = make_app()
    assert win._panes[0].doc is ctext and win._active == 2      # 最後開的在左邊
    win.toggle_split(True)
    assert win._panes[1].doc is itext                           # 右邊 = 最近使用的另一個
    assert not win._panes[1].frame.isHidden()
    assert _names(win) == ["Item.json", "右｜ItemText.json", "左｜CommonText.json"]
    assert win._editors is not None and win._docs[1].editors.get("ItemText") is not None
    _close(win)
    print("  PASS  test_split_right_shows_other_doc")


def test_click_file_goes_to_active_pane_and_swaps():
    env, win, (item, itext, ctext) = make_app()
    win.toggle_split(True)                                      # 左 ctext / 右 itext
    win._set_active_pane(1)
    assert win._active == 1 and win.manager is itext.manager
    win._file_bar.setCurrentIndex(0)                            # 右邊改顯示 Item
    assert win._panes[1].doc is item and win._panes[0].doc is ctext
    win._file_bar.setCurrentIndex(2)                            # 點左邊正在顯示的 → 對調
    assert win._panes[1].doc is ctext and win._panes[0].doc is item
    assert win._active == 2 and win._active_pane == 1
    _close(win)
    print("  PASS  test_click_file_goes_to_active_pane_and_swaps")


def test_close_doc_in_other_pane_refills():
    env, win, (item, itext, ctext) = make_app()
    win.toggle_split(True)                                      # 左 ctext(作用) / 右 itext
    win._close_doc(1)                                           # 關掉右邊的 ItemText
    assert len(win._docs) == 2
    assert win._panes[0].doc is ctext and win._panes[1].doc is item
    assert win.manager is ctext.manager                         # 作用中仍是左邊
    _close(win)
    print("  PASS  test_close_doc_in_other_pane_refills")


def test_close_active_left_moves_right_over():
    env, win, docs = make_app(("item", "itext"))
    item, itext = docs
    win.toggle_split(True)                                      # 左 itext(作用) / 右 item
    win._close_doc(1)
    assert win._panes[0].doc is item and win._panes[1].doc is None
    assert win._panes[1].stack.currentWidget() is win._panes[1].placeholder
    assert win.manager is item.manager
    _close(win)
    print("  PASS  test_close_active_left_moves_right_over")


def test_single_doc_split_shows_placeholder():
    env, win, (item,) = make_app(("item",))
    win.toggle_split(True)
    assert win._panes[1].doc is None
    assert win._panes[1].stack.currentWidget() is win._panes[1].placeholder
    _close(win)
    print("  PASS  test_single_doc_split_shows_placeholder")


def test_unsplit_keeps_active_side():
    env, win, (item, itext, ctext) = make_app()
    win.toggle_split(True)
    win._set_active_pane(1)                                     # 作用中 = 右邊 itext
    win.toggle_split(False)
    assert win._panes[1].frame.isHidden()
    assert win._panes[0].doc is itext and win.manager is itext.manager
    assert len(win._docs) == 3                                  # 沒有關檔
    assert _names(win) == ["Item.json", "ItemText.json", "CommonText.json"]
    _close(win)
    print("  PASS  test_unsplit_keeps_active_side")


def test_mouse_press_sets_active_pane():
    env, win, (item, itext, ctext) = make_app()
    win.toggle_split(True)
    from PySide6.QtCore import QEvent, QPointF, Qt
    from PySide6.QtGui import QMouseEvent
    target = itext.tab_widget
    ev = QMouseEvent(QEvent.MouseButtonPress, QPointF(5, 5), QPointF(5, 5),
                     Qt.LeftButton, Qt.LeftButton, Qt.NoModifier)
    win.eventFilter(target, ev)
    assert win._active_pane == 1 and win.manager is itext.manager
    _close(win)
    print("  PASS  test_mouse_press_sets_active_pane")


def test_narrow_action_bar_moves_buttons_to_second_row():
    env, win, (item, itext, ctext) = make_app()
    win._switch_doc(0)
    ed = win._editors["Item"]
    ed._action_bar.resize(260, 50); ed._fit_action_bar()
    assert ed._btn_box.parent() is ed._action_row2 and not ed._action_row2.isHidden()
    ed._action_bar.resize(1400, 50); ed._fit_action_bar()
    assert ed._btn_box.parent() is ed._action_bar and ed._action_row2.isHidden()
    assert all(b.text() == t for b, t in ed._action_btns)          # 寬了文字放回來
    _close(win)
    print("  PASS  test_narrow_action_bar_moves_buttons_to_second_row")


def test_action_bar_returns_to_one_row_when_icons_fit():
    """從第二列變寬到「只留圖示放得下、帶文字放不下」→ 要回第一列（只留圖示）。"""
    env, win, (item, itext, ctext) = make_app()
    win._switch_doc(0)
    ed = win._editors["Item"]
    ed._action_bar.resize(260, 50); ed._fit_action_bar()
    assert ed._btn_box.parent() is ed._action_row2
    from PySide6.QtWidgets import QPushButton
    n_btn = len(ed._btn_box.findChildren(QPushButton))
    row1 = ed._action_bar.layout().sizeHint().width()            # 第一列（不含按鈕）
    need = row1 + 6 + n_btn * 36 + 6 * (n_btn - 1) + 10
    ed._action_bar.resize(need, 50); ed._fit_action_bar()
    assert ed._btn_box.parent() is ed._action_bar, need
    _close(win)
    print("  PASS  test_action_bar_returns_to_one_row_when_icons_fit")


def test_ctrl_d_quick_copies_in_active_editor():
    env, win, (item, itext, ctext) = make_app()
    win._switch_doc(0)
    ed = win._editors["Item"]
    M.TableEditor.rename_confirm = staticmethod(lambda p, o, n, c, pl, st: (c, pl))
    try:
        ed.current_cls_val = M._ALL_GROUPS
        ed._load_cls_list(); ed._load_item_list()
        ed._card_list.item(0).setSelected(True)
        ed.current_master_idx = ed._card_list.item(0).data(M.Qt.UserRole)
        n = len(item.manager.tables["Item"])
        win._quick_copy_current()
        assert len(item.manager.tables["Item"]) == n + 1
        assert "Potion_Hp_02" in set(item.manager.tables["Item"]["CodeID"])
    finally:
        M.TableEditor.rename_confirm = None
    _close(win)
    print("  PASS  test_ctrl_d_quick_copies_in_active_editor")


if __name__ == "__main__":
    tests = [v for k, v in dict(globals()).items() if k.startswith("test_") and callable(v)]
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
