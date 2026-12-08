"""多視窗：檔案分頁／筆記分頁拖出成獨立視窗（offscreen Qt）。

用法：  QT_QPA_PLATFORM=offscreen .venv/Scripts/python.exe tests/test_multi_window_ui.py
"""
import os
import sys

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from test_split_view_ui import make_app, _names  # noqa: E402
from test_copy_rename_ui import M  # noqa: E402
from PySide6.QtCore import QPoint, Qt  # noqa: E402
from PySide6.QtTest import QTest  # noqa: E402
from PySide6.QtWidgets import QApplication  # noqa: E402


def _close_all():
    for w in list(M.App._windows):
        for d in w._docs:
            d.manager.dirty = False
        w.close()
    QApplication.processEvents()


def _drag(widget, start: QPoint, end_global: QPoint):
    """在 widget 上按下 start、拖到螢幕座標 end_global 放開。"""
    QTest.mousePress(widget, Qt.LeftButton, Qt.NoModifier, start)
    mid = widget.mapFromGlobal(end_global)
    for k in range(1, 6):
        p = start + (mid - start) * k / 5
        QTest.mouseMove(widget, QPoint(int(p.x()), int(p.y())))
    QTest.mouseRelease(widget, Qt.LeftButton, Qt.NoModifier, mid)
    QApplication.processEvents()


def test_move_doc_to_new_window_keeps_unsaved_state():
    env, win, (item, itext, ctext) = make_app()
    item.manager.dirty = True
    new = win.move_doc_to_window(0, None)
    QApplication.processEvents()                              # 編輯器是延後建立的
    assert new is not win and new in M.App._windows and new.isVisible()
    assert [d.manager for d in new._docs] == [item.manager] and new.manager is item.manager
    assert new.manager.dirty
    assert _names(win) == ["ItemText.json", "CommonText.json"]
    assert new._editors.get("Item") is not None
    _close_all()


def test_windows_share_config_and_text_files():
    env, win, (item, itext, ctext) = make_app()
    new = win.move_doc_to_window(1, None)                     # ItemText 到新視窗
    assert new._shared is win._shared and new._text_store is win._text_store
    assert win._text_store.is_open(env.itext)                 # 在別的視窗開著也找得到
    assert win._text_store.manager_for(env.itext) is itext.manager    # 不會再開一份
    _close_all()


def test_move_back_and_empty_secondary_window_closes():
    env, win, (item, itext, ctext) = make_app()
    new = win.move_doc_to_window(0, None)
    new.move_doc_to_window(0, win)
    QApplication.processEvents()
    assert new not in M.App._windows
    assert "Item.json" in "".join(_names(win))
    _close_all()


def test_main_window_keeps_running_with_welcome_when_last_doc_moves_out():
    env, win, docs = make_app(files=("item",))
    win.move_doc_to_window(0, None)
    assert win in M.App._windows and win._docs == []
    _close_all()


def test_drag_file_tab_out_of_window_makes_new_window():
    env, win, (item, itext, ctext) = make_app()
    win.show()
    bar = win._file_bar
    start = bar.tabRect(0).center()
    far = bar.mapToGlobal(start) + QPoint(0, 400)
    before = len(M.App._windows)
    orig = M.App._window_at
    M.App._window_at = staticmethod(lambda _gp: None)        # 放開的位置是桌面
    try:
        _drag(bar, start, far)
    finally:
        M.App._window_at = orig
    assert len(M.App._windows) == before + 1
    new = M.App._windows[-1]
    assert [os.path.basename(d.manager.json_path) for d in new._docs] == ["Item.json"]
    _close_all()


def test_drag_file_tab_onto_other_window_merges():
    env, win, (item, itext, ctext) = make_app()
    win.show()
    other = win.move_doc_to_window(2, None)                   # CommonText 自己一個視窗
    bar = win._file_bar
    start = bar.tabRect(0).center()
    orig = M.App._window_at
    M.App._window_at = staticmethod(lambda _gp: other)       # 放開的位置在另一個視窗上
    try:
        _drag(bar, start, bar.mapToGlobal(start) + QPoint(0, 400))
    finally:
        M.App._window_at = orig
    assert [os.path.basename(d.manager.json_path) for d in other._docs] == ["CommonText.json", "Item.json"]
    assert _names(win) == ["ItemText.json"]
    _close_all()


def test_short_drag_inside_bar_does_nothing():
    env, win, (item, itext, ctext) = make_app()
    win.show()
    bar = win._file_bar
    start = bar.tabRect(0).center()
    before = len(M.App._windows)
    _drag(bar, start, bar.mapToGlobal(start) + QPoint(15, 0))
    assert len(M.App._windows) == before and len(win._docs) == 3
    _close_all()


def test_new_window_stays_on_screen():
    env, win, docs = make_app(files=("item", "itext"))
    g = QApplication.primaryScreen().availableGeometry()
    new = win.move_doc_to_window(0, None, QPoint(g.right() - 10, g.bottom() - 10))
    fr = new.frameGeometry()
    assert g.contains(fr.topLeft()), (fr, g)                  # 沒有跑到螢幕外
    assert new.width() <= max(g.width(), new.minimumWidth())    # 比螢幕大會先縮（最小尺寸為下限）
    assert new.height() <= max(g.height(), new.minimumHeight())
    _close_all()


def _with_note(win):
    win._notes_cfg().append({"id": "n1", "name": "筆記A", "type": "text", "content": "內容", "open": True})
    win._rebuild_note_tabs()
    tw = win._tab_widget
    return tw, next(i for i in range(tw.count()) if isinstance(tw.widget(i), M.NotePage))


def test_note_float_is_snappable_top_level_window():
    env, win, docs = make_app(files=("item",))
    _with_note(win)
    win._float_note("n1")
    w = win._note_floats["n1"]["win"]
    assert w.parent() is None                                 # 獨立視窗（有工作列、可左右半邊排版）
    flags = w.windowFlags()
    assert flags & Qt.WindowMaximizeButtonHint and flags & Qt.WindowMinimizeButtonHint
    _close_all()
    from PySide6.QtWidgets import QDialog
    assert not any(isinstance(x, QDialog) and x.isVisible() for x in QApplication.topLevelWidgets())


def test_drag_note_tab_out_floats_it():
    env, win, docs = make_app(files=("item",))
    win.show()
    tw, i = _with_note(win)
    bar = tw.tabBar()
    start = bar.tabRect(i).center()
    _drag(bar, start, bar.mapToGlobal(start) + QPoint(0, 300))
    assert "n1" in win._note_floats
    _close_all()


def test_moving_doc_docks_its_floating_notes_first():
    env, win, docs = make_app(files=("item", "itext"))
    win._file_bar.setCurrentIndex(0)
    _with_note(win)
    win._float_note("n1")
    page = win._note_floats["n1"]["page"]
    page.from_data({"type": "text", "content": "改過"}) if hasattr(page, "from_data") else None
    new = win.move_doc_to_window(0, None)
    assert win._docs[0].note_floats == {} and new._docs[0].note_floats == {}
    note = next(n for n in new._docs[0].manager.config["__notes__"] if n["id"] == "n1")
    assert note["open"] is True
    _close_all()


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
            _close_all()
    print(f"\n{len(tests) - failed}/{len(tests)} passed")
    sys.exit(1 if failed else 0)
