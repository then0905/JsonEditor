"""App 層：背景開文字檔、編輯器同步、存檔連帶文字檔（offscreen Qt）。

用法：  QT_QPA_PLATFORM=offscreen .venv/Scripts/python.exe tests/test_text_app_ui.py
"""
import json
import os
import sys

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from test_copy_rename_ui import Env, M, app, _accept_all  # noqa: E402
from PySide6.QtWidgets import QApplication
from json_data_manager import JsonDataManager


def make_app():
    env = Env()                       # 只借用暫存檔與 config 欄位設定
    os.chdir(env.tmp)                 # App 的 config.json 寫在暫存資料夾
    win = M.App()
    mgr = JsonDataManager(shared=win._shared)
    mgr.load_json(env.item)
    mgr.config.update(env.mgr.config)
    win._add_document(mgr)
    QApplication.processEvents()
    return env, win, mgr


def _close(win):
    for d in win._docs:            # 關窗不要跳「未儲存」詢問
        d.manager.dirty = False
    win.close()


def _wait(win, timeout=20.0):
    import time
    end = time.time() + timeout
    while time.time() < end:
        QApplication.processEvents()
        if win._active_worker is None:
            return
        time.sleep(0.01)
    raise AssertionError("save worker did not finish")


def test_copy_opens_text_doc_in_background_and_save_writes_both():
    env, win, mgr = make_app()
    ed = win._editors["Item"]
    assert ed is not None
    M.TableEditor.rename_confirm = staticmethod(_accept_all)
    try:
        ed._create_from_template({"name": "t", "pk": "Potion_Hp_01"}, "Potion_Hp_05")
    finally:
        M.TableEditor.rename_confirm = None
    assert len(win._docs) == 2 and win._active == 0          # 背景開、沒切過去
    assert win._file_bar.tabText(1) == "ItemText.json *"
    assert win._docs[1].manager.dirty
    win.save_file(); _wait(win)
    with open(env.itext, encoding="utf-8") as f:
        keys = [r["TextID"] for r in json.load(f)]
    with open(env.item, encoding="utf-8") as f:
        ids = [r["CodeID"] for r in json.load(f)]
    assert "TM_Potion_Hp_05_Name" in keys and "TM_Potion_Hp_05_Intro" in keys
    assert "Potion_Hp_05" in ids
    assert not win._docs[1].manager.dirty and win._file_bar.tabText(1) == "ItemText.json"
    _close(win)
    print("  PASS  test_copy_opens_text_doc_in_background_and_save_writes_both")


def test_built_text_editor_syncs_after_insert():
    env, win, mgr = make_app()
    # 先把 ItemText 開成分頁並建好它的編輯器
    tm = JsonDataManager(shared=win._shared); tm.load_json(env.itext)
    win._add_document(tm)
    QApplication.processEvents()
    ted = win._editors["ItemText"]
    win._switch_doc(0)
    ed = win._editors["Item"]
    M.TableEditor.rename_confirm = staticmethod(_accept_all)
    try:
        ed._create_from_template({"name": "t", "pk": "Potion_Hp_01"}, "Potion_Hp_05")
    finally:
        M.TableEditor.rename_confirm = None
    assert len(win._docs) == 2                       # 沒重複開
    assert ted.df is tm.tables["ItemText"]           # 編輯器 df 已同步成新表
    assert "TM_Potion_Hp_05_Name" in list(ted.df["TextID"])
    _close(win)
    print("  PASS  test_built_text_editor_syncs_after_insert")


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
