"""欄位編輯器直接改 text_ref 文字（offscreen Qt）。

用法：  QT_QPA_PLATFORM=offscreen .venv/Scripts/python.exe tests/test_text_inline_ui.py
"""
import os
import sys

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from test_copy_rename_ui import Env, M, app  # noqa: E402


def _open_item(env, idx=0):
    ed = env.editor()
    ed.current_cls_val = M._ALL_GROUPS
    ed._load_cls_list(); ed._load_item_list()
    ed._load_editor(idx)
    return ed, ed._field_panel


def test_box_shows_text_and_edit_writes_text_file():
    env = Env()
    ed, fp = _open_item(env)
    box = fp._ref_boxes["Name"]
    assert box.toPlainText() == "小型生命藥劑" and not box.isReadOnly()
    assert env.texts(env.itext) is None            # 只讀取不會開檔
    box.setPlainText("小型生命藥水")
    fp.flush_ref_text()
    assert ("TM_Potion_Hp_01_Name", "小型生命藥水") in env.texts(env.itext)
    from text_store import norm_path
    assert env.open[norm_path(env.itext)].dirty
    assert env.store.linked_dirty(env.item) == [norm_path(env.itext)]
    print("  PASS  test_box_shows_text_and_edit_writes_text_file")


def test_missing_key_typing_creates_row_at_end():
    env = Env()
    env.mgr.tables["Item"].loc[0, "Intro"] = "TM_New_Intro"
    ed, fp = _open_item(env)
    box = fp._ref_boxes["Intro"]
    assert box.toPlainText() == "" and "TM_New_Intro" in box.placeholderText()
    box.setPlainText("新說明")
    fp.flush_ref_text()
    assert env.texts(env.itext)[-1] == ("TM_New_Intro", "新說明")
    print("  PASS  test_missing_key_typing_creates_row_at_end")


def test_shared_hint():
    env = Env()
    ed, fp = _open_item(env)
    lbl = fp._ref_shared["Type"]
    assert not lbl.isHidden() and lbl.text().startswith("共用 2 筆")
    assert fp._ref_shared["Name"].isHidden()
    print("  PASS  test_shared_hint")


def test_load_row_does_not_write():
    env = Env()
    ed, fp = _open_item(env)
    ed._load_editor(1)
    fp.flush_ref_text()
    assert env.texts(env.itext) is None and not env.mgr.dirty
    print("  PASS  test_load_row_does_not_write")


def test_without_store_box_is_readonly():
    env = Env()
    env.mgr.hooks.pop("text_store")
    ed, fp = _open_item(env)
    assert fp._ref_boxes["Name"].isReadOnly()
    assert fp._ref_boxes["Name"].toPlainText() == "小型生命藥劑"
    print("  PASS  test_without_store_box_is_readonly")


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
