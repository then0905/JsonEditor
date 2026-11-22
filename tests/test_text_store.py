"""跨檔文字服務 TextStore 測試（純 python，免 Qt）。

用法：  .venv/Scripts/python.exe tests/test_text_store.py
"""
import json
import os
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from json_data_manager import JsonDataManager
from text_store import TextStore

TEXTS = [{"TextID": "TM_A_Name", "TextContent": "甲"},
         {"TextID": "TM_A_Intro", "TextContent": "甲說明"},
         {"TextID": "TM_B_Name", "TextContent": "乙"}]


def setup():
    tmp = tempfile.mkdtemp(prefix="ts_")
    tpath = os.path.join(tmp, "ItemText.json")
    with open(tpath, "w", encoding="utf-8") as f:
        json.dump(TEXTS, f, ensure_ascii=False)
    boot = JsonDataManager(config_path=os.path.join(tmp, "config.json"))
    opened, changed = {}, []

    def find_open(p):
        return opened.get(os.path.normcase(os.path.normpath(p)))

    def open_bg(p):
        m = JsonDataManager(shared=boot.shared_state())
        m.config_path = boot.config_path
        m.load_json(p)
        opened[os.path.normcase(os.path.normpath(p))] = m
        return m

    store = TextStore(find_open, open_bg, changed.append)
    boot.hooks["text_store"] = store
    return tmp, tpath, boot, store, opened, changed


def _keys(m):
    df = next(iter(m.tables.values()))
    return list(df["TextID"])


def test_set_text_opens_file_in_background():
    tmp, tpath, boot, store, opened, changed = setup()
    assert not store.is_open(tpath)
    ok = store.set_text(tpath, "TextID", "TM_C_Name", "TextContent", "丙", source="Item.json")
    assert ok and store.is_open(tpath)
    m = store._find(tpath)
    assert _keys(m)[-1] == "TM_C_Name" and m.dirty
    assert changed == [tpath]


def test_insert_after_key():
    tmp, tpath, boot, store, opened, changed = setup()
    store.set_text(tpath, "TextID", "TM_A2_Name", "TextContent", "甲2", after_key="TM_A_Intro")
    assert _keys(store._find(tpath)) == ["TM_A_Name", "TM_A_Intro", "TM_A2_Name", "TM_B_Name"]


def test_update_existing_keeps_other_unsaved_edits():
    tmp, tpath, boot, store, opened, changed = setup()
    m = open_bg = store._open_bg(tpath)
    df = next(iter(m.tables.values()))
    m.update_cell(next(iter(m.tables)), 2, "TextContent", "乙改")   # 使用者先手動改（未存）
    store.set_text(tpath, "TextID", "TM_A_Name", "TextContent", "甲改")
    df = next(iter(m.tables.values()))
    assert list(df["TextContent"])[:3] == ["甲改", "甲說明", "乙改"]
    assert store._find(tpath) is m


def test_resolve_and_exists():
    tmp, tpath, boot, store, opened, changed = setup()
    assert store.resolve(tpath, "TextID", "TM_A_Name", "TextContent") is None  # 未開檔
    store._open_bg(tpath)
    assert store.resolve(tpath, "TextID", "TM_A_Name", "TextContent") == "甲"
    assert store.exists(tpath, "TextID", "TM_B_Name")
    assert not store.exists(tpath, "TextID", "TM_Z")


def test_linked_dirty():
    tmp, tpath, boot, store, opened, changed = setup()
    src = os.path.join(tmp, "Item.json")
    store.set_text(tpath, "TextID", "TM_C_Name", "TextContent", "丙", source=src)
    assert [os.path.normcase(p) for p in store.linked_dirty(src)] == [os.path.normcase(os.path.normpath(tpath))]
    store._find(tpath).dirty = False
    assert store.linked_dirty(src) == []


def test_manager_get_ref_text_prefers_open_doc():
    tmp, tpath, boot, store, opened, changed = setup()
    assert boot.get_ref_text(tpath, "TextID", "TM_A_Name", "TextContent") == "甲"   # 磁碟
    store.set_text(tpath, "TextID", "TM_A_Name", "TextContent", "甲新")
    assert boot.get_ref_text(tpath, "TextID", "TM_A_Name", "TextContent") == "甲新"  # 記憶體


def test_set_texts_batch_inserts_after_and_skips_existing():
    tmp, tpath, boot, store, opened, changed = setup()
    src = os.path.join(tmp, "Item.json")
    n = store.set_texts(tpath, "TextID", "TextContent",
                        [("TM_A2_Name", "甲2"), ("TM_B_Name", "不該覆蓋"), ("TM_A3_Name", "甲3")],
                        after_key="TM_A_Intro", source=src)
    assert n == 2
    m = store._find(tpath)
    assert _keys(m) == ["TM_A_Name", "TM_A_Intro", "TM_A2_Name", "TM_A3_Name", "TM_B_Name"]
    df = next(iter(m.tables.values()))
    assert list(df["TextContent"])[4] == "乙"                  # 既有 key 不覆蓋
    assert changed == [tpath] and m.dirty
    assert store.linked_dirty(src)


def test_set_texts_missing_after_key_appends():
    tmp, tpath, boot, store, opened, changed = setup()
    store.set_texts(tpath, "TextID", "TextContent", [("TM_Z", "z")], after_key="TM_None")
    assert _keys(store._find(tpath))[-1] == "TM_Z"


def test_manager_for_opens_background_once():
    tmp, tpath, boot, store, opened, changed = setup()
    calls = []
    orig = store._open_bg_cb
    store._open_bg_cb = lambda p: (calls.append(p), orig(p))[1]
    m1 = store.manager_for(tpath)
    m2 = store.manager_for(tpath)
    assert m1 is m2 and len(calls) == 1


if __name__ == "__main__":
    fns = [v for k, v in dict(globals()).items() if k.startswith("test_") and callable(v)]
    for f in fns:
        f()
        print("PASS", f.__name__)
    print(f"ALL {len(fns)} PASSED")
