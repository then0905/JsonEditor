"""複製 / 從範本新增 → 自動換 ID＋建立文字（offscreen Qt，實際建構 TableEditor）。

用法：  QT_QPA_PLATFORM=offscreen .venv/Scripts/python.exe tests/test_copy_rename_ui.py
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
from text_store import TextStore, norm_path

ITEMS = [
    {"CodeID": "Potion_Hp_01", "Lv": 1, "Name": "TM_Potion_Hp_01_Name",
     "Type": "TM_Potion", "FileName": "Potion_Hp_01", "Intro": "TM_Potion_Hp_01_Intro",
     "ItemEffectDataList": [{"CodeID": "Potion_Hp_01", "ItemComponentID": "Restoration",
                             "Memo": "Potion_Hp_01 回血"}]},
    {"CodeID": "Potion_Mp_01", "Lv": 1, "Name": "TM_Potion_Mp_01_Name",
     "Type": "TM_Potion", "FileName": "Potion_Mp_01", "Intro": "TM_Potion_Mp_01_Intro",
     "ItemEffectDataList": [{"CodeID": "Potion_Mp_01", "ItemComponentID": "Restoration",
                             "Memo": ""}]},
]
ITEM_TEXT = [
    {"TextID": "TM_Potion_Hp_01_Name", "TextContent": "小型生命藥劑"},
    {"TextID": "TM_Potion_Hp_01_Intro", "TextContent": "回復少許生命"},
    {"TextID": "TM_Potion_Mp_01_Name", "TextContent": "小型魔力藥劑"},
    {"TextID": "TM_Potion_Mp_01_Intro", "TextContent": "回復少許魔力"},
]
COMMON_TEXT = [{"TextID": "TM_Potion", "TextContent": "藥水"}]


def _dump(path, data):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False)


class Env:
    """暫存 Item + ItemText + CommonText，模擬 App 的開檔清單與 TextStore。"""

    def __init__(self):
        self.tmp = tempfile.mkdtemp(prefix="crui_")
        self.item = os.path.join(self.tmp, "Item.json")
        self.itext = os.path.join(self.tmp, "ItemText.json")
        self.ctext = os.path.join(self.tmp, "CommonText.json")
        _dump(self.item, ITEMS); _dump(self.itext, ITEM_TEXT); _dump(self.ctext, COMMON_TEXT)
        self.mgr = JsonDataManager(config_path=os.path.join(self.tmp, "config.json"))
        self.mgr.load_json(self.item)
        cols = self.mgr.config.setdefault("Item", {}).setdefault("columns", {})
        cols["Lv"] = {"type": "int"}
        cols["Name"] = {"type": "text_ref", "text_ref": {"json_path": "ItemText.json",
                                                         "key_col": "TextID", "val_col": "TextContent"}}
        cols["Intro"] = {"type": "text_ref", "text_ref": {"json_path": "ItemText.json",
                                                          "key_col": "TextID", "val_col": "TextContent"}}
        cols["Type"] = {"type": "text_ref", "text_ref": {"json_path": "CommonText.json",
                                                         "key_col": "TextID", "val_col": "TextContent"}}
        self.open = {norm_path(self.item): self.mgr}
        self.store = TextStore(lambda p: self.open.get(norm_path(p)), self._open_bg)
        self.mgr.hooks["text_store"] = self.store

    def _open_bg(self, p):
        m = JsonDataManager(shared=self.mgr.shared_state())
        m.config_path = self.mgr.config_path
        m.load_json(p)
        self.open[norm_path(p)] = m
        return m

    def editor(self):
        return M.TableEditor("Item", self.mgr)

    def texts(self, path):
        m = self.open.get(norm_path(path))
        if m is None:
            return None
        df = next(iter(m.tables.values()))
        return list(zip(df["TextID"], df["TextContent"]))


def _accept_all(parent, old, new, changes, plans, src_texts):
    _accept_all.seen = (changes, plans)
    return changes, plans


def _row(mgr, pk):
    df = mgr.tables["Item"]
    return df[df["CodeID"].astype(str) == pk].iloc[0]


def test_template_copy_renames_and_creates_texts():
    env = Env(); ed = env.editor()
    M.TableEditor.rename_confirm = staticmethod(_accept_all)
    ed._create_from_template({"name": "t", "pk": "Potion_Hp_01"}, "Potion_Hp_05")
    r = _row(env.mgr, "Potion_Hp_05")
    assert r["Name"] == "TM_Potion_Hp_05_Name"
    assert r["Intro"] == "TM_Potion_Hp_05_Intro"
    assert r["FileName"] == "Potion_Hp_05"
    assert r["Type"] == "TM_Potion"
    sdf = env.mgr.sub_tables["Item.ItemEffectDataList"]
    srow = sdf[sdf["CodeID"].astype(str) == "Potion_Hp_05"].iloc[0]
    assert srow["Memo"] == "Potion_Hp_05 回血"
    # 文字插在來源文字後面、內容複製來源
    assert env.texts(env.itext)[:4] == [
        ("TM_Potion_Hp_01_Name", "小型生命藥劑"),
        ("TM_Potion_Hp_05_Name", "小型生命藥劑"),
        ("TM_Potion_Hp_01_Intro", "回復少許生命"),
        ("TM_Potion_Hp_05_Intro", "回復少許生命"),
    ]
    assert env.texts(env.ctext) is None          # 共用文字檔沒被開、沒新增
    assert env.store.linked_dirty(env.item) == [norm_path(env.itext)]
    print("  PASS  test_template_copy_renames_and_creates_texts")


def test_copy_master_item_uses_same_flow():
    env = Env(); ed = env.editor()
    M.TableEditor.rename_confirm = staticmethod(_accept_all)
    ed.current_master_idx = 1
    orig = M.QInputDialog.getText
    M.QInputDialog.getText = staticmethod(lambda *a, **k: ("Potion_Mp_09", True))
    try:
        ed.copy_master_item()
    finally:
        M.QInputDialog.getText = orig
    r = _row(env.mgr, "Potion_Mp_09")
    assert r["Name"] == "TM_Potion_Mp_09_Name" and r["FileName"] == "Potion_Mp_09"
    keys = [k for k, _ in env.texts(env.itext)]
    assert "TM_Potion_Mp_09_Name" in keys and "TM_Potion_Mp_09_Intro" in keys
    print("  PASS  test_copy_master_item_uses_same_flow")


def test_copy_includes_sub_rows_after_source():
    env = Env(); ed = env.editor()
    M.TableEditor.rename_confirm = staticmethod(_accept_all)
    ed.current_master_idx = 0
    orig = M.QInputDialog.getText
    M.QInputDialog.getText = staticmethod(lambda *a, **k: ("Potion_Hp_07", True))
    try:
        ed.copy_master_item()
    finally:
        M.QInputDialog.getText = orig
    df = env.mgr.tables["Item"]
    assert list(df["CodeID"])[:3] == ["Potion_Hp_01", "Potion_Hp_07", "Potion_Mp_01"]
    sdf = env.mgr.sub_tables["Item.ItemEffectDataList"]
    rows = sdf[sdf["CodeID"].astype(str) == "Potion_Hp_07"]
    assert len(rows) == 1 and rows.iloc[0]["Memo"] == "Potion_Hp_07 回血"
    assert len(sdf[sdf["CodeID"].astype(str) == "Potion_Hp_01"]) == 1     # 來源不動
    print("  PASS  test_copy_includes_sub_rows_after_source")


def test_template_button_removed():
    env = Env(); ed = env.editor()
    assert "範本" not in [t for _, t in ed._action_btns]
    print("  PASS  test_template_button_removed")


def _select(ed, pks):
    ed.current_cls_val = M._ALL_GROUPS
    ed._load_cls_list(); ed._load_item_list()
    lw = ed._card_list
    lw.clearSelection()
    for i in range(lw.count()):
        idx = lw.item(i).data(M.Qt.UserRole)
        if str(ed.df.at[idx, ed.pk_key]) in pks:
            lw.item(i).setSelected(True)
            ed.current_master_idx = idx


def test_quick_copy_increments_and_inserts_after():
    env = Env(); ed = env.editor()
    M.TableEditor.rename_confirm = staticmethod(_accept_all)
    _select(ed, {"Potion_Hp_01"})
    ed.quick_copy()
    df = env.mgr.tables["Item"]
    assert list(df["CodeID"])[:3] == ["Potion_Hp_01", "Potion_Hp_02", "Potion_Mp_01"]
    r = _row(env.mgr, "Potion_Hp_02")
    assert r["Name"] == "TM_Potion_Hp_02_Name"
    assert str(df.at[ed.current_master_idx, "CodeID"]) == "Potion_Hp_02"
    print("  PASS  test_quick_copy_increments_and_inserts_after")


def test_quick_copy_remember_skips_dialog():
    env = Env(); ed = env.editor()
    calls = []

    def remember_all(parent, old, new, changes, plans, src_texts):
        calls.append(new)
        return changes, plans, True
    M.TableEditor.rename_confirm = staticmethod(remember_all)
    _select(ed, {"Potion_Hp_01"})
    ed.quick_copy()
    _select(ed, {"Potion_Hp_02"})
    ed.quick_copy()
    assert calls == ["Potion_Hp_02"], calls
    r = _row(env.mgr, "Potion_Hp_03")
    assert r["Name"] == "TM_Potion_Hp_03_Name"        # 記住的換 ID 選擇照樣套用
    keys = [k for k, _ in env.texts(env.itext)]
    assert "TM_Potion_Hp_03_Name" in keys
    print("  PASS  test_quick_copy_remember_skips_dialog")


def test_quick_copy_multi_selection():
    env = Env(); ed = env.editor()
    M.TableEditor.rename_confirm = staticmethod(_accept_all)
    _select(ed, {"Potion_Hp_01", "Potion_Mp_01"})
    ed.quick_copy()
    ids = list(env.mgr.tables["Item"]["CodeID"])
    assert ids == ["Potion_Hp_01", "Potion_Hp_02", "Potion_Mp_01", "Potion_Mp_02"], ids
    print("  PASS  test_quick_copy_multi_selection")


def test_quick_copy_in_multi_select_exits_multi():
    env = Env(); ed = env.editor()
    M.TableEditor.rename_confirm = staticmethod(_accept_all)
    _select(ed, {"Potion_Hp_01", "Potion_Mp_01"})
    ed._on_selection_changed()
    assert ed._multi_idxs is not None
    ed.quick_copy()
    assert ed._multi_idxs is None
    sel = [str(ed.df.at[it.data(M.Qt.UserRole), "CodeID"]) for it in ed._card_list.selectedItems()]
    assert sel == ["Potion_Mp_02"], sel
    print("  PASS  test_quick_copy_in_multi_select_exits_multi")


def test_copy_selects_new_items_class():
    """分類欄＝主鍵時，新項目在另一個分類 → 左側分類要跟著切過去，不能停在來源。"""
    env = Env(); ed = env.editor()
    M.TableEditor.rename_confirm = staticmethod(_accept_all)
    ed.current_master_idx = 1
    ed.current_cls_val = ed.df.at[1, ed.cls_key]
    orig = M.QInputDialog.getText
    M.QInputDialog.getText = staticmethod(lambda *a, **k: ("Potion_Mp_10", True))
    try:
        ed.copy_master_item()
    finally:
        M.QInputDialog.getText = orig
    new_idx = ed.df.index[ed.df[ed.pk_key].astype(str) == "Potion_Mp_10"][0]
    assert ed.current_master_idx == new_idx
    assert str(ed.current_cls_val) == str(ed.df.at[new_idx, ed.cls_key])
    print("  PASS  test_copy_selects_new_items_class")


def test_keep_none_only_changes_pk():
    env = Env(); ed = env.editor()
    M.TableEditor.rename_confirm = staticmethod(lambda *a: ([], []))
    ed._create_from_template({"name": "t", "pk": "Potion_Hp_01"}, "Potion_Hp_06")
    r = _row(env.mgr, "Potion_Hp_06")
    assert r["Name"] == "TM_Potion_Hp_01_Name" and r["FileName"] == "Potion_Hp_01"
    assert env.texts(env.itext) is None          # 沒寫文字 → 文字檔也沒被開
    print("  PASS  test_keep_none_only_changes_pk")


def test_cancel_creates_nothing():
    env = Env(); ed = env.editor()
    M.TableEditor.rename_confirm = staticmethod(lambda *a: None)
    n = len(env.mgr.tables["Item"])
    ed._create_from_template({"name": "t", "pk": "Potion_Hp_01"}, "Potion_Hp_07")
    assert len(env.mgr.tables["Item"]) == n
    print("  PASS  test_cancel_creates_nothing")


def test_existing_text_key_not_recreated():
    env = Env(); ed = env.editor()
    M.TableEditor.rename_confirm = staticmethod(_accept_all)
    # 目標 key 已存在（例如 Potion_Mp_01 的文字）→ 不再建立
    ed._create_from_template({"name": "t", "pk": "Potion_Hp_01"}, "Potion_Mp_01x")
    changes, plans = _accept_all.seen
    assert {p.new_key for p in plans} == {"TM_Potion_Mp_01x_Name", "TM_Potion_Mp_01x_Intro"}
    env2 = Env(); ed2 = env2.editor()
    env2.mgr.tables["Item"].loc[1, "CodeID"] = "Potion_Mp_01"
    ed2._create_from_template({"name": "t", "pk": "Potion_Mp_01"}, "Potion_Hp_01")
    # Potion_Hp_01 的 Name/Intro 文字原本就有 → plans 為空
    assert _accept_all.seen[1] == []
    print("  PASS  test_existing_text_key_not_recreated")


def test_preview_dialog_unchecking_field_drops_its_text():
    env = Env()
    from copy_rename import plan_changes, text_plans
    row = dict(ITEMS[0]); row.pop("ItemEffectDataList")
    ch = plan_changes(row, {}, "Potion_Hp_01", "X1", env.mgr.config["Item"]["columns"],
                      {}, {"CodeID"}, {})
    pl = text_plans(ch)
    dlg = M.RenamePreviewDialog(None, "Potion_Hp_01", "X1", ch, pl)
    name_i = [c.col for c in ch].index("Name")
    dlg._change_cbs[name_i].setChecked(False)
    dlg._ok()
    chosen, plans = dlg.result_value
    assert "Name" not in [c.col for c in chosen]
    assert [p.new_key for p in plans] == ["TM_X1_Intro"]
    print("  PASS  test_preview_dialog_unchecking_field_drops_its_text")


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
        finally:
            M.TableEditor.rename_confirm = None
    print(f"\n{len(tests) - failed}/{len(tests)} passed")
    sys.exit(1 if failed else 0)
