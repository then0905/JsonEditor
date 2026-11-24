"""欄位查文字（text_ref / text_lookup + key 前綴）：純邏輯＋表單顯示＋對照補齊（offscreen Qt）。

用法：  QT_QPA_PLATFORM=offscreen .venv/Scripts/python.exe tests/test_text_lookup.py
"""
import json
import os
import sys
import tempfile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from PySide6.QtWidgets import QApplication  # noqa: E402

app = QApplication.instance() or QApplication([])

import main as M  # noqa: E402
from json_data_manager import JsonDataManager  # noqa: E402
from text_lookup import lookup_spec, lookup_key  # noqa: E402

LK = {"json_path": "JobText.json", "key_col": "TextID", "val_col": "TextContent", "key_prefix": "TM_"}


def test_lookup_spec():
    s = lookup_spec({"type": "enum", "text_lookup": dict(LK)})
    assert s == LK, s
    assert lookup_key(s, "Sword") == "TM_Sword"
    assert lookup_key(s, "  ") == ""
    t = lookup_spec({"type": "text_ref", "text_ref": {"json_path": "X.json"}})
    assert t == {"json_path": "X.json", "key_col": "TextID", "val_col": "TextContent", "key_prefix": ""}
    assert lookup_key(t, "TM_A") == "TM_A"
    assert lookup_spec({"type": "enum"}) is None
    assert lookup_spec({"type": "enum", "text_lookup": {"json_path": " "}}) is None
    assert lookup_spec(None) is None


def _dump(p, d):
    with open(p, "w", encoding="utf-8") as f:
        json.dump(d, f, ensure_ascii=False)


def _skill_env():
    tmp = tempfile.mkdtemp(prefix="lookup_")
    _dump(os.path.join(tmp, "Skill.json"), [{"SkillID": "S1", "Job": "Sword", "Passive": True},
                                             {"SkillID": "S2", "Job": "Mage", "Passive": False}])
    _dump(os.path.join(tmp, "JobText.json"), [{"TextID": "TM_Sword", "TextContent": "劍士"}])
    mgr = JsonDataManager(config_path=os.path.join(tmp, "config.json"))
    mgr.load_json(os.path.join(tmp, "Skill.json"))
    mgr.config.setdefault("Skill", {})["primary_key"] = "SkillID"
    mgr.config["Skill"].setdefault("columns", {})["Job"] = {
        "type": "enum", "options": ["Mage", "Sword"], "text_lookup": dict(LK)}
    mgr.config["Skill"]["columns"]["Passive"] = {"type": "bool"}
    mgr.save_config()
    return tmp, mgr


def _open(mgr, idx):
    ed = M.TableEditor("Skill", mgr)
    ed.current_cls_val = M._ALL_GROUPS
    ed._load_cls_list(); ed._load_item_list()
    ed._load_editor(idx)
    return ed, ed._field_panel


def test_form_shows_lookup_text():
    tmp, mgr = _skill_env()
    ed, fp = _open(mgr, 0)
    lbl = fp._lookup_lbls["Job"]
    assert "劍士" in lbl.text() and not lbl.isHidden(), lbl.text()
    fp._widgets["Job"].setCurrentText("Mage")                 # 改值 → 跟著更新
    assert "找不到" in lbl.text() and "TM_Mage" in lbl.text(), lbl.text()
    ed._load_editor(1)
    assert "TM_Mage" in fp._lookup_lbls["Job"].text()


def test_fill_uses_lookup_text():
    from fill_rules import render_text
    tmp, mgr = _skill_env()
    item_p = os.path.join(tmp, "Item.json")
    _dump(item_p, [{"CodeID": "Book_S1", "Intro": "TM_Book_S1_Intro"}])
    _dump(os.path.join(tmp, "ItemText.json"), [{"TextID": "TM_Book_S1_Intro", "TextContent": "x"}])
    im = JsonDataManager(config_path=mgr.config_path)
    im.load_json(item_p)
    im.config.setdefault("Item", {})["primary_key"] = "CodeID"
    im.config["Item"].setdefault("columns", {})["Intro"] = {
        "type": "text_ref", "text_ref": {"json_path": "ItemText.json"}}
    from text_store import TextStore, norm_path
    opened = {norm_path(item_p): im, norm_path(mgr.json_path): mgr}
    store = TextStore(lambda p: opened.get(norm_path(p)), lambda p: None)
    im.hooks["text_store"] = store
    ed = M.TableEditor("Item", im)
    rule = {"name": "書", "base_pk": "Book_S1", "source_path": "Skill.json", "source_table": "Skill",
            "id_pattern": "Book_{SkillID}", "text_patterns": {"Intro": "{Job}之書"}, "field_patterns": {}}
    job = ed._fill_job(rule)
    s1 = next(r for r in job.src_rows if r["SkillID"] == "S1")
    assert job.src_sample("Job", s1) == "劍士"
    assert job._txt_cache.get(("Job", "Sword")) == "劍士"               # 快取用 (欄, 值) 存
    it = job.example_item("Book_S2")
    assert job.build(job.example_item("Book_S1") or it)                 # smoke
    _m, _s, texts, _f = job.build(type(it)("Book_X", "S1", s1))
    assert texts["Intro"] == ("劍士之書", False), texts["Intro"]
    _m, _s, texts, _f = job.build(it)
    assert texts["Intro"] == ("Mage之書", True)                         # 找不到 → 原值＋標黃


def test_config_dialog_saves_lookup():
    tmp, _m = _skill_env()
    cwd = os.getcwd()
    os.chdir(tmp)                                    # App 讀寫 cwd 的 config.json → 隔離在暫存夾
    try:
        win = M.App()
    finally:
        os.chdir(cwd)
    mgr = JsonDataManager(shared=win._shared, config_path=_m.config_path)
    mgr.load_json(os.path.join(tmp, "Skill.json"))
    mgr.config["Skill"] = json.loads(json.dumps(_m.config["Skill"]))
    win._add_document(mgr)
    seen = {}

    def fake_exec(dlg):
        if not dlg.windowTitle().startswith("配置"):
            return M.QDialog.Rejected
        pre = dlg.findChild(M.QLineEdit, "lookup_prefix:Job")
        seen["pre"] = pre.text()
        seen["job_row_visible"] = not dlg.findChild(M.QWidget, "lookup_row:Job").isHidden()
        seen["sid_row_hidden"] = dlg.findChild(M.QWidget, "lookup_row:SkillID").isHidden()
        seen["bool_btn_hidden"] = dlg.findChild(M.QPushButton, "lookup_btn:Passive").isHidden()
        pre.setText("JOB_")
        dlg.findChild(M.QPushButton, "lookup_btn:SkillID").setChecked(True)
        dlg.findChild(M.QLineEdit, "lookup_path:SkillID").setText("JobText.json")
        return M.QDialog.Accepted

    orig = M.QDialog.exec
    M.QDialog.exec = fake_exec
    try:
        win._show_config_dialog("Skill")
    finally:
        M.QDialog.exec = orig
    assert seen == {"pre": "TM_", "job_row_visible": True, "sid_row_hidden": True,
                    "bool_btn_hidden": True}, seen                       # bool 不提供查文字
    cols = mgr.config["Skill"]["columns"]
    assert cols["Job"]["type"] == "enum" and cols["Job"]["options"] == ["Mage", "Sword"]
    assert cols["Job"]["text_lookup"] == {"json_path": "JobText.json", "key_col": "TextID",
                                          "val_col": "TextContent", "key_prefix": "JOB_"}
    assert cols["SkillID"]["text_lookup"]["json_path"] == "JobText.json"
    for d in win._docs:
        d.manager.dirty = False
    win.close()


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
