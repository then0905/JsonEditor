"""HLO 擴充：動作列掛載、規則檔路徑、組出對話框、對帳視窗（offscreen Qt）。

用法：  QT_QPA_PLATFORM=offscreen .venv/Scripts/python.exe tests/test_intro_ui.py
"""
import json
import os
import sys
import tempfile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
sys.path.insert(0, HERE)

from PySide6.QtWidgets import QApplication  # noqa: E402

app = QApplication.instance() or QApplication([])

import main as M  # noqa: E402
import plugins  # noqa: E402
import plugins.hlo as hlo  # noqa: E402
from plugins.hlo import settings  # noqa: E402
from json_data_manager import JsonDataManager  # noqa: E402
from test_intro_apply import make_env, skill, comp  # noqa: E402


def _btn_texts(ed):
    return [t for _b, t in ed._action_btns]


def _item_mgr(cfg_path):
    tmp = tempfile.mkdtemp(prefix="item_")
    p = os.path.join(tmp, "Item.json")
    with open(p, "w", encoding="utf-8") as f:
        json.dump([{"CodeID": "P1", "Intro": "x", "Eff": [{"CodeID": "P1", "M": 1}]}], f)
    m = JsonDataManager(config_path=cfg_path)
    m.load_json(p)
    return m


def test_buttons_only_on_skill_shape():
    mgr = make_env([skill("A", [comp("A", "Damage")])], {})
    ed = M.TableEditor("SkillData", mgr)
    assert "從說明組出" in _btn_texts(ed) and "說明對帳" in _btn_texts(ed)
    ied = M.TableEditor("Item", _item_mgr(mgr.config_path))
    assert "從說明組出" not in _btn_texts(ied) and "說明對帳" not in _btn_texts(ied)


def test_plugin_exception_does_not_break_editor():
    mgr = make_env([skill("A", [comp("A", "Damage")])], {})
    orig = hlo.actions_for

    def boom(_ed):
        raise RuntimeError("壞掉")
    hlo.actions_for = boom
    try:
        ed = M.TableEditor("SkillData", mgr)
        assert "從說明組出" not in _btn_texts(ed) and "新增" in _btn_texts(ed)
        assert plugins.actions_for(ed) == []
    finally:
        hlo.actions_for = orig


def test_rules_path_saved_globally():
    mgr = make_env([skill("A", [comp("A", "Damage")])], {})
    p = os.path.join(tempfile.mkdtemp(), "SkillIntroRules.json")
    settings.set_rules_path(mgr, p)
    assert mgr._full_config["_plugins"]["hlo"]["rules_path"] == p
    other = JsonDataManager(config_path=mgr.config_path)
    with open(p, "w", encoding="utf-8") as f:
        f.write("[]")
    assert settings.rules_path(other) == p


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
