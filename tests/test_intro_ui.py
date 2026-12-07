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


from plugins.hlo import intro_ui  # noqa: E402
from plugins.hlo.intro_rules import rules_from_rows  # noqa: E402

SUB = "SkillData.SkillOperationDataList"


def R(rid, pat, acts):
    return {"RuleID": rid, "Pattern": pat,
            "Actions": [dict(zip(("Kind", "Target", "Field", "Value"), a)) for a in acts]}


UI_RULES = [
    R("dmg", "造成傷害", [("新增組件", "本規則組件", "", "Damage")]),
    R("tgt", "最多{N}名", [("設定欄位", "全部組件", "TargetCount", "{N}")]),
    R("stun", "附帶{秒}秒暈眩", [("新增組件", "本規則組件", "", "CrowdControl"),
                             ("設定欄位", "本規則組件", "InfluenceStatus", "Stun"),
                             ("設定欄位", "本規則組件", "EffectDurationTime", "{秒}")]),
]


def _editor(skills, texts, select="A"):
    mgr = make_env(skills, texts)
    ed = M.TableEditor("SkillData", mgr)
    msgs = []
    ed.status_message.connect(lambda t, _c: msgs.append(t))
    if select is not None:
        idx = int(ed.df.index[ed.df["SkillID"].astype(str) == select][0])
        ed._load_editor(idx)
    return ed, msgs


def test_compose_no_selection_message():
    ed, msgs = _editor([skill("A", [comp("A", "Damage")])], {"TM_A_Intro": "造成傷害"}, select=None)
    ed.current_master_idx = None
    before = len(ed.manager.sub_tables[SUB])
    intro_ui.open_compose(ed)
    assert any("先選一筆技能" in m for m in msgs)
    assert len(ed.manager.sub_tables[SUB]) == before and not ed.manager.dirty


def test_compose_blank_intro_message():
    ed, msgs = _editor([skill("A", [comp("A", "Damage")], intro_key="TM_Nope")], {})
    intro_ui.open_compose(ed)
    assert any("讀不到說明" in m for m in msgs)
    assert not ed.manager.dirty


def test_compose_dialog_apply_respects_checks():
    ed, msgs = _editor([skill("A", [comp("A", "Damage", TargetCount=1)]),
                        skill("B", [comp("B", "Damage")])],
                       {"TM_A_Intro": "對最多三名造成傷害，附帶1秒暈眩"})
    rules, _ = rules_from_rows(UI_RULES)
    dlg = intro_ui.ComposeDialog(ed, rules, [])
    dmg, cc = dlg.plan.comps
    tc = next(ch for ch in dmg.changes if ch.field == "TargetCount")
    assert tc.checked is False and cc.row_idx is None and cc.comp_id == "CrowdControl"
    dlg.set_checked(tc, True)
    assert dlg.apply() == (1, 1)
    df = ed.manager.sub_tables[SUB]
    rows = df[df["SkillID"].astype(str) == "A"]
    assert list(rows["SkillComponentID"]) == ["Damage", "CrowdControl"]
    assert str(rows.iloc[0]["TargetCount"]) in ("3", "3.0")
    assert str(rows.iloc[1]["EffectDurationTime"]) in ("1", "1.0")
    assert ed._sub_panels["SkillOperationDataList"]._model.rowCount() == 2
    assert any("新增 1 個組件" in m for m in msgs)


def test_compose_dialog_highlights():
    ed, _ = _editor([skill("A", [comp("A", "Damage")])], {"TM_A_Intro": "造成傷害，召喚一隻狼"})
    rules, _ = rules_from_rows(UI_RULES)
    dlg = intro_ui.ComposeDialog(ed, rules, [])
    html = dlg.intro_html
    assert f"background:{intro_ui.HIT_BG}" in html and "造成傷害" in html
    assert f"background:{intro_ui.MISS_BG}" in html and "召喚一隻狼" in html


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
