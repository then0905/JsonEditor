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
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "plugins"))  # 擴充資料夾
sys.path.insert(0, HERE)

from PySide6.QtWidgets import QApplication  # noqa: E402
from PySide6.QtCore import Qt  # noqa: E402

app = QApplication.instance() or QApplication([])

import main as M  # noqa: E402
import plugin_host  # noqa: E402
from hlo_skill_intro import settings  # noqa: E402
from json_data_manager import JsonDataManager  # noqa: E402
from test_intro_apply import make_env, skill, comp, rows_of  # noqa: E402


def _btn_texts(ed):
    return [t for _b, t in ed._action_btns]


def _plugin_texts(ed):
    return [b.text() for b in ed._plugin_btns]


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
    mine = ["說明公式化系統", "說明公式化健檢"]                    # 只看這個擴充自己的按鈕（別的擴充也可能在同一列）
    assert [t for t in _plugin_texts(ed) if t in mine] == mine
    assert not set(_plugin_texts(ed)) & set(_btn_texts(ed))      # 不跟新增／複製／刪除擠在同一排
    assert not ed._plugin_bar.isHidden() and "技能說明公式化" in ed._plugin_bar_label.text()
    assert not any(b.styleSheet() for b in ed._plugin_btns if b.text() in mine)   # 跟其他按鈕同一套樣式，不自帶底色
    ied = M.TableEditor("Item", _item_mgr(mgr.config_path))
    assert not set(_plugin_texts(ied)) & set(mine) and "技能說明公式化" not in ied._plugin_bar_label.text()


def test_plugin_exception_does_not_break_editor():
    import tempfile as _t
    base = _t.mkdtemp()
    d = os.path.join(base, "broken_when_plugin")
    os.makedirs(d)
    with open(os.path.join(d, "plugin.json"), "w", encoding="utf-8") as f:
        f.write('{"name": "壞掉的條件"}')
    with open(os.path.join(d, "__init__.py"), "w", encoding="utf-8") as f:
        f.write("def register(api):\n    api.add_action('壞', lambda ed: None, when=lambda ed: 1 / 0)\n")
    host = plugin_host.PluginHost([base])
    host.load()
    old = plugin_host.get_host()
    plugin_host.set_host(host)
    try:
        mgr = make_env([skill("A", [comp("A", "Damage")])], {})
        ed = M.TableEditor("SkillData", mgr)
        assert "壞" not in _btn_texts(ed) and "新增" in _btn_texts(ed)
    finally:
        plugin_host.set_host(old)


def test_rules_path_saved_globally():
    mgr = make_env([skill("A", [comp("A", "Damage")])], {})
    p = os.path.join(tempfile.mkdtemp(), "SkillIntroRules.json")
    settings.set_rules_path(mgr, p)
    assert mgr._full_config["_plugins"]["hlo"]["rules_path"] == p
    other = JsonDataManager(config_path=mgr.config_path)
    with open(p, "w", encoding="utf-8") as f:
        f.write("[]")
    assert settings.rules_path(other) == p


def test_rules_config_seeded_once_not_overwritten():
    mgr = make_env([skill("A", [comp("A", "Damage")])], {})
    p = os.path.join(tempfile.mkdtemp(), "SkillIntroRules.json")
    settings.write_empty_rules(p)
    settings.seed_rules_config(mgr, p)
    cfg = mgr._full_config[os.path.normpath(p)]
    assert cfg["詞庫"]["primary_key"] == "Word" and cfg["詞庫"]["classification_key"] == "Kind"
    kind = cfg["詞庫"]["columns"]["Kind"]
    assert kind["type"] == "enum" and "效果" in kind["options"] and kind["note"]
    assert cfg["組合"]["columns"]["OncePerClause"]["type"] == "bool"
    cfg["詞庫"]["classification_key"] = "Value"            # 使用者自己改過
    mgr.save_config()
    settings.seed_rules_config(mgr, p)
    assert mgr._full_config[os.path.normpath(p)]["詞庫"]["classification_key"] == "Value"
    other = JsonDataManager(config_path=mgr.config_path)
    other.load_json(p)
    assert other.config["詞庫"]["classification_key"] == "Value"


def test_rules_config_adds_new_kind_options_and_skill_rule_table():
    mgr = make_env([skill("A", [comp("A", "Damage")])], {})
    p = os.path.join(tempfile.mkdtemp(), "SkillIntroRules.json")
    settings.write_empty_rules(p)
    settings.seed_rules_config(mgr, p)
    cfg = mgr._full_config[os.path.normpath(p)]
    cfg["詞庫"]["columns"]["Kind"]["options"] = ["目標", "我自己加的"]     # 舊版設定：缺新詞類
    del cfg["整招規則"]
    settings.seed_rules_config(mgr, p)
    opts = mgr._full_config[os.path.normpath(p)]["詞庫"]["columns"]["Kind"]["options"]
    assert opts[:2] == ["目標", "我自己加的"] and "對敵" in opts and "參照" in opts and "待補" in opts
    assert "Replace" in mgr._full_config[os.path.normpath(p)]["整招規則"]["columns"]


def test_rules_config_adds_new_columns_without_touching_existing():
    mgr = make_env([skill("A", [comp("A", "Damage")])], {})
    p = os.path.join(tempfile.mkdtemp(), "SkillIntroRules.json")
    settings.write_empty_rules(p)
    settings.seed_rules_config(mgr, p)
    cfg = mgr._full_config[os.path.normpath(p)]
    del cfg["組合"]["columns"]["OnlyIfNone"]                 # 模擬舊版建的設定
    cfg["組合"]["columns"]["Needs"]["note"] = "我自己改的說明"
    settings.seed_rules_config(mgr, p)
    cols = mgr._full_config[os.path.normpath(p)]["組合"]["columns"]
    assert cols["OnlyIfNone"]["type"] == "bool" and "備胎" in cols["OnlyIfNone"]["note"]
    assert cols["Needs"]["note"] == "我自己改的說明"


def test_new_rules_file_uses_two_tables():
    from hlo_skill_intro.intro_rules import load_rules
    p = os.path.join(tempfile.mkdtemp(), "SkillIntroRules.json")
    settings.write_empty_rules(p)
    rules, errs = load_rules(p)
    assert errs == [] and rules.words == [] and rules.combos == []


from hlo_skill_intro import intro_ui  # noqa: E402
from hlo_skill_intro.intro_rules import rules_from_tables, WORDS_TABLE, COMBOS_TABLE  # noqa: E402

SUB = "SkillData.SkillOperationDataList"


def W(word, kind, value="", extra=""):
    return {"Word": word, "Kind": kind, "Value": value, "Extra": extra}


UI_WORDS = [W("造成", "動作"), W("附帶", "動作"), W("回復", "動作"), W("傷害", "名詞"),
            W("生命值", "名詞"), W("一名友軍", "目標", "1"), W("最多{N}名", "目標"),
            W("{N}秒", "秒"), W("暈眩", "效果", "CrowdControl:Stun"), W("{x}%", "百分比"),
            W("持續{N}秒", "秒"), W("緩速", "效果", "Debuff:SpeedSlow"), W("攻擊力", "要改寫")]
UI_COMBOS = [{"ComboID": "傷害", "Needs": "造成;傷害", "Component": "Damage", "OncePerClause": True},
             {"ComboID": "治療", "Needs": "回復;生命值", "Component": "Health", "OncePerClause": True}]


def UI_RULES():
    rules, errs = rules_from_tables(UI_WORDS, UI_COMBOS)
    assert errs == [], errs
    return rules


def _editor(skills, texts, select="A"):
    mgr = make_env(skills, texts)
    ed = M.TableEditor("SkillData", mgr)
    msgs = []
    ed.status_message.connect(lambda t, _c: msgs.append(t))
    if select is not None:
        idx = int(ed.df.index[ed.df["SkillID"].astype(str) == select][0])
        ed._load_editor(idx)
    return ed, msgs


def test_compose_no_selection_still_opens_window():
    # 沒選技能也要開得起來（之前會擋住、只跳一行提示，使用者不知道怎麼批次）
    ed, msgs = _editor([skill("A", [comp("A", "Damage")])], {"TM_A_Intro": "造成傷害"}, select=None)
    ed.current_master_idx = None
    before = len(ed.manager.sub_tables[SUB])
    win = intro_ui.open_compose(ed)
    assert win is not None and win.plans == [] and win.scope == "one"
    assert "選" in win.target_lbl.text()                       # 告訴使用者下一步
    assert len(ed.manager.sub_tables[SUB]) == before and not ed.manager.dirty
    win.close()


def test_compose_blank_intro_message():
    ed, msgs = _editor([skill("A", [comp("A", "Damage")], intro_key="TM_Nope")], {})
    intro_ui.open_compose(ed)
    assert any("讀不到說明" in m for m in msgs)
    assert not ed.manager.dirty


def test_compose_dialog_apply_respects_checks():
    ed, msgs = _editor([skill("A", [comp("A", "Damage", TargetCount=1)]),
                        skill("B", [comp("B", "Damage")])],
                       {"TM_A_Intro": "對最多三名造成傷害，附帶1秒暈眩"})
    dlg = intro_ui.IntroSystemWindow(ed, UI_RULES(), [])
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
    ed, _ = _editor([skill("A", [comp("A", "Damage")])], {"TM_A_Intro": "造成傷害，提升攻擊力，揮出武器"})
    dlg = intro_ui.IntroSystemWindow(ed, UI_RULES(), [])
    html = dlg.intro_html
    assert f"background:{intro_ui.HIT_BG}" in html and ">造成</span>" in html and ">傷害</span>" in html
    assert f"background:{intro_ui.MISS_BG};\" title=" in html and ">攻擊力</span>" in html
    assert ">揮出武器</span>" not in html                # 敘述句不標黃


def _with_text_store(ed):
    from text_store import TextStore, norm_path
    mgr = ed.manager
    tp = os.path.join(os.path.dirname(mgr.json_path), "SkillText.json")
    tm = JsonDataManager(config_path=mgr.config_path)
    tm.load_json(tp)
    mgr.hooks["text_store"] = TextStore(lambda p: tm if norm_path(p) == norm_path(tp) else None,
                                        lambda p: None)
    return tm


def _text(tm, key):
    df = tm.tables["SkillText"]
    return str(df.loc[df["TextID"] == key, "TextContent"].iloc[0])


def test_hlo_plugin_registers_sync_listener():
    from hlo_skill_intro import intro_sync
    host = plugin_host.get_host()
    assert any(fn is intro_sync.on_cell_changed for _pid, fn in host._cell_listeners)


def test_compose_converts_intro_numbers_to_placeholders():
    ed, msgs = _editor([skill("A", [comp("A", "Damage")])],
                       {"TM_A_Intro": "造成傷害，並緩速15%，持續2.5秒"})
    tm = _with_text_store(ed)
    dlg = intro_ui.IntroSystemWindow(ed, UI_RULES(), [])
    assert [(n.display, n.checked) for n in dlg.plan.intro] == [("15%", True), ("2.5秒", True)]
    assert "{15%:Debuff}" in dlg.intro_preview(dlg.plan.intro[0])
    dlg.apply()
    assert _text(tm, "TM_A_Intro") == "造成傷害，並緩速{15%:Debuff}，持續{2.5秒:Debuff}"
    assert any("連動數字" in m for m in msgs)


def test_compose_unchecked_numbers_stay_plain():
    ed, _ = _editor([skill("A", [comp("A", "Damage")])], {"TM_A_Intro": "造成傷害，並緩速15%，持續2.5秒"})
    tm = _with_text_store(ed)
    dlg = intro_ui.IntroSystemWindow(ed, UI_RULES(), [])
    for n in dlg.plan.intro:
        dlg.set_checked(n, False)
    dlg.apply()
    assert _text(tm, "TM_A_Intro") == "造成傷害，並緩速15%，持續2.5秒" and not tm.dirty


def test_click_exception_is_reported_not_raised():
    ed, msgs = _editor([skill("A", [comp("A", "Damage")])], {"TM_A_Intro": "造成傷害"})
    orig = intro_ui.open_compose

    def boom(_ed):
        raise RuntimeError("測試用錯誤")
    intro_ui.open_compose = boom
    try:
        slot = next(f for t, _i, _tip, f in plugin_host.get_host().actions_for(ed) if t == "說明公式化系統")
        slot()                                  # 不可往外拋
        assert any("擴充出錯" in m for m in msgs)
    finally:
        intro_ui.open_compose = orig


def test_compose_dialog_shows_clause_breakdown():
    ed, _ = _editor([skill("A", [comp("A", "Damage")])],
                    {"TM_A_Intro": "使用長杖敲擊，造成傷害，附帶1秒暈眩"})
    bd = intro_ui.IntroSystemWindow(ed, UI_RULES(), []).breakdown_html
    assert "造成〔動作〕" in bd and "傷害〔名詞〕" in bd and "→ Damage" in bd
    assert "CrowdControl(Stun)" in bd and "使用長杖敲擊" in bd and "敘述句" in bd


def test_compose_highlights_each_keyword_separately():
    ed, _ = _editor([skill("A", [comp("A", "Health")])], {"TM_A_Intro": "回復一名友軍的生命值"})
    html = intro_ui.IntroSystemWindow(ed, UI_RULES(), []).intro_html
    assert ">回復</span>" in html and ">生命值</span>" in html and ">回復一名友軍的生命值<" not in html


from test_intro_apply import RULES as REC_RULES  # noqa: E402


def _rec_dialog():
    ed, _ = _editor(
        [skill("A", [comp("A", "Damage")]),
         skill("B", [comp("B", "Damage"), comp("B", "Utility", InfluenceStatus="RemoveAllCC")]),
         skill("C", [comp("C", "Damage")], Job="Mage"),
         skill("D", [comp("D", "Damage")])],
        {"TM_A_Intro": "造成傷害", "TM_B_Intro": "造成傷害，緩速", "TM_C_Intro": "造成一隻狼",
         "TM_D_Intro": "造成傷害，造成一隻狼，揮出武器"}, select=None)
    rp = os.path.join(tempfile.mkdtemp(), "SkillIntroRules.json")
    with open(rp, "w", encoding="utf-8") as f:
        json.dump(REC_RULES, f, ensure_ascii=False)
    nav = []
    dlg = intro_ui.ReconcileDialog(ed, rp, lambda *a: nav.append(a))
    return dlg, rp, nav


def _col0(t):
    return [t.item(r, 0).text() for r in range(t.rowCount())]


def test_reconcile_dialog_summary_and_tabs():
    dlg, _rp, _nav = _rec_dialog()
    s = dlg.summary.text()
    assert "完全對上 1" in s and "部分對上 2" in s and "對不上 1" in s
    reps = dlg.reports
    assert dlg.t_unmatched.rowCount() == sum(len(r.unmatched) for r in reps) == 2
    assert dlg.t_comp.rowCount() == sum(1 for r in reps if r.missing or r.extra) == 2
    assert dlg.t_diff.rowCount() == sum(len(r.value_diffs) for r in reps) == 0
    assert dlg.t_rank.item(0, 0).text() == "造成一隻狼" and dlg.t_rank.item(0, 1).text() == "2"
    assert dlg.t_narr.rowCount() == 1 and dlg.t_narr.item(0, 2).text() == "揮出武器"


def test_reconcile_rank_column_fits_text():
    ed, _ = _editor([skill("A", [comp("A", "Damage")])],
                    {"TM_A_Intro": "造成傷害，擁有龍鱗狀態才可以施放而且說明很長很長很長很長很長很長很長很長很長很長很長很長很長很長很長很長很長很長很長很長很長很長"}, select=None)
    rp = os.path.join(tempfile.mkdtemp(), "r.json")
    with open(rp, "w", encoding="utf-8") as f:
        json.dump(REC_RULES, f, ensure_ascii=False)
    dlg = intro_ui.ReconcileDialog(ed, rp, lambda *a: None)
    t = dlg.t_rank
    fit = max(t.sizeHintForColumn(0), t.horizontalHeader().sectionSizeHint(0))
    assert t.columnWidth(0) == fit, (t.columnWidth(0), fit)      # 有依內容調整欄寬


def test_reconcile_dialog_empty_skills_not_in_comp_tab():
    ed, _ = _editor([skill("A", [comp("A", "Damage")]), skill("E", [])],
                    {"TM_A_Intro": "造成傷害", "TM_E_Intro": "造成傷害"}, select=None)
    rp = os.path.join(tempfile.mkdtemp(), "r.json")
    with open(rp, "w", encoding="utf-8") as f:
        json.dump(REC_RULES, f, ensure_ascii=False)
    dlg = intro_ui.ReconcileDialog(ed, rp, lambda *a: None)
    assert "還沒有資料 1" in dlg.summary.text() and "完全對上 1" in dlg.summary.text()
    assert dlg.t_comp.rowCount() == 0


def test_reconcile_dialog_double_click_navigates():
    dlg, _rp, nav = _rec_dialog()
    sid = dlg.t_comp.item(0, 0).text()
    dlg.t_comp.cellDoubleClicked.emit(0, 1)
    rep = next(r for r in dlg.reports if r.skill_id == sid)
    assert nav == [("SkillData", False, rep.row_idx, None)]


def test_compose_preview_follows_new_component_checks():
    ed, _ = _editor([skill("A", [comp("A", "Debuff", InfluenceStatus="Bleeding")])],
                    {"TM_A_Intro": "緩速15%"})
    dlg = intro_ui.IntroSystemWindow(ed, UI_RULES(), [])
    n = dlg.plan.intro[0]
    assert dlg.intro_preview(n) == "{15%:Debuff#2}"
    new_cp = next(cp for cp in dlg.plan.comps if cp.row_idx is None)
    dlg.set_checked(new_cp, False)
    assert dlg.intro_preview(n) == "（不轉換）"


def test_reconcile_stale_tab_and_sync_all():
    ed, _ = _editor([skill("A", [comp("A", "Damage", EffectValue=1.5)]),
                     skill("B", [comp("B", "Damage", EffectValue=1.0)])],
                    {"TM_A_Intro": "造成{135%:Damage}傷害", "TM_B_Intro": "造成{100%:Damage}傷害，回復{30%:Health}"},
                    select=None)
    tm = _with_text_store(ed)
    rp = os.path.join(tempfile.mkdtemp(), "r.json")
    with open(rp, "w", encoding="utf-8") as f:
        json.dump(REC_RULES, f, ensure_ascii=False)
    dlg = intro_ui.ReconcileDialog(ed, rp, lambda *a: None)
    rows = [[dlg.t_stale.item(r, c).text() for c in (0, 2, 3)] for r in range(dlg.t_stale.rowCount())]
    assert ["A", "135%", "150%"] in rows
    assert any(r[0] == "B" and "Health" in dlg.t_stale.item(i, 4).text() for i, r in enumerate(rows))





def test_reconcile_job_filter_and_rerun():
    dlg, rp, _nav = _rec_dialog()
    dlg.job.setCurrentText("Mage")
    for t in (dlg.t_unmatched, dlg.t_comp):
        assert t.rowCount() >= 1 and set(_col0(t)) == {"C"}
    dlg.job.setCurrentIndex(0)
    with open(rp, "w", encoding="utf-8") as f:
        json.dump({WORDS_TABLE: REC_RULES[WORDS_TABLE] + [W("一隻狼", "效果", "Summon")],
                   COMBOS_TABLE: REC_RULES[COMBOS_TABLE]}, f, ensure_ascii=False)
    dlg.rerun()
    texts = [dlg.t_unmatched.item(r, 2).text() for r in range(dlg.t_unmatched.rowCount())]
    assert "造成一隻狼" not in texts and dlg.t_rank.rowCount() == 0


def test_unfilled_tab_preview_apply_and_filter():
    ed, _ = _editor([skill("A", [comp("A", "Damage")]), skill("B", [], Job="Dragonknight"),
                     skill("C", [], Job="Mage")],
                    {"TM_A_Intro": "造成傷害", "TM_B_Intro": "提升攻擊力，造成傷害，暈眩1秒",
                     "TM_C_Intro": "吟唱3秒"}, select=None)
    path = os.path.join(os.path.dirname(HERE), "plugins", "hlo_skill_intro", "SkillIntroRules.json")
    rec = intro_ui.ReconcileDialog(ed, path, lambda _t, _s, idx, _c: ed._load_editor(idx))
    rec.job.setCurrentText("Dragonknight")
    assert rec.t_drafts.rowCount() == 1
    assert "CrowdControl(Stun)" in rec.t_drafts.item(0, 2).text()
    assert "攻擊力" in rec.t_drafts.item(0, 3).text()
    assert not ed.manager.dirty
    rec.show()
    rec.t_drafts.cellDoubleClicked.emit(0, 0)
    win = ed._hlo_system
    assert not win.isModal() and win.isVisible()             # 不擋編輯器
    assert win.pk_value == "B" and "待確認" in win.breakdown_html
    assert "攻擊力" in win.breakdown_html and "倍率" in win.breakdown_html
    for n in win.plan.intro:
        win.set_checked(n, False)
    win.apply()
    assert rec.t_drafts.rowCount() == 0                       # 系統套用後健檢自動重算
    assert rec.job.currentText() == "Dragonknight"
    assert ed.manager.dirty and len(ed.manager.sub_tables[SUB]) == 3
    win.close(); rec.close()


def _sys_rules_path():
    return os.path.join(os.path.dirname(HERE), "plugins", "hlo_skill_intro", "SkillIntroRules.json")


def test_system_batch_applies_each_skill_with_fresh_row_numbers():
    # B、C 都沒有組件：先插 B 的新列會讓子表重新編號，C 的計畫要用套用當下的資料重算
    ed, msgs = _editor([skill("A", [comp("A", "Damage")]), skill("B", []), skill("C", [])],
                       {"TM_A_Intro": "造成傷害", "TM_B_Intro": "造成傷害，附帶1秒暈眩",
                        "TM_C_Intro": "對最多三名造成傷害"}, select=None)
    idxs = [int(ed.df.index[ed.df["SkillID"].astype(str) == k][0]) for k in ("B", "C")]
    win = intro_ui.IntroSystemWindow(ed, UI_RULES(), [], targets=idxs)
    assert win.batch and [sp.pk_value for sp in win.plans] == ["B", "C"]
    assert win.b_ok.text().startswith("套用（2 招")
    win.apply()
    df = ed.manager.sub_tables[SUB]
    assert list(df[df["SkillID"].astype(str) == "B"]["SkillComponentID"]) == ["Damage", "CrowdControl"]
    c_rows = df[df["SkillID"].astype(str) == "C"]
    assert list(c_rows["SkillComponentID"]) == ["Damage"]
    assert str(c_rows.iloc[0]["TargetCount"]) in ("3", "3.0")
    assert any("已處理 2 招" in m for m in msgs)


def test_system_batch_unchecked_skill_is_skipped():
    ed, _ = _editor([skill("A", [comp("A", "Damage")]), skill("B", []), skill("C", [])],
                    {"TM_A_Intro": "造成傷害", "TM_B_Intro": "造成傷害", "TM_C_Intro": "造成傷害"}, select=None)
    idxs = list(ed.df.index)[1:]
    win = intro_ui.IntroSystemWindow(ed, UI_RULES(), [], targets=idxs)
    win.set_skill_checked(win.plans[1], False)
    assert win.b_ok.text().startswith("套用（1 招")
    win.apply()
    df = ed.manager.sub_tables[SUB]
    assert set(df["SkillID"].astype(str)) == {"A", "B"}


def test_system_skips_skill_changed_after_preview():
    ed, msgs = _editor([skill("A", [comp("A", "Damage")]), skill("B", [])],
                       {"TM_A_Intro": "造成傷害", "TM_B_Intro": "造成傷害"}, select="B")
    win = intro_ui.IntroSystemWindow(ed, UI_RULES(), [])
    assert [cp.comp_id for cp in win.plan.comps] == ["Damage"]
    # 視窗開著時，使用者自己在子表加了 Damage → 預覽過期，不可再加一次
    from hlo_skill_intro.intro_apply import apply_plan
    apply_plan(ed.manager, "SkillData", "B", intro_ui.build_skill_plan(ed, ed.current_master_idx, UI_RULES(), M._C).plan)
    win.apply()
    df = ed.manager.sub_tables[SUB]
    assert list(df[df["SkillID"].astype(str) == "B"]["SkillComponentID"]) == ["Damage"]
    assert any("略過 B" in m for m in msgs)


def test_system_window_follows_list_selection():
    ed, _ = _editor([skill("A", [comp("A", "Damage")]), skill("B", [])],
                    {"TM_A_Intro": "造成傷害", "TM_B_Intro": "造成傷害"})
    win = intro_ui.open_compose(ed)
    assert win is ed._hlo_system and not win.isModal() and win.pk_value == "A"
    b = int(ed.df.index[ed.df["SkillID"].astype(str) == "B"][0])
    ed._load_editor(b)
    win.follow_selection()
    assert win.pk_value == "B" and not win.batch
    assert intro_ui.open_compose(ed) is win                    # 再按一次是叫回同一個視窗
    win.close()


def _three(select="A"):
    return _editor([skill("A", [comp("A", "Damage")]), skill("B", []), skill("C", [])],
                   {"TM_A_Intro": "造成傷害", "TM_B_Intro": "造成傷害", "TM_C_Intro": "造成傷害"}, select=select)


def _idx(ed, key):
    return int(ed.df.index[ed.df["SkillID"].astype(str) == key][0])


def test_system_opens_on_unfilled_batch_without_selection():
    ed, _ = _three(select=None)
    ed.current_master_idx = None
    win = intro_ui.open_compose(ed)
    assert win.scope in ("list_unfilled", "all_unfilled")
    assert win.batch and [sp.pk_value for sp in win.plans] == ["B", "C"]
    win.close()


def test_system_scope_buttons_switch_between_one_and_batch():
    ed, _ = _three()
    win = intro_ui.open_compose(ed)
    assert win.scope == "one" and win.pk_value == "A" and not win.batch
    assert "2" in win.scope_btns["all_unfilled"].text()          # 按鈕上就看得到有幾招
    win.set_scope("all_unfilled")
    assert win.scope_btns["all_unfilled"].isChecked() and not win.scope_btns["one"].isChecked()
    assert win.batch and [sp.pk_value for sp in win.plans] == ["B", "C"]
    win.set_scope("one")
    assert not win.batch and win.pk_value == "A"
    win.close()


def test_system_picked_scope_needs_multi_select():
    ed, _ = _three()
    win = intro_ui.open_compose(ed)
    assert not win.scope_btns["picked"].isEnabled()              # 沒多選時是灰的，提示要 Ctrl／Shift
    ed._enter_multi([_idx(ed, "A"), _idx(ed, "C")])
    win.follow_selection()
    assert win.scope == "picked" and [sp.pk_value for sp in win.plans] == ["A", "C"]
    assert win.scope_btns["picked"].isEnabled() and "2" in win.scope_btns["picked"].text()
    win.close()


def test_system_list_unfilled_scope_uses_visible_list_only():
    ed, _ = _three()
    ed.current_cls_val = M._ALL_GROUPS          # 清單顯示（全部）
    ed._load_item_list()
    cl = ed._card_list
    for r in range(cl.count()):
        if cl.item(r).data(Qt.UserRole) == _idx(ed, "C"):
            cl.item(r).setHidden(True)          # 像被搜尋／分類濾掉
    win = intro_ui.open_compose(ed)
    win.set_scope("list_unfilled")
    assert [sp.pk_value for sp in win.plans] == ["B"]
    win.set_scope("all_unfilled")
    assert [sp.pk_value for sp in win.plans] == ["B", "C"]
    win.close()


def test_system_batch_keeps_scope_when_clicking_list():
    ed, _ = _three()
    win = intro_ui.open_compose(ed)
    win.set_scope("all_unfilled")
    ed._load_editor(_idx(ed, "C"))
    win.follow_selection()
    assert win.scope == "all_unfilled" and [sp.pk_value for sp in win.plans] == ["B", "C"]
    assert win.current.pk_value == "C"                          # 點清單＝跳到批次裡那一招
    win.close()


def test_system_check_all_and_none():
    ed, _ = _three()
    win = intro_ui.open_compose(ed)
    win.set_scope("all_unfilled")
    win.set_all_checked(False)
    assert not win.b_ok.isEnabled() and win.count() == 0
    win.set_all_checked(True)
    assert win.b_ok.text().startswith("套用（2 招")
    win.close()


def test_reconcile_send_drafts_opens_batch_and_windows_are_modeless():
    ed, _ = _editor([skill("A", [comp("A", "Damage")]), skill("B", []), skill("C", [])],
                    {"TM_A_Intro": "造成傷害", "TM_B_Intro": "造成傷害", "TM_C_Intro": "造成傷害"}, select=None)
    rec = intro_ui.ReconcileDialog(ed, _sys_rules_path(), lambda *a: None)
    assert not rec.isModal()
    assert "還沒有資料的技能（2）" in [rec.tabs.tabText(i) for i in range(rec.tabs.count())]
    win = rec.send_drafts()
    assert win.batch and [sp.pk_value for sp in win.plans] == ["B", "C"] and "健檢" in win.source
    win.close()


FILL_ROWS = [{"Component": "Damage", "AddType": "*", "Field": "EffectValue", "Unit": "%", "Position": "名稱前"}]


def FILL_RULES():
    rules, errs = rules_from_tables(UI_WORDS, UI_COMBOS, FILL_ROWS)
    assert errs == [], errs
    return rules


def test_system_shows_and_fills_numbers_data_has_but_intro_lacks():
    # 狂戰士之路：資料有數值、說明沒寫 → 系統視窗要看得到、能補（之前整窗「不用改」、套用 0 處）
    ed, msgs = _editor([skill("A", [comp("A", "Damage", EffectValue=1.5)])], {"TM_A_Intro": "造成傷害"})
    tm = _with_text_store(ed)
    win = intro_ui.IntroSystemWindow(ed, FILL_RULES(), [])
    assert win.current.fill.inserted == ["150%"]
    assert win.count() == 1 and win.b_ok.isEnabled()
    assert "150%" in win.tb.toPlainText()                      # 說明預覽看得到補完的樣子
    texts = []
    it = win.tree.invisibleRootItem()
    stack = [it.child(i) for i in range(it.childCount())]
    while stack:
        x = stack.pop()
        texts.append(x.text(0))
        stack += [x.child(i) for i in range(x.childCount())]
    assert any("③" in t for t in texts) and any("150%" in t for t in texts)
    win.apply()
    assert _text(tm, "TM_A_Intro") == "造成{150%:Damage}傷害"
    assert any("補上 1 招說明沒寫的數字" in m for m in msgs)


def test_system_unchecked_fill_keeps_intro():
    ed, _ = _editor([skill("A", [comp("A", "Damage", EffectValue=1.5)])], {"TM_A_Intro": "造成傷害"})
    tm = _with_text_store(ed)
    win = intro_ui.IntroSystemWindow(ed, FILL_RULES(), [])
    win.set_checked(win.current.fill_pick, False)
    assert win.count() == 0
    win.apply()
    assert _text(tm, "TM_A_Intro") == "造成傷害" and not tm.dirty


def test_system_batch_includes_skills_that_only_need_numbers():
    ed, _ = _editor([skill("A", [comp("A", "Damage", EffectValue=1.5)]), skill("B", [comp("B", "Damage", EffectValue=2)])],
                    {"TM_A_Intro": "造成傷害", "TM_B_Intro": "造成200%傷害"}, select=None)
    tm = _with_text_store(ed)
    win = intro_ui.IntroSystemWindow(ed, FILL_RULES(), [], targets=list(ed.df.index))
    a = next(sp for sp in win.plans if sp.pk_value == "A")
    assert a.checked and "補 150%" in intro_ui._summary(a)
    win.apply()
    assert _text(tm, "TM_A_Intro") == "造成{150%:Damage}傷害"


def test_system_fill_skipped_when_data_changed_after_preview():
    ed, msgs = _editor([skill("A", [comp("A", "Damage", EffectValue=1.5)])], {"TM_A_Intro": "造成傷害"})
    tm = _with_text_store(ed)
    win = intro_ui.IntroSystemWindow(ed, FILL_RULES(), [])
    sdf = ed.manager.sub_tables[SUB]
    sdf.loc[sdf["SkillID"].astype(str) == "A", "EffectValue"] = 2.0     # 視窗開著時改了數值
    win.apply()
    assert _text(tm, "TM_A_Intro") == "造成傷害" and any("略過 A" in m for m in msgs)





# ── 一鍵雙向（從資料寫說明、補句、數字方向）────────────────────────────
intro_ui.SNAPSHOT_PATH = os.path.join(tempfile.mkdtemp(prefix="snap_"), "intro_snapshot.json")   # 不寫進擴充資料夾
BOTH_FILLS = FILL_ROWS + [{"Component": "Debuff", "AddType": "Rate", "Field": "EffectValue", "Unit": "%", "Position": "名稱前"},
                          {"Component": "Debuff", "AddType": "*", "Field": "EffectDurationTime", "Unit": "秒", "Position": "句尾"}]


def BOTH_RULES():
    rules, errs = rules_from_tables(UI_WORDS, UI_COMBOS, BOTH_FILLS)
    assert errs == [], errs
    return rules


def _plan_of(win, sid):
    return next(sp for sp in win.plans if sp.pk_value == sid)


def _fresh_snap():
    intro_ui.SNAPSHOT_PATH = os.path.join(tempfile.mkdtemp(prefix="snap_"), "intro_snapshot.json")


def test_one_click_three_modes():
    _fresh_snap()
    slow = comp("C", "Debuff", InfluenceStatus="SpeedSlow", AddType="Rate", EffectValue=0.15, EffectDurationTime=3)
    ed, msgs = _editor([skill("A", []), skill("B", [comp("B", "Damage", EffectValue=1.5)]),
                        skill("C", [comp("C", "Damage", EffectValue=1.2), slow])],
                       {"TM_A_Intro": "造成傷害", "TM_C_Intro": "揮劍，造成{120%:Damage}傷害"}, select=None)
    tm = _with_text_store(ed)
    win = intro_ui.IntroSystemWindow(ed, BOTH_RULES(), [], targets=list(ed.df.index))
    assert [(sp.pk_value, sp.mode) for sp in win.plans] == [("A", "to_data"), ("B", "to_text"), ("C", "both")]
    b = _plan_of(win, "B")
    assert b.written is not None and "{150%:Damage}" in b.written.text and b.write_pick.checked
    c = _plan_of(win, "C")
    assert c.appended is not None and c.appended.added == ["Debuff(SpeedSlow)"]
    win.apply()
    assert "{150%:Damage}" in _text(tm, "TM_B_Intro")
    after_c = _text(tm, "TM_C_Intro")
    assert after_c.startswith("揮劍，造成{120%:Damage}傷害。") and "緩速" in after_c, after_c
    assert list(ed.manager.sub_tables[SUB][lambda d: d["SkillID"].astype(str) == "A"]["SkillComponentID"]) == ["Damage"]


def test_blank_intro_key_listed():
    _fresh_snap()
    ed, msgs = _editor([skill("A", [comp("A", "Damage", EffectValue=1.5)], intro_key="")], {})
    tm = _with_text_store(ed)
    win = intro_ui.IntroSystemWindow(ed, BOTH_RULES(), [])
    sp = win.current
    assert sp.mode == "to_text" and sp.write_pick is None
    assert any("沒有說明 key" in n for n in sp.notes), sp.notes
    assert win.count() == 0
    win.apply()
    assert not tm.dirty


def test_ask_numbers_default_unchecked():
    _fresh_snap()
    ed, _ = _editor([skill("A", [comp("A", "Damage", EffectValue=1.4)])], {"TM_A_Intro": "造成{130%:Damage}傷害"})
    tm = _with_text_store(ed)
    win = intro_ui.IntroSystemWindow(ed, BOTH_RULES(), [])
    picks = win.current.number_picks
    assert [(p.diff.direction, p.to_data, p.checked) for p in picks] == [("ask", True, False), ("ask", False, False)]
    assert win.count() == 0
    win.set_checked(picks[0], True)                     # 寫回資料：用說明的 130%
    win.apply()
    rows = rows_of(ed.manager, "A")
    assert abs(float(rows[0][1]["EffectValue"]) - 1.3) < 1e-9, rows
    assert _text(tm, "TM_A_Intro") == "造成{130%:Damage}傷害"


def test_snapshot_decides_direction_and_is_saved():
    _fresh_snap()
    ed, _ = _editor([skill("A", [comp("A", "Damage", EffectValue=1.25)])], {"TM_A_Intro": "造成{125%:Damage}傷害"})
    tm = _with_text_store(ed)
    win = intro_ui.IntroSystemWindow(ed, BOTH_RULES(), [])
    win.apply()                                         # 兩邊一致：記下快照
    from hlo_skill_intro.intro_snapshot import SnapshotStore
    from text_store import norm_path
    snap = SnapshotStore(intro_ui.SNAPSHOT_PATH).get(norm_path(ed.manager.json_path), "A")
    assert snap.get("Damage", (None,))[0] == 1.25, snap
    sdf = ed.manager.sub_tables[SUB]
    sdf.loc[sdf["SkillID"].astype(str) == "A", "EffectValue"] = 1.3     # 之後只改了資料
    win.refresh(win.targets)
    picks = win.current.number_picks
    assert [(p.diff.direction, p.to_data, p.checked) for p in picks] == [("to_text", False, True)]
    win.apply()
    assert _text(tm, "TM_A_Intro") == "造成{130%:Damage}傷害"


def test_health_buttons_open_system_window():
    _fresh_snap()
    ed, _ = _editor([skill("A", [comp("A", "Damage", EffectValue=1.5)]), skill("B", []),
                     skill("C", [comp("C", "Damage", EffectValue=1.0)])],
                    {"TM_A_Intro": "造成{135%:Damage}傷害", "TM_B_Intro": "造成傷害", "TM_C_Intro": "造成傷害"},
                    select=None)
    _with_text_store(ed)
    rec = intro_ui.ReconcileDialog(ed, _sys_rules_path(), lambda *a: None)
    rec.b_fill.click()
    win = ed._hlo_system
    assert win.isVisible() and win.batch and [sp.pk_value for sp in win.plans] == ["A", "C"]
    rec.b_sync.click()
    assert ed._hlo_system is win and [sp.pk_value for sp in win.plans] == ["A"]
    assert not any(isinstance(v, type) and k == "FillDialog" for k, v in vars(intro_ui).items())
    win.close()


def _snap_put(ed, sid, entries):
    from hlo_skill_intro.intro_snapshot import SnapshotStore
    st = SnapshotStore(intro_ui.SNAPSHOT_PATH)
    st.put(intro_ui._snap_key(ed), sid, entries)
    st.save()


def _snap_get(ed, sid):
    from hlo_skill_intro.intro_snapshot import SnapshotStore
    return SnapshotStore(intro_ui.SNAPSHOT_PATH).get(intro_ui._snap_key(ed), sid)


def test_convert_numbers_does_not_sync_ask_placeholders():
    # ② 把 15% 轉成連動數字時，不可順手把「兩邊都變／沒快照」的 130% 改成資料的 140%
    _fresh_snap()
    slow = comp("A", "Debuff", InfluenceStatus="SpeedSlow", AddType="Rate", EffectValue=0.15, EffectDurationTime=2)
    ed, _ = _editor([skill("A", [comp("A", "Damage", EffectValue=1.4), slow])],
                    {"TM_A_Intro": "造成{130%:Damage}傷害，並緩速15%，持續2秒"})
    tm = _with_text_store(ed)
    win = intro_ui.IntroSystemWindow(ed, BOTH_RULES(), [])
    assert win.current.plan.intro and all(not p.checked for p in win.current.number_picks)
    win.apply()
    assert _text(tm, "TM_A_Intro").startswith("造成{130%:Damage}傷害"), _text(tm, "TM_A_Intro")


def test_remapped_ref_keeps_snapshot_and_asks_number():
    _fresh_snap()
    burn = comp("A", "Debuff", InfluenceStatus="Burn", EffectDurationTime=5)
    slow = comp("A", "Debuff", InfluenceStatus="SpeedSlow", AddType="Rate", EffectValue=0.15, EffectDurationTime=3)
    ed, _ = _editor([skill("A", [burn, slow])], {"TM_A_Intro": "緩速{15%:Debuff}"})
    tm = _with_text_store(ed)
    _snap_put(ed, "A", {"Debuff": (0.15, "Debuff", "SpeedSlow")})
    win = intro_ui.IntroSystemWindow(ed, BOTH_RULES(), [])
    sp = win.current
    assert sp.remap_pick is not None and sp.remap.changed == [("Debuff", "Debuff#2")]
    assert all(not p.checked for p in sp.number_picks)          # 指錯列的數字不預設改
    assert _snap_get(ed, "A")["Debuff"][2] == "SpeedSlow"         # 開視窗不可蓋掉
    if sp.fill_pick is not None:
        win.set_checked(sp.fill_pick, False)                    # 只驗 ⑦
    win.apply()
    assert _text(tm, "TM_A_Intro") == "緩速{15%:Debuff#2}"
    snap = _snap_get(ed, "A")
    assert snap.get("Debuff#2", (None, None, None))[2] == "SpeedSlow", snap
    assert win.current.remap_pick is None                       # 套用完不會再冒出假的重新對位


def test_number_choices():
    from hlo_skill_intro.intro_snapshot import NumberDiff
    f = intro_ui.number_choices
    def d(direction, rows=((0, "EffectValue"),), val=1.3):
        return NumberDiff("Damage", "130%", val, direction, list(rows))
    assert [(p.to_data, p.checked) for p in f(d("to_data"))] == [(True, True)]
    assert [(p.to_data, p.checked) for p in f(d("to_data", rows=()))] == [(False, False)]   # 寫不回資料：不預設改說明
    assert [(p.to_data, p.checked) for p in f(d("to_data", val=0))] == [(False, False)]     # 原值 0：正負不明，不寫回
    assert [(p.to_data, p.checked) for p in f(d("to_text"))] == [(False, True)]
    assert [(p.to_data, p.checked) for p in f(d("ask"))] == [(True, False), (False, False)]
    assert [(p.to_data, p.checked) for p in f(d("ask", rows=()))] == [(False, False)]
    assert [(p.to_data, p.checked) for p in f(d("to_text"), wrong_row=True)] == [(False, False)]


def test_apply_reuses_word_usage():
    _fresh_snap()
    ed, _ = _editor([skill("A", [comp("A", "Damage", EffectValue=1.5)]), skill("B", [comp("B", "Damage", EffectValue=1.2)])],
                    {"TM_B_Intro": "造成{120%:Damage}傷害"}, select=None)
    _with_text_store(ed)
    calls = []
    orig = intro_ui._table_texts
    intro_ui._table_texts = lambda e: calls.append(1) or orig(e)
    try:
        win = intro_ui.IntroSystemWindow(ed, BOTH_RULES(), [], targets=list(ed.df.index))
        n0 = len(calls)
        win.apply()
        assert len(calls) - n0 <= 1, len(calls) - n0               # 套用中不重算整張表的用字
    finally:
        intro_ui._table_texts = orig


def test_append_skipped_when_row_changed_after_preview():
    _fresh_snap()
    slow = comp("A", "Debuff", InfluenceStatus="SpeedSlow", AddType="Rate", EffectValue=0.15, EffectDurationTime=3)
    ed, msgs = _editor([skill("A", [comp("A", "Damage", EffectValue=1.2), slow])], {"TM_A_Intro": "造成{120%:Damage}傷害"})
    tm = _with_text_store(ed)
    win = intro_ui.IntroSystemWindow(ed, BOTH_RULES(), [])
    assert win.current.append_pick is not None
    sdf = ed.manager.sub_tables[SUB]
    sdf.loc[sdf["InfluenceStatus"].astype(str) == "SpeedSlow", "EffectDurationTime"] = 9.0
    win.apply()
    assert _text(tm, "TM_A_Intro") == "造成{120%:Damage}傷害" and any("略過 A" in m for m in msgs)


def test_number_skipped_when_data_changed_after_preview():
    _fresh_snap()
    ed, msgs = _editor([skill("A", [comp("A", "Damage", EffectValue=1.3)])], {"TM_A_Intro": "造成{125%:Damage}傷害"})
    tm = _with_text_store(ed)
    _snap_put(ed, "A", {"Damage": (1.25, "Damage", "")})
    win = intro_ui.IntroSystemWindow(ed, BOTH_RULES(), [])
    assert [(p.diff.direction, p.checked) for p in win.current.number_picks] == [("to_text", True)]
    sdf = ed.manager.sub_tables[SUB]
    sdf.loc[sdf["SkillID"].astype(str) == "A", "EffectValue"] = 1.4
    win.apply()
    assert _text(tm, "TM_A_Intro") == "造成{125%:Damage}傷害" and any("略過 A" in m for m in msgs)


def _cell(ed, sid, col):
    return rows_of(ed.manager, sid)[0][1][col]


def test_write_numbers_all_or_nothing():
    ed, _ = _editor([skill("A", [comp("A", "Damage", EffectValue=1.2)])], {"TM_A_Intro": "造成傷害"})
    assert not intro_ui.write_numbers(ed.manager, "SkillData", "A", [(rows_of(ed.manager, "A")[0][0], "EffectValue"),
                                                                    (rows_of(ed.manager, "A")[0][0], "NoSuchCol")], 1.5)
    assert abs(float(_cell(ed, "A", "EffectValue")) - 1.2) < 1e-9


def test_write_numbers_keyed_item():
    ed, _ = _editor([skill("A", [comp("A", "Damage", ConditionOR="Random_30;Hp_50")])], {"TM_A_Intro": "造成傷害"})
    i = rows_of(ed.manager, "A")[0][0]
    assert not intro_ui.write_numbers(ed.manager, "SkillData", "A", [(i, "ConditionOR.Mp")], 40)   # 沒有這一項
    assert _cell(ed, "A", "ConditionOR") == "Random_30;Hp_50"
    assert intro_ui.write_numbers(ed.manager, "SkillData", "A", [(i, "ConditionOR.Random")], 40)
    assert _cell(ed, "A", "ConditionOR") == "Random_40;Hp_50"                                    # 分隔符照原本


def test_write_numbers_cost_list():
    cost = [{"SkillID": "A", "CostType": "Arrow", "CostID": "Arrow", "CostQty": "3"}]
    ed, _ = _editor([skill("A", [comp("A", "Damage")], ExtraCostList=cost)], {"TM_A_Intro": "造成傷害"})
    assert intro_ui.write_numbers(ed.manager, "SkillData", "A", [(-1, "ExtraCostList.Arrow")], 5)
    sub = ed.manager.sub_tables["SkillData.ExtraCostList"]
    assert float(sub.loc[sub["SkillID"].astype(str) == "A", "CostQty"].iloc[0]) == 5


def test_required_fields_learned_from_table_texts():
    """寫說明前，從整張表人寫的說明學「資料有填就一定要寫到」的欄位，交給寫說明用。"""
    _fresh_snap()
    ed, msgs = _editor([skill("B", [comp("B", "Damage", EffectValue=1.5)]),
                        skill("C", [comp("C", "Damage", EffectValue=1.2)])],
                       {"TM_C_Intro": "揮劍，造成{120%:Damage}傷害"}, select=None)
    _with_text_store(ed)
    win = intro_ui.IntroSystemWindow(ed, BOTH_RULES(), [], targets=list(ed.df.index))
    assert ("Damage", "EffectValue") in win._cache["required"], win._cache.get("required")


def test_partial_write_not_checked_by_default():
    """有寫不出來的列：寫出的說明不完整，預設不勾，要使用者看過才寫。"""
    _fresh_snap()
    ed, msgs = _editor([skill("B", [comp("B", "Damage", EffectValue=1.5), comp("B", "Nothing")])], {}, select="B")
    _with_text_store(ed)
    win = intro_ui.IntroSystemWindow(ed, BOTH_RULES(), [])
    sp = win.current
    assert sp.written.unwritten and sp.write_pick is not None and not sp.write_pick.checked, sp.written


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
