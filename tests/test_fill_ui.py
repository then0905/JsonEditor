"""對照補齊（TableEditor.fill_preview / apply_fill / FillRuleDialog），offscreen Qt。

用法：  QT_QPA_PLATFORM=offscreen .venv/Scripts/python.exe tests/test_fill_ui.py
"""
import json
import os
import shutil
import sys
import tempfile
import time

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from PySide6.QtWidgets import QApplication

app = QApplication.instance() or QApplication([])

import main as M
from json_data_manager import JsonDataManager
from text_store import TextStore, norm_path

ITEMS = [
    {"CodeID": "Potion_1", "Name": "TM_Potion_1_Name", "Intro": "TM_Potion_1_Intro",
     "FileName": "Potion_1", "Price": 5, "Eff": []},
    {"CodeID": "Book_S1", "Name": "TM_Book_S1_Name", "Intro": "TM_Book_S1_Intro",
     "FileName": "Book_S1", "Price": 15,
     "Eff": [{"CodeID": "Book_S1", "Memo": "learn S1"}]},
    {"CodeID": "Potion_2", "Name": "TM_Potion_2_Name", "Intro": "TM_Potion_2_Intro",
     "FileName": "Potion_2", "Price": 6, "Eff": []},
]
ITEM_TEXT = [
    {"TextID": "TM_Book_S1_Name", "TextContent": "劍一之書"},
    {"TextID": "TM_Book_S1_Intro", "TextContent": "學會劍一"},
    {"TextID": "TM_Potion_1_Name", "TextContent": "藥一"},
]
SKILLS = [
    {"SkillID": "S1", "Job": "Sword", "Name": "TM_S1_Name"},
    {"SkillID": "S2", "Job": "Sword", "Name": "TM_S2_Name"},
    {"SkillID": "S3", "Job": "Mage", "Name": "TM_S3_Name"},
]
SKILL_TEXT = [
    {"TextID": "TM_S1_Name", "TextContent": "劍一"},
    {"TextID": "TM_S2_Name", "TextContent": "劍二"},
]
RULE = {"name": "書", "base_pk": "Book_S1", "source_path": "Skill.json",
        "source_table": "Skill", "id_pattern": "Book_{SkillID}",
        "text_patterns": {"Name": "{Name}之書"}, "field_patterns": {"FileName": "Book"}}


def _dump(path, data):
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False)


def _tref(path):
    return {"type": "text_ref", "text_ref": {"json_path": path, "key_col": "TextID",
                                             "val_col": "TextContent"}}


class Env:
    def __init__(self, items=ITEMS, skills=SKILLS):
        self.tmp = tempfile.mkdtemp(prefix="fill_")
        self.item = os.path.join(self.tmp, "Item.json")
        self.itext = os.path.join(self.tmp, "ItemText.json")
        self.skill = os.path.join(self.tmp, "Skill.json")
        self.stext = os.path.join(self.tmp, "SkillText.json")
        _dump(self.item, items); _dump(self.itext, ITEM_TEXT)
        _dump(self.skill, skills); _dump(self.stext, SKILL_TEXT)
        cfgp = os.path.join(self.tmp, "config.json")
        self.mgr = JsonDataManager(config_path=cfgp)
        self.mgr.load_json(self.item)
        cols = self.mgr.config.setdefault("Item", {}).setdefault("columns", {})
        cols["Name"] = _tref("ItemText.json"); cols["Intro"] = _tref("ItemText.json")
        cols["Price"] = {"type": "int"}
        self.mgr.config["Item"]["primary_key"] = "CodeID"
        self.mgr.save_config()
        self.open = {norm_path(self.item): self.mgr}
        self.store = TextStore(lambda p: self.open.get(norm_path(p)), self._open_bg)
        self.mgr.hooks["text_store"] = self.store

    def _open_bg(self, p):
        m = JsonDataManager(shared=self.mgr.shared_state())
        m.config_path = self.mgr.config_path
        m.load_json(p)
        if os.path.basename(p) == "Skill.json":
            m.config.setdefault("Skill", {}).setdefault("columns", {})["Name"] = _tref("SkillText.json")
        self.open[norm_path(p)] = m
        return m

    def editor(self):
        return M.TableEditor("Item", self.mgr)

    def texts(self, path):
        m = self.open.get(norm_path(path))
        df = next(iter(m.tables.values()))
        return list(zip(df["TextID"], df["TextContent"]))


def _ids(mgr):
    return list(mgr.tables["Item"]["CodeID"])


def _row(mgr, pk):
    df = mgr.tables["Item"]
    return df[df["CodeID"].astype(str) == pk].iloc[0]


def test_fill_creates_missing_in_source_order_after_base():
    env = Env(); ed = env.editor()
    plan, _ = ed.fill_preview(RULE)
    assert [i.new_id for i in plan.missing] == ["Book_S2", "Book_S3"]
    assert plan.existing == ["Book_S1"]
    made, texts = ed.apply_fill(RULE, ["Book_S2", "Book_S3"])
    assert made == 2
    assert _ids(env.mgr) == ["Potion_1", "Book_S1", "Book_S2", "Book_S3", "Potion_2"]
    assert env.mgr.dirty


def test_fill_replaces_base_src_in_strings():
    env = Env(); ed = env.editor()
    ed.apply_fill(RULE, ["Book_S2"])
    sdf = env.mgr.sub_tables["Item.Eff"]
    r = sdf[sdf["CodeID"].astype(str) == "Book_S2"]
    assert len(r) == 1 and r.iloc[0]["Memo"] == "learn S2"
    assert _row(env.mgr, "Book_S2")["Name"] == "TM_Book_S2_Name"
    assert len(sdf[sdf["CodeID"].astype(str) == "Book_S1"]) == 1


def test_fill_field_pattern_overrides():
    env = Env(); ed = env.editor()
    ed.apply_fill(RULE, ["Book_S2"])
    assert _row(env.mgr, "Book_S2")["FileName"] == "Book"


def test_fill_text_from_source_and_fallback():
    env = Env(); ed = env.editor()
    plan, details = ed.fill_preview(RULE)
    assert details["Book_S2"]["texts"]["Name"] == ("劍二之書", False)
    assert details["Book_S3"]["texts"]["Name"] == ("TM_S3_Name之書", True)
    assert details["Book_S2"]["fields"] == {"FileName": "Book"}
    _, n_txt = ed.apply_fill(RULE, ["Book_S2", "Book_S3"])
    t = env.texts(env.itext)
    keys = [k for k, _ in t]
    assert keys[:6] == ["TM_Book_S1_Name", "TM_Book_S2_Name", "TM_Book_S3_Name",
                        "TM_Book_S1_Intro", "TM_Book_S2_Intro", "TM_Book_S3_Intro"], keys
    d = dict(t)
    assert d["TM_Book_S2_Name"] == "劍二之書" and d["TM_Book_S3_Name"] == "TM_S3_Name之書"
    assert d["TM_Book_S2_Intro"] == "學會劍一"            # 沒文字規則 → 照抄底稿
    assert n_txt == 4
    assert env.store.linked_dirty(env.item)


def test_fill_skips_existing_and_existing_text_keys():
    env = Env(); ed = env.editor()
    env.store.set_text(env.itext, "TextID", "TM_Book_S2_Name", "TextContent", "手寫的")
    ed.apply_fill(RULE, ["Book_S2"])
    ed.apply_fill(RULE, ["Book_S2"])                          # 再補一次：已存在不重建
    assert _ids(env.mgr).count("Book_S2") == 1
    assert dict(env.texts(env.itext))["TM_Book_S2_Name"] == "手寫的"


def test_fill_rule_saved_to_config():
    env = Env(); ed = env.editor()
    ed.save_fill_rule(dict(RULE))
    ed.save_fill_rule(dict(RULE, id_pattern="Book_{SkillID}"))   # 同名 → 取代
    with open(env.mgr.config_path, encoding="utf-8") as f:
        raw = json.load(f)
    def _find(d):
        if isinstance(d, dict):
            if "fill_rules" in d:
                return d["fill_rules"]
            for v in d.values():
                r = _find(v)
                if r is not None:
                    return r
        return None
    rules = _find(raw)
    assert len(rules) == 1 and rules[0]["name"] == "書"


def test_fill_same_file_source():
    env = Env(); ed = env.editor()
    rule = {"name": "自己", "base_pk": "Potion_1", "source_path": "Item.json",
            "source_table": "Item", "id_pattern": "Copy_{CodeID}",
            "text_patterns": {}, "field_patterns": {}}
    plan, _ = ed.fill_preview(rule)
    assert [i.new_id for i in plan.missing] == ["Copy_Potion_1", "Copy_Book_S1", "Copy_Potion_2"]
    ed.apply_fill(rule, ["Copy_Potion_2"])
    assert "Copy_Potion_2" in _ids(env.mgr)


def test_fill_base_not_matching_pattern():
    env = Env(); ed = env.editor()
    rule = dict(RULE, base_pk="Potion_1")
    plan, _ = ed.fill_preview(rule)
    assert plan.base_src is None and len(plan.missing) == 2 and plan.existing == ["Book_S1"]
    ed.apply_fill(rule, ["Book_S3"])
    assert _row(env.mgr, "Book_S3")["Name"] == "TM_Book_S3_Name"


def test_fill_errors_block():
    env = Env(); ed = env.editor()
    plan, _ = ed.fill_preview(dict(RULE, id_pattern="Book_{Nope}"))
    assert plan.errors and plan.missing == []
    plan, _ = ed.fill_preview(dict(RULE, base_pk="Ghost"))
    assert any("Ghost" in e for e in plan.errors)
    assert ed.apply_fill(dict(RULE, base_pk="Ghost"), ["Book_S2"]) == (0, 0)


def test_fill_dialog_preview_and_create():
    env = Env(); ed = env.editor()
    dlg = M.FillRuleDialog(ed, ed, dict(RULE))
    dlg._recompute()
    assert dlg._table.rowCount() == 2
    assert "2" in dlg._create_btn.text()
    dlg._create()
    assert "Book_S3" in _ids(env.mgr)
    assert ed._fill_rules()[0]["id_pattern"] == "Book_{SkillID}"


def test_fill_581_perf():
    src = r"D:\HLO\HolyLand\engine\HLO\Assets\AddressablesAssets\Json"
    need = ["Item.json", "ItemText.json", "SkillData.json", "SkillText.json"]
    if not all(os.path.exists(os.path.join(src, f)) for f in need):
        print("  SKIP  test_fill_581_perf（找不到 3D 專案資料）"); return
    tmp = tempfile.mkdtemp(prefix="fillperf_")
    for f in need:
        shutil.copy(os.path.join(src, f), tmp)
    ip = os.path.join(tmp, "Item.json")
    with open(ip, encoding="utf-8-sig") as f:          # 資料可能已建過技能書：只留底稿，量 500+ 筆的建立
        rows = json.load(f)
        base_id = next(r["CodeID"] for r in rows if r.get("CodeID") in ("SkillBook_Sword_1", "SkillBook_Sword_01"))
        items = [r for r in rows if not str(r.get("CodeID", "")).startswith("SkillBook_")
                 or r.get("CodeID") == base_id]
    _dump(ip, items)
    mgr = JsonDataManager(config_path=os.path.join(tmp, "config.json"))
    mgr.load_json(ip)
    cols = mgr.config.setdefault("Item", {}).setdefault("columns", {})
    cols["Name"] = _tref("ItemText.json"); cols["Intro"] = _tref("ItemText.json")
    opened = {norm_path(mgr.json_path): mgr}

    def open_bg(p):
        m = JsonDataManager(shared=mgr.shared_state()); m.config_path = mgr.config_path
        m.load_json(p)
        if os.path.basename(p) == "SkillData.json":
            m.config.setdefault("SkillData", {}).setdefault("columns", {})["Name"] = _tref("SkillText.json")
        opened[norm_path(p)] = m
        return m
    store = TextStore(lambda p: opened.get(norm_path(p)), open_bg)
    mgr.hooks["text_store"] = store
    ed = M.TableEditor("Item", mgr)
    rule = {"name": "技能書", "base_pk": base_id, "source_path": "SkillData.json",
            "source_table": "SkillData", "id_pattern": "SkillBook_{SkillID}",
            "text_patterns": {"Name": "{Name}技能書"}, "field_patterns": {"FileName": "SkillBook"}}
    plan, _ = ed.fill_preview(rule)
    t0 = time.perf_counter()
    made, n_txt = ed.apply_fill(rule, [i.new_id for i in plan.missing])
    dt = time.perf_counter() - t0
    print(f"  perf: {made} 筆、文字 {n_txt} 筆、{dt:.2f} 秒")
    assert made == len(plan.missing) >= 500
    assert dt < 3.0, dt


def test_fill_src_id_prefix_not_double_replaced():
    env = Env(skills=SKILLS + [{"SkillID": "S1_EX", "Job": "Sword", "Name": "TM_S1_EX_Name"}])
    ed = env.editor()
    ed.apply_fill(RULE, ["Book_S1_EX"])
    r = _row(env.mgr, "Book_S1_EX")
    assert r["Name"] == "TM_Book_S1_EX_Name", r["Name"]
    sdf = env.mgr.sub_tables["Item.Eff"]
    assert sdf[sdf["CodeID"].astype(str) == "Book_S1_EX"].iloc[0]["Memo"] == "learn S1_EX"


def test_fill_rule_rename_and_delete():
    env = Env(); ed = env.editor()
    ed.save_fill_rule(dict(RULE))
    ed.save_fill_rule(dict(RULE, name="技能書"), orig_name="書")       # 改名不多一條
    assert [r["name"] for r in ed._fill_rules()] == ["技能書"]
    ed.delete_fill_rule("技能書")
    assert ed._fill_rules() == []


def test_fill_empty_copied_text_is_flagged():
    env = Env(); ed = env.editor()
    _, details = ed.fill_preview(dict(RULE, base_pk="Potion_1"))
    assert details["Book_S2"]["texts"]["Intro"] == ("", True)        # 底稿沒文字 → 標黃


def test_fill_dialog_new_rule_does_not_open_files():
    env = Env(); ed = env.editor()
    before = set(env.open)
    dlg = M.FillRuleDialog(ed, ed, None)
    assert dlg._src_file.currentText() == ""
    assert set(env.open) == before
    dlg2 = M.FillRuleDialog(ed, ed, dict(RULE, source_path="../Other/Skill.json"))
    assert dlg2._src_file.currentText() == "../Other/Skill.json"     # 別資料夾的來源不被換掉


def _kinds(env, job):
    from fill_form import column_kinds
    return column_kinds(list(env.mgr.tables["Item"].columns), "CodeID", job.base, {"Name", "Intro"})


def test_job_example_results():
    env = Env(); ed = env.editor()
    job = ed._fill_job(dict(RULE))
    item = job.example_item()
    assert item.new_id == "Book_S2"
    res = job.column_results(item, _kinds(env, job))
    assert res["CodeID"] == ("Book_S2", "")
    assert res["Name"] == ("劍二之書", "")
    assert res["Intro"] == ("學會劍一", "")                 # 沒填 → 照抄底稿文字
    assert res["FileName"] == ("Book", "")
    assert res["Price"] == ("15", "")
    assert job.base_text("Name") == "劍一之書"
    assert job.src_sample("Name", item.src_row) == "劍二"       # 來源文字欄 → 解析後文字
    assert job.src_sample("SkillID", item.src_row) == "S2"
    assert job.example_item("Book_S3").new_id == "Book_S3"
    r3 = job.column_results(job.example_item("Book_S3"), _kinds(env, job))
    assert r3["Name"][1] == "fallback"                      # S3 沒有技能文字


def test_job_auto_flag_and_no_missing_example():
    env = Env(); ed = env.editor()
    rule = dict(RULE, field_patterns={})
    job = ed._fill_job(rule)
    res = job.column_results(job.example_item(), _kinds(env, job))
    assert res["FileName"] == ("Book_S2", "auto"), res["FileName"]
    ed.apply_fill(rule, ["Book_S2", "Book_S3"])
    job2 = ed._fill_job(rule)
    assert job2.plan.missing == []
    assert job2.example_item().new_id == "Book_S2"          # 全建過仍有範例（跳過底稿本身）


def test_job_base_loaded_even_with_errors():
    env = Env(); ed = env.editor()
    job = ed._fill_job(dict(RULE, id_pattern="Book_{Nope}"))
    assert job.plan.errors
    assert job.base["CodeID"] == "Book_S1"
    assert job.example_item() is None


def _built_env():
    """先用 RULE 建好 Book_S2、Book_S3，再回傳 (env, ed)。"""
    env = Env(); ed = env.editor()
    ed.apply_fill(dict(RULE), ["Book_S2", "Book_S3"])
    return env, ed


def _text_of(env, key):
    return dict(env.texts(env.itext)).get(key)


def test_update_changes_only_filled_cells():
    env, ed = _built_env()
    # 手改其中一筆的 Price（空白格）→ 更新不能蓋掉
    df = env.mgr.tables["Item"]
    i3 = df.index[df["CodeID"] == "Book_S3"][0]
    env.mgr.update_cell("Item", i3, "Price", "99")
    rule = dict(RULE, text_patterns={"Name": "新{Name}"}, field_patterns={"FileName": "Book2"})
    job = ed._fill_job(rule)
    assert [i.new_id for i in job.existing_items()] == ["Book_S2", "Book_S3"]
    changes, skipped = job.update_changes()
    got = {(c.row_id, c.col): (c.kind, c.old, c.new, c.fallback) for c in changes}
    assert got == {
        ("Book_S2", "FileName"): ("value", "Book", "Book2", False),
        ("Book_S3", "FileName"): ("value", "Book", "Book2", False),
        ("Book_S2", "Name"): ("text", "劍二之書", "新劍二", False),
        ("Book_S3", "Name"): ("text", "TM_S3_Name之書", "新TM_S3_Name", True),   # 來源沒文字 → 標黃
    }, got
    assert skipped == 0
    made = job.apply_updates(changes)
    assert made == (2, 2), made
    df = env.mgr.tables["Item"]
    assert set(df[df["CodeID"].isin(["Book_S2", "Book_S3"])]["FileName"]) == {"Book2"}
    assert str(df.at[i3, "Price"]) == "99"                           # 手改的值沒被蓋
    assert _text_of(env, "TM_Book_S2_Name") == "新劍二"
    assert ed._fill_job(rule).update_changes()[0] == []                # 再算一次：沒有差異


def test_update_skips_shared_text_key():
    env, ed = _built_env()
    df = env.mgr.tables["Item"]
    i3 = df.index[df["CodeID"] == "Book_S3"][0]
    env.mgr.update_cell("Item", i3, "Name", "TM_Book_S2_Name")       # 兩筆共用同一個 key
    changes, skipped = ed._fill_job(dict(RULE, text_patterns={"Name": "X{Name}"})).update_changes()
    assert not [c for c in changes if c.col == "Name"]
    assert skipped == 2


def test_dialog_update_mode():
    env, ed = _built_env()
    rule = dict(RULE, field_patterns={"FileName": "Book2"})
    dlg = M.FillRuleDialog(ed, ed, rule); dlg._recompute()
    assert "2" in dlg._mode_update.text()                           # 「更新已存在的（2 處會變）」
    dlg._mode_update.click()
    assert dlg._table.rowCount() == 2
    assert dlg._create_btn.text() == "更新 2 處"
    dlg._table.item(1, 0).setCheckState(M.Qt.Unchecked)             # 取消一處
    assert dlg._create_btn.text() == "更新 1 處"
    dlg._create()
    df = env.mgr.tables["Item"]
    assert sorted(df[df["CodeID"].isin(["Book_S2", "Book_S3"])]["FileName"]) == ["Book", "Book2"]
    assert ed._fill_rules()[0]["field_patterns"] == {"FileName": "Book2"}


def _env_shared():
    """多一欄共用文字 Type（所有道具都用 TM_Common），和一筆 Name 用共用 key 的 Gem。"""
    items = [dict(r, Type="TM_Common") for r in ITEMS]
    items.append({"CodeID": "Gem", "Name": "TM_Common", "Intro": "", "FileName": "Gem",
                  "Price": 1, "Type": "TM_Common", "Eff": []})
    env = Env(items=items)
    env.mgr.config["Item"]["columns"]["Type"] = _tref("ItemText.json")
    return env


def _dlg(env, rule):
    ed = env.editor()
    dlg = M.FillRuleDialog(ed, ed, rule)
    dlg._recompute()
    return ed, dlg


def test_dialog_cells_from_old_rule():
    env = _env_shared()
    ed, dlg = _dlg(env, dict(RULE, text_patterns={"Name": "{Name}之書", "Type": "TM_X"}))
    assert dlg._id_pat is dlg._cells["CodeID"]
    assert dlg._cells["CodeID"].text() == "Book_{SkillID}"
    assert dlg._cells["Name"].text() == "{Name}之書"
    assert dlg._cells["FileName"].text() == "Book"
    assert "Type" not in dlg._cells                              # 共用文字不給填
    assert dlg._cells["Price"].placeholderText() == "底稿：15"
    assert dlg._cells["Name"].placeholderText() == "底稿：劍一之書"
    assert dlg._cells["Intro"].text() == "" and dlg._cells["Intro"].placeholderText() == "底稿：學會劍一"
    assert "劍二之書" in dlg._results["Name"].text()
    assert "Book_S2" in dlg._results["CodeID"].text()
    r = dlg.rule()
    assert r["text_patterns"] == {"Name": "{Name}之書"}             # 舊規則的共用欄被移除
    assert r["field_patterns"] == {"FileName": "Book"}


def test_dialog_auto_flag_and_cell_error():
    env = _env_shared()
    ed, dlg = _dlg(env, dict(RULE))
    dlg._cells["FileName"].setText(""); dlg._recompute()
    t = dlg._results["FileName"].text()
    assert "Book_S2" in t and "⚠" in t, t
    dlg._cells["Intro"].setText("{Nope}"); dlg._recompute()
    assert "來源沒有 Nope" in dlg._results["Intro"].text()
    assert "劍二之書" in dlg._results["Name"].text()                # 其他格照常
    assert not dlg._create_btn.isEnabled()
    assert dlg._table.rowCount() == 2
    assert "紅字" in dlg._create_btn.text()                    # 停用時說明原因                          # 打錯一格，預覽清單不會整個消失


def test_dialog_insert_buttons_and_example_switch():
    env = _env_shared()
    ed, dlg = _dlg(env, dict(RULE))
    b = dlg._insert_btns["SkillID"]
    assert "例" in b.text() and "S2" in b.text(), b.text()
    assert "劍二" in dlg._insert_btns["Name"].text()              # 文字欄顯示解析後文字
    e = dlg._cells["FileName"]
    e.setText("B_"); e.setCursorPosition(2); dlg._last_edit = e
    b.click()
    assert e.text() == "B_{SkillID}"
    dlg._recompute()
    dlg._table.selectRow(1)
    assert "Book_S3" in dlg._results["CodeID"].text()


def test_dialog_base_change_keeps_cells():
    env = _env_shared()
    ed, dlg = _dlg(env, dict(RULE))
    dlg._cells["Name"].setText("X{Name}")
    dlg._base.setCurrentText("Gem"); dlg._recompute()
    assert "Name" not in dlg._cells                             # Gem 的 Name 是共用 key
    assert dlg._cells["Price"].placeholderText() == "底稿：1"
    dlg._base.setCurrentText("Potion_2"); dlg._recompute()
    assert dlg._cells["Name"].placeholderText() == "底稿：（無文字）"    # 文字欄沒文字不說「空白」
    dlg._base.setCurrentText("Book_S1"); dlg._recompute()
    assert dlg._cells["Name"].text() == "X{Name}"                 # 換回來內容還在


def test_dialog_new_rule_defaults_base_to_selected():
    env = _env_shared(); ed = env.editor()
    df = env.mgr.tables["Item"]
    ed.current_master_idx = df.index[df["CodeID"] == "Potion_2"][0]
    dlg = M.FillRuleDialog(ed, ed, None)
    assert dlg._base.currentText() == "Potion_2"


def test_dialog_keeps_field_pattern_on_text_col():
    env = _env_shared()
    ed, dlg = _dlg(env, dict(RULE, field_patterns={"FileName": "Book", "Name": "TM_Fixed"}))
    assert dlg.rule()["field_patterns"] == {"FileName": "Book", "Name": "TM_Fixed"}   # 表單表達不了的舊設定不丟


def test_dialog_save_applies_pending_base_change():
    env = _env_shared()
    ed, dlg = _dlg(env, dict(RULE))
    dlg._cells["Name"].setText("X{Name}")
    dlg._base.setCurrentText("Gem")                              # 還在 300ms 等待中就按儲存
    dlg._save_only()
    assert "Name" not in ed._fill_rules()[0]["text_patterns"]


def test_dialog_text_col_keyed_by_source_id():
    items = [dict(r) for r in ITEMS]
    items[1]["Name"] = "TM_S1_Name"                              # 底稿 Book_S1 的 Name key 用來源 ID
    env = Env(items=items)
    ed, dlg = _dlg(env, dict(RULE))
    assert "Name" in dlg._cells
    last = dlg._cells["CodeID"]; dlg._last_edit = last
    dlg._cells["CodeID"].setText("Bk_{SkillID}"); dlg._recompute()   # 種類改變 → 表單重建
    assert dlg._last_edit is dlg._cells["CodeID"]                    # 游標所在格跟著新格子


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
