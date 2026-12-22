"""HLO 圖表擴充：視窗與各頁（offscreen Qt，實際建構 TableEditor）。

用法：  QT_QPA_PLATFORM=offscreen .venv/Scripts/python.exe tests/test_charts_ui.py
"""
import json
import os
import sys
import tempfile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
sys.path.insert(0, os.path.join(ROOT, "plugins"))

from PySide6.QtGui import QColor
from PySide6.QtWidgets import QApplication

app = QApplication.instance() or QApplication([])

import main as M
import plugin_host
from json_data_manager import JsonDataManager
from hlo_charts import charts_ui as U
from hlo_charts import charts_data as D

FILES = {
    "LvAndExp.json": [{"Lv": 1, "EXP": 50}, {"Lv": 2, "EXP": 125}, {"Lv": 3}],
    "Monster.json": [{"MonsterCodeID": "M1", "Name": "TM_M1", "Lv": 1, "EXP": 5, "MaxHP": 25, "ATK": 3},
                     {"MonsterCodeID": "M2", "Name": "TM_M2", "Lv": 2, "EXP": 8, "MaxHP": 32, "ATK": 5}],
    "MonsterText.json": [{"TextID": "TM_M1", "TextContent": "史萊姆"}],
    "DropItem.json": [{"MonsterCodeID": "M1", "AreaID": "V", "MinCoin": 8, "MaxCoin": 12, "DropItemList": [
                          {"DropItemID": "Herb", "Probability": 50, "DropCountMin": 1, "DropCountMax": 3},
                          {"DropItemID": "W1", "Probability": 5, "DropCountMin": 1, "DropCountMax": 1}]},
                      {"MonsterCodeID": "M2", "AreaID": "V", "MinCoin": 0, "MaxCoin": 0, "DropItemList": [
                          {"DropItemID": "Herb", "Probability": 10, "DropCountMin": 2, "DropCountMax": 2}]}],
    "Item.json": [{"CodeID": "Herb", "Name": "TM_Herb"}, {"CodeID": "Potion", "Name": "TM_Potion"}],
    "ItemText.json": [{"TextID": "TM_Herb", "TextContent": "藥草"}],
    "Weapon.json": [{"CodeID": "W1", "Name": "TM_W1", "MeleeATK": 6, "ForgeConfigList": [
        {"CodeID": "W1", "ForgeLv": 1, "SuccessProbability": 90, "SuperiorSuccessProbability": 100, "DestroyedProbability": 10, "MeleeATK": 1, "Redeem": 5},
        {"CodeID": "W1", "ForgeLv": 2, "SuccessProbability": 50, "SuperiorSuccessProbability": 80, "DestroyedProbability": 20, "MeleeATK": 3, "Redeem": 5}]}],
    "Armor.json": [{"CodeID": "A1", "Name": "TM_A1", "DEF": 4, "ForgeConfigList": [
        {"CodeID": "A1", "ForgeLv": 1, "SuccessProbability": 90, "SuperiorSuccessProbability": 100, "DestroyedProbability": 10, "DEF": 1, "MDEF": 2}]}],
    "CardDraw.json": [{"CardID": "S", "LV": 1, "Weight": 5}, {"CardID": "W", "LV": 2, "Weight": 3},
                      {"CardID": "K", "LV": 2, "Weight": 1.995}, {"CardID": "Z", "LV": 2, "Weight": 0.005}],
    "CardBonus.json": [{"CardID": "S", "JobRankDataList": [{"CardID": "S", "RankLv": 1, "NeedCount": 20},
                                                            {"CardID": "S", "RankLv": 2, "NeedCount": 50},
                                                            {"CardID": "S", "RankLv": 3, "NeedCount": 0}]}],
    "GameSetting.json": [{"GameSettingID": "DrawPity_LV2", "GameSettingValue": "10"}],
    "SkillData.json": [{"SkillID": "K1", "Name": "TM_K1", "Type": "Circle", "Distance": 6, "Width": 0, "Height": 0, "CircleDistance": 0},
                       {"SkillID": "K2", "Name": "TM_K2", "Type": "Arrow", "Distance": 12, "Width": 2, "Height": 8, "CircleDistance": 0},
                       {"SkillID": "K3", "Name": "TM_K3", "Type": "Cone", "Distance": 5, "Width": 0, "Height": 0, "CircleDistance": 0}],
    "SkillText.json": [{"TextID": "TM_K1", "TextContent": "旋風斬"}],
    "Quest.json": [{"QuestID": "Q1"}],
}


def make(table="Monster", files=None, drop=()):
    tmp = tempfile.mkdtemp(prefix="chui_")
    for name, data in (files or FILES).items():
        if name in drop:
            continue
        with open(os.path.join(tmp, name), "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False)
    mgr = JsonDataManager(config_path=os.path.join(tmp, "config.json"))
    mgr.load_json(os.path.join(tmp, table + ".json"))
    ed = M.TableEditor(table, mgr)
    ed.current_cls_val = M._ALL_GROUPS
    ed._load_cls_list(); ed._load_item_list()
    return ed, mgr


def _host():
    h = plugin_host.PluginHost([os.path.join(ROOT, "plugins")])
    h.load()
    return h


def test_plugin_loads_and_button_only_on_chart_tables():
    h = _host()
    info = next(p for p in h.plugins if p.id == "hlo_charts")
    assert info.status == "loaded", info.error
    ed, _ = make("Monster")
    assert "資料圖表" in [a[0] for a in h.actions_for(ed)]
    ed, _ = make("Quest")
    assert "資料圖表" not in [a[0] for a in h.actions_for(ed)]


def test_open_window_default_page_follows_table_and_reuses_window():
    ed, _ = make("Monster")
    w = U.open_charts(ed)
    assert list(w.pages) == ["growth", "drop", "forge", "card", "shape"] and w.current_page == "growth"
    assert U.open_charts(ed) is w
    w.show_page("card")
    assert w.current_page == "card" and w.nav["card"].isChecked() and not w.nav["growth"].isChecked()
    ed2, _ = make("SkillData")
    assert U.open_charts(ed2).current_page == "shape"
    ed3, _ = make("Weapon")
    assert U.open_charts(ed3).current_page == "forge"


def test_growth_page():
    ed, _ = make("Monster")
    p = U.open_charts(ed).pages["growth"]
    assert p.table.rowCount() == 3
    row = [p.table.item(0, c).text() for c in range(p.table.columnCount())]
    assert row[0] == "1" and row[1] == "50" and "史萊姆" in row[3] and "10" in row[3], row
    assert "滿級" in p.table.item(2, 1).text() and p.table.item(1, 2).text() == "50"
    exp = p.exp_chart.series[0]
    assert [(x, y) for x, y in exp.points] == [(1, 50), (2, 125)]
    names = [s.name for s in p.monster_chart.series]
    assert names == ["經驗", "血量", "攻擊"] and p.monster_chart.series[1].points == [(1, 25), (2, 32)]


def test_drop_page_three_modes():
    ed, _ = make("DropItem")
    p = U.open_charts(ed).pages["drop"]
    assert p.mode == "monster" and p.pick_list.count() == 2
    p.select("M1")
    assert [r.label for r in p.bars.rows] == ["藥草（Herb）", "W1"]            # 期望值高的在前
    assert "1" in p.bars.rows[0].text and "50%" in p.bars.rows[0].text
    assert "10" in p.summary.text()                                           # 平均金幣
    p.set_mode("item")
    assert p.pick_list.count() == 2
    p.select("Herb")
    assert [r.label for r in p.bars.rows] == ["史萊姆（M1）", "M2"]
    p.set_mode("never")
    txt = p.never_text()
    assert "Potion" in txt and "A1" in txt and "Herb" not in txt and "W1" not in txt.split("武器")[1].split("防具")[0]


def test_forge_page():
    ed, _ = make("Weapon")
    p = U.open_charts(ed).pages["forge"]
    assert p.pick_list.count() == 2
    p.select("W1")
    assert [s.name for s in p.rate_chart.series] == ["一般強化石成功率", "高純度強化石成功率", "失敗後損毀率"]
    assert p.rate_chart.series[0].points == [(1, 90.0), (2, 50.0)]
    assert [s.name for s in p.stat_chart.series] == ["MeleeATK"]
    assert p.stat_chart.series[0].points == [(0, 6), (1, 7), (2, 9)]            # 裝備本身 6 ＋ 強化值
    assert p.table.rowCount() == 2 and "10" in p.table.item(1, 4).text()        # 每按一次壞掉 10%
    p.select("A1")
    assert [s.name for s in p.stat_chart.series] == ["DEF", "MDEF"]


def test_card_page():
    ed, _ = make("CardDraw")
    p = U.open_charts(ed).pages["card"]
    assert [r.label.split("（")[0] for r in p.bars.rows] == ["S", "W", "K", "Z"]
    assert "權重 1.995" in p.bars.rows[2].text and "權重 0.005" in p.bars.rows[3].text   # 權重照原值寫，不四捨五入
    assert "50" in p.bars.rows[0].text and "權重 5" in p.bars.rows[0].text
    assert "1 階 50%" in p.summary.text() and "2 階 50%" in p.summary.text()
    assert "10" in p.pity.text() and "保底" in p.pity.text()
    p.select("S")
    assert "70" in p.rank.text() and "20" in p.rank.text()
    p.select("W")
    assert "沒有" in p.rank.text()                                              # CardBonus 沒有這張卡


def test_shape_page_follows_editor_and_reads_unsaved_edits():
    ed, mgr = make("SkillData")
    ed._load_editor(1)                                                         # K2
    w = U.open_charts(ed)
    p = w.pages["shape"]
    assert p.current == "K2" and p.view.shape.kind == "box" and (p.view.shape.length, p.view.shape.width) == (8.0, 2.0)
    ed._load_editor(0)
    w.sync_from_editor()
    assert p.current == "K1" and p.view.shape.kind == "circle_self" and p.view.shape.radius == 6.0
    mgr.update_cell("SkillData", 0, "Distance", "9")                           # 還沒存檔
    w.sync_from_editor()
    assert p.view.shape.radius == 9.0
    p.follow.setChecked(False)
    ed._load_editor(2)
    w.sync_from_editor()
    assert p.current == "K1"                                                   # 不跟了
    p.select("K3")
    assert p.view.shape.kind == "cone" and "角度是 0" in p.warn.text()
    assert "旋風斬" in p.pick_list.item(0).text()


def test_missing_files_show_which_file_instead_of_crashing():
    ed, _ = make("Monster", drop=("LvAndExp.json", "DropItem.json", "Armor.json", "Weapon.json", "CardDraw.json",
                                  "SkillData.json"))
    w = U.open_charts(ed)
    assert "LvAndExp.json" in w.pages["growth"].notice.text() and not w.pages["growth"].notice.isHidden()
    assert "DropItem.json" in w.pages["drop"].notice.text()
    assert "Armor.json" in w.pages["forge"].notice.text() and "Weapon.json" in w.pages["forge"].notice.text()
    assert "CardDraw.json" in w.pages["card"].notice.text()
    assert "SkillData.json" in w.pages["shape"].notice.text()


def test_reload_rereads_disk():
    ed, mgr = make("Monster")
    w = U.open_charts(ed)
    assert w.pages["growth"].table.rowCount() == 3
    with open(os.path.join(os.path.dirname(mgr.json_path), "LvAndExp.json"), "w", encoding="utf-8") as f:
        json.dump([{"Lv": 1, "EXP": 50}], f)
    w.reload()
    assert w.pages["growth"].table.rowCount() == 1


def _has_color(img, hexcolor, tol=40):
    want = QColor(hexcolor)
    for y in range(img.height()):
        for x in range(img.width()):
            c = img.pixelColor(x, y)
            if abs(c.red() - want.red()) + abs(c.green() - want.green()) + abs(c.blue() - want.blue()) < tol:
                return True
    return False


def test_line_chart_draws_series_in_its_color():
    ch = U.LineChart()
    ch.resize(480, 240)
    ch.set_series([U.Series("測試", "#34D399", [(1, 10), (2, 40), (3, 20)])])
    assert _has_color(ch.grab().toImage(), "#34D399")
    ch.set_series([])                                                           # 沒資料不會出錯
    ch.grab()
    ch.set_series([U.Series("對數", "#34D399", [(1, 50), (2, 43438100)])], log=True)
    assert _has_color(ch.grab().toImage(), "#34D399")


def test_bar_list_draws_and_reports_click():
    b = U.BarList()
    b.resize(400, 120)
    b.set_rows([U.Bar("甲", 5, "5", "#FBBF24", "a"), U.Bar("乙", 0, "0", "#FBBF24", "b")])
    assert _has_color(b.grab().toImage(), "#FBBF24")
    got = []
    b.picked.connect(got.append)
    b.pick_at(1)
    assert got == ["b"] and b.selected == "b"


def test_shape_view_draws_each_kind():
    from hlo_charts.charts_calc import Shape
    v = U.ShapeView()
    v.resize(360, 360)
    for sh in (Shape("circle_self", radius=6), Shape("circle_target", radius=3, cast_range=10),
               Shape("box", length=8, width=2), Shape("cone", radius=5, angle=90), Shape("single", cast_range=9),
               Shape("none"), Shape("box", length=0, width=0)):
        v.set_shape(sh)
        img = v.grab().toImage()
        assert _has_color(img, U.ACCENT) == (sh.kind not in ("none",) and not (sh.kind == "box" and sh.length == 0)), sh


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
