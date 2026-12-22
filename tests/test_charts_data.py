"""HLO 圖表擴充：讀同資料夾的資料表（無 Qt）＋真實 3D 資料對照（只讀）。

用法：  .venv/Scripts/python.exe tests/test_charts_data.py
"""
import json
import os
import sys
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
sys.path.insert(0, os.path.join(ROOT, "plugins"))

from hlo_charts import charts_calc as C  # noqa: E402
from hlo_charts import charts_data as D  # noqa: E402

REAL = r"D:\HLO\HolyLand\engine\HLO\Assets\AddressablesAssets\Json"


def _folder(files: dict) -> str:
    tmp = tempfile.mkdtemp(prefix="chd_")
    for name, data in files.items():
        with open(os.path.join(tmp, name), "w", encoding="utf-8") as f:
            f.write(data if isinstance(data, str) else json.dumps(data, ensure_ascii=False))
    return tmp


def test_load_reads_tables_and_reports_missing():
    d = D.load(_folder({"LvAndExp.json": [{"Lv": 1, "EXP": 50}], "Monster.json": [{"MonsterCodeID": "A"}]}))
    assert d.table("LvAndExp") == [{"Lv": 1, "EXP": 50}] and len(d.table("Monster")) == 1
    assert d.table("DropItem") == [] and "DropItem" in d.missing and "LvAndExp" not in d.missing
    assert d.missing_of("LvAndExp", "DropItem", "Armor") == ["DropItem", "Armor"]


def test_load_broken_file_is_reported_not_raised():
    d = D.load(_folder({"Monster.json": "{不是 JSON", "Armor.json": {"不是": "陣列"}, "Weapon.json": "\ufeff[]"}))
    assert d.table("Monster") == [] and d.table("Armor") == [] and d.table("Weapon") == []
    assert "Monster" in d.broken and "Armor" in d.broken and "Weapon" not in d.broken


def test_names_resolve_through_text_files_with_fallback():
    d = D.load(_folder({
        "Monster.json": [{"MonsterCodeID": "M1", "Name": "TM_M1_Name"}, {"MonsterCodeID": "M2", "Name": "TM_M2_Name"}],
        "MonsterText.json": [{"TextID": "TM_M1_Name", "TextContent": "史萊姆"}],
        "Item.json": [{"CodeID": "I1", "Name": "TM_I1_Name"}], "ItemText.json": [{"TextID": "TM_I1_Name", "TextContent": "藥草"}],
        "Weapon.json": [{"CodeID": "W1", "Name": "TM_W1_Name"}], "WeaponText.json": [{"TextID": "TM_W1_Name", "TextContent": "鐵劍"}],
        "CardDraw.json": [{"CardID": "Sword", "LV": 1, "Weight": 1}], "JobText.json": [{"TextID": "TM_Sword", "TextContent": "劍士"}],
    }))
    assert d.name("M1") == "史萊姆" and d.name("M2") == "M2" and d.name("沒這個") == "沒這個"
    assert d.name("I1") == "藥草" and d.name("W1") == "鐵劍" and d.name("Sword") == "劍士"
    assert d.label("M1") == "史萊姆（M1）" and d.label("M2") == "M2"


def test_names_with_line_breaks_become_one_line():
    d = D.load(_folder({"Monster.json": [{"MonsterCodeID": "M1", "Name": "TM_M1"}],
                        "MonsterText.json": [{"TextID": "TM_M1", "TextContent": "哥布林大隊長\n崔西斯"}]}))
    assert d.name("M1") == "哥布林大隊長 崔西斯"


def test_catalog_and_known_ids():
    d = D.load(_folder({"Item.json": [{"CodeID": "I1"}], "Weapon.json": [{"CodeID": "W1"}], "Armor.json": [{"CodeID": "A1"}]}))
    assert d.catalog() == {"道具": ["I1"], "武器": ["W1"], "防具": ["A1"]}
    assert d.known_ids() == {"I1", "W1", "A1"}


def test_setting_value():
    d = D.load(_folder({"GameSetting.json": [{"GameSettingID": "DrawPity_LV2", "GameSettingValue": "10"}]}))
    assert d.setting("DrawPity_LV2") == 10.0 and d.setting("沒有") is None


def test_handles_table_decides_where_button_shows():
    assert D.handles("Monster") and D.handles("SkillData") and D.handles("Armor")
    assert not D.handles("SkillText") and not D.handles("Quest")
    assert D.page_for("Weapon") == "forge" and D.page_for("LvAndExp") == "growth" and D.page_for("DropItem") == "drop"
    assert D.page_for("CardBonus") == "card" and D.page_for("SkillData") == "shape" and D.page_for("Item") == "drop"


# ── 真實資料（只讀）：手算對照 ──
def _real():
    if not os.path.isdir(REAL):
        print("  （找不到 3D 專案資料夾，略過真實資料測試）")
        return None
    return D.load(REAL)


def test_real_growth():
    d = _real()
    if d is None:
        return
    g = {r.lv: r for r in C.growth(d.table("LvAndExp"), d.table("Monster"))}
    assert len(g) == 50 and g[1].need == 50 and g[2].need == 125 and g[50].need is None
    k1 = {k.monster: k.kills for k in g[1].kills}
    assert k1["Monster_Origin_0"] == 10                      # 50 ÷ 5
    k2 = {k.monster: k.kills for k in g[2].kills}
    assert k2["Monster_Origin_1"] == 16                      # 125 ÷ 8 = 15.6 → 16
    assert g[50].total == sum(r.need for r in g.values() if r.need)


def test_real_drops():
    d = _real()
    if d is None:
        return
    t = {m.monster: m for m in C.drop_table(d.table("DropItem"))}
    assert len(t) == 26 and sum(len(m.rows) for m in t.values()) == 801
    m = t["Monster_Origin_3"]
    assert m.coin == 10.0                                    # 8～12
    assert {r.item: r.expected for r in m.rows}["Heavy_Head_02"] == 0.05   # 5% × 1 個
    src = C.drop_sources(d.table("DropItem"))
    assert "Monster_Origin_3" in [s.monster for s in src["Heavy_Head_02"]]
    nd = C.never_dropped(d.table("DropItem"), d.catalog())
    assert set(nd) == {"道具", "武器", "防具"}
    print("  沒有怪會掉：", {k: len(v) for k, v in nd.items()},
          "；掉落表對不到的 ID：", len(C.unknown_drops(d.table("DropItem"), d.known_ids())))


def test_real_forge():
    d = _real()
    if d is None:
        return
    eq = next(a for a in d.table("Armor") if a["CodeID"] == "Heavy_Head_01")
    f = C.forge_curve(eq)
    assert [r.lv for r in f.rows] == list(range(1, 11))
    assert (f.rows[0].success, f.rows[0].superior, f.rows[0].destroy, f.rows[0].destroy_per_try) == (90.0, 100.0, 10.0, 1.0)
    assert f.rows[0].bonus["DEF"] == 1 and f.rows[1].bonus["DEF"] == 2 and "DEF" in f.stats
    assert all(len(C.forge_curve(e).rows) > 0 for e in d.table("Armor") + d.table("Weapon"))


def test_real_cards():
    d = _real()
    if d is None:
        return
    odds = C.card_odds(d.table("CardDraw"))
    assert len(odds) == 42 and abs(sum(c.chance for c in odds) - 100.0) < 1e-3
    total = sum(float(c["Weight"]) for c in d.table("CardDraw"))
    sword = next(c for c in odds if c.card == "Sword")
    assert abs(sword.chance - 5 / total * 100) < 1e-4 and abs(total - 139.305) < 1e-6   # 手算 5 ÷ 139.305 = 3.589%
    r = C.rank_needs(next(b for b in d.table("CardBonus") if b["CardID"] == "Sword"))
    assert r.steps == [(1, 20), (2, 50), (3, 80), (4, 120), (5, 0)] and r.total == 270
    assert d.setting("DrawPity_LV2") == 10.0 and d.name("Sword") == "劍士"


def test_real_shapes():
    d = _real()
    if d is None:
        return
    skills = d.table("SkillData")
    kinds = {}
    for s in skills:
        kinds[C.skill_shape(s).kind] = kinds.get(C.skill_shape(s).kind, 0) + 1
    assert sum(kinds.values()) == len(skills) and set(kinds) <= {"circle_self", "circle_target", "box", "cone", "single", "none"}
    bad = [(s["SkillID"], C.skill_shape(s).problems[0]) for s in skills if C.skill_shape(s).problems]
    print("  形狀統計：", kinds, "；範圍是 0 的：", len(bad), bad[:6])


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
