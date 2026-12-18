"""HLO 擴充：用真實 SkillData 跑說明公式化健檢（煙霧測試；找不到遊戲資料就 SKIP）。

用法：  .venv/Scripts/python.exe tests/test_intro_real_data.py [--top N]
只讀遊戲 JSON，不寫回；config 用暫存檔，不動真正的 config.json。
"""
import os
import sys
import tempfile
import time

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "plugins"))  # 擴充資料夾
sys.stdout.reconfigure(encoding="utf-8")

from json_data_manager import JsonDataManager  # noqa: E402
from hlo_skill_intro.intro_rules import load_rules  # noqa: E402
from hlo_skill_intro.intro_apply import collect_skills, norm_cell, reconcile, skill_catalog, unmatched_ranking  # noqa: E402

GAMES = [r"D:\HLO\HolyLand\engine\HLO\Assets\AddressablesAssets\Json",   # 3D（開發目標）
         r"D:\HLO\HLO_IdleGame\Assets\Resources\Json"]                    # 舊版（只讀規格來源）
GAME = next((g for g in GAMES if os.path.exists(os.path.join(g, "SkillData.json"))), GAMES[0])
RULES = os.path.join(ROOT, "plugins", "hlo_skill_intro", "SkillIntroRules.json")


def main(top=20):
    sp, tp = os.path.join(GAME, "SkillData.json"), os.path.join(GAME, "SkillText.json")
    if not os.path.exists(sp):
        print("SKIP（找不到遊戲資料）")
        return 0
    rules, errs = load_rules(RULES)
    assert errs == [], errs
    mgr = JsonDataManager(config_path=os.path.join(tempfile.mkdtemp(), "config.json"))
    mgr.load_json(sp)
    cfg = mgr.config.setdefault("SkillData", {})
    cfg["primary_key"] = "SkillID"
    ref = {"type": "text_ref", "text_ref": {"json_path": tp, "key_col": "TextID",
                                            "val_col": "TextContent"}}
    cfg.setdefault("columns", {})["Intro"] = ref
    t0 = time.perf_counter()
    items = collect_skills(mgr, "SkillData",
                           lambda k: mgr.get_ref_text(tp, "TextID", k, "TextContent"))
    # 同職業技能名單（和健檢視窗一樣）：「消耗所有{技能}」「若使用{技能}」靠它找 ID
    catalog = skill_catalog((norm_cell(m.get("Job")), mgr.get_ref_text(tp, "TextID", norm_cell(m.get("Name")), "TextContent") or "",
                             m["__pk__"]) for _r, m, _c, _t in items)
    reps = reconcile(items, rules, catalog)
    dt = time.perf_counter() - t0
    assert len(reps) == 581, len(reps)
    assert dt < 5, dt
    n = {k: sum(1 for r in reps if r.status == k) for k in ("ok", "partial", "none", "empty")}
    filled = [r for r in reps if r.status != "empty"]
    kinds = sum(1 for r in filled if not r.missing and not r.extra)
    print(f"資料：{GAME}")
    print(f"詞庫 {len(rules.words)} 詞、組合 {len(rules.combos)} 條；{len(reps)} 筆，{dt:.2f} 秒")
    print(f"完全對上 {n['ok']}、部分 {n['partial']}、對不上 {n['none']}、還沒有資料的技能 {n['empty']}")
    print(f"已填組件的 {len(filled)} 筆中，組件種類完全對上 {kinds}")
    print("沒認出排行：")
    for s, k in unmatched_ranking(reps)[:top]:
        print(f"  {k:3d}  {s}")
    return 0


if __name__ == "__main__":
    top = int(sys.argv[sys.argv.index("--top") + 1]) if "--top" in sys.argv else 20
    sys.exit(main(top))
