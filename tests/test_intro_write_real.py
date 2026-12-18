"""HLO 擴充：用真實 SkillData 驗「從資料寫說明」（找不到遊戲資料就 SKIP；只讀不寫）。

有組件的技能只給資料，跑 write_from_data，再用 reconcile 組回去比對。
用法：  .venv/Scripts/python.exe tests/test_intro_write_real.py [--side N]
"""
import collections
import os
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from test_intro_real_data import GAME, RULES  # noqa: E402  （同時設好 sys.path 與 stdout 編碼）
import tempfile  # noqa: E402

from json_data_manager import JsonDataManager  # noqa: E402
from hlo_skill_intro.intro_rules import load_rules  # noqa: E402
from hlo_skill_intro.intro_apply import collect_skills, norm_cell, reconcile, skill_catalog  # noqa: E402
from hlo_skill_intro.intro_sync import external_lookup  # noqa: E402
from hlo_skill_intro.intro_write import learn_required, word_usage, write_from_data  # noqa: E402

TARGET = 262        # 12-18 全部 267 對上，留一點餘裕


def main(side=0):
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
    cfg.setdefault("columns", {})["Intro"] = {"type": "text_ref", "text_ref": {
        "json_path": tp, "key_col": "TextID", "val_col": "TextContent"}}
    items = collect_skills(mgr, "SkillData", lambda k: mgr.get_ref_text(tp, "TextID", k, "TextContent"))
    catalog = skill_catalog((norm_cell(m.get("Job")), mgr.get_ref_text(tp, "TextID", norm_cell(m.get("Name")), "TextContent") or "",
                             m["__pk__"]) for _r, m, _c, _t in items)
    usage = word_usage([t for *_x, t in items if t], rules)
    ext = external_lookup(mgr, rules)
    required = learn_required(items, rules, catalog)
    have = [it for it in items if it[2]]
    t0 = time.perf_counter()
    ok, reasons, rows = 0, collections.Counter(), []
    for r, m, comps, human in have:
        res = write_from_data(dict(m), comps, rules, catalog, usage, ext, required)
        rep = reconcile([(r, dict(m), comps, res.text)], rules, catalog, required)[0]
        good = rep.status == "ok" and not res.unwritten and not rep.silent
        ok += good
        for u in res.unwritten:
            reasons[u.split("：")[0]] += 1
        rows.append((m["__pk__"], good, human, res.text, res.unwritten))
    dt = time.perf_counter() - t0
    print(f"資料：{GAME}")
    print(f"完全對上 {ok}/{len(have)}（目標 ≥ {TARGET}），{dt:.1f} 秒")
    print("寫不出的原因：")
    for k, v in reasons.most_common(20):
        print(f"  {v:3d}  {k}")
    for pk, good, human, text, un in [x for x in rows if not x[1]]:
        print(f"  ✗ {pk}：{'；'.join(un) or '組回對不上'}")
    if side:
        step = max(1, len(rows) // side)
        for pk, good, human, text, _un in rows[::step][:side]:
            print(f"\n[{pk}] {'✓' if good else '✗'}\n  人工：{human}\n  產生：{text}")
    assert ok >= TARGET, f"只對上 {ok} 招"
    return 0


if __name__ == "__main__":
    side = int(sys.argv[sys.argv.index("--side") + 1]) if "--side" in sys.argv else 0
    sys.exit(main(side))
