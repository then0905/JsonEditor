"""HLO 擴充設定：規則檔路徑存在全域 config（_full_config["_plugins"]["hlo"]）。"""
from __future__ import annotations

import json
import os

REPO_RULES = r"D:\HLO\excel工具\JsonEditor\plugins\hlo_skill_intro\SkillIntroRules.json"


def _section(manager) -> dict:
    plug = manager._full_config.setdefault("_plugins", {})
    return plug.setdefault("hlo", {})


def set_rules_path(manager, path: str) -> None:
    _section(manager)["rules_path"] = os.path.normpath(path)
    manager.save_config()


def rules_path(manager) -> str | None:
    cur = (manager._full_config.get("_plugins", {}) or {}).get("hlo", {}).get("rules_path")
    if cur and os.path.exists(cur):
        return cur
    # repo 那份優先：部署版 exe 旁邊的擴充資料夾每次部署會被蓋掉，在那裡改規則會遺失
    for cand in (REPO_RULES,
                 os.path.join(os.path.dirname(os.path.abspath(__file__)), "SkillIntroRules.json")):
        if os.path.exists(cand):
            set_rules_path(manager, cand)
            return os.path.normpath(cand)
    return None


def ensure_rules_path(parent, manager) -> str | None:
    """找不到規則檔時請使用者選一個現有的、或建立新的空規則檔。"""
    p = rules_path(manager)
    if p:
        seed_rules_config(manager, p)
        return p
    from PySide6.QtWidgets import QFileDialog, QMessageBox
    box = QMessageBox(parent)
    box.setWindowTitle("找不到說明規則檔")
    box.setText("還沒設定技能說明規則檔（SkillIntroRules.json）。要選現有的檔案，還是建立一個新的？")
    pick = box.addButton("選擇現有檔案", QMessageBox.AcceptRole)
    make = box.addButton("建立新檔", QMessageBox.ActionRole)
    box.addButton("取消", QMessageBox.RejectRole)
    box.exec()
    start = os.path.dirname(REPO_RULES) if os.path.isdir(os.path.dirname(REPO_RULES)) else ""
    if box.clickedButton() is pick:
        path, _ = QFileDialog.getOpenFileName(parent, "選擇規則檔", start, "JSON (*.json)")
    elif box.clickedButton() is make:
        path, _ = QFileDialog.getSaveFileName(parent, "建立規則檔",
                                              os.path.join(start, "SkillIntroRules.json"), "JSON (*.json)")
        if path and not os.path.exists(path):
            write_empty_rules(path)
    else:
        return None
    if not path:
        return None
    set_rules_path(manager, path)
    seed_rules_config(manager, path)
    return os.path.normpath(path)


def write_empty_rules(path: str) -> None:
    """新的空規則檔：詞庫、組合兩張空表。"""
    from .intro_rules import (COMBOS_TABLE, EXTERNALS_TABLE, FILLS_TABLE, REVIEW_TABLE, SENTENCES_TABLE,
                              SKILL_RULES_TABLE, WORDS_TABLE)
    with open(path, "w", encoding="utf-8") as f:
        json.dump({WORDS_TABLE: [], COMBOS_TABLE: [], FILLS_TABLE: [], SKILL_RULES_TABLE: [], REVIEW_TABLE: [],
                   SENTENCES_TABLE: [], EXTERNALS_TABLE: []}, f,
                  ensure_ascii=False, indent=2)


def _rules_table_config() -> dict:
    from .intro_rules import (COMBOS_TABLE, EXTERNALS_TABLE, FILLS_TABLE, KIND_HELP, KINDS, REVIEW_SCOPES,
                              REVIEW_TABLE, SENTENCES_TABLE, SKILL_RULES_TABLE, WORDS_TABLE)

    def col(t="string", note="", **kw):
        return {"type": t, "note": note, **kw}
    kind_note = "\n".join(f"{k}：{v}" for k, v in KIND_HELP.items())
    words = {
        "use_icon": False, "image_path": "", "primary_key": "Word", "classification_key": "Kind",
        "columns": {
            "Word": col(note="說明裡要認的詞。{N} 抓一個數字，{x}% 抓百分比（自動 ÷100）"),
            "Kind": col("enum", kind_note, options=list(KINDS)),
            "Value": col(note="依詞類填：屬性／元素填 InfluenceStatus；效果填「組件」或「組件:狀態」；"
                              "條件填 ConditionOR 值；更換、秒內填「原組件>新組件」；技能欄位填欄位名；目標填數字；"
                              "依職業填「攻擊類型=狀態」用；分隔（例 MeleeATK=MeleeATK；隊伍=ATK）"),
            "Extra": col(note="只給「效果」用：欄位=值（設定）或 欄位+=值（加進清單），多個用逗號。"
                              "例 TargetCount=-4、ConditionOR+=InCombatStatus_True"),
            "Note": col(note="備註"),
        },
        "sub_tables": {},
    }
    combos = {
        "use_icon": False, "image_path": "", "primary_key": "ComboID", "classification_key": "Component",
        "columns": {
            "ComboID": col(note="組合名稱（預覽的「來源」欄會顯示）"),
            "Needs": col(note="同一句要有哪些詞，用 ; 分隔、順序不拘。每段寫 a|b（其中一個詞）或 @詞類（該詞類任一個詞）。"
                              "例 造成|給予;@元素;傷害"),
            "Component": col(note="組出的組件（SkillComponentID）"),
            "Status": col(note="InfluenceStatus；寫 @詞類 就取那個詞的 Value（例 @屬性）"),
            "OncePerClause": col("bool", "打勾＝同一句只組一次（例「造成火屬性傷害」只算一個屬性傷害）"),
            "OnlyIfNone": col("bool", "打勾＝備胎：整段說明沒有別的組合組出同一種組件時才算"
                                      "（例「使用砍擊，造成…傷害」不會多算一個傷害）"),
            "Note": col(note="備註"),
        },
        "sub_tables": {},
    }
    fills = {
        "use_icon": False, "image_path": "", "primary_key": "Component", "classification_key": "Component",
        "columns": {
            "Component": col(note="組件（SkillComponentID）；* ＝任何組件（例 機率條件）"),
            "AddType": col(note="這個組件的 AddType 是什麼時用這列；* 或空白＝不限（AddType 完全相同的列優先）"),
            "Status": col(note="只給這個 InfluenceStatus 用；* 或空白＝不限（狀態完全相同的列最優先）。"
                               "Unit 選「百分點」時一定要填，例 BlockRate"),
            "Field": col(note="要補的欄位，例 EffectValue、EffectDurationTime；清單欄位裡的代碼寫「欄位.代碼」，"
                              "例 ConditionOR.Random（Random_0.3）、Bonus.CDRefund（CDRefund_1）；"
                              "別的表的值寫「前綴.主鍵」，例 設定.TrapInstallTime（前綴在「外部數值」表設定）"),
            "Unit": col("enum", "% ＝資料×100（1.1→110%）；點＝原值（8→8點）；秒＝原值（2.5→2.5秒）；"
                                "距離＝原值（擊退5.4距離）；百分點＝原值就是百分比（格擋率 15→15%，% 寫在連動數字括號外）；"
                                "空白＝只寫數字（筆記寫法「灼傷x」：灼傷12）",
                        options=["%", "點", "秒", "距離", "百分點", ""]),
            "Position": col("enum", "名稱前＝數值放在名稱前面（提升8點近距離物理命中）；句尾＝那一句最後加「，持續N秒」；"
                                    "名稱後＝數值緊接在名稱後面（附帶灼傷12）；指定字前＝插在 Anchor 那段字前面（有機率 → 有30%機率）",
                            options=["名稱前", "名稱後", "句尾", "指定字前"]),
            "Anchor": col(note="Position 選「指定字前」時，插在同一句哪段字前面（例 機率）；"
                              "選「名稱後」時可填：名稱後面緊接這段字就放它後面（例 目標 → 擊退目標5.4距離）"),
            "Note": col(note="備註"),
        },
        "sub_tables": {},
    }
    skill_rules = {
        "use_icon": False, "image_path": "", "primary_key": "Field", "classification_key": "Field",
        "columns": {
            "Field": col(note="技能（母表）的欄位，例 Characteristic（主動＝true）"),
            "Value": col(note="那個欄位等於這個值時套用；true／false 不分大小寫"),
            "Replace": col(note="整招換組件：原組件>新組件，例 PassiveBuff>ContinuanceBuff"),
            "Note": col(note="備註"),
        },
        "sub_tables": {},
    }
    rx = "正規表示式（regex），空白＝不看。"
    reviews = {
        "use_icon": False, "image_path": "", "primary_key": "Reason", "classification_key": "Reason",
        "columns": {
            **{k: col(note=f"{v}要對到的句型。{rx}") for k, v in REVIEW_SCOPES.items()},
            "Exclude": col(note=f"本句對到這個句型就不算（例 並造成）。{rx}"),
            "Reason": col(note="待確認的原因，會顯示在預覽和對帳的「待確認」裡"),
            "Note": col(note="備註"),
        },
        "sub_tables": {},
    }
    sentences = {
        "use_icon": False, "image_path": "", "primary_key": "Sentence", "classification_key": "Component",
        "columns": {
            "Component": col(note="Data 有這個組件（取第一個）時才補；例 Damage、PlaceTrap"),
            "Sentence": col(note="說明整句都沒寫時，補數字會把這句加在說明最後；拆說明時也認得這句。"
                                 "{欄位:單位} 是數字位置，單位是 % ／點／秒或空白；清單欄位寫「欄位.代碼」。"
                                 "例 此傷害無視{Bonus.IgnoreDEF:%}防禦、陷阱存在時間為{EffectDurationTime:秒}"),
            "Note": col(note="備註"),
        },
        "sub_tables": {},
    }
    externals = {
        "use_icon": False, "image_path": "", "primary_key": "Prefix", "classification_key": "Prefix",
        "columns": {
            "Prefix": col(note="說明裡用的前綴（中文），例 設定 → {1.5秒:設定.TrapInstallTime}"),
            "File": col(note="哪個 JSON；相對於 SkillData 所在資料夾，例 GameSetting.json"),
            "KeyCol": col(note="主鍵欄，例 GameSettingID"),
            "ValueCol": col(note="值的欄位，例 GameSettingValue"),
            "Note": col(note="備註"),
        },
        "sub_tables": {},
    }
    return {WORDS_TABLE: words, COMBOS_TABLE: combos, FILLS_TABLE: fills, SKILL_RULES_TABLE: skill_rules,
            REVIEW_TABLE: reviews, SENTENCES_TABLE: sentences, EXTERNALS_TABLE: externals}


def seed_rules_config(manager, path: str) -> None:
    """規則檔還沒有編輯器設定時，建好預設：依詞類分類、Kind 下拉、各欄說明。
    已有設定時只補「新版才有的欄位」，使用者改過的不動。"""
    key = os.path.normpath(path)
    cur = manager._full_config.get(key)
    want = _rules_table_config()
    if not (isinstance(cur, dict) and cur):
        manager._full_config[key] = want
        manager.save_config()
        return
    changed = False
    for tname, tcfg in want.items():
        have = cur.get(tname)
        if have is None:
            cur[tname] = tcfg       # 新版才有的表
            changed = True
            continue
        if not isinstance(have, dict):
            continue                # 設定被改壞：不替他重建
        cols = have.setdefault("columns", {})
        for cname, ccfg in tcfg["columns"].items():
            if cname not in cols:
                cols[cname] = ccfg
                changed = True
            elif ccfg.get("options") and isinstance(cols[cname], dict):
                opts = cols[cname].setdefault("options", [])     # 下拉選單：補上新版才有的選項，原有的不動
                for o in ccfg["options"]:
                    if o not in opts:
                        opts.append(o)
                        changed = True
    if changed:
        manager.save_config()
