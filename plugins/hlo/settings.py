"""HLO 擴充設定：規則檔路徑存在全域 config（_full_config["_plugins"]["hlo"]）。"""
from __future__ import annotations

import json
import os

REPO_RULES = r"D:\HLO\excel工具\JsonEditor\plugins\hlo\SkillIntroRules.json"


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
    for cand in (os.path.join(os.path.dirname(os.path.abspath(__file__)), "SkillIntroRules.json"),
                 REPO_RULES):
        if os.path.exists(cand):
            set_rules_path(manager, cand)
            return os.path.normpath(cand)
    return None


def ensure_rules_path(parent, manager) -> str | None:
    """找不到規則檔時請使用者選一個現有的、或建立新的空規則檔。"""
    p = rules_path(manager)
    if p:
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
            with open(path, "w", encoding="utf-8") as f:
                json.dump([], f)
    else:
        return None
    if not path:
        return None
    set_rules_path(manager, path)
    return os.path.normpath(path)
