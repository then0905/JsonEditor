"""HLO 專用擴充：從技能說明組出 SkillData、說明對帳。"""
from __future__ import annotations

from .intro_apply import skill_shape


def actions_for(editor) -> list:
    if skill_shape(editor.manager, editor.table_name) is None:
        return []
    from .intro_sync import install
    install(editor.manager)             # 改 Data 自動同步說明裡的 {顯示:參照}

    def _compose():
        from .intro_ui import open_compose
        open_compose(editor)

    def _reconcile():
        from .intro_ui import open_reconcile
        open_reconcile(editor)

    return [
        ("從說明組出", "pencil", "讀這筆的說明文字，自動組出組件與看得出的數字（只補空格）", _compose),
        ("說明對帳", "note", "用規則把每一筆說明重組一次，和實際資料比對", _reconcile),
    ]
