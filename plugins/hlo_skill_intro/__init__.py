"""HLO 技能說明擴充：從說明組出 SkillData、說明對帳、說明數值佔位符。

編輯器的插件主機會呼叫 register(api)；這裡自己決定掛哪些按鈕、監聽哪些事件。
"""
from __future__ import annotations

from .intro_apply import skill_shape


def _is_skill_table(editor) -> bool:
    """Intro 是文字參照欄、而且有 SkillOperationDataList 子表的表（不寫死檔名）。"""
    return skill_shape(editor.manager, editor.table_name) is not None


def _compose(editor):
    from .intro_ui import open_compose
    open_compose(editor)


def _reconcile(editor):
    from .intro_ui import open_reconcile
    open_reconcile(editor)


def register(api) -> None:
    api.add_action("從說明組出", _compose, when=_is_skill_table, icon="pencil",
                   tip="讀這筆的說明文字，自動組出組件與看得出的數字（只補空格）")
    api.add_action("說明對帳", _reconcile, when=_is_skill_table, icon="note",
                   tip="用規則把每一筆說明重組一次，和實際資料比對")
    from .intro_sync import on_cell_changed
    api.on_cell_changed(on_cell_changed)          # 改 Data 自動同步說明裡的 {顯示:參照}
