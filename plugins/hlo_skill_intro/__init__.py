"""HLO 技能說明公式化：說明公式化系統（說明 → 資料，可批次）、說明公式化健檢、說明裡的連動數字（佔位符）。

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


SYSTEM_COLOR = "#2563EB"     # 藍：說明 → 資料
CHECK_COLOR = "#D97706"      # 琥珀：檢查、要處理的問題


def register(api) -> None:
    api.add_action("說明公式化系統", _compose, when=_is_skill_table, icon="pencil", color=SYSTEM_COLOR,
                   tip="讀選取技能的說明文字，把看得出的組件和數字填進資料（只填空格），"
                       "說明裡的數字改成會跟資料連動的寫法。\n視窗上方「處理範圍」可切換：這一招／清單多選／還沒有資料的技能（批次）。沒選技能也能開。視窗開著也能繼續編輯")
    api.add_action("說明公式化健檢", _reconcile, when=_is_skill_table, icon="note", color=CHECK_COLOR,
                   tip="整張表檢查：說明哪些句子看不懂、說明和資料哪裡不一致、哪些技能還沒有資料。\n視窗開著也能繼續編輯")
    from .intro_placeholders import highlight_spans
    if hasattr(api, "add_text_highlight"):                        # 舊版編輯器沒有這個 API：不上色、其他照常
        api.add_text_highlight(highlight_spans, when=_is_skill_table)   # 說明裡的連動數字換色
    from .intro_sync import on_cell_changed
    api.on_cell_changed(on_cell_changed)          # 改 Data 自動同步說明裡的 {顯示:參照}
