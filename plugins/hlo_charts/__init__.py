"""HLO 資料圖表（唯讀）：成長曲線、掉落總覽、強化曲線、抽卡機率、技能範圍形狀。

編輯器的插件主機會呼叫 register(api)。只讀資料、不改任何東西。
"""
from __future__ import annotations

from .charts_data import handles


def _is_chart_table(editor) -> bool:
    """圖表用得到的那幾張表才顯示按鈕（成長、掉落、裝備、卡片、技能）。"""
    return handles(editor.table_name)


def _open(editor):
    from .charts_ui import open_charts
    win = open_charts(editor)
    win.show()
    win.raise_()
    win.activateWindow()


def register(api) -> None:
    api.add_action("資料圖表", _open, when=_is_chart_table, icon="table",
                   tip="唯讀圖表：成長曲線、掉落總覽、強化曲線、抽卡機率、技能範圍形狀。\n"
                       "讀目前檔案同資料夾裡已存檔的資料表，不會改任何資料。視窗開著也能繼續編輯")
