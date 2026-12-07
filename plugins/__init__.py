"""擴充掛載點。

主程式只呼叫 ``actions_for(editor)`` 要動作列按鈕；各擴充自行判斷這張表適不適用。
擴充出錯一律吞掉（印到 stderr），不能讓編輯器開不了表。
"""
from __future__ import annotations

import sys
import traceback


def _guard(editor, text, fn):
    """按鈕點下去出錯：印 traceback、狀態列顯示紅字，不往外拋。"""
    def run():
        try:
            fn()
        except Exception as e:
            traceback.print_exc(file=sys.stderr)
            sig = getattr(editor, "status_message", None)
            if sig is not None:
                host = sys.modules.get(type(editor).__module__)
                color = getattr(host, "_C", {}).get("red", "#EF4444")
                sig.emit(f"擴充出錯（{text}）：{e}", color)
    return run


def actions_for(editor) -> list:
    """→ [(文字, 圖示名, 提示, 函式)]；函式已包好錯誤處理。"""
    out = []
    try:
        from . import hlo
        for text, icon, tip, fn in hlo.actions_for(editor) or []:
            out.append((text, icon, tip, _guard(editor, text, fn)))
    except Exception:
        traceback.print_exc(file=sys.stderr)
        return []
    return out
