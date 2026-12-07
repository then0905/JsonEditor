"""擴充掛載點。

主程式只呼叫 ``actions_for(editor)`` 要動作列按鈕；各擴充自行判斷這張表適不適用。
擴充出錯一律吞掉（印到 stderr），不能讓編輯器開不了表。
"""
from __future__ import annotations

import sys
import traceback


def actions_for(editor) -> list:
    """→ [(文字, 圖示名, 提示, 函式)]"""
    out = []
    try:
        from . import hlo
        out.extend(hlo.actions_for(editor) or [])
    except Exception:
        traceback.print_exc(file=sys.stderr)
        return []
    return out
