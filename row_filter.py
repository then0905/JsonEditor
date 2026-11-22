"""條件過濾的純邏輯（無 Qt）。

條件 = (欄位, 值, 是否陣列欄)。陣列欄（逗號分隔清單或 list）用「包含這一項」比對，
其他欄用「整個值相等」（一律轉字串比）。多個條件 = 全部符合。
"""
from __future__ import annotations


def _is_blank(v) -> bool:
    return v is None or (isinstance(v, float) and v != v) or (isinstance(v, str) and not v.strip())


def split_multi(val) -> list[str]:
    if isinstance(val, (list, tuple)):
        return [str(x).strip() for x in val if not _is_blank(x)]
    if _is_blank(val):
        return []
    return [p.strip() for p in str(val).split(",") if p.strip()]


def _get(row, col):
    try:
        return row[col]
    except (KeyError, IndexError):
        return None


def match(row, conds) -> bool:
    for col, value, is_array in conds or ():
        v = _get(row, col)
        if is_array:
            if str(value) not in split_multi(v):
                return False
        else:
            if v is None or ("" if _is_blank(v) else str(v)) != str(value):
                return False
    return True


def value_counts(values, is_array: bool) -> list[tuple[str, int]]:
    counts: dict[str, int] = {}
    for v in values:
        parts = split_multi(v) if is_array else ["" if _is_blank(v) else str(v)]
        for p in parts:
            counts[p] = counts.get(p, 0) + 1
    return sorted(counts.items(), key=lambda kv: (-kv[1], kv[0]))
