"""對照補齊視窗「新資料每一格」表單的純邏輯（無 Qt、無 pandas）。

每一欄一個格子，格子填的都是「值」：
- pk     主鍵格 → 規則的 id_pattern（必填）
- text   文字欄，底稿的 key 含底稿 ID（每筆有自己的文字）→ 格子填文字內容 → text_patterns
- shared 文字欄，底稿用共用 key（TM_None 之類）→ 不給填，新資料沿用同一個 key
- value  其他欄 → 格子填欄位值 → field_patterns
空白格 = 照底稿（底稿裡的 ID 會自動換），不存進規則。
"""
from __future__ import annotations

from copy_rename import id_pattern
from fill_rules import placeholders

KIND_PK, KIND_TEXT, KIND_SHARED, KIND_VALUE = "pk", "text", "shared", "value"


def column_kinds(columns, pk, base_row, text_cols, extra_ids=()) -> dict:
    """依底稿那筆決定每欄的種類；還沒有底稿時文字欄一律先當 text。
    extra_ids：建立時也會被換掉的 ID（底稿反推出的來源 ID），key 含它們的文字欄也算 text。"""
    out = {}
    ids = [str(base_row.get(pk, ""))] if base_row and base_row.get(pk) else []
    ids += [str(x) for x in extra_ids or () if str(x or "")]
    pats = [id_pattern(i) for i in ids]
    pat = pats or None
    for col in columns:
        if col == pk:
            out[col] = KIND_PK
        elif col in text_cols:
            if base_row is None or pat is None:
                out[col] = KIND_TEXT
            else:
                v = base_row.get(col)
                hit = isinstance(v, str) and any(p.search(v) for p in pat)
                out[col] = KIND_TEXT if hit else KIND_SHARED
        else:
            out[col] = KIND_VALUE
    return out


def rule_to_cells(rule: dict, kinds: dict) -> dict:
    rule = rule or {}
    cells = {}
    tp = rule.get("text_patterns") or {}
    fp = rule.get("field_patterns") or {}
    for col, kind in kinds.items():
        if kind == KIND_PK:
            v = rule.get("id_pattern") or ""
        elif kind == KIND_TEXT:
            v = tp.get(col, "")
        elif kind == KIND_VALUE:
            v = fp.get(col, "")
        else:
            v = ""
        if v:
            cells[col] = str(v)
    return cells


def kept_field_patterns(rule: dict, kinds: dict) -> dict:
    """舊規則裡表單表達不了的 field_patterns（設在文字欄、或表裡沒有的欄）：原樣保留、存檔時併回去。"""
    return {c: v for c, v in ((rule or {}).get("field_patterns") or {}).items()
            if kinds.get(c) != KIND_VALUE}


def cells_to_rule(cells: dict, kinds: dict) -> tuple:
    """回傳 (id_pattern, text_patterns, field_patterns)；空白格、共用文字欄不存。"""
    idp, tp, fp = "", {}, {}
    for col, raw in (cells or {}).items():
        kind = kinds.get(col)
        if kind == KIND_PK:
            idp = (raw or "").strip()
        elif not (raw or "").strip() or kind not in (KIND_TEXT, KIND_VALUE):
            continue
        elif kind == KIND_TEXT:
            tp[col] = raw
        else:
            fp[col] = raw
    return idp, tp, fp


def cell_errors(cells: dict, src_cols) -> dict:
    """{欄: 錯誤說明}：格子裡用了來源沒有的 {欄位}。還沒選來源（src_cols 空）就不判。"""
    if not src_cols:
        return {}
    out = {}
    for col, raw in (cells or {}).items():
        bad = [p for p in placeholders(raw or "") if p not in src_cols]
        if bad:
            out[col] = f"來源沒有 {'、'.join(bad)} 欄位"
    return out
