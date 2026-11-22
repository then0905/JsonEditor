"""複製項目時「自動換 ID」的純邏輯（無 Qt 依賴）。

複製 / 從範本新增時，新母列與複製出的子表列裡含舊 ID 的文字值，以「完整詞」
比對換成新 ID；text_ref 欄位被換掉時另外產生「要在文字檔建立的新文字」計畫。
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field

# 只在這些型別（或未設型別）的欄位找舊 ID；int/float/bool 一律跳過
TEXT_TYPES = {"string", "text_ref", "enum", "array"}


@dataclass
class Change:
    scope: str          # "" = 母表，其餘 = 子表名
    row: int            # 子表：複製列序號；母表：-1
    col: str
    old: str
    new: str
    text_ref: dict | None = field(default=None)   # 該欄是 text_ref 時的文字表設定


@dataclass
class TextPlan:
    change: Change
    path: str           # config 內原樣（可能是相對路徑）
    key_col: str
    val_col: str
    src_key: str
    new_key: str


def id_pattern(old_id: str) -> re.Pattern:
    return re.compile(r"(?<![A-Za-z0-9])" + re.escape(old_id) + r"(?![A-Za-z0-9])")


def _col_type(cols_cfg: dict, col: str) -> str:
    cc = cols_cfg.get(col)
    return cc.get("type", "string") if isinstance(cc, dict) else "string"


def _scan(row: dict, pat, new_id, cols_cfg, skip, scope, row_no) -> list[Change]:
    out = []
    for col, val in row.items():
        if col in skip or not isinstance(val, str) or not val:
            continue
        ctype = _col_type(cols_cfg, col)
        if ctype not in TEXT_TYPES:
            continue
        new_val = pat.sub(new_id, val)
        if new_val == val:
            continue
        tref = None
        if ctype == "text_ref":
            cc = cols_cfg.get(col) or {}
            tref = cc.get("text_ref") if isinstance(cc.get("text_ref"), dict) else {}
        out.append(Change(scope, row_no, col, val, new_val, tref))
    return out


def plan_changes(master_row: dict, sub_rows: dict, old_id: str, new_id: str,
                 master_cols_cfg: dict, sub_cols_cfg: dict,
                 skip_master: set, skip_sub: dict) -> list[Change]:
    """列出所有「舊 ID → 新 ID」的候選替換（母表在前、子表依序）。"""
    old_id, new_id = str(old_id), str(new_id)
    if not old_id or old_id == new_id:
        return []
    pat = id_pattern(old_id)
    changes = _scan(master_row, pat, new_id, master_cols_cfg or {},
                    set(skip_master or ()), "", -1)
    for sub_name, rows in (sub_rows or {}).items():
        cfg = (sub_cols_cfg or {}).get(sub_name) or {}
        skip = set((skip_sub or {}).get(sub_name) or ())
        for i, r in enumerate(rows):
            changes += _scan(r, pat, new_id, cfg, skip, sub_name, i)
    return changes


_TAIL_NUM = re.compile(r"^(.*?)(\d+)$")


def increment_id(old: str, existing: set) -> str | None:
    """ID 最後一段數字 +1（保留位數，溢位照實際位數）；已存在就繼續加。
    結尾不是數字 → None。"""
    m = _TAIL_NUM.match(str(old))
    if not m:
        return None
    head, num = m.group(1), m.group(2)
    width, n = len(num), int(num)
    while True:
        n += 1
        cand = f"{head}{n:0{width}d}"
        if cand not in existing:
            return cand


def plan_changes_pairs(master_row: dict, sub_rows: dict, pairs, master_cols_cfg: dict,
                       sub_cols_cfg: dict, skip_master: set, skip_sub: dict) -> list[Change]:
    """多組 (舊, 新) 一次代換：同一個值只對「原始值」掃一次，長的舊字串優先，
    不會在前一組換完的結果上再換一次。"""
    mapping = {}
    for old, new in pairs:
        old, new = str(old or ""), str(new or "")
        if old and old != new and old not in mapping:
            mapping[old] = new
    if not mapping:
        return []
    olds = sorted(mapping, key=len, reverse=True)
    pat = re.compile(r"(?<![A-Za-z0-9])(?:" + "|".join(re.escape(o) for o in olds)
                     + r")(?![A-Za-z0-9])")
    repl = lambda m: mapping[m.group(0)]
    changes = _scan(master_row, pat, repl, master_cols_cfg or {}, set(skip_master or ()), "", -1)
    for sub_name, rows in (sub_rows or {}).items():
        cfg = (sub_cols_cfg or {}).get(sub_name) or {}
        skip = set((skip_sub or {}).get(sub_name) or ())
        for i, r in enumerate(rows):
            changes += _scan(r, pat, repl, cfg, skip, sub_name, i)
    return changes


def text_plans(changes: list[Change]) -> list[TextPlan]:
    """被換掉 ID 的 text_ref 欄位 → 需要在文字檔建立的新文字（沒設路徑的略過）。"""
    out = []
    for c in changes:
        if c.text_ref is None:
            continue
        path = (c.text_ref.get("json_path") or "").strip()
        if not path:
            continue
        out.append(TextPlan(c, path,
                            c.text_ref.get("key_col") or "TextID",
                            c.text_ref.get("val_col") or "TextContent",
                            c.old, c.new))
    return out
