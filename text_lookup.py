"""欄位「查文字」設定的純邏輯（無 Qt）。

兩種來源統一成同一個 spec：
- text_ref 型別欄：`text_ref = {json_path, key_col, val_col}`，欄位值本身就是 key。
- 其他型別欄（enum、string…）：選填 `text_lookup = {json_path, key_col, val_col, key_prefix}`，
  key = key_prefix + 欄位值（例：值 Sword、前綴 TM_ → 查 TM_Sword）。唯讀，只用來顯示／代換。
"""
from __future__ import annotations


def lookup_spec(col_cfg) -> dict | None:
    """回傳 {json_path, key_col, val_col, key_prefix}；沒設定（或沒填路徑）→ None。"""
    if not isinstance(col_cfg, dict):
        return None
    if col_cfg.get("type") == "text_ref":
        src, prefix = col_cfg.get("text_ref"), ""
    else:
        src = col_cfg.get("text_lookup")
        prefix = (src or {}).get("key_prefix") if isinstance(src, dict) else ""
    if not isinstance(src, dict):
        return None
    path = (src.get("json_path") or "").strip()
    if not path:
        return None
    return {"json_path": path,
            "key_col": src.get("key_col") or "TextID",
            "val_col": src.get("val_col") or "TextContent",
            "key_prefix": prefix or ""}


def lookup_key(spec: dict, value) -> str:
    v = "" if value is None else str(value).strip()
    return (spec.get("key_prefix") or "") + v if v else ""
