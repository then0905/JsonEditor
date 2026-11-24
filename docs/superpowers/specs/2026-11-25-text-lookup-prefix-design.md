# 欄位「查文字」（key 前綴）簡短設計

## 為什麼

遊戲資料慣例：欄位存 ID（`Sword`、`SkillBook`…），顯示文字放在文字檔的 `TM_` + ID（`JobText.json` 的 `TM_Sword` = 劍士）。
3D 專案掃描：至少 23 個欄位、11 張表用這個寫法（SkillData.Job、Item.TypeID、Weapon.TypeID、Monster.ClassID…）。
對照補齊要用到「職業中文名」時，`{Job}` 只能帶出 `Sword`，做不到。

## 目標 / 非目標

- 目標：任何欄位都能在配置設定「查文字」（文字檔、key 欄、文字欄、key 前綴），程式不寫死任何遊戲名詞。
- 目標：主畫面表單在該欄下方顯示查到的文字；對照補齊 `{欄}` 與插入按鈕範例用查到的文字。
- 非目標：查文字是**唯讀**，不在這裡改文字（這些多半是共用文字）；子表格子顯示（之後再做）。
- 反目標：不能把 enum 欄改成 text_ref（會失去下拉選單）；不能自動猜前綴。

## 做法（使用者已同意方向；實作時的調整）

原本說「在文字參照設定多一個 key 前綴」。實作時發現這些欄位多是 enum（有下拉選項），改成 text_ref 型別會失去下拉、還會變成可改文字。
所以改成：**型別不變**，欄位多一個選填設定 `text_lookup`。

- config：`columns[欄].text_lookup = {json_path, key_col, val_col, key_prefix}`（text_ref 欄仍用原本的 `text_ref`）。
- `text_lookup.py`（純邏輯）：`lookup_spec(col_cfg)` 統一回傳 text_ref／text_lookup 的查法；`lookup_key(spec, value)` = 前綴 + 值。
- 配置視窗：每欄型別旁多一顆「查文字…」，按了展開一列（文字表路徑、key 欄、文字欄、前綴）；已設定的自動展開；text_ref 型別不顯示。
- 表單：有查文字的欄，值下方一行「文字：劍士」；找不到黃字「找不到文字（TM_X）」；值空白不顯示；多選時隱藏。
- 對照補齊：`FillJob._resolve_src` 改用 `lookup_spec`，所以來源欄設了查文字，`{Job}` → 劍士、按鈕「Job 例 劍士」。
