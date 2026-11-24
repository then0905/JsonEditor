# 對照補齊：更新已存在的資料（簡短設計）

## 為什麼

規則改了（Intro 想帶職業名、TypeID 填錯），已經建好的 580 筆不會跟著變；對照補齊只建「還缺的」。

## 決定（使用者選 A）

- **只重新套用規則裡「有填的格子」**（text_patterns、field_patterns）；空白格（照底稿）不動 → 手改過的價格等不會被蓋掉。
- 不碰主鍵、子表。

| 方案 | 結果 |
|---|---|
| A 只更新有填的格子 | 採用 |
| B 空白格也跟底稿同步 | 不採用：會蓋掉個別手改的值 |

## 行為

- 對象：本表已存在、且 ID 對得上「ID 規則 × 來源某一列」的資料（`plan.existing`）。
- 欄位值格：`render(樣式, 來源列)` 跟目前值不同 → 一處變更。
- 文字格：用該筆**自己的 key**（例 `TM_SkillBook_Sword_2_Intro`）的目前文字比對；不同 → 一處變更。
  key 空白 → 略過；同一個 key 被本表多筆共用 → 略過並提示（避免改到別人的文字）。
- 內容一樣的不列出。

## 畫面

- 第 ③ 步多兩顆切換：［建立還缺的（N）］［更新已存在的（M 處會變）］。
- 更新模式清單：✓、ID、欄位、現在、→ 改成（找不到來源文字的標黃）；取消勾選＝那一處不改。
- 按鈕「更新 N 處」；規則一併存起來。

## 實作

- `FillJob.existing_items()`、`FillJob.update_changes() -> (changes, skipped_shared)`、`FillJob.apply_updates(changes)`。
- 文字批次寫入：`TextStore.update_texts(path, key_col, val_col, items, source)`（已有 key 改內容、沒有的補在表尾；on_changed 一次）。
- 欄位值走 `manager.update_cell`（保留 dirty 標記與增量驗證）。
