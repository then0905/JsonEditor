# 對照補齊視窗改版 Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 對照補齊視窗把「文字規則／欄位規則」合成一張「新資料每一格」清單，灰字＝底稿現值、右邊即時結果、教學列＋帶範例值的插入按鈕。

**Architecture:** 純邏輯放新模組 `fill_form.py`（欄位分類、規則↔格子對應、格子錯誤）；`FillJob` 加「範例列結果」等查詢方法；`FillRuleDialog` 重寫表單區，預覽清單／按鈕列保留。config 格式不變。

**Tech Stack:** Python 3、PySide6、pandas；測試為直接執行的 offscreen 腳本（`tests/run` 方式同現有）。

**Spec:** `docs/superpowers/specs/2026-11-24-fill-dialog-unified-values-design.md`

## Global Constraints

- config `fill_rules` 格式不變：`id_pattern`、`text_patterns`、`field_patterns`；舊規則要能原樣打開。
- 共用文字欄不可填；舊規則裡它的 `text_patterns` 打開時忽略、存檔時移除。
- 空白格不存進規則。
- 所有 UI 文字繁體中文；樣式走 `APP_QSS`／`_C`。

## Review Focus

1. 底稿還沒選／選了不存在的 ID → 表單不當掉，結果欄顯示「—」。
2. 某格 `{打錯}` → 只有那格紅字，其他格結果照常；建立按鈕停用。
3. 來源全部已建過（還缺 0）→ 範例列仍取來源第一列，結果照樣顯示。
4. 換底稿使欄位分類改變（文字欄 ↔ 共用）→ 已填的格子內容保留。
5. 來源欄是文字參照 → 插入按鈕範例顯示解析後文字，不是 key。

---

### Task 1: 純邏輯 `fill_form.py` ＋ FillJob 查詢方法

**Files:** Create `fill_form.py`、`tests/test_fill_form.py`；Modify `fill_apply.py`、`main.py`（`fill_preview` 改用 `job.details()`）；Test `tests/test_fill_ui.py`

**Interfaces — Produces:**
- `fill_form.KIND_PK/KIND_TEXT/KIND_SHARED/KIND_VALUE = "pk"/"text"/"shared"/"value"`
- `column_kinds(columns: list, pk: str, base_row: dict|None, text_cols: set) -> dict[str, str]`：text_ref 欄的底稿值含底稿 ID（整字）→ text，否則 shared；無底稿 → text_ref 一律 text。
- `rule_to_cells(rule: dict, kinds: dict) -> dict[str, str]`
- `cells_to_rule(cells: dict, kinds: dict) -> tuple[str, dict, dict]`（id_pattern, text_patterns, field_patterns）
- `cell_errors(cells: dict, src_cols: set) -> dict[str, str]`（欄 → 「來源沒有 X 欄位」）
- `FillJob.compute()`：有底稿就載入（即使有錯）；存 `self.src_rows`、`self.src_cols`。
- `FillJob.base_text(col) -> str`、`FillJob.example_item(prefer_id=None) -> FillItem|None`、
  `FillJob.column_results(item, kinds) -> dict[col, (text, flag)]`（flag: "" / "auto" / "fallback"）、
  `FillJob.src_sample(col, row) -> str`、`FillJob.details() -> dict`

- [ ] 寫 `tests/test_fill_form.py`（分類、雙向對應、空白不存、共用不存、錯誤）與 test_fill_ui 的 job 測試（範例列、還缺 0 時仍有範例、auto 旗標、src_sample 解析文字），跑 → FAIL
- [ ] 實作，跑 → PASS；全套測試綠；commit

### Task 2: 對話框改版

**Files:** Modify `main.py`（`FillRuleDialog`）；Test `tests/test_fill_ui.py`

- 表單：規則名稱、底稿（新規則預設＝目前選取的項目）、來源檔＋表。
- 教學列、「放入來源的值」按鈕（文字「欄 例 範例值」，tooltip 插入 `{欄}`，插到最後聚焦格）。
- 捲動清單：每欄一列「欄名｜輸入框（灰字 底稿：…）｜→ 結果」；共用欄顯示說明不給填；子表說明一行。
- 預覽表 4 欄（✓、新 ID、來源、名稱）；點列 → 換範例列。
- 屬性：`_cells: dict[col, QLineEdit]`、`_results: dict[col, QLabel]`、`_insert_btns: dict[col, QPushButton]`、`_kinds`、`_example_id`；`_id_pat` 指向主鍵格。

- [ ] 寫 UI 測試：舊規則填回格子、共用欄無輸入框、灰字、結果、清空→⚠、`{Nope}` 只紅那格且建立停用、插入按鈕、點列換範例、rule() 往返、換底稿保留內容 → FAIL
- [ ] 實作 → PASS；全套綠；commit

### Task 3: 文件、截圖驗證、部署

- [ ] CLAUDE.md 對照補齊段落改寫；windows 平台截圖逐張檢查；commit
- [ ] 最終審查（subagent）→ 修正 → 部署（先請使用者關閉 JsonEditor）
