# 對照補齊／快速複製／多選編輯／條件過濾 Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 在 JsonEditor 加入通用的「對照補齊」、Ctrl+D 快速複製、卡片多選一起改、條件過濾，並把「範本」併進複製。

**Architecture:**
- 純邏輯放在無 Qt 的新模組，各自有 assert 測試：
  - `fill_rules.py`：規則代換、反推、缺／多／已存在的分類。
  - `row_filter.py`：條件比對、值計數。
  - `copy_rename.increment_id`：ID 尾碼 +1。
- `TextStore` 加批次寫入與「取得任一檔 manager」的 API，跨檔讀寫都走它。
- UI 改動集中在 `main.py` 的 `TableEditor`、`FieldEditorWidget`，以及新的 `FillRuleDialog`。

**Tech Stack:** Python 3、PySide6、pandas；測試是純 python assert 加 offscreen Qt 腳本（非 pytest）。

**Spec:** `docs/superpowers/specs/2026-11-22-batch-fill-filter-design.md`

## Global Constraints

- 不改遊戲 JSON 的格式與欄位；所有寫入都經過 manager（`update_cell`，或與 `_create_from_template` 相同的 DataFrame 插入流程）。寫入後要標 dirty、`validator.validate_table`、`_build_search_index`。
- 規則不寫死任何表名或欄位名。`fill_rules.py` 與 `row_filter.py` 不得出現 SkillBook、SkillData、Item 之類的字。
- config 新 key：`fill_rules`（表級陣列）。格式照設計文件，含 `name`、`base_pk`、`source_path`、`source_table`、`id_pattern`、`text_patterns`、`field_patterns`。
- `source_path` 是相對於目標 JSON 的路徑，用 `_ref_abs_path(manager, p)` 解析。
- 581 筆對照補齊從按「建立」到可操作：開發機 3 秒內。母列要一次 concat；文字一次寫入，只重建一次搜尋索引。
- UI：用 `_mk_btn`、`APP_QSS`、`_ti_icon`；新控件要補 QSS；不在子表 tab 標題加字（tab 標題被當識別字用）。
- 所有使用者可見文字用繁體中文。
- 測試照專案慣例：`QT_QPA_PLATFORM=offscreen .venv/Scripts/python.exe tests/<file>.py`；每個檔案結尾印 `N/N passed`，失敗時 exit 1。
- 改完要跑全部測試（`run_all` 腳本：逐一執行 `tests/test_*.py`），全過才能 commit。

## Review Focus

1. **底稿 ID 不符合規則形狀**（例如 `SkillBook_Sword_01` 對 `SkillBook_{SkillID}`）：仍然要能產生；只跳過「來源 ID 代換」，並在視窗顯示提示。不能拋例外。→ Task 1、Task 5 的測試。
2. **來源欄位值含 regex 特殊字元或空值**（例如 `Monster.Test(1)`、空字串）：反推與代換不能壞；來源 ID 為空的列要略過並計數。→ Task 1。
3. **目標表已有部分資料**：只補缺的；已存在的不覆蓋，包括已存在的文字 key。→ Task 1、Task 5。
4. **多選時切換選取或關檔，有未確認的批次修改**：不能默默寫入，也不能寫進錯的列。只在確認後、用確認當下的索引寫入。→ Task 7。
5. **過濾後清單是空的、或目前選中的項目被濾掉**：表單清空，不能還停在被濾掉的項目上讓人繼續改。→ Task 6。

---

### Task 1: fill_rules 引擎

**Files:**
- Create: `fill_rules.py`
- Test: `tests/test_fill_rules.py`

**Interfaces:**
- Produces:
  - `placeholders(pattern: str) -> list[str]`：依序回傳 `{X}` 的欄位名，不重複。
  - `render(pattern: str, values: dict) -> str`：`{X}` 換成 `str(values[X])`；缺欄位時拋 `KeyError(X)`。
  - `reverse(pattern: str, text: str) -> dict | None`：把 pattern 轉成具名群組正則（字面部分 `re.escape`，群組用 `(.+?)` 並整串錨定），比對成功時回傳 `{欄位: 值}`。
  - `@dataclass FillItem: new_id: str; src_id: str; src_row: dict`
  - `@dataclass FillPlan: missing: list[FillItem]; existing: list[str]; extra: list[str]; skipped_blank: int; base_src: dict | None; errors: list[str]`
  - `plan_fill(id_pattern: str, source_rows: list[dict], target_ids: list[str], base_pk: str) -> FillPlan`
    - `missing` 照來源順序。
    - `existing` 是已在目標的新 ID。
    - `extra` 是目標裡符合 pattern 形狀（`reverse` 不為 None）但來源算不出來的 ID。
    - `skipped_blank` 是 pattern 用到的欄位為空的來源列數。
    - `base_src` 是 `reverse(id_pattern, base_pk)`。
    - `errors` 列出 pattern 用到、但來源沒有的欄位名。
  - `render_text(pattern: str, src_row: dict, resolve: Callable[[str, str], str | None]) -> tuple[str, bool]`
    - 每個 `{X}` 先呼叫 `resolve(X, raw)` 取文字；回傳 None 時用 raw。
    - 回傳 `(文字, 是否有任何欄位退回原始值)`。

- [ ] **Step 1：寫失敗測試** `tests/test_fill_rules.py`，至少涵蓋：

```python
assert placeholders("SkillBook_{SkillID}") == ["SkillID"]
assert render("SkillBook_{SkillID}", {"SkillID": "Sword_2"}) == "SkillBook_Sword_2"
assert reverse("SkillBook_{SkillID}", "SkillBook_Sword_2") == {"SkillID": "Sword_2"}
assert reverse("SkillBook_{SkillID}", "Potion_Hp_01") is None
assert reverse("{A}_{B}", "x_y_z") is not None          # 多群組不拋例外
src = [{"SkillID": "Sword_1"}, {"SkillID": "Sword_2"}, {"SkillID": ""}, {"SkillID": "M.(1)"}]
p = plan_fill("SkillBook_{SkillID}", src, ["SkillBook_Sword_1", "SkillBook_Old_9", "Potion_1"], "SkillBook_Sword_01")
assert [i.new_id for i in p.missing] == ["SkillBook_Sword_2", "SkillBook_M.(1)"]
assert p.existing == ["SkillBook_Sword_1"] and p.extra == ["SkillBook_Old_9"]
assert p.skipped_blank == 1 and p.base_src == {"SkillID": "Sword_01"}
assert plan_fill("X_{Nope}", src, [], "X_1").errors == ["Nope"]
txt, fb = render_text("{Name}技能書", {"Name": "TM_S1"}, lambda c, v: "重擊" if v == "TM_S1" else None)
assert (txt, fb) == ("重擊技能書", False)
assert render_text("{Name}書", {"Name": "TM_S9"}, lambda c, v: None) == ("TM_S9書", True)
```

- [ ] **Step 2：執行測試**，預期 FAIL（ModuleNotFoundError）。
- [ ] **Step 3：實作 `fill_rules.py`**（無 Qt、無 pandas）。
- [ ] **Step 4：執行測試**，預期 `N/N passed`。
- [ ] **Step 5：Commit** `feat: 對照補齊規則引擎（fill_rules）`

### Task 2: TextStore 批次寫入與取得 manager

**Files:**
- Modify: `text_store.py`
- Test: `tests/test_text_store.py`（新增測試）

**Interfaces:**
- Produces:
  - `TextStore.manager_for(path) -> JsonDataManager | None`：已開就回傳那份，否則在背景開。
  - `TextStore.set_texts(path, key_col, val_col, items: list[tuple[str, str]], after_key=None, source=None) -> int`
    - 已存在的 key 不覆蓋，直接略過。
    - 新的列依序一次插在 `after_key` 後面（找不到 `after_key` 時插在表尾）。
    - 只呼叫一次 `_build_search_index`、`validate_table`、`on_changed`。
    - 回傳實際建立的筆數。

- [ ] **Step 1：寫失敗測試**
  - `test_set_texts_batch_inserts_after_and_skips_existing`：插入 3 筆，其中 1 筆已存在。斷言回傳 2、順序在 after_key 之後、`on_changed` 只被呼叫 1 次。
  - `test_manager_for_opens_background_once`：同一路徑呼叫兩次，只觸發一次 open_bg。
- [ ] **Step 2：執行測試**，預期 FAIL。
- [ ] **Step 3：實作。**
- [ ] **Step 4：執行測試**，預期全過。
- [ ] **Step 5：Commit** `feat: TextStore 批次寫入文字、取得任一檔 manager`

### Task 3: 複製含子表列、拿掉範本 UI

**Files:**
- Modify: `main.py`（`TableEditor.copy_master_item`、`_setup_ui` 工具列、`_item_ctx_menu`、`_load_item_list` 的 ⭐ 標記）
- Test: `tests/test_copy_rename_ui.py`

**Interfaces:**
- Produces: `TableEditor._clone_item(src_idx: int, new_id: str, confirm=True) -> int | None`
  - 深拷貝母列＋所有子表列（子表 FK 換成 new_id），走 `_confirm_copy_rename`（confirm=False 時不跳預覽，直接採用全部候選）。
  - 新列插在來源列正後方，並建立文字。
  - 回傳新列的 df index；取消時回傳 None。
  - 這段由 `_create_from_template` 現有的拷貝邏輯抽出來；`_create_from_template` 改成呼叫它（保留，讓舊測試繼續有效）。
- `copy_master_item` 改成：輸入 ID → `_clone_item` → 選中新項目（分類切換沿用剛修好的邏輯）。

- [ ] **Step 1：寫失敗測試**
  - `test_copy_includes_sub_rows_after_source`：複製 Potion_Hp_01 → Potion_Hp_07。斷言子表多一列且 FK＝Potion_Hp_07、Memo 換成新 ID；新母列的位置＝來源位置 +1。
  - `test_template_button_removed`：工具列文字清單不含「範本」。
- [ ] **Step 2：執行測試**，預期 FAIL。
- [ ] **Step 3：實作。**
  - 拿掉工具列的「範本」按鈕，`_action_btns` 跟著少一個。
  - 拿掉右鍵選單的「設為範本／移除範本」。
  - 拿掉卡片上的 ⭐ 前綴。
  - config 的 `templates` 不動。
- [ ] **Step 4：跑本檔與 `tests/test_templates.py`**，預期全過。
- [ ] **Step 5：Commit** `feat: 複製也複製子表列並插在來源後；移除範本按鈕`

### Task 4: Ctrl+D 快速複製

**Files:**
- Modify: `copy_rename.py`（`increment_id`）、`main.py`（`TableEditor.quick_copy`、快捷鍵、右鍵「快速複製」、`RenamePreviewDialog` 加「不再詢問」勾選）
- Test: `tests/test_copy_rename.py`、`tests/test_copy_rename_ui.py`

**Interfaces:**
- Consumes: Task 3 的 `_clone_item`。
- Produces:
  - `increment_id(old: str, existing: set[str]) -> str | None`
    - 最後一段連續數字 +1，保留位數（溢位時位數照實際增加）。
    - 已存在就繼續加，直到找到空的。
    - 結尾不是數字時回傳 None。
  - `TableEditor.quick_copy()`
    - 對每個選取項目依清單順序各做一次 `_clone_item`；`increment_id` 為 None 的項目退回 `copy_master_item` 的輸入流程。
    - 最後選中最後一筆新項目。
  - `RenamePreviewDialog` 新屬性 `remember: bool`（勾選框「這次開啟期間不再詢問」）。
    - TableEditor 存 `_rename_memory: dict | None`，內容是勾選了哪些 (scope, col) 與是否建立文字。
    - 有記憶時不跳視窗，直接照記憶套用。
    - `reload_after_config` 和重新開檔時清空。

- [ ] **Step 1：寫失敗測試**

```python
assert increment_id("Sword_01", set()) == "Sword_02"
assert increment_id("Booty_009", set()) == "Booty_010"
assert increment_id("A_99", set()) == "A_100"
assert increment_id("Sword_01", {"Sword_02", "Sword_03"}) == "Sword_04"
assert increment_id("Revive", set()) is None
```

  另外寫 UI 測試：
  - `test_quick_copy_increments_and_inserts_after`
  - `test_quick_copy_remember_skips_dialog`：第二次呼叫時 confirm 函式的呼叫次數不增加。
  - `test_quick_copy_multi_selection`：選 2 筆，各產生 1 筆。
- [ ] **Step 2：執行測試**，預期 FAIL。
- [ ] **Step 3：實作。** 快捷鍵掛在 TableEditor：`QAction(shortcut="Ctrl+D", shortcutContext=Qt.WidgetWithChildrenShortcut)`，只在卡片清單／表單有焦點時生效，不能搶走子表的 Ctrl+D。
- [ ] **Step 4：執行測試**，預期全過。
- [ ] **Step 5：Commit** `feat: Ctrl+D 快速複製（尾碼 +1、可記住換 ID 選擇）`

### Task 5: 對照補齊視窗與套用

**Files:**
- Modify: `main.py`
  - 新增 `FillRuleDialog(QDialog)`
  - `TableEditor`：工具列「對照補齊」按鈕、`_fill_menu`、`apply_fill`、`_fill_rules()`
- Test: 新增 `tests/test_fill_ui.py`

**Interfaces:**
- Consumes: Task 1 的 `plan_fill`、`render`、`render_text`、`reverse`；Task 2 的 `manager_for`、`set_texts`；Task 3 的 `_clone_item` 拷貝邏輯（這裡需要批次版，見下）。
- Produces:
  - `TableEditor._fill_rules() -> list`：config `fill_rules`，不存在時建立空陣列，做法同 `_templates()`。
  - `TableEditor.fill_preview(rule: dict) -> tuple[FillPlan, dict]`
    - 讀來源（用 `store.manager_for(_ref_abs_path(self.manager, rule["source_path"]))`；來源路徑等於自己時用 `self.manager`）。
    - 算出 plan，並為每個 missing 預先算好欄位值與文字。
    - dict 的內容：`{new_id: {"fields": {...}, "texts": {col: (text, fallback)}}}`。
  - `TableEditor.apply_fill(rule: dict, chosen_ids: list[str]) -> tuple[int, int]`：回傳（建立筆數，建立文字筆數）。演算法：
    1. 對每個新 ID：拷貝底稿母列與子表列（FK 換新 ID）。字串欄位做兩次整字代換：底稿 ID → 新 ID；如果 `base_src` 存在，再把底稿的來源 ID → 新的來源 ID（只對 pattern 用到的欄位）。欄位型別過濾與 `copy_rename.TEXT_TYPES` 相同；主鍵與 FK 不參與代換。`field_patterns` 的欄位直接用 `render` 的結果覆蓋，不參與代換。
    2. 所有新母列一次 concat，插在底稿正後方，照 chosen 順序；子表列各表一次 concat。
    3. 文字：用 `copy_rename.plan_changes` 加 `text_plans` 找出換了 key 的 text_ref 欄位。內容優先用 `text_patterns` 的 `render_text`，沒有規則時照抄底稿文字。依文字檔分組後呼叫一次 `set_texts(after_key=底稿的 key)`。
    4. 標 dirty、`_reload_all`，選中第一筆新項目，狀態列顯示「已補齊 N 筆（建立文字 M 筆）」。
  - `FillRuleDialog(parent, editor, rule: dict | None)`：
    - 上半部是規則表單：
      - 規則名稱、底稿（下拉：目標表主鍵）。
      - 來源檔：下拉列出目標 JSON 同資料夾的 `*.json`。來源表：下拉列出所選檔的表。
      - ID 規則、文字規則：目標表每個 text_ref 欄位一列輸入框。
      - 欄位規則：「＋加欄位」選目標母表欄位。
      - 「可用欄位」的按鈕列，點一下就在目前焦點的輸入框插入 `{欄}`。
    - 下半部是預覽：
      - 計數列（還缺／已存在／多出來的）。
      - QTableWidget，欄位是：勾選、新 ID、來源 ID、名稱（第一個文字規則的結果）、欄位規則的值。退回原始值的列標黃。
      - 「多出來的」用摺疊清單顯示。
    - 改規則後 300ms 重算預覽。`errors` 不為空時，欄位名標紅、建立鈕停用並顯示原因。
    - 按鈕：「儲存規則」（只存）、「取消」、「建立 N 筆」（先存規則再 `apply_fill`）。
    - 測試替身：類別屬性 `FillRuleDialog.exec_override`，用法同 `rename_confirm`。
  - 工具列「對照補齊」按鈕（圖示 `table-plus`；`_TI_HEX` 沒有的話先補 codepoint）。
    - 有規則時點按鈕跳選單：各規則加上「新增規則…」。
    - 沒有規則時直接開空白的 `FillRuleDialog`。

- [ ] **Step 1：寫失敗測試** `tests/test_fill_ui.py`。建一個小型環境：Item（含底稿 `Book_S1`，Name／Intro 是 text_ref → ItemText，FileName＝`Book_S1`，子表一列 Memo＝`learn S1`）、Skill.json（S1／S2／S3，Name 是 text_ref → SkillText）、SkillText、ItemText。規則：
  - `id_pattern`：`Book_{SkillID}`
  - `text_patterns`：`{"Name": "{Name}之書"}`
  - `field_patterns`：`{"FileName": "Book"}`

  測試項目：
  - `test_fill_creates_missing_in_source_order_after_base`：建立 Book_S2、Book_S3，位置緊接在底稿後。
  - `test_fill_replaces_base_src_in_strings`：子表 Memo＝`learn S2`，FK＝Book_S2。
  - `test_fill_field_pattern_overrides`：FileName＝`Book`。
  - `test_fill_text_from_source_and_fallback`：Name 文字＝「劍二之書」；SkillText 缺 S3 時＝`TM_S3_Name之書`，預覽標記 fallback＝True。Intro 照抄底稿文字。
  - `test_fill_skips_existing_and_existing_text_keys`：已存在的資料與文字 key 不覆蓋。
  - `test_fill_rule_saved_to_config`
  - `test_fill_same_file_source`：來源是 Item 自己。
  - `test_fill_base_not_matching_pattern`：底稿 ID 不符合規則形狀，仍然能產生、不拋例外。
  - `test_fill_581_perf`：用 3D 專案真實 `SkillData.json`、`SkillText.json`、`Item.json`、`ItemText.json` 的複本（路徑 `D:\HLO\HolyLand\engine\HLO\Assets\AddressablesAssets\Json`；不存在就 SKIP 並印出原因），規則 `SkillBook_{SkillID}`，斷言 `apply_fill` 耗時 < 3 秒並印出秒數。
- [ ] **Step 2：執行測試**，預期 FAIL。
- [ ] **Step 3：實作。**
- [ ] **Step 4：執行測試**，預期全過，並記錄效能秒數。
- [ ] **Step 5：用 windows 平台截圖看視窗**（3D 資料複本、規則同上）。確認暗色樣式、新控件沒有亮白底、預覽表可捲動。
- [ ] **Step 6：Commit** `feat: 對照補齊（規則存 config、預覽、批次建立含文字）`

### Task 6: 條件過濾

**Files:**
- Create: `row_filter.py`
- Modify: `main.py`（`TableEditor`：搜尋框旁「條件」按鈕、標籤列、計數標籤、`_load_item_list` 加過濾）
- Test: 新增 `tests/test_row_filter.py`、`tests/test_filter_ui.py`

**Interfaces:**
- Produces:
  - `split_multi(val) -> list[str]`：list 型別直接回傳；字串以 `,` 分割並 strip；空值回傳 `[]`。
  - `match(row: dict, conds: list[tuple[str, str, bool]]) -> bool`
    - cond 是 `(欄位, 值, 是否陣列欄)`。
    - 陣列欄：值在 `split_multi` 的結果裡就算符合。一般欄：`str(row[col]) == 值`。
    - 多個條件要全部符合。
  - `value_counts(values: list, is_array: bool) -> list[tuple[str, int]]`：依次數由多到少排序；次數相同時照字串排序。
  - `TableEditor._conds: list[tuple[str, str, bool]]`：每個 editor 各自一份，關檔時隨 editor 消失。
  - 陣列欄的判斷：config 型別是 `array`，或該欄有任一值含 `,`。
  - 「條件」按鈕：選單先選欄位（目標母表欄位），再跳出可搜尋的值清單（QListWidget＋搜尋框的小 QDialog）。text_ref 欄位的值顯示成 `key（文字）`。
  - 標籤：`QPushButton` 樣式的 chip，文字 `欄 ＝ 顯示值 ×`，點擊就移除該條件。
  - 計數標籤：`顯示 {n}／{total}`。
  - `_load_item_list` 在既有分類與搜尋過濾之後，再套用 `match`。目前選中的項目被濾掉時，清空表單（`current_master_idx = None`，表單顯示「— 請選擇項目 —」）。

- [ ] **Step 1：寫失敗測試**

```python
assert split_multi("MeleeATK, SingleTarget") == ["MeleeATK", "SingleTarget"]
rows = [{"Type": "A", "Tags": "x,y"}, {"Type": "B", "Tags": "y"}, {"Type": "A", "Tags": ""}]
assert [match(r, [("Type", "A", False)]) for r in rows] == [True, False, True]
assert [match(r, [("Tags", "y", True)]) for r in rows] == [True, True, False]
assert [match(r, [("Type", "A", False), ("Tags", "x", True)]) for r in rows] == [True, False, False]
assert value_counts(["x,y", "y", ""], True) == [("y", 2), ("x", 1)]
```

  另外寫 UI 測試：
  - `test_filter_chip_limits_cards_and_count`：卡片數與計數文字正確。
  - `test_filter_with_search_and_class`：三者是「而且」。
  - `test_filtered_out_selection_clears_form`
  - `test_remove_chip_restores`
- [ ] **Step 2：執行測試**，預期 FAIL。
- [ ] **Step 3：實作。**
- [ ] **Step 4：執行測試**，預期全過。
- [ ] **Step 5：截圖確認**標籤列在窄寬度（分割視窗）會換行、不會擠壞工具列。
- [ ] **Step 6：Commit** `feat: 條件過濾（欄位＝值標籤，可疊加，陣列欄用包含比對）`

### Task 7: 多選一起改

**Files:**
- Modify: `main.py`（`FieldEditorWidget`：`load_multi`、批次提交；`TableEditor`：選取變化時切換模式、確認寫入、多選刪除、子表區提示）
- Test: 新增 `tests/test_multi_edit_ui.py`

**Interfaces:**
- Produces:
  - `FieldEditorWidget.load_multi(rows: pandas.DataFrame, idxs: list[int])`
    - 各欄值相同時顯示該值；不同時清空並設 placeholder「（多個值）」。
    - 主鍵欄與 text_ref 文字框設為唯讀。
    - 設 `self._multi_idxs = idxs`。
  - `FieldEditorWidget.multi_commit = Signal(str, object)`
    - 批次模式下，欄位編輯完成時才發出：文字類欄位在失去焦點或按 Enter 時，bool／enum 在改變時。
    - 值沒變（仍是空的「多個值」）時不發。
    - 批次模式下不發 `field_changed`。
  - `TableEditor._on_selection_changed()`：選取數 ≥2 時進入批次模式。
    - 標題顯示「已選 N 筆」。
    - 子表區換成提示文字「多選時不編輯子表」。
    - 選回 1 筆時恢復一般模式（`_load_editor`）。
  - `TableEditor._on_multi_commit(col, value)`
    - 確認框「把 N 筆的 {col} 改成 {value}？」。
    - 確定後，對 `_multi_idxs` 每筆 `update_cell`，接著 `_refresh_validation_visuals`、`_load_item_list`（保留選取）。
    - 取消時把欄位顯示還原。
    - 測試替身：類別屬性 `multi_confirm`。
  - `delete_master_item` 在多選時刪除全部選到的（確認框寫出筆數）。
  - `current_master_idx` 在批次模式設為 None，避免一般編輯路徑寫到單一列。

- [ ] **Step 1：寫失敗測試**
  - `test_multi_shows_common_and_mixed`：Lv 相同時顯示值；Name 不同時是空的，placeholder 是「（多個值）」。
  - `test_multi_commit_updates_all_selected`：Price 改 20，三筆都變 20，dirty＝True。
  - `test_multi_commit_cancel_keeps_data`
  - `test_multi_pk_and_textbox_readonly`
  - `test_selection_change_before_commit_does_not_write`：改了值、還沒確認就換選取，資料不變。
  - `test_multi_delete_removes_all_selected`
- [ ] **Step 2：執行測試**，預期 FAIL。
- [ ] **Step 3：實作。**
- [ ] **Step 4：執行測試**，預期全過。
- [ ] **Step 5：截圖確認**批次模式的標題與「（多個值）」顯示清楚。
- [ ] **Step 6：Commit** `feat: 卡片多選一起改（多個值顯示、確認後批次寫入、多選刪除）`

### Task 8: 收尾：文件、整體驗證、部署

**Files:**
- Modify: `CLAUDE.md`（新增「對照補齊」「快速複製」「條件過濾」「多選編輯」小節；範本改為「舊 config 保留不顯示」）
- 遊戲 repo 的資料待修清單：在 `D:\HLO\HolyLand\engine\HLO` 找既有的資料待修清單；找不到時新建 `D:\HLO\HolyLand\engine\HLO\DATA_FIX_QUEUE.md`，記下「Item.json：`SkillBook_Sword_01` 改名為 `SkillBook_Sword_1`，以符合對照補齊規則 `SkillBook_{SkillID}`」。

- [ ] **Step 1：跑全部測試**，全過。
- [ ] **Step 2：用 3D 資料複本做整段實測並截圖**：
  - 對照補齊技能書 581 筆，看預覽與結果。
  - 條件「TypeID ＝ SkillBook」。
  - 多選 3 筆改 Price。
  - Ctrl+D。
  - 存檔後重新讀檔，確認原有資料無損、新增筆數正確。
- [ ] **Step 3：更新 CLAUDE.md**，commit `docs: 對照補齊／快速複製／過濾／多選 使用說明`。
- [ ] **Step 4：打包部署**：Nuitka 指令照 `JsonEditor.bat`，接著 robocopy `/MIR /XF config.json`。
  - 部署前檢查 JsonEditor.exe 是否在執行；在執行就不能強制關閉，要請使用者先關。
  - 部署後試開確認。
