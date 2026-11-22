# 複製自動換 ID、文字自動建立、分割視窗 — 實作計畫

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 複製／範本新增時自動換掉含舊 ID 的值並建立對應文字；主畫面可直接改文字；主視窗可左右分割顯示兩個 JSON。

**Architecture:** 換 ID 規則放無 Qt 的 `copy_rename.py`；跨檔文字讀寫放無 Qt 的 `text_store.py`，由 App 建立後經 `shared_state()["hooks"]` 交給所有 manager；UI（預覽視窗、文字框、分割窗格）留在 `main.py`。

**Tech Stack:** Python 3 / PySide6 / pandas；測試為 `.venv/Scripts/python.exe tests/xxx.py`（純 assert，非 pytest）。

**Spec:** `docs/superpowers/specs/2026-11-22-copy-rename-text-split-design.md`

## Global Constraints

- 完整詞比對：`(?<![A-Za-z0-9])` + `re.escape(old)` + `(?![A-Za-z0-9])`。
- 只處理型別 `string / text_ref / enum / array` 或未設型別的欄；`int / float / bool` 跳過；母表主鍵、子表外鍵跳過。
- 新文字內容＝來源 key 文字（找不到則空字串），插在來源文字列正後方；直接輸入建立的新 key 插在文字表最後。
- 新控件一律補 QSS（禁止原生亮白）；按鈕用 `_mk_btn`；圖示走 `_ti_icon`。
- 不在 tab 標題加徽章文字以外的識別用途（檔案列文字可加 ◧/◨，因檔案列以索引識別而非文字）。

## Review Focus

1. 舊 ID 是另一個 ID 的前綴（`Booty_1` vs `Booty_10`）→ 不換。→ Task 1 測試。
2. 數字主鍵（等級表 `5`）複製 → 數值欄不被換。→ Task 1 測試。
3. 文字檔同時開在分頁且已手動修改未存 → 自動建立寫入同一份資料、不覆蓋。→ Task 2 測試。
4. 文字檔的 TableEditor 已建立時被背景寫入 → 該編輯器的 `df` 必須同步（否則下次編輯覆蓋）。→ Task 2/4 測試。
5. 分割時關閉另一窗格正在顯示的檔案 → 兩窗格索引正確、不崩潰。→ Task 6 測試。

---

### Task 1: 換 ID 規則（copy_rename.py）

**Files:** Create `copy_rename.py`；Test `tests/test_copy_rename.py`

**Interfaces — Produces:**
- `@dataclass Change: scope: str ("" = 母表, 其餘 = 子表名), row: int (子表為複製列序號，母表 -1), col: str, old: str, new: str, text_ref: dict | None`
- `TEXT_TYPES = {"string","text_ref","enum","array"}`
- `plan_changes(master_row: dict, sub_rows: dict[str, list[dict]], old_id: str, new_id: str, master_cols_cfg: dict, sub_cols_cfg: dict[str, dict], skip_master: set[str], skip_sub: dict[str, set[str]]) -> list[Change]`
- `@dataclass TextPlan: change: Change, path: str (config 內原樣), key_col: str, val_col: str, src_key: str, new_key: str`
- `text_plans(changes: list[Change]) -> list[TextPlan]`（只取 text_ref 非 None 者；key_col/val_col 預設 TextID/TextContent）

- [ ] 測試：`Potion_Hp_01→Potion_Hp_05` 換 Name/Intro/FileName；`TM_Potion` 不換；`Booty_1` 不換 `TM_Booty_10_Name`；int 欄 `Lv="5"` 在 old_id=`5` 時不換；子表外鍵欄不出現在結果；text_plans 只對 text_ref 欄產生。
- [ ] 實作、跑測試通過、commit。

### Task 2: 文字檔服務（text_store.py）＋ manager 掛鉤

**Files:** Create `text_store.py`；Modify `json_data_manager.py`（`__init__`、`shared_state`、`get_ref_text`）；Test `tests/test_text_store.py`

**Interfaces — Produces:**
- `JsonDataManager.hooks: dict`（shared_state 帶 `"hooks"`；`get_ref_text` 若 `hooks.get("text_store")` 有開啟中的檔，從它讀）
- `class TextStore(find_open: Callable[[str], JsonDataManager|None], open_bg: Callable[[str], JsonDataManager|None], on_changed: Callable[[str], None] = lambda p: None)`
  - `resolve(abs_path, key_col, key, val_col) -> str | None`（None＝檔未開或 key 不存在由 `exists` 分辨）
  - `is_open(abs_path) -> bool`
  - `exists(abs_path, key_col, key) -> bool`
  - `set_text(abs_path, key_col, key, val_col, text, after_key: str | None = None, source: str | None = None) -> bool`：key 存在則改值、不存在則插列（after_key 存在→其後，否則表尾）；設 `dirty`；記錄 `source → abs_path` 連帶關係；呼叫 `on_changed(abs_path)`。
  - `linked_dirty(source_path) -> list[str]`（回傳仍 dirty 的連帶文字檔）

- [ ] 測試：未開檔 → `set_text` 呼叫 `open_bg` 後寫入；已開檔已有未存修改 → 寫入同一 manager、原修改仍在；`after_key` 插入位置；`linked_dirty`；manager `get_ref_text` 對已開檔回傳記憶體值（含未存修改）。
- [ ] 實作、測試通過、commit。

### Task 3: 複製／範本新增接上換 ID＋文字建立＋預覽視窗

**Files:** Modify `main.py`（`TableEditor.copy_master_item`、`_create_from_template`，新增 `RenamePreviewDialog`、`TableEditor._apply_copy_rename`）；Test `tests/test_copy_rename_ui.py`

**Interfaces:**
- Consumes：Task 1 `plan_changes / text_plans`、Task 2 `TextStore.set_text / resolve`。
- Produces：`TableEditor.rename_confirm`（類別屬性，`Callable[[QWidget, list[Change], list[TextPlan]], tuple[list[Change], list[TextPlan]] | None]`；預設開 `RenamePreviewDialog`，None＝取消）；測試以替身覆寫。
- 文字檔路徑：相對路徑以目前 JSON 所在資料夾解析（同 `_update_ref_label`）。

- [ ] 測試：Item＋ItemText＋CommonText 暫存檔，複製 `Potion_Hp_01→Potion_Hp_05` 後母列 Name/Intro/FileName、子表 CodeID 正確；ItemText 新增兩列在來源列之後、內容相同；CommonText 無新增；替身回傳「全部不換」→ 只換主鍵、無文字；回傳 None → 不建立；範本新增同樣生效。
- [ ] 實作（無候選時不跳窗；取消欄位時其 TextPlan 一併排除）、測試通過、commit。

### Task 4: 欄位編輯器直接改文字＋共用提示

**Files:** Modify `main.py`（`FieldEditorWidget` text_ref 區塊、`load_row`、`refresh_ref_labels`、`_update_ref_label`）；Test `tests/test_text_inline_ui.py`

**Interfaces:** `_ref_labels` 改為 `_ref_boxes: dict[col, QTextEdit]`＋`_ref_shared: dict[col, QLabel]`；編輯時 `TextStore.set_text(..., source=目前 JSON 路徑)`。

- [ ] 測試：改文字框 → ItemText manager 該列值改變、dirty；key 不存在時輸入 → 表尾新增；`TM_Potion` 被 3 列使用時共用標籤顯示「共用 3 筆」；load_row 不觸發寫入。
- [ ] 實作、測試通過、commit。

### Task 5: 存檔連帶文字檔＋背景開檔、編輯器同步

**Files:** Modify `main.py`（`App.__init__` 建 TextStore、`save_file` 改 `_save_doc(doc, then)`、新增 `_find_open_mgr / _open_doc_background / _on_text_changed`）

- `_open_doc_background(path)`：同步 `load_json`、`_add_document(mgr, activate=False)`。
- `_on_text_changed(path)`：該 doc 已建立的 TableEditor 呼叫 `_reload_all(...)` 保持目前選取，並 `_refresh_all_ref_displays()`、更新檔案列 `*`。
- 存檔：主檔存完 → 依序存 `linked_dirty`，各自跑驗證閘門。
- [ ] offscreen 測試（加在 test_text_inline_ui.py）：App 開 Item.json → 複製 → ItemText 以背景分頁出現且 dirty → save → 兩檔皆寫入、重開無損。
- [ ] 實作、測試通過、commit。

### Task 6: 分割視窗

**Files:** Modify `main.py`（App `_setup_content`、`_active` 改屬性、`_switch_doc`、`_close_doc`、`_add_document`、頂列按鈕）；Test `tests/test_split_view_ui.py`

**Interfaces:** `App._panes: list[_Pane]`（`_Pane(frame, stack, doc: int)`）、`App._active_pane: int`、`App.toggle_split()`、`App._active` 屬性 getter/setter 映射到作用中窗格的 doc。

- [ ] 測試：開 3 檔 → 分割 → 右窗格顯示非左邊檔；點左邊顯示中的檔案於右窗格作用時 → 對調；關閉右窗格的檔案 → 右窗格補另一檔；只開 1 檔分割 → 右邊提示；關分割 → 只剩左窗格、檔案仍開；Ctrl+S 存作用中窗格的檔。
- [ ] 實作、測試通過、commit。

### Task 7: 全部測試、實際資料、截圖、打包

- [ ] 跑 `tests/` 全部既有＋新測試。
- [ ] 實際載入遊戲 Item.json（複製到暫存資料夾）複製 `Potion_Hp_01`、確認 ItemText、存檔重開無損。
- [ ] `QT_QPA_PLATFORM=windows` 截圖預覽視窗、文字框、分割畫面。
- [ ] 更新 CLAUDE.md 功能說明；跑 `JsonEditor.bat` 部署；commit。
