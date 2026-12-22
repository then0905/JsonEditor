# SkillExcelEditor (JsonEditor) — 開發規範

## 專案概述
- **PySide6 (Qt)** 製作的暗色主題遊戲資料編輯器；後端編輯的是 **JSON** 檔（早期的 CTk/tk + Excel 版本已淘汰）。
- 關鍵檔案：
  - `main.py` — 全部 UI（App 視窗、TableEditor、欄位編輯器、子表 model/view、配置視窗、驗證規則視窗、打包入口）。
  - `json_data_manager.py` — 資料層 `JsonDataManager`（載入/儲存 JSON、欄位/子表增刪改、健檢）。
  - `validation.py` — 資料驗證規則引擎（無 Qt 依賴；規則模型、AST 白名單表達式、增量重驗）。
  - `data_manager.py` — 舊的 Excel/openpyxl 資料層（目前主程式未使用，保留參考）。
  - `config.json` — 以「JSON 檔的正規化絕對路徑」為 key 的設定檔（每個資料檔一份設定）。
  - `assets/tabler-icons.ttf` — 內建的 Tabler 圖示字型（工具列圖示用，須隨打包帶上）。
- 開發目標：穩定、流暢、生產品質（零 bug、零 UI 卡頓）。

---

## 資料模型（兩層，務必理解）
載入 `.json` 後（見 `JsonDataManager.load_json`）：
- 頂層是「物件陣列」→ 每筆是一列母表資料，存進 `tables[表名]`（pandas DataFrame，全字串）。
- 母表某欄若是 **array-of-objects** → 抽成子表，存進 `sub_tables["母表名.欄位名"]`，並注入 FK 欄（= 母表 `primary_key`）。
- 母表某欄若是 **array-of-primitives** → 以逗號合併成字串顯示。
- **目前只支援兩層**（母表 + 一層子表）；子表列裡再包 array-of-objects 不被支援。
- 儲存（`save_json`）會把子表依 FK 重組回各母表記錄的巢狀陣列；注入的 FK 欄預設不輸出（見 `_sub_fk_is_data`）。
- 沒有資料的子表靠 config 定義在重載時重建（`load_json` 尾段），避免空子表消失。

### config 結構（每個資料檔）
```
{ "<json路徑>": { "<表名>": {
    "primary_key": ..., "classification_key": ...,
    "use_icon": bool, "image_path"/"image_preview": ...,
    "text_ref_source": {json_path,key_col,val_col},
    "columns": { "<欄>": {"type","note","options","suggest_from"} },
    "sub_tables": { "<子表>": {"foreign_key","note","columns":{...}} }
} } }
```
欄位 `type`：`string / int / float / bool / enum / array / text_ref`。
`note` 會在欄位標題 / 子表分頁標題 hover 時顯示；子表的 `note` 在「配置設定」視窗每張子表底下編輯。

### 資料驗證規則（validations）
- 每張母表 config 下的 `validations` 陣列（規則結構見 `validation.normalize_rule` 與
  `docs/superpowers/specs/2026-07-12-validation-rules-design.md`）。
- 語意：`when` 成立而 `then` 不成立 → 違規；`when` 留空 = 每列都檢查 `then`。
  `scope: ""`=母表、`"子表名"`=子表；子表規則可用 `master.欄位`，母表規則可下子表聚合條件
  （builder 的 `{"agg": …}` 或 expr 的 `any_sub()/count_sub()`）。
- 引擎掛在 `manager.validator`（`ValidationEngine`）：`load_json` 尾端 `reload()` 全量驗證、
  `update_cell` 觸發 `on_cell_edited` 增量重驗（改 PK/FK 會整表重驗）；列增刪/搬移後 UI 端呼叫
  `validate_table()`（見 `_reload_all` / `_refresh_sub_tables(revalidate=True)`）。
- 上色：子表格背景（規則色 alpha 120，優先於 dirty 黃）、母表欄位編輯器邊框＋標籤、
  項目卡片右上小點（紅=error/黃=warn）、子表分頁標題轉紅＋tooltip 計數。
- 存檔閘門：`save_file` 先 `validate_all()`；error 擋存檔、warn 可「仍要儲存」，
  清單點擊經 `navigate_to` 跳到違規儲存格。關閉程式的批次儲存**不**過閘門。
- 表達式安全：`SafeExpr` 只允許比較/布林/四則/白名單函式，`ast` 驗證後自行遞迴求值，
  絕不走 eval/exec；新增白名單函式要同時改 `_ALLOWED_FUNC_NAMES` 與 `_RowCtx.call`。
- 測試：`tests/test_validation.py`（引擎、免 Qt）、`tests/test_validation_ui.py`（offscreen UI）。

### 欄位綁定（field_bindings）
- 每母表 config 下 `field_bindings:{scope:{enabled,driver,groups:{值:[欄位]}}}`（scope ""=母表）；
  引擎在 `field_binding.py`（`manager.binding`，無 Qt）。設定 UI 在驗證視窗第二分頁（勾選矩陣）。
- 語意：沒被任何 group 提到的欄位＝共用（永遠顯示）；driver/FK/PK 永遠顯示；
  資料值沒設定 group → 該列全顯示。**只控制顯示/鎖定，值一律不動**（使用者決策 B）。
- 呈現：母表表單隱藏欄位區塊；子表「聯集隱欄」（目前這筆母資料所有列的相關欄位聯集，
  `SubTablePanel.apply_column_binding`）＋不相關格灰化鎖定（model flags/data）。
- 驗證整合：違規標記跳過不相關格（`_validate_rule_row` 過濾），全不相關則整筆不記。
- 測試：`tests/test_field_binding.py`、`tests/test_field_binding_ui.py`。

### 複製換 ID＋文字自動建立（copy_rename / text_store）
- 複製項目（含子表列，插在來源正後方；`TableEditor._clone_item`）→ `copy_rename.plan_changes` 找出含舊 ID 的值（完整詞比對、
  只看 string/text_ref/enum/array 欄、跳過主鍵與子表外鍵）→ `RenamePreviewDialog` 勾選。
  測試用 `TableEditor.rename_confirm` 換掉對話框。
- 被換掉的 text_ref 欄位 → 在文字檔建立新 key（內容複製來源文字、插在來源列之後）；
  新 key 已存在就不建。共用文字（沒被換 ID 的）不會被複製。
- `TextStore`（`text_store.py`，App 建立，經 `manager.hooks["text_store"]` 共享）：
  文字檔已開在分頁 → 寫進那份記憶體資料；沒開 → 背景開成分頁（不切過去）。
  `get_ref_text` 對已開的文字檔讀記憶體（含未存修改）。寫入後 App `_on_text_changed`
  同步該文字檔已建立的編輯器（插列會換 df → `_reload_all`）。
- 欄位表單的 text_ref：下方文字框可直接改（停 400ms 寫入，存檔前 `flush_ref_text`），
  key 找不到時輸入即建立（表尾）；同 key 被多列使用時顯示「共用 N 筆」。
- 存檔：主檔存完後 `_save_linked_texts` 連同被它帶動且未存的文字檔一起存
  （文字檔有驗證 error 則跳過並提示）。
- 背景執行緒一律經 `App._keep_thread` 保留參考到 `finished`，否則 done 後放掉參考
  會讓 QThread 在執行中被銷毀而閃退（0xC0000409）。

### 分割視窗
- 頂列分割按鈕 `toggle_split()`；`_panes`（左右兩個 `_Pane`：frame＋stack＋placeholder＋doc）。
  沒顯示的分頁元件停在隱藏的 `_park`。檔案列仍一條、索引對齊 `_docs`，
  點檔案 = 放進作用中窗格（`_active_pane`，滑鼠按哪邊哪邊就作用中，App eventFilter）；
  點到另一邊正在顯示的檔案 → 左右對調。分割時檔名前加「左｜」「右｜」。
- `self._active` 仍是「作用中檔案索引」的一般整數；操作非作用中檔案用 `_ensure_editor_for(doc)`。
- 同一個檔案不會同時出現在兩邊（每個檔案只有一組分頁元件／編輯器）。

### 多視窗（分頁拖出）
- 每個視窗都是完整的 `App`；`App._windows` 是所有開著的視窗。拖出來的用 `App(shared_from=原視窗)` 建，
  共用 `_shared`（config／最近檔案／文字快取／hooks）與同一個 `TextStore`。
- TextStore 回呼是跨視窗的靜態方法（`_find_open_any` / `_open_bg_any` / `_text_changed_any`），
  文字檔開在別的視窗也找得到，不會重複開；`_save_linked_texts` 用 `_doc_anywhere` 跨視窗存。
- `move_doc_to_window(i, target=None, pos=None)`：`_remove_doc(i)`（關檔共用的結構移除，不問存檔）
  → 目標視窗 `_add_document(manager)`；編輯器在新視窗重建，資料與 dirty 留在 manager。副視窗變空就關。
- 拖曳在 App 的全域 eventFilter（`_tab_drag_event`）：檔案列或任一檔案的表/筆記分頁列，拖離分頁列
  `DRAG_OUT_PX` 外放開 → `_drop_tab`；`_window_at(螢幕座標)` 判斷放在哪個視窗（自己＝不動）。
- 筆記浮動視窗是**無父物件**的 `QDialog(None, Qt.Window|MinMax|Close)`（才有工作列、能 Windows 左右半邊排版），
  所以 closeEvent／移檔前一定要 `_close_all_note_floats()`。新視窗位置用 `_place_on_screen`（先 show 才量得到外框）。
- 項目工具列寬度不夠（例如分割）時，`_fit_action_bar` 從右邊按鈕開始改成只留圖示；
  連只留圖示都放不下 → 整組按鈕（`_btn_box`）移到第二列 `_action_row2`。改按鈕文字後要
  `box.updateGeometry()`，否則外層版面用快取的舊尺寸判斷。

### 查文字（text_lookup.py）
- string／enum 欄可選填 config `text_lookup:{json_path, key_col, val_col, key_prefix}`，key = 前綴＋值
  （例：Job=Sword、前綴 TM_ → JobText 的 TM_Sword）。**型別不變、唯讀**，不寫死任何前綴或檔名。
- `lookup_spec(col_cfg)` 統一 text_ref（前綴空）與 text_lookup；`lookup_key(spec, 值)`。
- 表單：值下方「文字：…」／黃字「找不到文字（key）」，多選隱藏；配置視窗每欄「查文字…」按鈕展開設定列。
- 對照補齊來源欄有設 → `{欄}` 與插入按鈕範例都用查到的文字。子表格子尚未顯示。

### 對照補齊（fill_rules / fill_apply）
- 規則存表級 config `fill_rules:[{name, base_pk, source_path, source_table, id_pattern,
  text_patterns:{欄:樣式}, field_patterns:{欄:樣式}}]`；`source_path` 相對目標 JSON。
- `fill_rules.py`（純邏輯）：`{欄位}` 代換 `render`、反推 `reverse`、
  `plan_fill` 分出 還缺／已存在／多出來（只列不刪）。**不可寫死任何表名或欄位名**。
- `fill_apply.FillJob`（manager/pandas）：從底稿深拷貝母列＋子表列 → 兩段整字換 ID
  （底稿 ID→新 ID；底稿反推出的來源 ID→新來源 ID）→ `field_patterns` 直接覆蓋 →
  文字：有 `text_patterns` 就用（`{欄}` 若在來源是 text_ref 會換成解析後文字，找不到退回原始值並標黃），
  否則照抄底稿文字。母列一次插在底稿後、文字依欄分組 `TextStore.set_texts` 一次寫。
- UI：`FillRuleDialog`（① 底稿＋來源 ② 「新資料每一格」表單 ③ 預覽勾選）；`TableEditor.fill_preview /
  apply_fill / save_fill_rule`。581 筆實測 0.1 秒（含畫面重載約 1.2 秒）。
  - **使用者不懂佔位符**：表單每欄一格、全部都是「填值」；灰字＝底稿現值、空白＝照底稿；右邊即時
    「→ 結果」（範例列＝預覽點的那列／第一筆還缺的／來源第一列）；⚠＝空白格被自動換了 ID。
    上方白話教學＋「放入來源的值」按鈕（顯示「欄 例 範例值」，插入 `{欄}` 到最後聚焦格）。
  - `fill_form.py`（純邏輯）：`column_kinds` 分 pk／text（底稿 key 含底稿 ID）／shared（共用 key，
    **不給填**）／value；`rule_to_cells`、`cells_to_rule` 對應到不變的 config 格式；`cell_errors`。
  - 某格 `{打錯}` → 只那格紅字，範例結果與預覽用「拿掉錯格」的規則照算；建立按鈕停用並寫「先修正紅字」。
  - `FillJob` 表單查詢：`base_text`、`src_sample`、`example_item`、`column_results`、`details`；
    有底稿就載入（即使規則有錯），表單才能顯示底稿現值。
- 範本（`templates`）已併入：工具列與右鍵不再顯示，config 保留不刪；`_create_from_template` 留作相容。

### 快速複製（Ctrl+D）
- `App` 層級快捷鍵轉給作用中編輯器 `TableEditor.quick_copy`（卡片清單是 NoFocus，掛在編輯器上會失效）。
- 新 ID = `copy_rename.increment_id`（尾碼 +1、保留位數、遇到已存在繼續加）；結尾非數字退回輸入流程。
- 預覽視窗可勾「這次開啟期間不再詢問」→ `TableEditor._rename_memory` 記住勾選的 (scope, col)。

### 條件過濾
- `row_filter.py`（純邏輯）：條件 `(欄, 值, 是否陣列欄)`；陣列欄（config array 或值含逗號）用「包含」，
  其他欄字串相等；多條件＝而且。`TableEditor._conds` 只在記憶體。
- `_load_item_list` 在分類、搜尋之後再套用；目前項目被濾掉 → `_clear_form()`。

### 多選一起改
- 卡片 Ctrl/Shift 選 ≥2 筆 → `_enter_multi`：表單 `load_multi`（相同值顯示、不同值「（多個值）」，
  主鍵與文字內容框唯讀，子表區隱藏）。批次模式下 `field_changed` 被攔下改成 `note_pending`，
  文字類欄位失焦才發 `multi_commit` → 確認（`TableEditor.multi_confirm` 可換替身）→ 每列 `update_cell`。
  換選取時未送出的值直接丟棄。多選時「刪除」刪全部選取。

### 照規律填值（series_fill.py）
- 子表數值欄一次填等差／等比：子表右鍵「照規律填這一欄…」或「欄位 ▾ ▸ 照規律填值…」→ `TableEditor.open_series_fill(col)`。
  選 ≥2 列只填選取，否則填這一筆的全部子表列（`series_fill_targets()`）。通用功能，不寫死表名欄名。
- `series_fill.py`（無 Qt）：`series(start, op, step, count, decimals)`（Decimal、五就進位）、`plan`、`numeric_columns`
  （設定 int/float 的欄；沒設型別的要「有值且全是數字」）、`guess`（從現值猜起始與間隔）。
- `SeriesFillDialog`：句子式＋即時預覽「現在→改成」；int 欄小數位鎖 0；被欄位綁定鎖住的列略過且數列不跳號。
  套用走 `apply_series_fill` → 逐格 `manager.update_cell`（進驗證、dirty；值沒變不重寫）。`TableEditor.series_fill_confirm` 可換替身。
- 編輯器沒有復原機制，這個功能靠預覽把關。測試：`tests/test_series_fill.py`、`test_series_fill_ui.py`。

### 擴充（插件主機 plugin_host.py）與 HLO 技能說明公式化
- **編輯器本體不認得任何擴充**（`tests/test_plugin_host.py` 檢查 main.py / json_data_manager.py / plugin_host.py 不出現 hlo）。
  `plugin_host.get_host()` 啟動時掃 `plugins/<id>/`（打包版在 exe 旁邊，原始檔、不編進 exe），
  有 `plugin.json`（name / version / description / enabled）的才算擴充；enabled 的 import 後呼叫 `register(api)`。
- API：`api.add_action(文字, run(editor), when=條件(editor), icon=, tip=)`、`api.on_cell_changed(fn(manager, 表, 列, 欄, 值))`、
  `api.plugin_id` / `api.plugin_dir`。`TableEditor` 動作列迴圈後問 `get_host().actions_for(self)`；
  App 第一個視窗把 `host.dispatch_cell_changed` 掛到資料層 `hooks["cell_changed"]`。
- 載入／when／按鈕執行／監聽出錯一律攔下（狀態列紅字、🧩 清單顯示「載入失敗：原因」），註冊到一半的按鈕不留。
  模組名＝資料夾名，和已有模組同名會拒絕載入。`更多 ▸ 擴充` 開 `PluginsDialog`：清單、勾選啟用（改 plugin.json，重開生效）。
- 打包：`JsonEditor.bat` 不再 `--include-package=plugins`，改 `--include-module=html,…`（擴充會用、主程式沒用到的標準模組要明確帶），
  部署時主程式 `/MIR /XD plugins`、再把 `plugins/` 複製到 `%DEPLOY%\plugins`（不刪部署版裡自己放的擴充）。
  驗證打包版：`JsonEditor.exe --check-plugins out.json`（載入並 import 每個子模組，寫結果後結束）。
- HLO 擴充 `plugins/hlo_skill_intro/`：`__init__.register` 掛「說明公式化系統」「說明公式化健檢」（when＝`skill_shape`）與 `intro_sync.on_cell_changed`；
  `intro_rules.py`（詞庫＋組合、`tokenize`、`compose`）、`intro_apply.py`（只補不蓋、對帳）、`intro_placeholders.py`、
  拆詞引擎的判斷：敘述句（整句沒有認得的詞）另列 `narrative`、不算落差；目標數先看同一句再沿用前一句；句中「在N秒內」只管那一句；整句只剩數字才給緊接上一句；條件 Extra `_Scope=Effect` 給後面的效果；組合 Status `@詞類.Key` 取詞的 Extra；規則檔「整招規則」表用技能母列（`compose(text, rules, master)`）。
  `intro_sync.py`、`intro_fill.py`（從 Data 補數字到說明：規則檔「數值寫法」表、名稱前／句尾、數字取代「程度」詞）、`intro_ui.py`、`settings.py`。測試 import 時把 `plugins/` 加進 sys.path、用 `hlo_skill_intro.xxx`。
- 適用判斷 `skill_shape`：Intro 欄是 text_ref ＋ 有 `SkillOperationDataList` 子表（不寫死檔名）。
- 規則檔 `plugins/hlo_skill_intro/SkillIntroRules.json`＝`{"詞庫": [...], "組合": [...]}` 兩張表（用編輯器本身維護；舊的單表片語格式會報錯）；路徑存全域
  config `_plugins.hlo.rules_path`（repo 那份優先：部署版旁邊的副本每次部署會被蓋掉）。
  第一次用時 `settings.seed_rules_config` 幫規則檔建編輯器設定（依 Kind 分類、Kind enum、各欄 note），已有設定不動。
- intro_ui 不 `import main`（主程式以 `__main__` 執行會載第二份），改用 `sys.modules[type(editor).__module__]`
  取 `APP_QSS/_C/_mk_btn`。
- 說明數值佔位符 `{顯示:參照}`（`intro_placeholders.py`）：說明公式化系統可把數字換成佔位符（`intro_apply.intro_refs/convert_intro`）；
  改 Data 自動同步說明（`intro_sync.py`）經插件主機的 `api.on_cell_changed` 收到通知。
- HLO 圖表擴充 `plugins/hlo_charts/`（唯讀）：「資料圖表」按鈕（when＝`charts_data.handles(表名)`），非模態 `ChartsWindow` 五頁
  （成長曲線、掉落總覽、強化曲線、抽卡機率、技能範圍）。`charts_calc.py`（純計算，檔頭列出每條規則在 3D 專案程式的出處）、
  `charts_data.py`（讀目前檔案同資料夾的兄弟 JSON＋文字表）、`charts_ui.py`（QPainter 自畫 `LineChart`／`BarList`／`ShapeView`，不用 QtCharts，打包不必多帶模組）。
  技能範圍頁在技能表開著時讀 `manager.tables` 記憶體值（含未存修改），每 400ms `sync_from_editor`。衍生數字只算程式確認過的，其餘不算。
  測試 `test_charts_calc.py`、`test_charts_data.py`（含真實資料只讀對照）、`test_charts_ui.py`。說明在 `docs/擴充說明/HLO_資料圖表.md`。
- 使用說明分開：編輯器本體在 `docs/使用說明/`，擴充每個大功能一個檔在 `docs/擴充說明/`（不要寫回編輯器說明）。
- 測試：`tests/test_plugin_host.py`、`test_plugin_ui.py`（插件主機）、`test_intro_rules.py`、`test_intro_apply.py`、`test_intro_placeholders.py`、`test_intro_sync.py`、
  `test_intro_ui.py`（offscreen）、`test_intro_real_data.py`（真實 3D 資料對帳，只讀；印出涵蓋率與沒認出排行）。

---

## UI 結構
- `App(QMainWindow)`：頂列只有一列（高 50px）：標誌、檔案分頁 `_file_bar`、＋、同步狀態、搜尋、健檢、驗證規則、分割、`更多 ▾`、儲存。
  少用的動作放 `更多`（`App._more_menu`，`_build_more_menu()` 建：開啟、新建、最近開啟、匯出 Excel、筆記、配置設定、擴充），新的少用動作加在這裡、不要往頂列塞按鈕。
  下面每個母表一個 `QTabWidget` 分頁。
- `TableEditor`：左＝分類清單（依 `classification_key`）、中＝項目清單、右＝欄位編輯器（上）＋子表 `QTabWidget`（下，含「跳到子表」下拉）。
- 子表 model/view：`SubTableModel` / `QTableView`（`headerData` 回傳 `note` 當 ToolTip）。

### 樣式與按鈕慣例
- 全域樣式 `APP_QSS`，配色字典 `_C`（顏色一律取 `_C`，不要另寫色碼或 `QColor(0x.., ..)`）。
- 底色三階：`bg`（視窗底）→ `panel`（分區面板）→ `card`（面板上的卡片）；`cardH` 給滑過／選取。
- 主色只有一個 `accent`；放在主色底上的字用 `_C_ON_ACCENT`（深色，不用白字）。用 `selection-background-color: accent` 時要一起給 `selection-color`。
- 按鈕用 `_mk_btn(text, role, icon=...)`。實心填色只有 `primary`，一個畫面一顆（主視窗是「儲存」）；其餘都是透明底＋細框：
  - `success`：新增類動作（淡主色字）。
  - `danger`：刪除類動作（紅字）。
  - `ghost` 或不給：其他次要動作（灰字）。
- 不畫分隔線：分區靠底色、圓角與間距；`_hsep()` / `_vsep()` 只是透明空隙，分割把手也是透明的。
- 介面標籤用中文小字（例：分類、子表、JSON 預覽），不用英文大寫；ID 不用等寬字（等寬只給 JSON／程式碼區塊）。
- 容器要上底色時，樣式一定帶選擇器（`QWidget#名稱 { ... }`），裸樣式會蓋掉裡面所有按鈕與輸入框。
- 擴充按鈕不可自帶底色：一律 `ghost`，`api.add_action(color=)` 只影響圖示顏色。
- 圖示用 `_ti_icon(name, color)`：把 Tabler 字型字符渲染成 `QIcon`（標籤仍用一般 CJK 字型）。新圖示要先在 `_TI_HEX` 補 codepoint。
- 上下移／複製等次要動作用純圖示＋tooltip。
- 結構操作收進 `欄位 ▾`、`子表 ▾` 下拉，避免工具列無限變長。
- 改外觀後用 `python tools/shot_ui.py <json> <輸出資料夾> [第幾筆]` 截圖比對（`--size`、`--split`、`--time` 見檔頭），測試是 `tests/test_theme_ui.py`。

---

## 開發注意
- 重建子表分頁（`_build_sub_tabs`）後會跳回第一個分頁；增/改欄位後要 `_select_sub_tab(tab_name)` 留在原分頁。
- 改 config 結構後呼叫 `manager.save_config()`；改完套用呼叫 `editor.reload_after_config()`。
- 載入/儲存走背景 `QThread`（`_LoadWorker`），完成後回主線程更新 UI。
- 查找一律用 dict/set 做 O(1)，避免迴圈線性掃描（見 `_search_index`、`_ref_dict`）。

---

## 打包與部署
- 雙擊 `JsonEditor.bat`：Nuitka `--standalone` → `nuitka_dist\main.dist\` → robocopy 部署到 `C:\Users\USER\Desktop\JsonEditor\JsonEditor`。
- **務必**帶上資料檔：`--include-data-files=assets/tabler-icons.ttf=assets/tabler-icons.ttf`（沒帶圖示會消失）。
- 專案路徑含中文「工具」，**必須**加 `--experimental=force-dependencies-pefile`，否則 Nuitka 依賴偵測會因編碼崩潰。
- 部署用 `robocopy /MIR /XF config.json`（config 是使用者設定，不覆蓋）；exit code < 8 皆為成功。

---

## 測試要求
- 新功能用生產級資料量（14+ sheets、1000+ rows）測試，確認無 UI 凍結。
- 切分類 → 選項目 → 子表行顯示正確、enum 下拉、bool checkbox 可用。
- 連結（text_ref）修改文字 → key 正確回寫。
- 存檔 → 重新載入 → 資料無損。
- 視窗縮放 → 母表/子表高度自適應。
