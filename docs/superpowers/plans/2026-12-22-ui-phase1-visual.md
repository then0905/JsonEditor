# 介面改版 第 1 階段：外觀與頂列 Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 不動任何功能位置的前提下，把編輯器換成三階深灰、少線、單一主色的外觀，並把「標題列＋檔案分頁列」併成一列。

**Architecture:** 只改 `main.py` 的設計系統（`_C`、`APP_QSS`、`_mk_btn`、`_hsep`／`_vsep`／`_sec_lbl`）和 `App._setup_content` 的頂列；資料層、驗證、欄位綁定、擴充主機都不碰。新測試檔 `tests/test_theme_ui.py` 專門驗這一階段。

**Tech Stack:** Python 3、PySide6、既有的免 pytest 測試寫法（每個測試檔自己跑、結尾印 `N/N passed`）。

**Spec:** `docs/superpowers/specs/2026-12-22-ui-layout-redesign-design.md`（第 5.2 節、第 7 節的階段 1）。示意圖在 `docs/superpowers/specs/2026-12-22-ui-layout-redesign/`。

## Global Constraints

- 編輯器本體（`main.py`、`json_data_manager.py`、`plugin_host.py`）不得出現任何擴充或遊戲專用的字；`tests/test_plugin_host.py` 要繼續通過。
- 這一階段**不搬功能**：清單、表單、子表的結構和現在一樣，只換外觀。第 2 階段以後的東西（欄位格、零值收起、清單矮列、版面選擇）一律不做。
- 配色值照 spec 5.2：背景 `#16171B`、面板 `#1D1E24`、卡片 `#24262D`、選取 `#2A2C35`、主色 `#7C8CF8`、文字 `#E4E5E9`／`#8A8E99`／`#6F7380`。綠 `#10B981`、黃 `#EAB308`、紅 `#EF4444` 不變。
- 圓角：面板 12、卡片 10、輸入框與欄位 9、按鈕 8。
- 一個畫面最多一顆主色實心按鈕。
- 不加動畫。
- 每個測試檔的跑法：`QT_QPA_PLATFORM=offscreen PYTHONIOENCODING=utf-8 ./.venv/Scripts/python.exe tests/<檔名>.py`，工作目錄是 repo 根目錄。
- 全部測試的跑法（下面稱「整套」）：
  `for f in tests/test_*.py; do QT_QPA_PLATFORM=offscreen PYTHONIOENCODING=utf-8 ./.venv/Scripts/python.exe "$f" 2>&1 | tail -1 | sed "s|^|$f: |"; done`
  預期每行都是 `N/N passed`，唯一例外是 `tests/test_intro_write_real.py` 的 `505/529`（已知狀況，不屬於這份計畫）。
- 提交只在本機、不推送；一律 `git commit -m … -- <這個任務列的檔案>`，提交前先看 `git diff --cached` 是空的。不要碰未追蹤的 `Demo_SkillData.xlsx` 和 `docs/JsonEditor使用說明.zip`。
- 不執行 `JsonEditor.bat`，不動部署版。

## Review Focus

1. **寫死的舊色碼**：`main.py` 有兩百多處 `setStyleSheet`，其中有不經 `_C` 直接寫 `#5558E0`、`#0ea371`、`#8B5CF6`、`white` 的地方。換了 `_C` 之後這些會變成孤島色塊。→ 任務 1 的測試掃整個 `main.py`。
2. **驗證與 dirty 的顏色還分得出來**：違規紅、警告黃、dirty 黃、欄位綁定灰化，在新底色上要看得見。→ 任務 1 的對比測試；`tests/test_validation_ui.py`、`tests/test_field_binding_ui.py` 要照過。
3. **頂列在窄視窗（900 px）和分割視窗**：檔案分頁多的時候不能把右邊按鈕擠出畫面。→ 任務 5 的測試。
4. **副視窗（分頁拖出來的第二個 `App`）**：頂列是每個視窗各建一次，選單裡的動作要作用在自己的視窗。→ 任務 5 的測試。
5. **擴充按鈕**：擴充傳進來的 `color` 現在是整顆底色，改完之後不能再蓋掉樣式，但按鈕要還在、還能按。→ 任務 2 的測試。

---

### Task 1: 配色表

**Files:**
- Modify: `main.py:52-71`（`_C`）、`main.py:101-457`（`APP_QSS` 裡直接寫死的色碼）、其他直接寫死舊色碼的行
- Create: `tests/test_theme_ui.py`

**Interfaces:**
- Produces: `_C` 的鍵不增不減，只換值。新增一個模組層常數 `_C_ON_ACCENT = "#14151A"`（放在主色底上的字色）。

- [ ] **Step 1: 寫失敗的測試**

`tests/test_theme_ui.py`，開頭比照 `tests/test_split_view_ui.py`（同樣的 `sys.path`、`from test_copy_rename_ui import Env, M, app`、同樣的結尾 runner）。

```python
import re

NEW = {"bg": "#16171B", "panel": "#1D1E24", "card": "#24262D", "cardH": "#2A2C35",
       "accent": "#7C8CF8", "txt": "#E4E5E9", "txt2": "#8A8E99", "txt3": "#6F7380",
       "green": "#10B981", "yellow": "#EAB308", "red": "#EF4444"}
OLD_HEX = ["#0F0F1A", "#14141F", "#17172A", "#1E1E32", "#252540", "#1C1C30", "#12121F",
           "#2A2A40", "#3A3A54", "#6366F1", "#5558E0", "#0ea371", "#8B5CF6"]


def test_palette_values():
    for k, v in NEW.items():
        assert M._C[k].upper() == v.upper(), (k, M._C[k])


def test_no_old_hex_left_in_main():
    src = open(M.__file__, encoding="utf-8").read()
    # _CAT（分類色）是另一組，不在這次範圍：先把那一段拿掉再掃
    src = re.sub(r"_CAT = \[.*?\n\]", "", src, flags=re.S)
    left = [h for h in OLD_HEX if h.lower() in src.lower()]
    assert not left, left


def _lum(hex_):
    r, g, b = (int(hex_[i:i + 2], 16) / 255 for i in (1, 3, 5))
    f = lambda c: c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b)


def _contrast(a, b):
    la, lb = sorted((_lum(a), _lum(b)), reverse=True)
    return (la + 0.05) / (lb + 0.05)


def test_text_and_status_readable_on_card():
    for k in ("txt", "txt2", "green", "yellow", "red", "accent"):
        assert _contrast(M._C[k], M._C["card"]) >= 4.0, (k, _contrast(M._C[k], M._C["card"]))
    assert _contrast(M._C["txt3"], M._C["card"]) >= 3.0
```

- [ ] **Step 2: 跑測試確認失敗**

Run: `QT_QPA_PLATFORM=offscreen PYTHONIOENCODING=utf-8 ./.venv/Scripts/python.exe tests/test_theme_ui.py`
Expected: `test_palette_values`、`test_no_old_hex_left_in_main` FAIL，最後一行 `1/3 passed`（對比那條可能先過，沒關係）。

- [ ] **Step 3: 換 `_C` 的值，清掉寫死的舊色碼**

`_C` 新值：

| 鍵 | 值 | 鍵 | 值 |
|---|---|---|---|
| bg | `#16171B` | border | `#30333B` |
| sidebar | `#1B1C21` | borderH | `#3D414B` |
| panel | `#1D1E24` | accent | `#7C8CF8` |
| card | `#24262D` | txt | `#E4E5E9` |
| cardH | `#2A2C35` | txt2 | `#8A8E99` |
| input | `#16171B` | txt3 | `#6F7380` |
| code | `#16171B` | txtAcc | `#AEB8FB` |

green／yellow／red／cyan 不變。寫死的 `#5558E0`（主色 hover）改成 `#8E9CFA`；`#0ea371` 改成 `_C['green']`；`#8B5CF6`（標誌漸層尾色）連同漸層一起拿掉，標誌改成 `_C['accent']` 純色底、字色 `_C_ON_ACCENT`。`_ROLE_ICON_COLOR["primary"]` 改成 `_C_ON_ACCENT`。

- [ ] **Step 4: 跑測試確認通過**

Run: 同 Step 2。Expected: `3/3 passed`。
再跑 `tests/test_field_binding_ui.py`、`tests/test_validation_ui.py`。Expected: 兩個都是全過（它們用 `M._C[...]` 比色，不寫死色碼）。

- [ ] **Step 5: Commit**

```bash
git commit -m "介面改版 1：配色換成三階深灰加單一主色" -- main.py tests/test_theme_ui.py
```

---

### Task 2: 按鈕三種樣式，擴充按鈕不再自帶底色

**Files:**
- Modify: `plugin_host.py:80-85`（`add_action` 的說明文字）
- Modify: `main.py:374-410`（`QPushButton[role=…]` 幾段 QSS）、`main.py:5385-5415`（`_build_plugin_bar`）、`main.py:7308-7317`（頂列的儲存按鈕）
- Test: `tests/test_theme_ui.py`

**Interfaces:**
- Consumes: Task 1 的 `_C`、`_C_ON_ACCENT`。
- Produces: `role` 的意義固定為：`"primary"`＝主色實心；`""`、`"ghost"`、`"success"`＝描邊（`success` 的字和圖示用主色，表示「新增」類）；`"danger"`＝描邊紅字。`_mk_btn` 簽名不變。

- [ ] **Step 1: 寫失敗的測試**

```python
def test_only_primary_role_is_filled():
    qss = M.APP_QSS
    def block(role):
        m = re.search(r'QPushButton\[role="%s"\]\s*\{\{?(.*?)\}' % role, qss, re.S)
        assert m, role
        return m.group(1)
    assert M._C["accent"].lower() in block("primary").lower()
    for role in ("success", "ghost", "danger"):
        b = block(role).lower()
        assert "background: transparent" in b or "background:transparent" in b, (role, b)


def test_plugin_button_color_does_not_fill_background():
    import plugin_host, tempfile
    from test_plugin_ui import _plugin
    base = tempfile.mkdtemp()
    _plugin(base, "theme_btn_plugin",
            "def register(api):\n    api.add_action('按我', lambda: None, color='#2563EB')\n")
    h = plugin_host.PluginHost([base]); h.load()
    old = plugin_host._HOST; plugin_host.set_host(h)
    try:
        ed = Env().editor()
        btns = [b for b in ed._plugin_btns if b.text() == "按我"]
        assert len(btns) == 1
        assert "background" not in btns[0].styleSheet().lower(), btns[0].styleSheet()
        assert btns[0].property("role") in ("", "ghost", None)
    finally:
        plugin_host.set_host(old)
```

- [ ] **Step 2: 跑測試確認失敗**

Expected: 兩條都 FAIL（`success` 現在是綠色實心；擴充按鈕 styleSheet 有 `background:#2563EB`）。

- [ ] **Step 3: 實作**

- QSS：`primary` 背景 `_C['accent']`、字 `_C_ON_ACCENT`、hover `#8E9CFA`、無邊框；其餘三種 `background: transparent; border: 1px solid _C['border']`，hover 邊框 `_C['borderH']`、背景 `_C['cardH']`。`success` 字色 `_C['txtAcc']`；`danger` 字色 `_C['red']`。所有按鈕 `border-radius: 8px`。
- `_build_plugin_bar`：不再對按鈕 `setStyleSheet`；role 一律 `"ghost"`；擴充給的 `color` 只拿來當圖示顏色（`icon_color=color`）。
- 頂列「儲存」的 role 由 `"success"` 改 `"primary"`。
- `plugin_host.py:80-85` `add_action` 的說明文字：`color` 從「按鈕底色」改成「圖示顏色」。簽名不變。

- [ ] **Step 4: 跑測試確認通過**

Run: `tests/test_theme_ui.py` → `5/5 passed`；`tests/test_plugin_ui.py`、`tests/test_intro_ui.py`、`tests/test_charts_ui.py` → 全過。

- [ ] **Step 5: Commit**

```bash
git commit -m "介面改版 1：按鈕收斂成三種樣式，擴充按鈕不再自帶底色" -- main.py plugin_host.py tests/test_theme_ui.py
```

---

### Task 3: 拿掉分隔線，面板用底色和圓角分區

**Files:**
- Modify: `main.py` 的 `APP_QSS`、`_hsep`／`_vsep`（`main.py:525-538`）、各面板建構處的 inline `border-*: 1px solid`
- Test: `tests/test_theme_ui.py`

**Interfaces:**
- Produces: `_hsep()`、`_vsep()` 仍回傳 `QFrame`（呼叫端不用改），但變成透明的間距元件（高／寬 8 px）。

- [ ] **Step 1: 寫失敗的測試**

```python
def test_separators_are_invisible_spacers():
    for f in (M._hsep(), M._vsep()):
        assert "transparent" in f.styleSheet()


def test_panel_dividers_removed():
    src = open(M.__file__, encoding="utf-8").read()
    n = len(re.findall(r"border-(?:top|bottom|left|right):\s*1px solid", src))
    assert n <= 6, n        # 只留：輸入框聚焦底線、表頭底線、選單分隔線這類


def test_no_divider_pixels_between_form_rows():
    ed = Env().editor()
    ed.resize(1200, 800); ed.show()
    ed.current_cls_val = M._ALL_GROUPS
    ed._load_cls_list(); ed._load_item_list(); ed._load_editor(0)
    for _ in range(20): app.processEvents()
    img = ed._field_panel.grab().toImage()
    border = M._C["border"].lower()
    x = img.width() // 2
    hits = [y for y in range(img.height()) if img.pixelColor(x, y).name().lower() == border]
    assert not hits, hits[:10]
```

- [ ] **Step 2: 跑測試確認失敗**

Expected: 三條都 FAIL（`n` 現在是幾十；表單中線上會掃到欄位之間的橫線）。

- [ ] **Step 3: 實作**

- `_hsep`／`_vsep`：透明、固定 8 px。
- `APP_QSS` 和各處 inline 樣式：面板之間、欄位列之間、工具列底部的 `border-*: 1px solid` 全拿掉。
- 三個主要面板（左分類欄、中清單、右明細）各自 `background: _C['panel']; border-radius: 12px`，面板之間和視窗邊緣留 10 px（外層 layout 的 margins／spacing）；`QSplitter::handle` 改透明、寬 10 px。
- 輸入元件（`QLineEdit`、`QComboBox`、`QSpinBox`、`QPlainTextEdit`、`QTextEdit`）：`background: _C['input']`、無邊框、`border-radius: 9px`；聚焦時 `border: 1px solid _C['accent']`。驗證違規的紅／黃邊框（`FieldEditorWidget._style_field`）優先權不變。
- 清單卡片（`ItemCardDelegate`）：圓角 10、選取用 `_C['cardH']` 加左側 3 px 主色條；拿掉外框線。高度這一階段不改。
- 子表格子：格線拿掉，表頭底下留一條 1 px（算在上面 6 條的額度內）。

- [ ] **Step 4: 跑測試確認通過**

Run: `tests/test_theme_ui.py` → `8/8 passed`。再跑 `tests/test_validation_ui.py`、`tests/test_field_binding_ui.py`、`tests/test_multi_edit_ui.py` → 全過。

- [ ] **Step 5: Commit**

```bash
git commit -m "介面改版 1：拿掉分隔線，面板改用底色與圓角分區" -- main.py tests/test_theme_ui.py
```

---

### Task 4: 介面標籤中文化、ID 不用等寬字

**Files:**
- Modify: `main.py:542-548`（`_sec_lbl`）、`main.py:3674`、`3879`、`3913`、`4005`、`9065` 附近的英文標籤；`main.py:807-808`、`4668` 的 `Consolas`
- Test: `tests/test_theme_ui.py`

**Interfaces:**
- Produces: `_sec_lbl(text)` 不再 `.upper()`，樣式改成 12 px、`_C['txt2']`、無字距。

- [ ] **Step 1: 寫失敗的測試**

```python
def test_no_english_caps_ui_labels():
    from PySide6.QtWidgets import QLabel, QPushButton
    ed = Env().editor()
    ed.current_cls_val = M._ALL_GROUPS
    ed._load_cls_list(); ed._load_item_list(); ed._load_editor(0)
    texts = [w.text() for w in ed.findChildren(QLabel)] + [w.text() for w in ed.findChildren(QPushButton)]
    bad = [t for t in texts if re.search(r"GROUPS|SUB-TABLES|JSON PREVIEW|IMAGE", t)]
    assert not bad, bad
    assert any(t.startswith("分類") for t in texts)
    assert any("子表" == t.strip() for t in texts)
    assert any("JSON 預覽" in t for t in texts)


def test_ids_not_monospace():
    src = open(M.__file__, encoding="utf-8").read()
    # 只允許 JSON 預覽的程式碼區塊和 QSS 的 code 區塊用等寬字
    assert src.count("Consolas") <= 2, src.count("Consolas")
```

- [ ] **Step 2: 跑測試確認失敗**

Expected: 兩條都 FAIL。

- [ ] **Step 3: 實作**

| 現在 | 改成 |
|---|---|
| `Groups · {cls_key}`（大寫） | `分類 · {cls_key}` |
| `SUB-TABLES` | `子表` |
| `▶  JSON PREVIEW`／`▼  JSON PREVIEW` | `▶  JSON 預覽`／`▼  JSON 預覽` |
| `IMAGE` 標籤 | `圖片` |
| `main.py:9065` 配置視窗的 `text.upper()` | 不轉大寫 |
| 頂列 `Pro` 副標 | 拿掉 |

清單卡片 ID（`main.py:808`）、明細標題（`main.py:4668`）、歡迎頁標誌（`main.py:5624`）、頂列標誌（`main.py:7289`）的字體改成跟全域一樣；JSON 預覽內容（`main.py:4013`）和 QSS 的 code 區塊（`main.py:302`）保留等寬。

- [ ] **Step 4: 跑測試確認通過**

Run: `tests/test_theme_ui.py` → `10/10 passed`。

- [ ] **Step 5: Commit**

```bash
git commit -m "介面改版 1：介面標籤改中文小字，ID 不用等寬字" -- main.py tests/test_theme_ui.py
```

---

### Task 5: 頂列和檔案分頁列併成一列

**Files:**
- Modify: `main.py` `App._setup_content`（頂列與 `file_row`，約 `7270-7395`）、`main.py:143-160`（`QTabBar#file-bar` QSS）、`main.py:7812`（`toggle_split` 對 `_split_btn` 的引用維持）
- Modify: `tests/test_plugin_ui.py:56-62`（「擴充」入口從按鈕變成選單項目）
- Test: `tests/test_theme_ui.py`

**Interfaces:**
- Produces:
  - `App._file_bar`（`QTabBar`，objectName `"file-bar"`）搬進頂列，屬性名和行為不變。
  - `App._more_menu: QMenu`，動作文字依序：`開啟…`、`新建…`、`最近開啟`、（分隔）、`匯出 Excel…`、`筆記`、`配置設定`、`擴充`。
  - `App._more_btn: QPushButton`（文字 `更多 ▾`）。
  - `App._split_btn`、`App._sync_dot`、`App._sync_lbl` 保留原名。
  - 頂列高 50 px，objectName 仍是 `"topbar"`。

版面（左到右）：標誌 28 px、`JsonEditor`、`_file_bar`（可伸縮、開啟捲動箭頭 `setUsesScrollButtons(True)`）、`＋`（開檔）、伸縮空白、同步狀態、`搜尋`、`健檢`、`驗證規則`、`_split_btn`（圖示）、`更多 ▾`、`儲存`（primary）。原本獨立的 `file_row` 整列拿掉。

> 跟 spec 的差異（Ruling 預先寫明）：spec 5.2 說表與筆記分頁也併進這一列。實際上每個開著的檔案有自己的表／筆記分頁元件，分割視窗時左右各一組，放不進共用的頂列。這一階段只併「標題列＋檔案列」（三層變兩層），表／筆記分頁留在各自窗格的最上面，樣式改成跟檔案分頁一致的膠囊（高 32 px、無底線、選取用 `_C['cardH']`）。

- [ ] **Step 1: 寫失敗的測試**

```python
from test_split_view_ui import make_app, _close


def test_file_bar_lives_in_topbar():
    env, win, docs = make_app()
    try:
        p = win._file_bar.parentWidget()
        while p is not None and p.objectName() != "topbar":
            p = p.parentWidget()
        assert p is not None
        assert p.height() == 50
    finally:
        _close(win)


def test_more_menu_has_moved_actions():
    env, win, docs = make_app()
    try:
        texts = [a.text() for a in win._more_menu.actions() if not a.isSeparator()]
        assert texts == ["開啟…", "新建…", "最近開啟", "匯出 Excel…", "筆記", "配置設定", "擴充"], texts
    finally:
        _close(win)


def test_topbar_fits_at_minimum_width_with_many_files():
    env, win, docs = make_app(files=("item", "itext", "ctext"))
    try:
        win.resize(900, 600); win.show()
        for _ in range(20): app.processEvents()
        save = [b for b in win.findChildren(M.QPushButton) if b.text().strip() == "儲存"][0]
        right = save.mapTo(win, save.rect().topRight()).x()
        assert 0 < right <= win.width(), (right, win.width())
        assert win._more_btn.isVisible() and win._split_btn.isVisible()
    finally:
        _close(win)


def test_secondary_window_menu_acts_on_itself():
    env, win, docs = make_app()
    try:
        win.move_doc_to_window(0)
        other = [w for w in M.App._windows if w is not win][0]
        assert other._more_menu is not win._more_menu
        act = [a for a in other._more_menu.actions() if a.text() == "擴充"][0]
        called = []
        other.open_plugins = lambda *a: called.append("other")
        win.open_plugins = lambda *a: called.append("main")
        act.trigger()
        assert called == ["other"], called
    finally:
        for w in list(M.App._windows):
            _close(w)
```

（選單動作要用「呼叫當下再查方法」的接法，例如 `triggered.connect(lambda: self.open_plugins())`，上面最後一條才測得出綁錯視窗。）

- [ ] **Step 2: 跑測試確認失敗**

Expected: 四條都 FAIL（`_more_menu` 不存在；`_file_bar` 的祖先沒有 `topbar`）。

- [ ] **Step 3: 實作 `_setup_content` 的頂列**

照上面 Interfaces 的版面。`最近開啟` 是子選單，內容沿用 `_show_recent_menu` 的產生方式（開選單時才填）。`筆記` 沿用 `_note_menu` 的內容當子選單。快捷鍵（Ctrl+S／O／W／F／D）不動。

- [ ] **Step 4: 改 `tests/test_plugin_ui.py::test_app_has_plugins_button_and_wires_cell_changed`**

把「找 toolTip 以『擴充』開頭的 `QPushButton`」改成「`win._more_menu` 裡有文字是『擴充』的動作」；後半段檢查 `cell_changed` 掛點的斷言一字不動。函式名稱不改。

- [ ] **Step 5: 跑測試確認通過**

Run: `tests/test_theme_ui.py` → `14/14 passed`；`tests/test_plugin_ui.py`、`tests/test_split_view_ui.py`、`tests/test_multi_window_ui.py`、`tests/test_text_app_ui.py` → 全過。

- [ ] **Step 6: Commit**

```bash
git commit -m "介面改版 1：標題列與檔案分頁列併成一列，少用的動作收進「更多」" -- main.py tests/test_theme_ui.py tests/test_plugin_ui.py
```

---

### Task 6: 整體驗收與文件

**Files:**
- Create: `tools/shot_ui.py`（截圖工具，開發用）
- Modify: `CLAUDE.md`（設計系統那幾段）

**Interfaces:**
- Produces: `tools/shot_ui.py <json 路徑> <輸出資料夾> [第幾筆=0]`：用 `QT_QPA_PLATFORM=windows` 開 `App`（1600×950）、載入指定 JSON、選「全部」分類、載入第 N 筆，存 `<表名>.png`。設定檔用輸出資料夾裡的 `config.json`（沒有就讓資料層自己建），**不讀不寫** repo 根目錄和部署版的 `config.json`；結束時不存檔。

- [ ] **Step 1: 寫 `tools/shot_ui.py`**

做法：先 `os.chdir(輸出資料夾)` 再建 `App`（資料層用相對路徑 `config.json`）；`_load_path` 之後用 `processEvents` 等到 `win._docs` 有東西；`win.grab().save(...)`；最後 `os._exit(0)`。

- [ ] **Step 2: 改版前後各截一組**

改版前：`git stash` 不可用。改用 `git worktree add ../JsonEditor_before 119b84b`，在那邊跑同一支腳本（把腳本複製過去），輸出到 `docs/superpowers/specs/2026-12-22-ui-layout-redesign/phase1/before/`；截完 `git worktree remove ../JsonEditor_before`。
改版後：輸出到 `…/phase1/after/`。
五張表：`SkillData.json`（第 40 筆）、`Weapon.json`、`Quest.json`、`JobText.json`、`StatusFormula.json`，路徑在 `D:/HLO/HolyLand/engine/HLO/Assets/AddressablesAssets/Json/`（只讀）。

Expected: 兩個資料夾各 5 張 PNG。逐張用眼睛比對：沒有殘留的藍紫底色塊、沒有欄位間橫線、主色實心按鈕每張只有「儲存」一顆、標籤沒有英文大寫、頂列一列。有不符的回對應任務修，不在這裡補丁。

- [ ] **Step 3: 量效能**

用同一支腳本加 `--time`：量「`_load_path` 到清單載入完成」和「連續 `_load_editor(i)` 切 50 筆」的秒數，改版前後各跑 3 次取中位數，印出兩行。
Expected: 兩項都不比改版前慢超過 20%。

- [ ] **Step 4: 跑整套測試**

Run: Global Constraints 的「整套」指令。
Expected: 每個檔都是 `N/N passed`，`test_intro_write_real.py` 是 `505/529`。

- [ ] **Step 5: 更新 `CLAUDE.md`**

把樣式慣例那一段改成新規則：三階底色、單一主色、按鈕三種 role 的意義、不畫分隔線、介面標籤用中文小字、擴充按鈕不可自帶底色、頂列的 `_more_menu`。舊描述（`success` 是綠色實心等）刪掉。

- [ ] **Step 6: Commit**

```bash
git add tools/shot_ui.py docs/superpowers/specs/2026-12-22-ui-layout-redesign/phase1
git commit -m "介面改版 1：截圖工具、前後對照圖、文件更新" -- tools/shot_ui.py CLAUDE.md docs/superpowers/specs/2026-12-22-ui-layout-redesign/phase1
```

---

## 之後的階段（各自另寫計畫）

| 階段 | 內容 |
|---|---|
| 2 | 三欄：清單矮列加標題、右欄標題區、欄位格、零值收起、`label`／`title_col`／`list_badge_col` |
| 3 | 子表區：單張不分頁、攤開、寬表收欄、放大、可拖比例 |
| 4 | `layout_choice.py`、整張格子、「檢視 ▾」、`classic` |
| 5 | 鍵值表：清單與卡片、原地編輯 |
| 6 | 擴充掛點 `add_row_summary` 與子表卡片檢視 |
