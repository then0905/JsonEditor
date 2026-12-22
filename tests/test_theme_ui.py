"""配色表與按鈕樣式（offscreen Qt）。

用法：  QT_QPA_PLATFORM=offscreen .venv/Scripts/python.exe tests/test_theme_ui.py
"""
import ast
import json
import os
import re
import sys

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from test_copy_rename_ui import Env, M, app  # noqa: E402
from test_split_view_ui import make_app, _close  # noqa: E402

NEW = {"bg": "#16171B", "panel": "#1D1E24", "card": "#24262D", "cardH": "#2A2C35",
       "accent": "#7C8CF8", "txt": "#E4E5E9", "txt2": "#8A8E99", "txt3": "#6F7380",
       "green": "#10B981", "yellow": "#EAB308", "red": "#EF4444",
       "sidebar": "#1B1C21", "input": "#16171B", "code": "#16171B",
       "border": "#30333B", "borderH": "#3D414B", "txtAcc": "#AEB8FB"}
OLD_HEX = ["#0F0F1A", "#14141F", "#17172A", "#1E1E32", "#252540", "#1C1C30", "#12121F",
           "#2A2A40", "#3A3A54", "#6366F1", "#5558E0", "#0ea371", "#8B5CF6",
           "#F0F0F5", "#8B8BA3", "#5A5A72", "#A5B4FC"]


def test_palette_values():
    for k, v in NEW.items():
        assert M._C[k].upper() == v.upper(), (k, M._C[k])
    print("  PASS  test_palette_values")


def test_no_old_hex_left_in_main():
    src = open(M.__file__, encoding="utf-8").read()
    # _CAT（分類色）是另一組，不在這次範圍：先把那一段拿掉再掃
    src = re.sub(r"_CAT = \[.*?\n\]", "", src, flags=re.S)
    left = [h for h in OLD_HEX if h.lower() in src.lower()]
    assert not left, left
    # 舊主色的 rgba() 寫法
    for rgb in ("99,102,241", "99, 102, 241"):
        assert rgb not in src, rgb
    print("  PASS  test_no_old_hex_left_in_main")


def test_no_old_palette_in_qcolor_literals():
    """舊配色也不能用數值寫法：0x17172A、(0x17, 0x17, 0x2A)、(23, 23, 42)。"""
    src = open(M.__file__, encoding="utf-8").read()
    src = re.sub(r"_CAT = \[.*?\n\]", "", src, flags=re.S)
    left = []
    for h in OLD_HEX + ["#1A1A2E", "#16213E", "#12121C"]:
        rgb = [int(h[i:i + 2], 16) for i in (1, 3, 5)]
        forms = [r"0x%s\b" % h[1:],
                 r"\b0x%02X\s*,\s*0x%02X\s*,\s*0x%02X\b" % tuple(rgb),
                 r"(?<![\w.])%d\s*,\s*%d\s*,\s*%d(?![\w.])" % tuple(rgb)]
        left += [(h, f) for f in forms if re.search(f, src, re.I)]
    assert not left, left
    print("  PASS  test_no_old_palette_in_qcolor_literals")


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
    print("  PASS  test_text_and_status_readable_on_card")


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
    print("  PASS  test_only_primary_role_is_filled")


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
    print("  PASS  test_plugin_button_color_does_not_fill_background")


def _style_blocks():
    """main.py 原始碼裡最內層的大括號區塊；顏色插值先換成 @名稱，不然會把區塊切斷。"""
    src = open(M.__file__, encoding="utf-8").read()
    src = re.sub(r"""\{_C\[["'](\w+)["']\]\}""", r"@\1", src)
    src = src.replace("{_C_ON_ACCENT}", "@onAccent")
    return re.findall(r"\{[^{}]*\}", src)


def test_no_white_text_on_accent():
    bg = re.compile(r"background(?:-color)?\s*:\s*@accent\b")
    white = re.compile(r"(?<![\w-])(?:selection-)?color\s*:\s*(?:white\b|#fff(?:fff)?\b)", re.I)
    bad = [b for b in _style_blocks() if bg.search(b) and white.search(b)]
    assert not bad, bad
    print("  PASS  test_no_white_text_on_accent")


def test_welcome_page_has_no_primary_button():
    from PySide6.QtWidgets import QPushButton
    w = M.WelcomeWidget(Env().editor().manager)
    btns = w.findChildren(QPushButton)
    assert btns
    filled = [b.text() for b in btns if b.property("role") == "primary"]
    assert not filled, filled
    print("  PASS  test_welcome_page_has_no_primary_button")


def test_accent_selection_has_selection_color():
    sel = re.compile(r"selection-background-color\s*:\s*@accent\b")
    color = re.compile(r"(?<![\w-])selection-color\s*:")
    blocks = [b for b in _style_blocks() if sel.search(b)]
    assert blocks
    bad = [b for b in blocks if not color.search(b)]
    assert not bad, bad
    print("  PASS  test_accent_selection_has_selection_color")


def test_separators_are_invisible_spacers():
    for f in (M._hsep(), M._vsep()):
        assert "transparent" in f.styleSheet()
    print("  PASS  test_separators_are_invisible_spacers")


def test_panel_dividers_removed():
    src = open(M.__file__, encoding="utf-8").read()
    n = len(re.findall(r"border-(?:top|bottom|left|right):\s*1px solid", src))
    assert n <= 6, n        # 只留：輸入框聚焦底線、表頭底線、選單分隔線這類
    print("  PASS  test_panel_dividers_removed")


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
    print("  PASS  test_no_divider_pixels_between_form_rows")


def test_container_styles_do_not_override_widgets():
    """外層容器不帶選擇器的底色會蓋掉 APP_QSS：實際開主視窗看按鈕與輸入框的像素。"""
    from PySide6.QtCore import QPoint
    from PySide6.QtWidgets import QPushButton
    from json_data_manager import JsonDataManager
    env = Env()
    cwd, qss = os.getcwd(), app.styleSheet()
    os.chdir(env.tmp)                               # App 的 config.json 寫在暫存資料夾
    app.setStyleSheet(M.APP_QSS)
    try:
        win = M.App(); win.resize(1400, 850)
        mgr = JsonDataManager(shared=win._shared)
        mgr.load_json(env.item); mgr.config.update(env.mgr.config)
        win._add_document(mgr); win.show()
        win._ensure_editor(0)
        ed = next(iter(win._editors.values()))
        ed.current_cls_val = M._ALL_GROUPS
        ed._load_cls_list(); ed._load_item_list(); ed._load_editor(0)
        for _ in range(20): app.processEvents()
        img = win.grab().toImage()
        def color(w, x, y):
            return img.pixelColor(w.mapTo(win, QPoint(x, y))).name().upper()
        save = [b for b in win.findChildren(QPushButton) if b.property("role") == "primary" and b.isVisible()][0]
        assert color(save, 6, save.height() // 2) == M._C["accent"].upper()
        box = ed._field_panel._widgets["Lv"]
        assert color(box, box.width() - 20, box.height() // 2) == M._C["input"].upper()
        win.close()
    finally:
        os.chdir(cwd); app.setStyleSheet(qss)
    print("  PASS  test_container_styles_do_not_override_widgets")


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
    print("  PASS  test_no_english_caps_ui_labels")


def test_ids_not_monospace():
    src = open(M.__file__, encoding="utf-8").read()
    # 只允許 JSON 預覽的程式碼區塊和 QSS 的 code 區塊用等寬字
    assert src.count("Consolas") <= 2, src.count("Consolas")
    print("  PASS  test_ids_not_monospace")


def test_list_action_buttons_keep_global_style():
    """清單上方那排按鈕的容器不可帶裸樣式，否則按鈕的描邊會被蓋掉。"""
    from PySide6.QtCore import QPoint
    from PySide6.QtWidgets import QPushButton
    from json_data_manager import JsonDataManager
    env = Env()
    cwd, qss = os.getcwd(), app.styleSheet()
    os.chdir(env.tmp)
    app.setStyleSheet(M.APP_QSS)
    win = None
    try:
        win = M.App(); win.resize(1400, 850)
        mgr = JsonDataManager(shared=win._shared)
        mgr.load_json(env.item); mgr.config.update(env.mgr.config)
        win._add_document(mgr); win.show()
        win._ensure_editor(0)
        ed = next(iter(win._editors.values()))
        ed.current_cls_val = M._ALL_GROUPS
        ed._load_cls_list(); ed._load_item_list(); ed._load_editor(0)
        for _ in range(20): app.processEvents()
        box_qss = ed._btn_box.styleSheet()
        assert not box_qss or "{" in box_qss, box_qss
        btns = [b for b in ed._btn_box.findChildren(QPushButton) if b.property("role") != "primary"]
        assert btns
        assert not [b.styleSheet() for b in btns if b.styleSheet()]
        plain = [b for b in btns if not b.property("role") and b.isVisible()][0]
        img = win.grab().toImage()
        edge = img.pixelColor(plain.mapTo(win, QPoint(0, plain.height() // 2))).name().upper()
        assert edge == M._C["border"].upper(), edge
    finally:
        if win is not None:
            win.close()
        os.chdir(cwd); app.setStyleSheet(qss)
    print("  PASS  test_list_action_buttons_keep_global_style")


def test_compare_and_welcome_keep_widget_styles():
    """CompareView／歡迎頁自己有底色，但樣式要帶選擇器，裡面的按鈕照全域樣式畫。"""
    from PySide6.QtCore import QPoint
    from PySide6.QtWidgets import QPushButton, QWidget
    ed = Env().editor()
    qss = app.styleSheet()
    app.setStyleSheet(M.APP_QSS)
    try:
        cases = [(M.CompareView(ed), "panel", "清空"),
                 (M.WelcomeWidget(ed.manager), "bg", "新建")]
        for w, key, btn_text in cases:
            w.resize(700, 500); w.show()
            for _ in range(10): app.processEvents()
            for box in [w] + [c for c in w.findChildren(QWidget) if type(c) is QWidget]:
                assert not box.styleSheet() or "{" in box.styleSheet() or \
                    box.styleSheet().strip() == "background:transparent;", box.styleSheet()
            img = w.grab().toImage()
            assert img.pixelColor(2, 2).name().upper() == M._C[key].upper(), (key, img.pixelColor(2, 2).name())
            btn = [b for b in w.findChildren(QPushButton) if btn_text in b.text()][0]
            edge = img.pixelColor(btn.mapTo(w, QPoint(0, btn.height() // 2))).name().upper()
            assert edge == M._C["border"].upper(), (btn.text(), edge)
            w.close()
    finally:
        app.setStyleSheet(qss)
    print("  PASS  test_compare_and_welcome_keep_widget_styles")


def test_table_gridline_uses_border_color():
    m = re.search(r"\nQTableView \{(.*?)\}", M.APP_QSS, re.S)
    assert m
    assert "gridline-color: %s;" % M._C["border"] in m.group(1), m.group(1)
    print("  PASS  test_table_gridline_uses_border_color")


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
    print("  PASS  test_file_bar_lives_in_topbar")


def test_more_menu_has_moved_actions():
    env, win, docs = make_app()
    try:
        texts = [a.text() for a in win._more_menu.actions() if not a.isSeparator()]
        assert texts == ["開啟…", "新建…", "最近開啟", "匯出 Excel…", "筆記", "配置設定", "擴充"], texts
    finally:
        _close(win)
    print("  PASS  test_more_menu_has_moved_actions")


def test_more_submenus_fill_when_opened():
    env, win, docs = make_app()
    try:
        acts = {a.text(): a for a in win._more_menu.actions()}
        recent, note = acts["最近開啟"].menu(), acts["筆記"].menu()
        opened = []
        win._load_recent = lambda p: opened.append(p)
        recent.aboutToShow.emit()
        recent.aboutToShow.emit()                       # 開兩次不重複
        items = [a for a in recent.actions() if not a.isSeparator()]
        paths = win.manager._recent_files
        assert paths and len(items) == len(paths) + 1, [a.text() for a in items]
        assert items[-1].text() == "清除記錄"
        items[0].trigger()
        assert opened == [paths[0]], opened
        note.aboutToShow.emit()
        assert [a.text() for a in note.actions()] == ["新增筆記…"]
    finally:
        _close(win)
    print("  PASS  test_more_submenus_fill_when_opened")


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
    print("  PASS  test_topbar_fits_at_minimum_width_with_many_files")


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
    print("  PASS  test_secondary_window_menu_acts_on_itself")


def test_section_labels_share_one_style():
    """小標只有一種樣式（_sec_lbl）：原始碼裡不再有 10px＋字距的寫法。"""
    tree = ast.parse(open(M.__file__, encoding="utf-8").read())
    def text(node):          # 相鄰的字串常值會併成同一個節點
        parts = node.values if isinstance(node, ast.JoinedStr) else [node]
        return "".join(p.value for p in parts
                       if isinstance(p, ast.Constant) and isinstance(p.value, str))
    bad = [n.lineno for n in ast.walk(tree)
           if isinstance(n, (ast.JoinedStr, ast.Constant))
           and "letter-spacing" in text(n) and re.search(r"font-size:\s*10px", text(n))]
    assert not bad, bad
    print("  PASS  test_section_labels_share_one_style")


# ── 對話框：容器的裸樣式不可蓋掉按鈕與輸入框 ──────────────────────────

_DIALOG_CFG = {
    "columns": {
        "CodeID": {"type": "string", "text_lookup": {"json_path": "CommonText.json",
                                                     "key_prefix": "TM_"}},
        "FileName": {"type": "enum", "options": ["Potion_Hp_01", "Potion_Mp_01"]},
        "Intro": {"type": "text_ref", "suggest_from": ["FileName"],
                  "text_ref": {"json_path": "ItemText.json", "key_col": "TextID",
                               "val_col": "TextContent"}},
    },
    "image_preview": {"path_segments": [{"type": "col", "col": "FileName"},
                                        {"type": "lit", "value": "x"}]},
    "validations": [{"name": "r", "when": {"logic": "and", "conds": [
                         {"field": "Lv", "op": "==", "value": "1"}]},
                     "then": [{"field": "Name", "op": "not_empty", "value": ""}]}],
    "field_bindings": {"": {"enabled": True, "driver": "FileName",
                            "groups": {"Potion_Hp_01": ["Lv"]}}},
}


def _each_dialog_state(check):
    """實際建出配置設定、Enum 選項、驗證規則（各分頁）、資料健檢、存檔閘門，
    每個畫面呼叫一次 check(名稱, 對話框)。exec 換成「show → 檢查 → 取消」。"""
    from PySide6.QtWidgets import QDialog, QPushButton, QTabWidget
    from json_data_manager import JsonDataManager
    env = Env()
    cwd, qss = os.getcwd(), app.styleSheet()
    os.chdir(env.tmp)
    app.setStyleSheet(M.APP_QSS)
    orig_exec = QDialog.exec
    seen = []

    def pump():
        for _ in range(10): app.processEvents()

    def show(name, dlg):
        dlg.resize(1100, max(dlg.height(), 700) if name != "config" else 4000)
        dlg.show(); pump()
        check(name, dlg)
        seen.append(name)

    def fake_exec(dlg):
        title = dlg.windowTitle()
        name = ("enum" if title.startswith("Enum") else "config" if title.startswith("配置")
                else "health" if title.startswith("資料健檢") else "gate")
        show(name, dlg)
        if name == "config":
            opts = [b for b in dlg.findChildren(QPushButton)
                    if "選項" in b.text() and b.isVisible()]
            assert opts, "配置設定裡沒有 Enum 選項按鈕"
            opts[0].click()
        dlg.hide()
        return QDialog.Rejected

    win = None
    try:
        QDialog.exec = fake_exec
        win = M.App(); win.resize(1400, 850)
        mgr = JsonDataManager(shared=win._shared)
        mgr.load_json(env.item)
        cfg = mgr.config.setdefault("Item", {})
        cfg.update(json.loads(json.dumps(env.mgr.config["Item"])))
        cfg["columns"].update(json.loads(json.dumps(_DIALOG_CFG["columns"])))
        cfg.update({k: v for k, v in _DIALOG_CFG.items() if k != "columns"})
        win._add_document(mgr); win.show(); pump()

        win._show_config_dialog("Item")

        dlg = M.ValidationRulesDialog(win, mgr, "Item")
        show("validation", dlg)
        dlg.f_mode_expr.setChecked(True); pump()
        check("validation-expr", dlg)
        tabs = dlg.findChild(QTabWidget)
        tabs.setCurrentIndex(1); pump()
        check("binding", dlg)
        dlg.hide()

        win._show_health_dialog("Item", [("error", "錯誤訊息"), ("warn", "警告訊息")])
        win._show_validation_gate(
            [{"severity": "error", "sheet": "Item", "is_sub": False, "row_idx": 0,
              "pk_val": "Potion_Hp_01", "cols": ["Lv"], "rule": {"name": "r"}}], 1, 0)
        assert seen == ["config", "enum", "validation", "health", "gate"], seen
    finally:
        QDialog.exec = orig_exec
        if win is not None:
            win.close()
        os.chdir(cwd); app.setStyleSheet(qss)


def _pixel(dlg, img, w, x):
    """w 左緣內側 x、垂直置中那一點在對話框畫面上的顏色；被捲出畫面回傳 None。"""
    from PySide6.QtCore import QPoint
    pt = QPoint(x, w.height() // 2)
    if not w.visibleRegion().contains(pt):
        return None
    return img.pixelColor(w.mapTo(dlg, pt)).name().upper()


def test_dialog_primary_buttons_are_painted():
    from PySide6.QtWidgets import QPushButton
    bad, counts = [], {}

    def check(name, dlg):
        img = dlg.grab().toImage()
        for b in dlg.findChildren(QPushButton):
            if b.property("role") != "primary" or not b.isVisible():
                continue
            c = _pixel(dlg, img, b, 6)
            assert c is not None, (name, b.text(), "看不到")
            counts[name] = counts.get(name, 0) + 1
            if c != M._C["accent"].upper():
                bad.append((name, b.text(), c))

    _each_dialog_state(check)
    assert not bad, bad
    # 一個畫面一顆
    assert counts == {n: 1 for n in ("config", "enum", "validation", "validation-expr",
                                     "binding", "health", "gate")}, counts
    print("  PASS  test_dialog_primary_buttons_are_painted")


def test_dialog_inputs_are_painted():
    from PySide6.QtWidgets import (QAbstractSpinBox, QComboBox, QLineEdit,
                                   QPlainTextEdit, QSpinBox, QTextEdit)
    bad, counts = [], {}

    def check(name, dlg):
        img = dlg.grab().toImage()
        for cls in (QLineEdit, QComboBox, QPlainTextEdit, QTextEdit, QSpinBox):
            for w in dlg.findChildren(cls):
                if not w.isVisible() or isinstance(w.parentWidget(),
                                                   (QComboBox, QAbstractSpinBox)):
                    continue
                c = _pixel(dlg, img, w, 3)
                if c is None:
                    continue
                counts[name] = counts.get(name, 0) + 1
                if c != M._C["input"].upper():
                    bad.append((name, cls.__name__, c))

    _each_dialog_state(check)
    assert not bad, (len(bad), sorted(set(bad)))
    for n in ("config", "enum", "validation", "validation-expr", "binding"):
        assert counts.get(n), (n, counts)
    print("  PASS  test_dialog_inputs_are_painted")


_LEAF_CTORS = {"QLabel", "QPushButton", "QLineEdit", "QCheckBox", "QRadioButton",
               "QPlainTextEdit", "_mk_btn", "_sec_lbl"}
# 建構型別看不出來的葉子（函式名, 變數名）
_LEAF_BY_PLACE = {
    ("_hsep", "f"), ("_vsep", "f"),        # 透明分隔空隙，沒有子元件
    ("_upd", "btn"),                       # bool 欄位的切換按鈕
    ("focus_field", "lbl"),                # 欄名標籤
    ("_style_field", "lbl"),
    ("_update_lookup", "lbl"), ("_refresh_results", "lbl"),
    # 欄位元件自己的違規／未存上色；陣列欄的 ChipsEdit 靠裸樣式把顏色傳給裡面才看得到
    ("_style_field", "w"),
}


def _bare_background_calls(src):
    """回傳不帶選擇器、又改底色、而且對象不是葉子元件的 setStyleSheet 呼叫。"""
    tree = ast.parse(src)
    parent = {c: p for p in ast.walk(tree) for c in ast.iter_child_nodes(p)}

    def funcs(node):                  # 由內到外的外層函式
        while node in parent:
            node = parent[node]
            if isinstance(node, (ast.FunctionDef, ast.Module)):
                yield node

    def ctor(v):
        return ast.unparse(v.func).split(".")[-1] if isinstance(v, ast.Call) else None

    assigns = {}                      # 名稱 → [(函式, 行號, 值節點)]
    def add(target, value, node):
        if isinstance(target, ast.Tuple) and isinstance(value, ast.Tuple):
            for t, v in zip(target.elts, value.elts):
                add(t, v, node)
        else:
            fn = next(funcs(node))
            assigns.setdefault(ast.unparse(target), []).append((fn, node.lineno, value))
    for n in ast.walk(tree):
        if isinstance(n, ast.Assign):
            for t in n.targets:
                add(t, n.value, n)
        elif isinstance(n, ast.AnnAssign) and n.value is not None:
            add(n.target, n.value, n)

    def lookup(name, call):
        """離呼叫最近的那次指派；self.x 跨方法找全部。"""
        if name.startswith("self."):
            return [v for _f, _l, v in assigns.get(name, [])
                    if not (isinstance(v, ast.Constant) and v.value is None)]
        for fn in funcs(call):
            found = [(l, v) for f, l, v in assigns.get(name, [])
                     if f is fn and l <= call.lineno]
            if found:
                return [max(found, key=lambda x: x[0])[1]]
        return []

    def text(node, call):
        if isinstance(node, ast.Constant):
            return str(node.value)
        if isinstance(node, ast.JoinedStr):
            return "".join(p.value if isinstance(p, ast.Constant) else "@" for p in node.values)
        if isinstance(node, ast.BinOp):
            return text(node.left, call) + text(node.right, call)
        if isinstance(node, ast.Name):
            return "".join(text(v, call) for v in lookup(node.id, call)
                           if isinstance(v, (ast.Constant, ast.JoinedStr, ast.BinOp)))
        return ""

    def is_leaf(name, call):
        fn = next((f.name for f in funcs(call) if isinstance(f, ast.FunctionDef)), "")
        if (fn, name) in _LEAF_BY_PLACE:
            return True
        values = lookup(name, call)
        kinds = {ctor(v) for v in values}
        if not values:                # for rb in (self.a, self.b): 看各元素
            loop = parent.get(parent.get(call))
            if isinstance(loop, ast.For) and isinstance(loop.iter, ast.Tuple):
                kinds = {ctor(v) for e in loop.iter.elts
                         for v in lookup(ast.unparse(e), call)}
        if kinds == {"QFrame"}:       # 只有當分隔空隙用的 QFrame 算葉子
            return name.startswith("sep")
        return bool(kinds) and kinds <= _LEAF_CTORS

    bad = []
    for n in ast.walk(tree):
        if (isinstance(n, ast.Call) and isinstance(n.func, ast.Attribute)
                and n.func.attr == "setStyleSheet" and n.args):
            s = text(n.args[0], n)
            name = ast.unparse(n.func.value)
            if "{" not in s and "background" in s and not is_leaf(name, n):
                bad.append((n.lineno, name))
    return sorted(bad)


def test_no_bare_container_stylesheet():
    # 掃描器自己要抓得到：容器與指到容器的變數不放行，葉子放行
    sample = ("def f():\n"
              "    a = QWidget(); a.setStyleSheet('background:red;')\n"
              "    b = QLabel(); b.setStyleSheet(f'background:{x};')\n"
              "    css = 'background:red;'\n"
              "    c = QFrame(); c.setStyleSheet(css)\n"
              "    d = QWidget(); d.setStyleSheet('QWidget#d {{ background:red; }}')\n")
    assert _bare_background_calls(sample) == [(2, "a"), (5, "c")], _bare_background_calls(sample)
    bad = _bare_background_calls(open(M.__file__, encoding="utf-8").read())
    assert not bad, (len(bad), bad)
    print("  PASS  test_no_bare_container_stylesheet")


# ── 清單卡片與子表表頭 ────────────────────────────────────────────────

def _card_pixel(state):
    from PySide6.QtCore import QRect
    from PySide6.QtGui import QColor, QImage, QPainter, QStandardItem, QStandardItemModel
    from PySide6.QtWidgets import QStyleOptionViewItem
    model = QStandardItemModel()
    item = QStandardItem()
    item.setData("A_01", M.ItemCardDelegate.R_PK)
    model.appendRow(item)
    img = QImage(240, 74, QImage.Format_RGB32)
    img.fill(QColor(M._C["panel"]))
    opt = QStyleOptionViewItem()
    opt.rect = QRect(0, 0, 240, 74)
    opt.state = state
    p = QPainter(img)
    M.ItemCardDelegate().paint(p, opt, model.index(0, 0))
    p.end()
    return img.pixelColor(150, 37)          # 卡片中段、沒有文字的地方


def test_selected_card_differs_from_hover():
    from PySide6.QtWidgets import QStyle
    base = QStyle.State_Enabled
    sel = _card_pixel(base | QStyle.State_Selected)
    hov = _card_pixel(base | QStyle.State_MouseOver)
    normal = _card_pixel(base)
    assert len({sel.name(), hov.name(), normal.name()}) == 3, (sel.name(), hov.name(), normal.name())
    diff = max(abs(sel.red() - normal.red()), abs(sel.green() - normal.green()),
               abs(sel.blue() - normal.blue()))
    assert diff >= 12, (sel.name(), normal.name(), diff)
    print("  PASS  test_selected_card_differs_from_hover")


def test_sub_table_header_left_aligned():
    from PySide6.QtCore import Qt
    qss = app.styleSheet()
    app.setStyleSheet(M.APP_QSS)
    try:
        ed = Env().editor()
        ed.resize(1200, 800); ed.show()
        ed.current_cls_val = M._ALL_GROUPS
        ed._load_cls_list(); ed._load_item_list(); ed._load_editor(0)
        for _ in range(20): app.processEvents()
        view = next(iter(ed._sub_panels.values()))._view
        hdr = view.horizontalHeader()
        assert hdr.defaultAlignment() & Qt.AlignLeft, hdr.defaultAlignment()
        assert hdr.defaultAlignment() & Qt.AlignVCenter, hdr.defaultAlignment()
        ed.close()
    finally:
        app.setStyleSheet(qss)
    print("  PASS  test_sub_table_header_left_aligned")


if __name__ == "__main__":
    tests = [v for k, v in dict(globals()).items() if k.startswith("test_") and callable(v)]
    failed = 0
    for fn in tests:
        try:
            fn()
        except Exception as e:
            failed += 1
            import traceback
            print(f"  FAIL  {fn.__name__}: {e}")
            traceback.print_exc()
    print(f"\n{len(tests) - failed}/{len(tests)} passed")
    sys.exit(1 if failed else 0)
