"""🧩 擴充清單視窗與 App 接上插件主機（offscreen Qt）。

用法：  QT_QPA_PLATFORM=offscreen .venv/Scripts/python.exe tests/test_plugin_ui.py
"""
import json
import os
import sys
import tempfile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from test_copy_rename_ui import M  # noqa: E402
import plugin_host  # noqa: E402
from PySide6.QtCore import Qt  # noqa: E402
from PySide6.QtWidgets import QPushButton  # noqa: E402


def _plugin(base, pid, code, **manifest):
    d = os.path.join(base, pid)
    os.makedirs(d)
    with open(os.path.join(d, "plugin.json"), "w", encoding="utf-8") as f:
        json.dump({"name": pid, "version": "0.1", "description": f"{pid} 說明", **manifest}, f, ensure_ascii=False)
    with open(os.path.join(d, "__init__.py"), "w", encoding="utf-8") as f:
        f.write(code)
    return d


def _host():
    base = tempfile.mkdtemp()
    ok = _plugin(base, "ui_ok_plugin", "def register(api):\n    pass\n")
    _plugin(base, "ui_off_plugin", "def register(api):\n    pass\n", enabled=False)
    _plugin(base, "ui_bad_plugin", "X = 1\n")
    h = plugin_host.PluginHost([base])
    h.load()
    return h, ok


def test_dialog_lists_status_and_toggle_writes_manifest():
    h, ok_dir = _host()
    dlg = M.PluginsDialog(h)
    t = dlg.table
    rows = {t.item(r, 1).text(): r for r in range(t.rowCount())}
    assert set(rows) == {"ui_ok_plugin", "ui_off_plugin", "ui_bad_plugin"}
    assert t.item(rows["ui_ok_plugin"], 3).text() == "已載入"
    assert t.item(rows["ui_off_plugin"], 3).text() == "已停用"
    assert t.item(rows["ui_bad_plugin"], 3).text().startswith("載入失敗：")
    assert t.item(rows["ui_off_plugin"], 0).checkState() == Qt.Unchecked
    t.item(rows["ui_ok_plugin"], 0).setCheckState(Qt.Unchecked)
    with open(os.path.join(ok_dir, "plugin.json"), encoding="utf-8") as f:
        assert json.load(f)["enabled"] is False
    assert "重開" in dlg.note.text()


def test_app_has_plugins_button_and_wires_cell_changed():
    win = M.App()
    tips = [b.toolTip() for b in win.findChildren(QPushButton)]
    assert any(t.startswith("擴充") for t in tips)
    hooks = win._boot_mgr.hooks.get("cell_changed") or []
    assert plugin_host.get_host().dispatch_cell_changed in hooks
    win.close()


def _fmt_ranges(box):
    blk = box.document().firstBlock()
    return [(r.start, r.length, r.format.foreground().color().name()) for r in blk.layout().formats()]


def test_form_text_boxes_colored_by_plugin_highlight():
    from test_copy_rename_ui import Env
    base = tempfile.mkdtemp()
    _plugin(base, "ui_hl_plugin", "import re\n"
            "def register(api):\n"
            "    api.add_text_highlight(lambda t: [(m.start(), m.end() - m.start(), '#22c55e')"
            " for m in re.finditer(r'\\{[^{}]+\\}', t)], when=lambda ed: ed.table_name == 'Item')\n")
    h = plugin_host.PluginHost([base]); h.load()
    old = plugin_host._HOST
    plugin_host.set_host(h)
    try:
        env = Env()
        ed = env.editor()
        ed.current_cls_val = M._ALL_GROUPS
        ed._load_cls_list(); ed._load_item_list(); ed._load_editor(0)
        box = ed._field_panel._ref_boxes["Name"]
        box.setPlainText("造成{150%:Damage}傷害")
        assert (2, 13, "#22c55e") in _fmt_ranges(box), _fmt_ranges(box)
        box.setPlainText("沒有連動數字")
        assert _fmt_ranges(box) == []
    finally:
        plugin_host.set_host(old)


if __name__ == "__main__":
    tests = [v for k, v in dict(globals()).items() if k.startswith("test_") and callable(v)]
    failed = 0
    for fn in tests:
        try:
            fn(); print(f"  PASS  {fn.__name__}")
        except Exception as e:
            failed += 1
            import traceback
            print(f"  FAIL  {fn.__name__}: {e!r}"); traceback.print_exc()
    print(f"\n{len(tests) - failed}/{len(tests)} passed")
    sys.exit(1 if failed else 0)
