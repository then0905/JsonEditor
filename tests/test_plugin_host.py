"""插件主機：掃 plugins 資料夾、讀 plugin.json、呼叫 register(api)（無 Qt）。

用法：  .venv/Scripts/python.exe tests/test_plugin_host.py
"""
import json
import os
import sys
import tempfile
import uuid

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

import plugin_host  # noqa: E402
from plugin_host import PluginHost  # noqa: E402


def make_plugin(base, pid, code, manifest=None):
    d = os.path.join(base, pid)
    os.makedirs(d)
    if manifest is not False:
        m = {"name": f"擴充 {pid}", "version": "1.0.0", "description": "測試用", "enabled": True}
        m.update(manifest or {})
        with open(os.path.join(d, "plugin.json"), "w", encoding="utf-8") as f:
            json.dump(m, f, ensure_ascii=False)
    with open(os.path.join(d, "__init__.py"), "w", encoding="utf-8") as f:
        f.write(code)
    return d


def uid(prefix):
    return f"{prefix}_{uuid.uuid4().hex[:8]}"


class FakeSignal:
    def __init__(self):
        self.got = []

    def emit(self, text, color):
        self.got.append((text, color))


class FakeEditor:
    def __init__(self, table):
        self.table_name = table
        self.status_message = FakeSignal()


GOOD = '''
CALLS = []
def register(api):
    api.add_action("按鈕A", lambda ed: CALLS.append(ed.table_name), icon="pencil", tip="提示",
                   when=lambda ed: ed.table_name == "SkillData")
    api.on_cell_changed(lambda m, t, r, c, v: CALLS.append((t, r, c, v)))
'''


def test_discovers_enabled_plugins_and_skips_disabled():
    base = tempfile.mkdtemp()
    good, off = uid("good"), uid("off")
    make_plugin(base, good, GOOD)
    make_plugin(base, off, "raise RuntimeError('停用的不該被載入')\n", {"enabled": False})
    make_plugin(base, uid("nomanifest"), "raise RuntimeError('沒有 plugin.json 不算擴充')\n", manifest=False)
    host = PluginHost([base])
    host.load()
    st = {p.id: p for p in host.plugins}
    assert set(st) == {good, off}
    assert st[good].status == "loaded" and st[good].name == f"擴充 {good}" and st[good].version == "1.0.0"
    assert st[off].status == "disabled" and off not in sys.modules


def test_actions_follow_when_and_run_with_editor():
    base = tempfile.mkdtemp()
    pid = uid("act")
    make_plugin(base, pid, GOOD)
    host = PluginHost([base])
    host.load()
    acts = host.actions_for(FakeEditor("SkillData"))
    assert [(t, i, tip) for t, i, tip, _f in acts] == [("按鈕A", "pencil", "提示")]
    assert host.actions_for(FakeEditor("Item")) == []
    acts[0][3]()
    assert sys.modules[pid].CALLS == ["SkillData"]


def test_action_groups_carry_plugin_name_and_color():
    base = tempfile.mkdtemp()
    pid = uid("grp")
    make_plugin(base, pid, '''
def register(api):
    api.add_action("藍", lambda ed: None, color="#2563EB", tip="t1")
    api.add_action("沒色", lambda ed: None)
    api.add_action("不顯示", lambda ed: None, when=lambda ed: False)
''', {"name": "我的擴充"})
    host = PluginHost([base])
    host.load()
    groups = host.action_groups_for(FakeEditor("Any"))
    assert [(name, [(t, tip, c) for t, _i, tip, c, _f in acts]) for name, acts in groups] == \
        [("我的擴充", [("藍", "t1", "#2563EB"), ("沒色", "", "")])]
    assert host.action_groups_for(FakeEditor("Any"))[0][1][0][4]() is None   # 包好錯誤處理的函式


def test_broken_plugins_reported_and_others_still_load():
    base = tempfile.mkdtemp()
    ok, syn, noreg, boom = uid("ok"), uid("syn"), uid("noreg"), uid("boom")
    make_plugin(base, ok, GOOD)
    make_plugin(base, syn, "def register(api)\n    pass\n")
    make_plugin(base, noreg, "X = 1\n")
    make_plugin(base, boom, '''
def register(api):
    api.add_action("半途", lambda ed: None)
    raise ValueError("註冊到一半壞掉")
''')
    host = PluginHost([base])
    host.load()
    st = {p.id: p for p in host.plugins}
    assert st[ok].status == "loaded"
    assert st[syn].status == "error" and "SyntaxError" in st[syn].error
    assert st[noreg].status == "error" and "register" in st[noreg].error
    assert st[boom].status == "error" and "註冊到一半壞掉" in st[boom].error
    texts = [t for t, *_ in host.actions_for(FakeEditor("SkillData"))]
    assert texts == ["按鈕A"]                          # 壞掉那個註冊到一半的按鈕不會留下來


def test_action_and_when_errors_are_guarded():
    base = tempfile.mkdtemp()
    pid = uid("err")
    make_plugin(base, pid, '''
def register(api):
    api.add_action("會壞", lambda ed: 1 / 0)
    api.add_action("條件壞", lambda ed: None, when=lambda ed: 1 / 0)
''')
    host = PluginHost([base])
    host.load()
    ed = FakeEditor("Any")
    acts = host.actions_for(ed)
    assert [t for t, *_ in acts] == ["會壞"]
    acts[0][3]()                                      # 不可往外拋
    assert ed.status_message.got and "會壞" in ed.status_message.got[0][0]


def test_cell_changed_dispatch_and_errors_swallowed():
    base = tempfile.mkdtemp()
    a, b = uid("cella"), uid("cellb")
    make_plugin(base, a, "def register(api):\n    api.on_cell_changed(lambda *x: 1 / 0)\n")
    make_plugin(base, b, GOOD)
    host = PluginHost([base])
    host.load()
    host.dispatch_cell_changed(None, "T", 3, "C", "v")
    assert sys.modules[b].CALLS == [("T", 3, "C", "v")]


def test_name_colliding_with_existing_module_is_rejected():
    base = tempfile.mkdtemp()
    make_plugin(base, "json", GOOD)
    host = PluginHost([base])
    host.load()
    p = host.plugins[0]
    assert p.status == "error" and "衝突" in p.error
    import json as real
    assert hasattr(real, "dumps")


def test_set_enabled_writes_manifest():
    base = tempfile.mkdtemp()
    pid = uid("tog")
    d = make_plugin(base, pid, GOOD)
    host = PluginHost([base])
    host.load()
    host.set_enabled(pid, False)
    with open(os.path.join(d, "plugin.json"), encoding="utf-8") as f:
        assert json.load(f)["enabled"] is False
    assert host.plugins[0].enabled is False


def test_self_check_imports_every_submodule():
    base = tempfile.mkdtemp()
    ok, bad = uid("chk_ok"), uid("chk_bad")
    d1 = make_plugin(base, ok, "def register(api):\n    pass\n")
    with open(os.path.join(d1, "helper.py"), "w", encoding="utf-8") as f:
        f.write("import html\nX = 1\n")
    d2 = make_plugin(base, bad, "def register(api):\n    pass\n")
    with open(os.path.join(d2, "ui.py"), "w", encoding="utf-8") as f:
        f.write("import a_module_that_does_not_exist_xyz\n")
    host = PluginHost([base])
    host.load()
    rep = {r["id"]: r for r in host.self_check()}
    assert rep[ok]["status"] == "loaded" and rep[ok]["module_errors"] == {}
    assert list(rep[bad]["module_errors"]) == [f"{bad}.ui"]
    assert "a_module_that_does_not_exist_xyz" in rep[bad]["module_errors"][f"{bad}.ui"]


def test_engine_source_does_not_name_any_plugin():
    for f in ("main.py", "json_data_manager.py", "plugin_host.py"):
        with open(os.path.join(ROOT, f), encoding="utf-8") as fh:
            src = fh.read().lower()
        assert "hlo" not in src, f"{f} 不該出現特定擴充的名字"


def test_repo_plugins_folder_loads_hlo_extension():
    host = PluginHost([plugin_host.default_plugin_dir()])
    host.load()
    st = {p.id: p for p in host.plugins}
    assert "hlo_skill_intro" in st and st["hlo_skill_intro"].status == "loaded", \
        [(p.id, p.status, p.error) for p in host.plugins]


def test_text_highlight_spans_follow_when_and_errors_are_swallowed():
    base = tempfile.mkdtemp()
    hl, bad = uid("hl"), uid("hlbad")
    make_plugin(base, hl, '''
import re
def register(api):
    api.add_text_highlight(lambda text: [(m.start(), m.end() - m.start(), "#22C55E") for m in re.finditer(r"\\{[^{}]+\\}", text)],
                           when=lambda ed: ed.table_name == "SkillData")
''')
    make_plugin(base, bad, "def register(api):\n    api.add_text_highlight(lambda text: 1 / 0)\n")
    host = PluginHost([base]); host.load()
    spans = host.text_highlight_spans(FakeEditor("SkillData"), "造成{150%:Damage}傷害")
    assert spans == [(2, 13, "#22C55E")], spans
    assert host.text_highlight_spans(FakeEditor("Item"), "造成{150%:Damage}傷害") == []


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
