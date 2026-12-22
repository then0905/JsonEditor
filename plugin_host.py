"""插件主機：編輯器本體不認得任何擴充，只提供這個主機和一組 API。

擴充＝ plugins/ 底下的一個資料夾：
    plugins/<id>/plugin.json    {"name", "version", "description", "enabled"}
    plugins/<id>/__init__.py    def register(api): ...

啟動時掃資料夾 → 讀 plugin.json → enabled 的載入並呼叫 register(api)。
擴充在 register 裡用 api 掛按鈕、監聽事件；載入或執行出錯一律攔下，不影響編輯器。
打包版的 plugins/ 放在 exe 旁邊（原始檔，不編進 exe），裝／拔擴充＝放進／刪掉資料夾。
"""
from __future__ import annotations

import importlib
import importlib.util
import json
import os
import sys
import traceback
from dataclasses import dataclass, field
from typing import Callable

MANIFEST = "plugin.json"
ERROR_COLOR = "#EF4444"


def default_plugin_dir() -> str:
    """打包版：exe 旁邊的 plugins/；原始碼執行：這個檔旁邊的 plugins/。"""
    frozen = getattr(sys, "frozen", False) or "__compiled__" in globals()
    base = os.path.dirname(sys.executable) if frozen else os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, "plugins")


@dataclass
class PluginInfo:
    id: str
    path: str
    name: str = ""
    version: str = ""
    description: str = ""
    enabled: bool = True
    status: str = "pending"         # loaded / disabled / error
    error: str = ""


@dataclass
class _Action:
    plugin: str
    text: str
    run: Callable
    when: Callable | None = None
    icon: str = ""
    tip: str = ""
    color: str = ""


@dataclass
class _Highlight:
    plugin: str
    spans: Callable
    when: Callable | None = None


class PluginAPI:
    """交給擴充 register(api) 用的介面。"""

    def __init__(self, info: PluginInfo):
        self._info = info
        self._actions: list[_Action] = []
        self._cell_listeners: list[Callable] = []
        self._highlights: list[_Highlight] = []

    @property
    def plugin_id(self) -> str:
        return self._info.id

    @property
    def plugin_dir(self) -> str:
        return self._info.path

    def add_action(self, text: str, run: Callable, *, when: Callable | None = None,
                   icon: str = "", tip: str = "", color: str = "") -> None:
        """加一個按鈕（放在項目清單上方的「擴充列」，同一個擴充的按鈕排在一起、前面標擴充名稱）。
        run(editor) 按下時呼叫；when(editor) 回傳 True 的表才顯示（省略＝每張表都顯示）；
        color 是按鈕底色（例 "#2563EB"，省略＝一般按鈕）。"""
        self._actions.append(_Action(self._info.id, text, run, when, icon, tip, color))

    def on_cell_changed(self, fn: Callable) -> None:
        """任何一格改了就呼叫 fn(manager, 表名, 列, 欄, 新值)。"""
        self._cell_listeners.append(fn)

    def add_text_highlight(self, spans: Callable, *, when: Callable | None = None) -> None:
        """表單文字框上色：spans(一行文字) 回傳 [(起點, 長度, 字色)]；when(editor) 同 add_action。"""
        self._highlights.append(_Highlight(self._info.id, spans, when))


class PluginHost:
    def __init__(self, dirs: list[str]):
        self.dirs = [d for d in dirs if d]
        self.plugins: list[PluginInfo] = []
        self._actions: list[_Action] = []
        self._cell_listeners: list[tuple[str, Callable]] = []
        self._highlights: list[_Highlight] = []

    # ── 載入 ──
    def load(self) -> list[PluginInfo]:
        self.plugins, self._actions, self._cell_listeners, self._highlights = [], [], [], []
        for base in self.dirs:
            if not os.path.isdir(base):
                continue
            for name in sorted(os.listdir(base)):
                path = os.path.join(base, name)
                if not os.path.isfile(os.path.join(path, MANIFEST)):
                    continue
                info = self._read_manifest(name, path)
                self.plugins.append(info)
                if info.status == "error":
                    continue
                if not info.enabled:
                    info.status = "disabled"
                    continue
                self._activate(info)
        return self.plugins

    @staticmethod
    def _read_manifest(pid: str, path: str) -> PluginInfo:
        info = PluginInfo(pid, os.path.normpath(path), name=pid)
        try:
            with open(os.path.join(path, MANIFEST), encoding="utf-8-sig") as f:
                m = json.load(f)
            if not isinstance(m, dict):
                raise ValueError("plugin.json 最外層要是物件")
        except Exception as e:
            info.status, info.error = "error", f"plugin.json 讀不了：{e}"
            return info
        info.name = str(m.get("name") or pid)
        info.version = str(m.get("version") or "")
        info.description = str(m.get("description") or "")
        info.enabled = m.get("enabled", True) is not False
        return info

    def _activate(self, info: PluginInfo) -> None:
        api = PluginAPI(info)
        try:
            mod = self._import(info)
            reg = getattr(mod, "register", None)
            if not callable(reg):
                raise AttributeError("__init__.py 沒有 register(api) 函式")
            reg(api)
        except Exception as e:
            info.status, info.error = "error", f"{type(e).__name__}: {e}"
            traceback.print_exc(file=sys.stderr)
            return                          # 註冊到一半的按鈕、監聽都不留
        self._actions += api._actions
        self._cell_listeners += [(info.id, fn) for fn in api._cell_listeners]
        self._highlights += api._highlights
        info.status = "loaded"

    @staticmethod
    def _under(file: str, folder: str) -> bool:
        f = os.path.normcase(os.path.abspath(file or ""))
        return f.startswith(os.path.normcase(os.path.abspath(folder)) + os.sep)

    def _import(self, info: PluginInfo):
        existing = sys.modules.get(info.id)
        if existing is not None:
            if self._under(getattr(existing, "__file__", ""), info.path):
                return existing
            raise ImportError(f"資料夾名稱「{info.id}」和已有的模組衝突，請改名")
        parent = os.path.dirname(info.path)
        if parent not in sys.path:
            sys.path.insert(0, parent)
        spec = importlib.util.find_spec(info.id)
        if spec is None or not self._under(spec.origin or "", info.path):
            raise ImportError(f"資料夾名稱「{info.id}」和已有的模組衝突，請改名")
        return importlib.import_module(info.id)

    # ── 給編輯器用 ──
    def actions_for(self, editor) -> list[tuple[str, str, str, Callable]]:
        """→ [(文字, 圖示, 提示, 已包好錯誤處理的函式)]；when 出錯的按鈕不顯示。"""
        out = []
        for a in self._actions:
            try:
                if a.when is not None and not a.when(editor):
                    continue
            except Exception:
                traceback.print_exc(file=sys.stderr)
                continue
            out.append((a.text, a.icon, a.tip, self._guard(editor, a)))
        return out

    def action_groups_for(self, editor) -> list[tuple[str, list[tuple[str, str, str, str, Callable]]]]:
        """→ [(擴充名稱, [(文字, 圖示, 提示, 底色, 已包好錯誤處理的函式)])]，依擴充分組、保持註冊順序。"""
        names = {p.id: p.name for p in self.plugins}
        groups: dict[str, list] = {}
        for a in self._actions:
            try:
                if a.when is not None and not a.when(editor):
                    continue
            except Exception:
                traceback.print_exc(file=sys.stderr)
                continue
            groups.setdefault(a.plugin, []).append((a.text, a.icon, a.tip, a.color, self._guard(editor, a)))
        return [(names.get(pid, pid), acts) for pid, acts in groups.items()]

    @staticmethod
    def _guard(editor, a: _Action):
        def run():
            try:
                a.run(editor)
            except Exception as e:
                traceback.print_exc(file=sys.stderr)
                sig = getattr(editor, "status_message", None)
                if sig is not None:
                    sig.emit(f"擴充出錯（{a.text}）：{e}", ERROR_COLOR)
        return run

    def text_highlight_spans(self, editor, text: str) -> list[tuple[int, int, str]]:
        """所有擴充對這行文字的上色區段；when 不符或出錯的擴充略過。"""
        out = []
        for h in self._highlights:
            try:
                if h.when is not None and not h.when(editor):
                    continue
                out += [(int(a), int(n), str(c)) for a, n, c in (h.spans(text) or [])]
            except Exception:
                traceback.print_exc(file=sys.stderr)
        return out

    def dispatch_cell_changed(self, manager, table, row, col, value) -> None:
        for _pid, fn in list(self._cell_listeners):
            try:
                fn(manager, table, row, col, value)
            except Exception:
                traceback.print_exc(file=sys.stderr)

    def self_check(self) -> list[dict]:
        """每個擴充的狀態＋把它資料夾裡每個 .py 都 import 一次（找出打包版少帶的模組）。"""
        out = []
        for info in self.plugins:
            errs = {}
            if info.status == "loaded":
                for fn in sorted(os.listdir(info.path)):
                    if not fn.endswith(".py") or fn == "__init__.py":
                        continue
                    name = f"{info.id}.{fn[:-3]}"
                    try:
                        importlib.import_module(name)
                    except Exception as e:
                        errs[name] = f"{type(e).__name__}: {e}"
            out.append({"id": info.id, "name": info.name, "version": info.version, "status": info.status,
                        "error": info.error, "path": info.path, "module_errors": errs})
        return out

    def set_enabled(self, pid: str, on: bool) -> None:
        """改 plugin.json 的 enabled（重開編輯器後生效）。"""
        for info in self.plugins:
            if info.id != pid:
                continue
            p = os.path.join(info.path, MANIFEST)
            with open(p, encoding="utf-8-sig") as f:
                m = json.load(f)
            m["enabled"] = bool(on)
            with open(p, "w", encoding="utf-8") as f:
                json.dump(m, f, ensure_ascii=False, indent=2)
            info.enabled = bool(on)


_HOST: PluginHost | None = None


def get_host() -> PluginHost:
    """全程式共用的主機（第一次取用時載入預設的 plugins 資料夾）。"""
    global _HOST
    if _HOST is None:
        _HOST = PluginHost([default_plugin_dir()])
        _HOST.load()
    return _HOST


def set_host(host: PluginHost | None) -> None:
    global _HOST
    _HOST = host
