"""HLO 擴充 UI：「從說明組出」預覽對話框、「說明對帳」報告視窗。

樣式與按鈕沿用主程式（APP_QSS、_C、_mk_btn）。主程式以腳本執行時模組名是 __main__，
所以從 editor 的類別所在模組取，不 import main（避免整個主程式被載入第二份）。
"""
from __future__ import annotations

import html
import sys

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (QDialog, QHBoxLayout, QLabel, QTextBrowser, QTreeWidget,
                               QTreeWidgetItem, QVBoxLayout)

from .intro_apply import ApplyPlan, Change, CompPlan, apply_plan, norm_cell, plan_apply, skill_shape
from .intro_rules import compose, load_rules
from .settings import ensure_rules_path

HIT_BG = "#14532D"      # 比中的片語
MISS_BG = "#713F12"     # 沒認出的句段


def _host(editor):
    return sys.modules[type(editor).__module__]


def _tree_qss(C) -> str:
    return (f"QTreeWidget{{background:{C['input']}; color:{C['txt']}; border:1px solid {C['border']};"
            f" border-radius:6px; font-size:12px;}}"
            f"QTreeWidget::item{{padding:3px 2px;}}"
            f"QTreeWidget::item:selected{{background:{C['card']}; color:{C['txt']};}}"
            f"QHeaderView::section{{background:{C['panel']}; color:{C['txt2']}; border:none;"
            f" border-bottom:1px solid {C['border']}; padding:4px 6px;}}")


def intro_for(editor, idx) -> tuple[str, str]:
    """→ (Intro key, 說明文字)；讀不到文字時文字為空字串。"""
    key = norm_cell(editor.df.at[idx, "Intro"]) if "Intro" in editor.df.columns else ""
    if not key:
        return "", ""
    text = editor._resolve_textref("Intro", key) or ""
    return key, ("" if text == key else text)


def highlight_html(text: str, composed) -> str:
    marks = [(m.start, m.end, HIT_BG, m.rule.rule_id) for m in composed.matches]
    marks += [(s, e, MISS_BG, "沒有規則認得這段") for s, e, _t in composed.unmatched]
    marks.sort()
    out, pos = [], 0
    for s, e, bg, tip in marks:
        if s < pos:
            continue
        out.append(html.escape(text[pos:s]))
        out.append(f'<span style="background:{bg};" title="{html.escape(tip)}">'
                   f'{html.escape(text[s:e])}</span>')
        pos = e
    out.append(html.escape(text[pos:]))
    return "".join(out)


# ── 從說明組出 ───────────────────────────────────────────────────────────
class ComposeDialog(QDialog):
    def __init__(self, editor, rules, rule_errors):
        H = _host(editor)
        super().__init__(editor)
        self.ed = editor
        self.H = H
        C = H._C
        self.idx = editor.current_master_idx
        pk, _sub, fk = skill_shape(editor.manager, editor.table_name)
        self.pk_value = norm_cell(editor.df.at[self.idx, pk])
        self.setWindowTitle(f"從說明組出 ─ {self.pk_value}")
        self.setStyleSheet(H.APP_QSS)
        self.setMinimumSize(760, 520)

        _key, text = intro_for(editor, self.idx)
        composed = compose(text, rules)
        m = editor.manager
        sdf = m.sub_tables[f"{editor.table_name}.{_sub}"]
        mine = sdf[sdf[fk].astype(str) == self.pk_value]
        comp_rows = [(int(i), dict(r)) for i, r in mine.iterrows()]
        master = dict(editor.df.loc[self.idx])
        self.plan: ApplyPlan = plan_apply(master, comp_rows, composed,
                                          set(editor.df.columns), set(sdf.columns))
        self.intro_html = highlight_html(text, composed)
        row_no = {idx: n + 1 for n, (idx, _r) in enumerate(comp_rows)}

        lo = QVBoxLayout(self)
        lo.setSpacing(8)
        cap = QLabel("說明文字　<span style='color:%s'>■</span> 比中的片語　"
                     "<span style='color:%s'>■</span> 沒有規則認得" % ("#22C55E", "#F59E0B"))
        cap.setStyleSheet(f"color:{C['txt2']}; font-size:12px; background:transparent;")
        lo.addWidget(cap)
        tb = QTextBrowser()
        tb.setHtml(f"<div style='font-size:14px; color:{C['txt']}'>{self.intro_html}</div>")
        tb.setMaximumHeight(84)
        tb.setStyleSheet(f"QTextBrowser{{background:{C['input']}; border:1px solid {C['border']};"
                         f" border-radius:6px; padding:4px;}}")
        lo.addWidget(tb)

        errs = list(rule_errors or []) + self.plan.errors
        if errs:
            el = QLabel("⚠ " + "\n⚠ ".join(errs))
            el.setWordWrap(True)
            el.setStyleSheet(f"color:{C['yellow']}; font-size:12px; background:transparent;")
            lo.addWidget(el)

        self.tree = QTreeWidget()
        self.tree.setColumnCount(4)
        self.tree.setHeaderLabels(["項目", "現在", "→ 會填成", "來源規則"])
        self.tree.setStyleSheet(_tree_qss(C))
        self.tree.setRootIsDecorated(True)
        self._items = []                    # [(item, Change|CompPlan)]
        self._by_obj = {}

        def _check_item(parent, obj, cols):
            it = QTreeWidgetItem(parent, cols)
            it.setFlags(it.flags() | Qt.ItemIsUserCheckable)
            it.setCheckState(0, Qt.Checked if obj.checked else Qt.Unchecked)
            self._items.append((it, obj))
            self._by_obj[id(obj)] = it
            return it

        if self.plan.skill:
            top = QTreeWidgetItem(self.tree, ["技能欄位"])
            for ch in self.plan.skill:
                _check_item(top, ch, [ch.field, ch.old, ch.new, ""])
            top.setExpanded(True)
        for cp in self.plan.comps:
            if cp.row_idx is None:
                top = _check_item(self.tree, cp, [f"＋新增 {cp.comp_id}", "", "", cp.origin])
                top.setForeground(0, QColor(C["green"]))
            else:
                top = QTreeWidgetItem(self.tree, [f"{cp.comp_id}（第 {row_no.get(cp.row_idx, '?')} 列，已有）",
                                                  "", "" if cp.changes else "不用改", cp.origin])
            for ch in cp.changes:
                _check_item(top, ch, [ch.field, ch.old, ch.new, ""])
            top.setExpanded(True)
        if not (self.plan.skill or self.plan.comps):
            QTreeWidgetItem(self.tree, ["沒有任何規則比中這段說明"])
        self.tree.setColumnWidth(0, 260)
        self.tree.setColumnWidth(1, 140)
        self.tree.setColumnWidth(2, 160)
        self.tree.itemChanged.connect(lambda *_: self._update_count())
        lo.addWidget(self.tree, 1)

        hint = QLabel("只補空格：已有值、且和規則不同的預設不勾；既有組件不會被刪。")
        hint.setStyleSheet(f"color:{C['txt3']}; font-size:11px; background:transparent;")
        lo.addWidget(hint)
        row = QHBoxLayout()
        row.addStretch(1)
        b_cancel = H._mk_btn("取消", "ghost")
        self.b_ok = H._mk_btn("套用", "primary")
        for b in (b_cancel, self.b_ok):
            b.setFixedHeight(32)
            b.setAutoDefault(False)
            row.addWidget(b)
        b_cancel.clicked.connect(self.reject)
        self.b_ok.clicked.connect(self._ok)
        lo.addLayout(row)
        self._update_count()

    def _sync(self):
        for it, obj in self._items:
            obj.checked = it.checkState(0) == Qt.Checked

    def _update_count(self):
        self._sync()
        n = self.plan.count()
        self.b_ok.setText(f"套用（{n} 處）")
        self.b_ok.setEnabled(n > 0)

    def set_checked(self, obj, on: bool):
        it = self._by_obj.get(id(obj))
        if it is not None:
            it.setCheckState(0, Qt.Checked if on else Qt.Unchecked)
        self._sync()

    def apply(self) -> tuple[int, int]:
        self._sync()
        ed = self.ed
        ed.flush_pending_edits()
        n_cells, n_new = apply_plan(ed.manager, ed.table_name, self.pk_value, self.plan)
        ed.df = ed.manager.tables[ed.table_name]
        ed._load_editor(self.idx)
        ed._refresh_sub_tables(revalidate=True)
        ed._refresh_validation_visuals()
        ed.status_message.emit(f"已填 {n_cells} 格、新增 {n_new} 個組件", self.H._C["green"])
        return n_cells, n_new

    def _ok(self):
        self.apply()
        self.accept()


def open_compose(editor) -> None:
    H = _host(editor)
    editor.flush_pending_edits()
    idx = editor.current_master_idx
    if idx is None or idx not in editor.df.index:
        editor.status_message.emit("先選一筆技能，再按「從說明組出」", H._C["yellow"])
        return
    key, text = intro_for(editor, idx)
    if not text:
        editor.status_message.emit(f"讀不到說明文字（Intro：{key or '空白'}）", H._C["yellow"])
        return
    path = ensure_rules_path(editor, editor.manager)
    if not path:
        return
    rules, errs = load_rules(path)
    ComposeDialog(editor, rules, errs).exec()


def open_reconcile(editor) -> None:          # Task 7 補完
    raise NotImplementedError
