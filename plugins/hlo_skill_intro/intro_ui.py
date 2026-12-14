"""HLO 擴充 UI：「從說明組出」預覽對話框、「說明對帳」報告視窗。

樣式與按鈕沿用主程式（APP_QSS、_C、_mk_btn）。主程式以腳本執行時模組名是 __main__，
所以從 editor 的類別所在模組取，不 import main（避免整個主程式被載入第二份）。
"""
from __future__ import annotations

import html
import sys

from PySide6.QtCore import Qt
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (QAbstractItemView, QComboBox, QDialog, QHBoxLayout, QLabel,
                               QTableWidget, QTableWidgetItem, QTabWidget, QTextBrowser,
                               QTreeWidget, QTreeWidgetItem, QVBoxLayout)

from .intro_apply import (ApplyPlan, Change, CompPlan, IntroNum, apply_plan, convert_intro, intro_refs, norm_cell,
                          compose_skill, plan_apply, review_notes, skill_catalog, skill_data, skill_shape,
                          table_attack_types, with_attack)
from .intro_placeholders import sync_text
from .intro_sync import write_intro
from .intro_rules import load_rules
from .settings import ensure_rules_path

HIT_BG = "#14532D"      # 認得的詞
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
    marks = [(a, b, HIT_BG, tip) for a, b, tip in composed.hits]
    marks += [(s, e, MISS_BG, "詞庫沒有這句的詞，或說得不夠清楚（要改寫）") for s, e, _t in composed.unmatched]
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


def breakdown_html(composed, C, notes=()) -> str:
    """每一句：句子 → 拆出的詞〔詞類〕 → 組出的組件。"""
    miss = {(s, e) for s, e, _t in composed.unmatched}
    narr = {(s, e) for s, e, _t in composed.narrative}
    lines = [f"<div style='color:{C['yellow']}'>待確認　{html.escape(note)}</div>" for note in notes]
    for cl in composed.clauses:
        words = "、".join(f"{html.escape(w)}〔{html.escape(k)}〕" for w, k in cl.words)
        if cl.made:
            tail = f"<span style='color:{C['green']}'>→ {html.escape('、'.join(cl.made))}</span>"
        elif (cl.start, cl.end) in narr:
            tail = f"<span style='color:{C['txt3']}'>（敘述句，不算落差）</span>"
        elif (cl.start, cl.end) in miss:
            tail = f"<span style='color:{C['yellow']}'>沒認出</span>"
        else:
            tail = f"<span style='color:{C['txt3']}'>（修飾整招，不另組組件）</span>"
        lines.append(f"<div style='margin:2px 0'>「{html.escape(cl.text)}」　"
                     f"<span style='color:{C['txt2']}'>{words or '—'}</span>　{tail}</div>")
    return "".join(lines)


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

        self.intro_key, text = intro_for(editor, self.idx)
        self.raw_intro = text
        master = with_attack(dict(editor.df.loc[self.idx]), table_attack_types(editor.manager, editor.table_name))
        catalog = {}
        if any(word in text for word in ("強化", "升級", "提升")) and "Job" in editor.df:
            same_job = editor.df[editor.df["Job"] == master.get("Job")]
            catalog = skill_catalog(
                (norm_cell(row.get("Job")), editor._resolve_textref("Name", norm_cell(row.get("Name"))),
                 norm_cell(row.get(pk))) for _, row in same_job.iterrows() if norm_cell(row.get("Name")))
        composed = compose_skill(text, rules, master, catalog)
        m = editor.manager
        sdf = m.sub_tables[f"{editor.table_name}.{_sub}"]
        mine = sdf[sdf[fk].astype(str) == self.pk_value]
        comp_rows = [(int(i), dict(r)) for i, r in mine.iterrows()]
        self.comp_rows = comp_rows
        self.plan: ApplyPlan = plan_apply(master, comp_rows, composed,
                                          set(editor.df.columns), set(sdf.columns))
        self.intro_html = highlight_html(composed.text, composed)
        notes = review_notes(composed, [cp.row_idx for cp in self.plan.comps])
        self.breakdown_html = breakdown_html(composed, C, notes)
        row_no = {idx: n + 1 for n, (idx, _r) in enumerate(comp_rows)}

        lo = QVBoxLayout(self)
        lo.setSpacing(8)
        cap = QLabel("說明文字　<span style='color:%s'>■</span> 認得的詞　"
                     "<span style='color:%s'>■</span> 沒認出／要改寫" % ("#22C55E", "#F59E0B"))
        cap.setStyleSheet(f"color:{C['txt2']}; font-size:12px; background:transparent;")
        lo.addWidget(cap)
        tb = QTextBrowser()
        tb.setHtml(f"<div style='font-size:14px; color:{C['txt']}'>{self.intro_html}</div>")
        tb.setMaximumHeight(84)
        tb.setStyleSheet(f"QTextBrowser{{background:{C['input']}; border:1px solid {C['border']};"
                         f" border-radius:6px; padding:4px;}}")
        lo.addWidget(tb)
        cap2 = QLabel("逐句拆解" + (f"　待確認 {len(notes)} 項" if notes else ""))
        cap2.setStyleSheet(f"color:{C['txt2']}; font-size:12px; background:transparent;")
        lo.addWidget(cap2)
        bd = QTextBrowser()
        bd.setHtml(f"<div style='font-size:12px; color:{C['txt']}'>{self.breakdown_html}</div>")
        bd.setMaximumHeight(154 if notes else 110)
        bd.setStyleSheet(tb.styleSheet())
        lo.addWidget(bd)

        errs = list(rule_errors or []) + self.plan.errors
        if errs:
            el = QLabel("⚠ " + "\n⚠ ".join(errs))
            el.setTextFormat(Qt.PlainText)
            el.setWordWrap(True)
            el.setStyleSheet(f"color:{C['yellow']}; font-size:12px; background:transparent;")
            lo.addWidget(el)

        self.tree = QTreeWidget()
        self.tree.setColumnCount(4)
        self.tree.setHeaderLabels(["項目", "現在", "→ 會填成", "來源"])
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
        if self.plan.intro:
            top = QTreeWidgetItem(self.tree, ["說明換成佔位符（寫回 SkillText）"])
            top.setForeground(0, QColor(C["txt2"]))
            for n in self.plan.intro:
                _check_item(top, n, [n.display, "", self.intro_preview(n), "數字"])
            top.setExpanded(True)
        if not (self.plan.skill or self.plan.comps):
            QTreeWidgetItem(self.tree, ["這段說明沒有組出任何東西"])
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

    def intro_preview(self, num) -> str:
        """這個數字會換成的佔位符（以目前勾選計算）。"""
        for n, ref in zip(self.plan.intro, intro_refs(self.plan, self.comp_rows)):
            if n is num:
                return f"{{{n.display}:{ref}}}" if ref else "（不轉換）"
        return ""

    def _sync(self):
        for it, obj in self._items:
            obj.checked = it.checkState(0) == Qt.Checked

    def _update_count(self):
        self._sync()
        tree = getattr(self, "tree", None)
        if tree is not None:
            tree.blockSignals(True)
            for it, obj in self._items:          # 勾選變了，佔位符的「第幾個」可能跟著變
                if isinstance(obj, IntroNum):
                    it.setText(2, self.intro_preview(obj))
            tree.blockSignals(False)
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
        msg = f"已填 {n_cells} 格、新增 {n_new} 個組件"
        n_ph = sum(1 for r in intro_refs(self.plan, self.comp_rows) if r)
        if n_ph:
            master, comps = skill_data(ed.manager, ed.table_name, self.pk_value)
            new_raw = convert_intro(self.raw_intro, self.plan, self.comp_rows)
            from .intro_sync import external_lookup
            new_raw = sync_text(new_raw, master or {}, comps, external_lookup(ed.manager)).text   # 沒勾的數值以 Data 為準
            if write_intro(ed.manager, ed.table_name, self.intro_key, new_raw):
                msg += f"、說明 {n_ph} 個數字換成佔位符"
            else:
                msg += "；說明沒寫回（找不到文字檔）"
        self.intro_written = n_ph
        ed.df = ed.manager.tables[ed.table_name]
        ed._load_editor(self.idx)
        ed._refresh_sub_tables(revalidate=True)
        ed._refresh_validation_visuals()
        ed.status_message.emit(msg, self.H._C["green"])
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


# ── 說明對帳 ─────────────────────────────────────────────────────────────
def _table_qss(C) -> str:
    return (f"QTableWidget{{background:{C['input']}; color:{C['txt']}; border:1px solid {C['border']};"
            f" border-radius:6px; gridline-color:{C['border']}; font-size:12px;}}"
            f"QTableWidget::item:selected{{background:{C['card']}; color:{C['txt']};}}"
            f"QHeaderView::section{{background:{C['panel']}; color:{C['txt2']}; border:none;"
            f" border-bottom:1px solid {C['border']}; padding:4px 6px;}}")


def _fmt_keys(keys) -> str:
    return "、".join(f"{c}({i})" if i else c for c, i in keys)


class ReconcileDialog(QDialog):
    ALL_JOBS = "全部職業"

    def __init__(self, editor, rules_path: str, navigate):
        H = _host(editor)
        super().__init__(editor)
        self.ed, self.H, self.rules_path, self.navigate = editor, H, rules_path, navigate
        C = H._C
        self.reports = []
        self.setWindowTitle(f"說明對帳 ─ {editor.table_name}")
        self.setStyleSheet(H.APP_QSS)
        self.setMinimumSize(900, 600)

        lo = QVBoxLayout(self)
        lo.setSpacing(8)
        top = QHBoxLayout()
        self.summary = QLabel()
        self.summary.setStyleSheet(f"color:{C['txt']}; font-size:13px; background:transparent;")
        top.addWidget(self.summary, 1)
        self.job = QComboBox()
        self.job.setMinimumWidth(160)
        self.job.currentIndexChanged.connect(lambda *_: self._fill())
        top.addWidget(self.job)
        lo.addLayout(top)
        self.err = QLabel()
        self.err.setWordWrap(True)
        self.err.setStyleSheet(f"color:{C['yellow']}; font-size:12px; background:transparent;")
        lo.addWidget(self.err)

        self.tabs = QTabWidget()
        self.t_drafts = self._mk_table(["技能ID", "名稱", "可組出的組件", "待確認／未識別"])
        self.t_drafts.setToolTip("雙擊技能可開啟預覽。按套用後才修改資料。")
        self.t_unmatched = self._mk_table(["技能ID", "名稱", "沒認出的句段"])
        self.t_rank = self._mk_table(["句段", "出現次數"])
        self.t_comp = self._mk_table(["技能ID", "名稱", "說明有、資料沒有", "資料有、說明沒講"])
        self.t_diff = self._mk_table(["技能ID", "組件", "欄位", "說明算出", "Data 現在"])
        self.t_stale = self._mk_table(["技能ID", "名稱", "說明寫", "資料值", "問題"])
        self.t_narr = self._mk_table(["技能ID", "名稱", "敘述句（沒有任何認得的詞）"])
        for t, name in ((self.t_unmatched, "沒認出的句段"), (self.t_rank, "出現次數排行"),
                        (self.t_comp, "組件對不上"), (self.t_diff, "數值不同"),
                        (self.t_stale, "說明數字過期"), (self.t_narr, "敘述句（不算落差）")):
            self.tabs.addTab(t, name)
        self.tabs.addTab(self.t_drafts, "尚未填組件")
        lo.addWidget(self.tabs, 1)

        hint = QLabel("雙擊一列跳到該技能。「尚未填組件」可雙擊開啟組出預覽。在規則檔的「詞庫」「組合」補詞、存檔後按「重新對帳」；"
                      "改過 Data 的數字可按「全部同步說明數字」。\n"
                      "「數值不同」只列說明裡寫了、和 Data 不一樣的數字，請判斷是說明還是 Data 要改；規則自己的預設值不會列進來。")
        hint.setStyleSheet(f"color:{C['txt3']}; font-size:11px; background:transparent;")
        lo.addWidget(hint)
        row = QHBoxLayout()
        b_open = H._mk_btn("開規則檔", "ghost")
        b_rerun = H._mk_btn("重新對帳", "primary")
        b_fill = H._mk_btn("從 Data 補數字到說明", "ghost")
        b_fill.setToolTip("說明裡沒寫數字的，照 Data 自動補成 {數字:組件}（套用前可逐筆勾選）")
        b_sync = H._mk_btn("全部同步說明數字", "ghost")
        b_sync.setToolTip("把說明裡 {數字:組件} 的數字全部改成 Data 的值（對不到資料的不動）")
        b_close = H._mk_btn("關閉", "ghost")
        for b in (b_open, b_rerun, b_fill, b_sync):
            b.setFixedHeight(32); b.setAutoDefault(False); row.addWidget(b)
        row.addStretch(1)
        b_close.setFixedHeight(32); b_close.setAutoDefault(False); row.addWidget(b_close)
        b_open.clicked.connect(self._open_rules)
        b_rerun.clicked.connect(self.rerun)
        b_sync.clicked.connect(lambda: self.sync_all())
        b_fill.clicked.connect(lambda: self.open_fill())
        b_close.clicked.connect(self.close)
        lo.addLayout(row)
        self.rerun()

    def _mk_table(self, headers):
        t = QTableWidget(0, len(headers))
        t.setHorizontalHeaderLabels(headers)
        t.setEditTriggers(QAbstractItemView.NoEditTriggers)
        t.setSelectionBehavior(QAbstractItemView.SelectRows)
        t.verticalHeader().setVisible(False)
        t.horizontalHeader().setStretchLastSection(True)
        t.setStyleSheet(_table_qss(self.H._C))
        t.cellDoubleClicked.connect(lambda r, _c, tt=t: self._goto(tt, r))
        return t

    def _name(self, master_key) -> str:
        key = norm_cell(master_key)
        return self.ed._resolve_textref("Name", key) if key else ""

    def rerun(self) -> None:
        from .intro_apply import collect_skills, reconcile
        from .intro_sync import stale_skills
        rules, errs = load_rules(self.rules_path)
        self.err.setText("⚠ " + "\n⚠ ".join(errs) if errs else "")
        self.err.setVisible(bool(errs))
        ed = self.ed
        items = collect_skills(ed.manager, ed.table_name,
                               lambda k: ed._resolve_textref("Intro", k))
        self._names = {r: self._name(m.get("Name")) for r, m, _c, _t in items}
        catalog = skill_catalog((norm_cell(m.get("Job")), self._names[r], m["__pk__"])
                                for r, m, _c, _t in items)
        self.reports = reconcile(items, rules, catalog)
        self.stale = stale_skills(ed.manager, ed.table_name)
        cur = self.job.currentText()
        jobs = sorted({r.job for r in self.reports if r.job})
        self.job.blockSignals(True)
        self.job.clear()
        self.job.addItems([self.ALL_JOBS] + jobs)
        if cur in jobs:
            self.job.setCurrentText(cur)
        self.job.blockSignals(False)
        self._fill()

    def _fill(self):
        from .intro_apply import unmatched_ranking
        job = self.job.currentText()
        reps = [r for r in self.reports if job in ("", self.ALL_JOBS) or r.job == job]
        n = {k: sum(1 for r in reps if r.status == k) for k in ("ok", "partial", "none", "empty")}
        self.summary.setText(f"完全對上 {n['ok']}　部分對上 {n['partial']}　對不上 {n['none']}"
                             f"　尚未填組件 {n['empty']}　（共 {len(reps)} 筆）")
        rows_u, rows_c, rows_d, rows_n = [], [], [], []
        for r in reps:
            nm = self._names.get(r.row_idx, "")
            rows_u += [(r, [r.skill_id, nm, s]) for s in r.unmatched]
            rows_n += [(r, [r.skill_id, nm, s]) for s in r.narrative]
            if r.status != "empty" and (r.missing or r.extra):
                rows_c.append((r, [r.skill_id, nm, _fmt_keys(r.missing), _fmt_keys(r.extra)]))
            rows_d += [(r, [r.skill_id, c, f, a, b]) for c, f, a, b in r.value_diffs]
        drafts = [r for r in reps if r.status == "empty"]
        suggested = sum(bool(r.missing) for r in drafts)
        if drafts:
            self.summary.setText(self.summary.text() + f"　有草稿 {suggested}　尚無組件建議 {len(drafts) - suggested}")
        rows = []
        for r in drafts:
            notes = list(r.review)
            notes.extend(s for s in r.unmatched if not any(s in note for note in r.review))
            if not r.intro:
                notes.append("讀不到說明文字")
            rows.append((r, [r.skill_id, self._names.get(r.row_idx, ""),
                             _fmt_keys(r.missing) or "尚無組件，請檢查說明", "、".join(notes) or "請核對預覽"]))
        self._put(self.t_drafts, rows)
        self.tabs.setTabText(self.tabs.indexOf(self.t_drafts), f"尚未填組件（{len(drafts)}）")
        self.t_drafts.setColumnWidth(0, 152)
        self.t_drafts.setColumnWidth(1, 120)
        self.t_drafts.setColumnWidth(2, 300)
        self._put(self.t_unmatched, rows_u)
        self._put(self.t_comp, rows_c)
        self._put(self.t_diff, rows_d)
        self._put(self.t_narr, rows_n)
        self._put(self.t_rank, [(None, [s, str(k)]) for s, k in unmatched_ranking(reps)])
        jobs = {r.skill_id: r.job for r in self.reports}
        rows_s = []
        for st in self.stale:
            if job not in ("", self.ALL_JOBS) and jobs.get(st.skill_id) != job:
                continue
            nm = self._names.get(st.row_idx, "")
            rows_s += [(st, [st.skill_id, nm, a, b, "說明數字和 Data 不同"]) for a, b in st.result.changes]
            rows_s += [(st, [st.skill_id, nm, "", "", e]) for e in st.result.errors]
        self._put(self.t_stale, rows_s)
        for t in (self.t_unmatched, self.t_comp, self.t_diff, self.t_rank, self.t_stale, self.t_narr):
            t.resizeColumnsToContents()

    @staticmethod
    def _put(t, rows):
        t.setRowCount(0)
        t.setRowCount(len(rows))
        for i, (rep, vals) in enumerate(rows):
            for j, v in enumerate(vals):
                it = QTableWidgetItem(v)
                it.setToolTip(v)
                if j == 0 and rep is not None:
                    it.setData(Qt.UserRole, rep.row_idx)
                t.setItem(i, j, it)

    def make_fill_dialog(self):
        from .intro_fill import plan_fill_all
        rules, errs = load_rules(self.rules_path)
        items, missing = plan_fill_all(self.ed.manager, self.ed.table_name, rules)
        return FillDialog(self, items, missing, errs)

    def open_fill(self):
        dlg = self.make_fill_dialog()
        if dlg.exec() and dlg.applied:
            self.rerun()

    def sync_all(self, confirm: bool = True) -> int:
        """把說明裡過期的數字全部改成 Data 的值。"""
        from .intro_sync import sync_all
        n = sum(1 for st in self.stale if st.result.changes)
        if not n:
            self.ed.status_message.emit("沒有過期的說明數字", self.H._C["green"])
            return 0
        if confirm:
            from PySide6.QtWidgets import QMessageBox
            ans = QMessageBox.question(self, "全部同步說明數字",
                                       f"要把 {n} 筆技能說明裡的數字改成 Data 的值嗎？\n"
                                       "（只改 {數字:組件} 裡的數字；改完要存 SkillText）")
            if ans != QMessageBox.Yes:
                return 0
        done = sync_all(self.ed.manager, self.ed.table_name)
        self.ed.status_message.emit(f"已同步 {done} 筆說明的數字", self.H._C["green"])
        self.rerun()
        return done

    def _goto(self, t, r):
        it = t.item(r, 0)
        idx = it.data(Qt.UserRole) if it is not None else None
        if idx is None:
            return
        if t is not self.t_drafts:
            self.navigate(self.ed.table_name, False, idx, None)
            return
        # 非模態對帳視窗開著時，主表可能已換列或改過 ID。重新核實後才開預覽。
        ed = self.ed
        ed.flush_pending_edits()
        shape = skill_shape(ed.manager, ed.table_name)
        if not shape or idx not in ed.df.index or norm_cell(ed.df.at[idx, shape[0]]) != it.text():
            self.rerun()
            return
        self.navigate(ed.table_name, False, idx, None)
        if ed.current_master_idx != idx or not intro_for(ed, idx)[1]:
            return
        rules, errs = load_rules(self.rules_path)
        dlg = ComposeDialog(ed, rules, errs)
        if dlg.exec() == QDialog.Accepted:
            self.rerun()
            self.raise_()

    def _open_rules(self):
        win = self.ed.window()
        fn = getattr(win, "_load_path", None)
        if callable(fn):
            fn(self.rules_path)


def open_reconcile(editor) -> None:
    editor.flush_pending_edits()
    path = ensure_rules_path(editor, editor.manager)
    if not path:
        return
    nav = getattr(editor.window(), "navigate_to", None)
    dlg = ReconcileDialog(editor, path, nav if callable(nav) else (lambda *a: None))
    dlg.setModal(False)
    editor._hlo_reconcile = dlg            # 保住參照，非模態視窗才不會被回收
    dlg.show()


# ── 從 Data 補數字到說明 ──────────────────────────────────────────────────
class FillDialog(QDialog):
    """整張表的補數字預覽：每筆一列、可勾選；另一頁列 Data 有、說明沒提到的組件。"""

    def __init__(self, rec: "ReconcileDialog", items, missing, rule_errors=()):
        super().__init__(rec)
        self.rec, self.ed, self.H = rec, rec.ed, rec.H
        self.items, self.missing, self.applied = items, missing, 0
        C = self.H._C
        self.setWindowTitle("從 Data 補數字到說明")
        self.setStyleSheet(self.H.APP_QSS)
        self.setMinimumSize(1000, 600)
        lo = QVBoxLayout(self)
        lo.setSpacing(8)
        cap = QLabel(f"說明裡沒寫數字的，照 Data 補成 {{數字:組件}}（數字取代「較高的、大量…」這類程度詞）。"
                     f"會改 {len(items)} 筆說明；判斷錯的取消勾選。")
        cap.setWordWrap(True)
        cap.setStyleSheet(f"color:{C['txt2']}; font-size:12px; background:transparent;")
        lo.addWidget(cap)
        if rule_errors:
            el = QLabel("⚠ " + "\n⚠ ".join(rule_errors))
            el.setTextFormat(Qt.PlainText)
            el.setWordWrap(True)
            el.setStyleSheet(f"color:{C['yellow']}; font-size:12px; background:transparent;")
            lo.addWidget(el)
        tabs = QTabWidget()
        self.table = rec._mk_table(["補", "技能ID", "名稱", "補之前", "補之後"])
        self.table.setWordWrap(True)
        self.missing_table = rec._mk_table(["技能ID", "名稱", "說明沒提到的組件"])
        tabs.addTab(self.table, f"會補的說明（{len(items)}）")
        tabs.addTab(self.missing_table, f"說明沒提到、要手動補（{len(missing)}）")
        lo.addWidget(tabs, 1)
        self._fill_tables()
        row = QHBoxLayout()
        b_all = self.H._mk_btn("全選", "ghost")
        b_none = self.H._mk_btn("全不選", "ghost")
        b_cancel = self.H._mk_btn("取消", "ghost")
        self.b_ok = self.H._mk_btn("套用", "primary")
        for b in (b_all, b_none, b_cancel, self.b_ok):
            b.setFixedHeight(32)
            b.setAutoDefault(False)
        row.addWidget(b_all); row.addWidget(b_none); row.addStretch(1)
        row.addWidget(b_cancel); row.addWidget(self.b_ok)
        lo.addLayout(row)
        b_all.clicked.connect(lambda: self._check_all(True))
        b_none.clicked.connect(lambda: self._check_all(False))
        b_cancel.clicked.connect(self.reject)
        self.b_ok.clicked.connect(self._ok)
        self.table.itemChanged.connect(lambda *_: self._update_count())
        self._update_count()

    def _fill_tables(self):
        t = self.table
        t.blockSignals(True)
        t.setRowCount(len(self.items))
        for r, it in enumerate(self.items):
            chk = QTableWidgetItem()
            chk.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled)
            chk.setCheckState(Qt.Checked if it.checked else Qt.Unchecked)
            t.setItem(r, 0, chk)
            sid = QTableWidgetItem(it.skill_id)
            sid.setData(Qt.UserRole, it.row_idx)
            t.setItem(r, 1, sid)
            t.setItem(r, 2, QTableWidgetItem(self.rec._names.get(it.row_idx, "")))
            t.setItem(r, 3, QTableWidgetItem(it.before))
            after = QTableWidgetItem(it.after)
            after.setForeground(QColor(self.H._C["green"]))
            tips = [("補上：" + "、".join(it.inserted)) if it.inserted else "",
                    ("換成佔位符：" + "、".join(it.converted)) if it.converted else ""]
            after.setToolTip("\n".join(x for x in tips if x))
            t.setItem(r, 4, after)
        t.resizeColumnsToContents()
        t.setColumnWidth(3, 420)
        t.blockSignals(False)
        mt = self.missing_table
        mt.setRowCount(len(self.missing))
        for r, m in enumerate(self.missing):
            sid = QTableWidgetItem(m.skill_id)
            sid.setData(Qt.UserRole, m.row_idx)
            mt.setItem(r, 0, sid)
            mt.setItem(r, 1, QTableWidgetItem(self.rec._names.get(m.row_idx, "")))
            mt.setItem(r, 2, QTableWidgetItem(f"{m.component}({m.status})" if m.status else m.component))
        mt.resizeColumnsToContents()

    def showEvent(self, ev):
        super().showEvent(ev)
        self.table.resizeRowsToContents()       # 顯示後欄寬才確定，這時再算換行後的列高

    def _sync(self):
        for r, it in enumerate(self.items):
            cell = self.table.item(r, 0)
            it.checked = cell is not None and cell.checkState() == Qt.Checked

    def _check_all(self, on: bool):
        self.table.blockSignals(True)
        for r in range(self.table.rowCount()):
            self.table.item(r, 0).setCheckState(Qt.Checked if on else Qt.Unchecked)
        self.table.blockSignals(False)
        self._update_count()

    def _update_count(self):
        self._sync()
        n = sum(1 for it in self.items if it.checked)
        self.b_ok.setText(f"套用（{n} 筆）")
        self.b_ok.setEnabled(n > 0)

    def apply(self) -> int:
        from .intro_fill import apply_fill
        self._sync()
        self.ed.flush_pending_edits()
        n = apply_fill(self.ed.manager, self.ed.table_name, self.items)
        self.applied = n
        self.ed.status_message.emit(f"已補 {n} 筆說明的數字（記得存檔）", self.H._C["green"])
        return n

    def _ok(self):
        self.apply()
        self.accept()
