"""HLO 擴充 UI：「說明公式化系統」（說明 → 資料，可批次）、「說明公式化健檢」、補數字視窗。

三個視窗都不擋編輯器（非模態）：開著也能點清單、改資料。套用前會用「現在的資料」重算一次，
和預覽不同的技能就略過，不會把舊預覽蓋上去。

顏色固定代表方向：藍＝說明 → 資料、綠＝資料 → 說明（連動數字、補數字）、
琥珀＝要你處理的問題、灰＝不用處理。

樣式與按鈕沿用主程式（APP_QSS、_C、_mk_btn）。主程式以腳本執行時模組名是 __main__，
所以從 editor 的類別所在模組取，不 import main（避免整個主程式被載入第二份）。
"""
from __future__ import annotations

import html
import re
import sys
from dataclasses import dataclass, field

from PySide6.QtCore import QEvent, Qt, QTimer
from PySide6.QtGui import QColor, QFont
from PySide6.QtWidgets import (QAbstractItemView, QComboBox, QDialog, QHBoxLayout, QLabel,
                               QTableWidget, QTableWidgetItem, QTabWidget, QTextBrowser,
                               QTreeWidget, QTreeWidgetItem, QVBoxLayout, QWidget)

from .intro_apply import (ApplyPlan, IntroNum, apply_plan, convert_intro, intro_refs, norm_cell,
                          compose_skill, plan_apply, review_notes, skill_catalog, skill_data, skill_shape,
                          table_attack_types, with_attack)
from .intro_fill import FillResult, fill_intro
from .intro_placeholders import sync_text
from .intro_sync import edit_count, external_lookup, write_intro
from .intro_rules import load_rules
from .settings import ensure_rules_path

HIT_BG = "#14532D"      # 認得的詞
MISS_BG = "#713F12"     # 沒認出的句段

# 方向色：文字色、底色
BLUE, BLUE_BG = "#60A5FA", "#172554"         # 說明 → 資料
GREEN, GREEN_BG = "#34D399", "#052E2B"       # 資料 → 說明
AMBER, AMBER_BG = "#FBBF24", "#3B2604"       # 要處理
BTN_BLUE, BTN_GREEN, BTN_AMBER = "#2563EB", "#059669", "#D97706"


def _host(editor):
    return sys.modules[type(editor).__module__]


def _tree_qss(C) -> str:
    return (f"QTreeWidget{{background:{C['input']}; color:{C['txt']}; border:1px solid {C['border']};"
            f" border-radius:6px; font-size:12px;}}"
            f"QTreeWidget::item{{padding:3px 2px;}}"
            f"QTreeWidget::item:selected{{background:{C['card']}; color:{C['txt']};}}"
            f"QHeaderView::section{{background:{C['panel']}; color:{C['txt2']}; border:none;"
            f" border-bottom:1px solid {C['border']}; padding:4px 6px;}}")


def _tabs(C) -> QTabWidget:
    """分頁：深色底、選到的底線加粗；字色不寫在樣式表裡，才能每頁用 setTabTextColor 上自己的方向色。"""
    tw = QTabWidget()
    tw.setStyleSheet(f"QTabWidget::pane{{border:none;}}"
                     f"QTabBar::tab{{background:{C['panel']}; padding:7px 14px; margin-right:2px;"
                     f" border:1px solid {C['border']}; border-bottom:3px solid {C['panel']};"
                     f" border-top-left-radius:6px; border-top-right-radius:6px; font-size:12px;}}"
                     f"QTabBar::tab:selected{{background:{C['card']}; border-bottom:3px solid {C['txtAcc']};"
                     f" font-weight:600;}}"
                     f"QTabBar::tab:hover:!selected{{background:{C['cardH']};}}")
    return tw


def _banner(C, color: str, bg: str, title: str, body: str) -> QLabel:
    """一條有色邊的說明：粗體標題＋一句白話。"""
    lb = QLabel(f"<b style='color:{color}'>{html.escape(title)}</b>　{body}")
    lb.setWordWrap(True)
    lb.setTextFormat(Qt.RichText)
    lb.setStyleSheet(f"QLabel{{background:{bg}; border-left:4px solid {color}; border-radius:4px;"
                     f" padding:6px 10px; color:{C['txt']}; font-size:12px;}}")
    return lb


def _color_btn(H, text: str, color: str, icon: str | None = None, tip: str = ""):
    b = H._mk_btn(text, "", icon=icon, icon_color="white" if icon else None)
    b.setStyleSheet(f"QPushButton{{background:{color}; color:white; border:1px solid {color};"
                    f" border-radius:6px; padding:0 14px; font-weight:600;}}"
                    f"QPushButton:hover{{border:1px solid white;}}"
                    f"QPushButton:disabled{{background:#3A3A54; border-color:#3A3A54; color:#8B8BA3;}}")
    b.setFixedHeight(32)
    b.setAutoDefault(False)
    if tip:
        b.setToolTip(tip)
    return b


def _plain_btn(H, text: str, role: str = "ghost", tip: str = ""):
    b = H._mk_btn(text, role)
    b.setFixedHeight(32)
    b.setAutoDefault(False)
    if tip:
        b.setToolTip(tip)
    return b


def _caption(C, text: str) -> QLabel:
    lb = QLabel(text)
    lb.setTextFormat(Qt.RichText)
    lb.setStyleSheet(f"color:{C['txt2']}; font-size:12px; background:transparent;")
    return lb


def _warn_label(C, errs) -> QLabel:
    el = QLabel("⚠ " + "\n⚠ ".join(errs))
    el.setTextFormat(Qt.PlainText)
    el.setWordWrap(True)
    el.setStyleSheet(f"color:{AMBER}; font-size:12px; background:transparent;")
    return el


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


_PH_RX = re.compile(r"\{([^{}:]+):[^{}]+\}")


def filled_html(raw: str) -> str:
    """補完的說明：{顯示:參照} 只顯示數字，用綠色標出（和遊戲裡看到的一樣）。"""
    out, pos = [], 0
    for m in _PH_RX.finditer(raw):
        out += [html.escape(raw[pos:m.start()]), f"<b style='color:{GREEN}'>{html.escape(m.group(1))}</b>"]
        pos = m.end()
    return "".join(out) + html.escape(raw[pos:])


def breakdown_html(composed, C, notes=()) -> str:
    """每一句：句子 → 拆出的詞〔詞類〕 → 組出的組件。"""
    miss = {(s, e) for s, e, _t in composed.unmatched}
    narr = {(s, e) for s, e, _t in composed.narrative}
    lines = [f"<div style='color:{AMBER}'>待確認　{html.escape(note)}</div>" for note in notes]
    for cl in composed.clauses:
        words = "、".join(f"{html.escape(w)}〔{html.escape(k)}〕" for w, k in cl.words)
        if cl.made:
            tail = f"<span style='color:{BLUE}'>→ {html.escape('、'.join(cl.made))}</span>"
        elif (cl.start, cl.end) in narr:
            tail = f"<span style='color:{C['txt3']}'>（敘述句，不用處理）</span>"
        elif (cl.start, cl.end) in miss:
            tail = f"<span style='color:{AMBER}'>看不懂，要改寫或補詞庫</span>"
        else:
            tail = f"<span style='color:{C['txt3']}'>（修飾整招，不另組組件）</span>"
        lines.append(f"<div style='margin:2px 0'>「{html.escape(cl.text)}」　"
                     f"<span style='color:{C['txt2']}'>{words or '—'}</span>　{tail}</div>")
    return "".join(lines)


# ── 一招的計畫（批次就是很多招）──────────────────────────────────────────
@dataclass
class FillPick:
    """③ 資料 → 說明：補上說明沒寫的數字（勾選用）。"""
    inserted: list
    checked: bool = True


@dataclass
class SkillPlan:
    idx: int
    pk_value: str
    name: str
    intro_key: str
    raw_intro: str
    plan: ApplyPlan
    comp_rows: list
    intro_html: str
    breakdown_html: str
    notes: list = field(default_factory=list)
    checked: bool = True
    fill: FillResult | None = None          # 資料有、說明沒寫的數字（已有組件的招才算）
    fill_pick: FillPick | None = None

    def todo(self) -> int:
        """勾選的要改處數：① ② 的格子／組件／數字，加 ③ 補數字（算一處）。"""
        return self.plan.count() + (1 if self.fill_pick is not None and self.fill_pick.checked else 0)


def build_skill_plan(editor, idx, rules, C, cache: dict | None = None) -> SkillPlan | None:
    """讀這一招現在的資料與說明，算出「會填什麼」；讀不到說明文字回 None。
    cache 給批次共用（攻擊類型、同職業技能名單），省得每招重算整張表。"""
    cache = {} if cache is None else cache
    m = editor.manager
    pk, sub, fk = skill_shape(m, editor.table_name)
    key, text = intro_for(editor, idx)
    if not text:
        return None
    if "types" not in cache:
        cache["types"] = table_attack_types(m, editor.table_name)
    master = with_attack(dict(editor.df.loc[idx]), cache["types"])
    catalog = {}
    if any(word in text for word in ("強化", "升級", "提升")) and "Job" in editor.df:
        job = master.get("Job")
        if ("catalog", job) not in cache:
            same_job = editor.df[editor.df["Job"] == job]
            cache[("catalog", job)] = skill_catalog(
                (norm_cell(row.get("Job")), editor._resolve_textref("Name", norm_cell(row.get("Name"))),
                 norm_cell(row.get(pk))) for _, row in same_job.iterrows() if norm_cell(row.get("Name")))
        catalog = cache[("catalog", job)]
    composed = compose_skill(text, rules, master, catalog)
    pk_value = norm_cell(editor.df.at[idx, pk])
    sdf = m.sub_tables[f"{editor.table_name}.{sub}"]
    mine = sdf[sdf[fk].astype(str) == pk_value]
    comp_rows = [(int(i), dict(r)) for i, r in mine.iterrows()]
    plan = plan_apply(master, comp_rows, composed, set(editor.df.columns), set(sdf.columns))
    notes = review_notes(composed, [cp.row_idx for cp in plan.comps])
    name_key = norm_cell(master.get("Name"))
    name = editor._resolve_textref("Name", name_key) if name_key else ""
    fill = None
    if comp_rows:
        if "ext" not in cache:
            cache["ext"] = external_lookup(m, rules)
        fr = fill_intro(text, master, [r for _i, r in comp_rows], rules, cache["ext"])
        fill = fr if fr.inserted else None
    sp = SkillPlan(idx, pk_value, name or "", key, text, plan, comp_rows,
                   highlight_html(composed.text, composed), breakdown_html(composed, C, notes), notes,
                   fill=fill, fill_pick=FillPick(list(fill.inserted)) if fill else None)
    sp.checked = sp.todo() > 0
    return sp


def _leaves(plan: ApplyPlan):
    """所有可勾的項目，固定順序（兩份結構相同的計畫可以一對一搬勾選）。"""
    yield from plan.skill
    for cp in plan.comps:
        yield cp
        yield from cp.changes
    yield from plan.intro


def plan_signature(sp: SkillPlan) -> tuple:
    """計畫的內容（不含子表列號）：預覽之後資料有沒有被改過，就比這個。"""
    pos = {idx: i for i, (idx, _r) in enumerate(sp.comp_rows)}
    p = sp.plan
    return (sp.raw_intro, len(sp.comp_rows),
            tuple((c.field, c.old, c.new) for c in p.skill),
            tuple((pos.get(cp.row_idx) if cp.row_idx is not None else None, cp.comp_id,
                   tuple((c.field, c.old, c.new) for c in cp.changes)) for cp in p.comps),
            tuple((n.start, n.end, n.display, n.comp, n.field, n.key) for n in p.intro))


def apply_skill_plan(editor, sp: SkillPlan) -> tuple[int, int, int, bool]:
    """→ (填了幾格, 新增幾個組件, 幾個數字改成連動數字, 說明有沒有寫回成功)。"""
    m = editor.manager
    n_cells, n_new = apply_plan(m, editor.table_name, sp.pk_value, sp.plan)
    n_ph = sum(1 for r in intro_refs(sp.plan, sp.comp_rows) if r)
    wrote = True
    if n_ph:
        master, comps = skill_data(m, editor.table_name, sp.pk_value)
        new_raw = convert_intro(sp.raw_intro, sp.plan, sp.comp_rows)
        from .intro_sync import external_lookup
        new_raw = sync_text(new_raw, master or {}, comps, external_lookup(m)).text   # 沒勾的數值以 Data 為準
        wrote = write_intro(m, editor.table_name, sp.intro_key, new_raw)
    return n_cells, n_new, (n_ph if wrote else 0), wrote


def _summary(sp: SkillPlan) -> str:
    p = sp.plan
    n_cells = sum(1 for c in p.skill if c.checked) + sum(
        1 for cp in p.comps if cp.row_idx is not None for c in cp.changes if c.checked)
    n_new = sum(1 for cp in p.comps if cp.row_idx is None and cp.checked)
    n_ph = sum(1 for r in intro_refs(p, sp.comp_rows) if r)
    parts = []
    if n_new:
        parts.append(f"新增 {n_new} 個組件")
    if n_cells:
        parts.append(f"填 {n_cells} 格")
    if n_ph:
        parts.append(f"{n_ph} 個數字改成連動")
    if sp.fill_pick is not None and sp.fill_pick.checked:
        parts.append(f"補 {'、'.join(sp.fill_pick.inserted)}")
    return "、".join(parts) or "沒有要改的"


def selected_targets(editor) -> list:
    """清單目前選的技能（多選＝批次）。"""
    multi = getattr(editor, "_multi_idxs", None)
    if multi:
        return [i for i in multi if i in editor.df.index]
    idx = editor.current_master_idx
    return [idx] if idx is not None and idx in editor.df.index else []


def unfilled_targets(editor, visible_only: bool) -> list:
    """還沒有任何組件、但有說明文字的技能。visible_only＝只看左邊清單目前顯示的（分類、搜尋）。"""
    shape = skill_shape(editor.manager, editor.table_name)
    if shape is None:
        return []
    pk, sub, fk = shape
    sdf = editor.manager.sub_tables.get(f"{editor.table_name}.{sub}")
    has = set(sdf[fk].astype(str)) if sdf is not None else set()
    if visible_only:
        cl = getattr(editor, "_card_list", None)
        if cl is None:
            return []
        idxs = [cl.item(r).data(Qt.UserRole) for r in range(cl.count()) if not cl.item(r).isHidden()]
    else:
        idxs = list(editor.df.index)
    return [i for i in idxs if i in editor.df.index and norm_cell(editor.df.at[i, pk]) not in has
            and intro_for(editor, i)[1]]


# 處理範圍：(代號, 說明)
SCOPES = (("one", "只處理左邊清單點到的那一招"),
          ("picked", "左邊清單用 Ctrl／Shift 多選的技能"),
          ("list_unfilled", "左邊清單目前顯示的（目前分類、搜尋結果）裡，還沒有任何組件的技能"),
          ("all_unfilled", "整張表裡還沒有任何組件的技能"),
          ("custom", "從健檢送過來的技能"))


# ── 說明公式化系統 ────────────────────────────────────────────────────────
class IntroSystemWindow(QDialog):
    """說明 → 資料。上方「處理範圍」切換單招／批次；沒選技能也能開。不擋編輯器。"""

    def __init__(self, editor, rules, rule_errors=(), targets=None, rules_path: str | None = None,
                 source: str = ""):
        H = _host(editor)
        super().__init__(editor)
        self.ed, self.H = editor, H
        C = H._C
        self.rules, self.rule_errors, self.rules_path = rules, list(rule_errors or []), rules_path
        self.plans: list[SkillPlan] = []
        self.no_intro: list[str] = []
        self.current: SkillPlan | None = None
        self.targets: list = []
        self.source = ""
        self._items = []                    # [(item, 物件, SkillPlan)]
        self._by_obj = {}
        self._skill_items = {}              # id(SkillPlan) → 批次的技能列
        self._seen_edits = edit_count()
        self.scope = "one"
        self._custom: list = []
        self._custom_src = ""
        self.setWindowTitle("說明公式化系統")
        self.setStyleSheet(H.APP_QSS)
        self.setMinimumSize(900, 660)
        self.setModal(False)
        self.setWindowFlag(Qt.WindowMinMaxButtonsHint, True)

        lo = QVBoxLayout(self)
        lo.setSpacing(8)
        # 處理範圍：一眼看得到「可以批次」、每種範圍有幾招
        srow = QHBoxLayout()
        srow.setSpacing(6)
        s_lbl = QLabel("處理範圍")
        s_lbl.setStyleSheet(f"color:{C['txt']}; font-size:13px; font-weight:700; background:transparent;")
        srow.addWidget(s_lbl)
        self.scope_btns = {}
        for key, tip in SCOPES:
            b = H._mk_btn("", "ghost")
            b.setCheckable(True)
            b.setFixedHeight(32)
            b.setAutoDefault(False)
            b.setToolTip(tip)
            b.setStyleSheet(f"QPushButton{{background:{C['panel']}; color:{C['txt']}; border:1px solid {C['border']};"
                            f" border-radius:6px; padding:0 12px; font-size:12px;}}"
                            f"QPushButton:hover{{border-color:{BLUE};}}"
                            f"QPushButton:checked{{background:{BTN_BLUE}; color:white; border-color:{BTN_BLUE};}}"
                            f"QPushButton:disabled{{color:#6B6B85; border-color:{C['border']};}}")
            b.clicked.connect(lambda _=False, k=key: self.set_scope(k))
            self.scope_btns[key] = b
            srow.addWidget(b)
        srow.addStretch(1)
        b_refresh = _plain_btn(H, "重新整理", tip="用現在的資料和規則檔重算")
        b_refresh.clicked.connect(lambda: self.set_scope(self.scope))
        srow.addWidget(b_refresh)
        lo.addLayout(srow)

        lo.addWidget(_banner(C, BLUE, BLUE_BG, "說明 → 資料",
                             "讀說明文字，把看得出的組件和數字填進 SkillData。"
                             f"<b style='color:{BLUE}'>只填空格</b>：已有的值不覆蓋、組件不刪。"))
        lo.addWidget(_banner(C, GREEN, GREEN_BG, "說明數字 → 連動數字",
                             "例：135% 改成 {135%:Damage}。之後改資料，說明裡的數字會"
                             f"<b style='color:{GREEN}'>自動跟著變</b>。"
                             f"資料有、說明沒寫的數字（例：每秒提高攻擊力 → 每秒提高 10點 攻擊力）也會在 ③ 補上。"))
        top = QHBoxLayout()
        self.target_lbl = QLabel()
        self.target_lbl.setTextFormat(Qt.RichText)
        self.target_lbl.setStyleSheet(f"color:{C['txt']}; font-size:13px; background:transparent;")
        top.addWidget(self.target_lbl, 1)
        self.b_all = _plain_btn(H, "全部勾選", tip="批次裡每一招都勾")
        self.b_none = _plain_btn(H, "全部取消", tip="批次裡每一招都不勾（再自己挑要的）")
        self.b_all.clicked.connect(lambda: self.set_all_checked(True))
        self.b_none.clicked.connect(lambda: self.set_all_checked(False))
        top.addWidget(self.b_all)
        top.addWidget(self.b_none)
        lo.addLayout(top)

        self.cap = _caption(C, "")
        lo.addWidget(self.cap)
        self.tb = QTextBrowser()
        self.tb.setMaximumHeight(112)
        self.tb.setStyleSheet(f"QTextBrowser{{background:{C['input']}; border:1px solid {C['border']};"
                              f" border-radius:6px; padding:4px;}}")
        lo.addWidget(self.tb)
        self.cap2 = _caption(C, "")
        lo.addWidget(self.cap2)
        self.bd = QTextBrowser()
        self.bd.setMaximumHeight(130)
        self.bd.setStyleSheet(self.tb.styleSheet())
        lo.addWidget(self.bd)
        self.err = QLabel()
        self.err.setWordWrap(True)
        self.err.setTextFormat(Qt.PlainText)
        self.err.setStyleSheet(f"color:{AMBER}; font-size:12px; background:transparent;")
        lo.addWidget(self.err)

        self.tree = QTreeWidget()
        self.tree.setColumnCount(4)
        self.tree.setHeaderLabels(["項目", "現在", "→ 會變成", "來源"])
        self.tree.setStyleSheet(_tree_qss(C))
        self.tree.setRootIsDecorated(True)
        self.tree.itemChanged.connect(lambda *_: self._update_count())
        self.tree.currentItemChanged.connect(lambda cur, _p: self._show_item(cur))
        lo.addWidget(self.tree, 1)

        hint = QLabel("勾選的才會改。改完記得存檔（SkillData 和 SkillText）。"
                      "這個視窗開著也能繼續點清單、改資料：「這一招／清單多選」會跟著清單換；"
                      "批次範圍不會被換掉，點清單裡批次中的技能會跳到那一招。")
        hint.setWordWrap(True)
        hint.setStyleSheet(f"color:{C['txt3']}; font-size:11px; background:transparent;")
        lo.addWidget(hint)
        row = QHBoxLayout()
        row.addStretch(1)
        b_close = _plain_btn(H, "關閉")
        self.b_ok = _color_btn(H, "套用", BTN_BLUE)
        row.addWidget(b_close)
        row.addWidget(self.b_ok)
        b_close.clicked.connect(self.close)
        self.b_ok.clicked.connect(self.apply)
        lo.addLayout(row)

        self._follow_timer = QTimer(self)
        self._follow_timer.setSingleShot(True)
        self._follow_timer.timeout.connect(self.follow_selection)
        cl = getattr(editor, "_card_list", None)
        if cl is not None:
            cl.itemSelectionChanged.connect(self._follow_timer.start)   # 等編輯器先處理完選取
        self.open_for(targets, source)

    # ── 相容單招的寫法 ──
    @property
    def plan(self) -> ApplyPlan | None:
        return self.current.plan if self.current else None

    @property
    def pk_value(self) -> str:
        return self.current.pk_value if self.current else ""

    @property
    def intro_html(self) -> str:
        return self.current.intro_html if self.current else ""

    @property
    def breakdown_html(self) -> str:
        return self.current.breakdown_html if self.current else ""

    @property
    def batch(self) -> bool:
        return len(self.plans) + len(self.no_intro) > 1

    # ── 重算 ──
    def _reload_rules(self):
        if self.rules_path:
            self.rules, self.rule_errors = load_rules(self.rules_path)

    def refresh(self, targets, source: str = "") -> None:
        self._reload_rules()
        ed = self.ed
        self.targets = [i for i in targets if i in ed.df.index]
        self.source = source
        cache = {}
        self.plans, self.no_intro = [], []
        pk = skill_shape(ed.manager, ed.table_name)[0]
        for idx in self.targets:
            sp = build_skill_plan(ed, idx, self.rules, self.H._C, cache)
            if sp is None:
                self.no_intro.append(norm_cell(ed.df.at[idx, pk]))
            else:
                self.plans.append(sp)
        self.current = self.plans[0] if self.plans else None
        self._seen_edits = edit_count()
        self._build_tree()
        self._show_current()
        self._update_count()
        self._update_scope_btns()

    # ── 處理範圍 ──
    def _default_scope(self) -> str:
        """沒指定時：清單多選→多選；點了一招→這一招；什麼都沒選→還沒有資料的技能（批次）。"""
        ed = self.ed
        if len(getattr(ed, "_multi_idxs", None) or []) >= 2:
            return "picked"
        if selected_targets(ed):
            return "one"
        if unfilled_targets(ed, True):
            return "list_unfilled"
        if unfilled_targets(ed, False):
            return "all_unfilled"
        return "one"

    def _targets_for(self, scope: str) -> list:
        ed = self.ed
        if scope == "one":
            idx = ed.current_master_idx
            return [idx] if idx is not None and idx in ed.df.index else []
        if scope == "picked":
            return [i for i in (getattr(ed, "_multi_idxs", None) or []) if i in ed.df.index]
        if scope == "list_unfilled":
            return unfilled_targets(ed, True)
        if scope == "all_unfilled":
            return unfilled_targets(ed, False)
        return [i for i in self._custom if i in ed.df.index]

    def open_for(self, targets=None, source: str = "") -> None:
        """targets 省略＝依清單選取自動挑範圍；一批（或有來源說明）＝「指定的技能」範圍。"""
        if targets is None:
            self.set_scope(self._default_scope())
        elif len(targets) > 1 or source:
            self._custom, self._custom_src = list(targets), source or "指定的技能"
            self.scope = "custom"
            self.refresh(targets, self._custom_src)
        else:
            self.scope = "one"
            self.refresh(targets)

    def set_scope(self, scope: str) -> None:
        self.scope = scope
        self.refresh(self._targets_for(scope), self._custom_src if scope == "custom" else "")

    def _update_scope_btns(self):
        ed = self.ed
        one = self._targets_for("one")
        pk = skill_shape(ed.manager, ed.table_name)[0]
        n_pick = len(self._targets_for("picked"))
        n_list = len(unfilled_targets(ed, True))
        n_all = len(unfilled_targets(ed, False))
        texts = {
            "one": f"這一招：{norm_cell(ed.df.at[one[0], pk])}" if one else "這一招（清單點一招）",
            "picked": f"清單多選的 {n_pick} 招" if n_pick >= 2 else "清單多選（Ctrl／Shift）",
            "list_unfilled": f"清單裡還沒有資料的 {n_list} 招",
            "all_unfilled": f"整張表還沒有資料的 {n_all} 招",
            "custom": f"{self._custom_src}：{len(self._custom)} 招",
        }
        enabled = {"one": bool(one) or self.scope == "one", "picked": n_pick >= 2,
                   "list_unfilled": n_list > 0, "all_unfilled": n_all > 0, "custom": bool(self._custom)}
        for key, b in self.scope_btns.items():
            b.setText(texts[key])
            b.setEnabled(enabled[key] or key == self.scope)
            b.setChecked(key == self.scope)
        self.scope_btns["custom"].setVisible(bool(self._custom))
        self.b_all.setVisible(self.batch)
        self.b_none.setVisible(self.batch)

    def follow_selection(self):
        """「這一招／清單多選」跟著清單換；批次範圍不換，點到批次裡的技能就跳過去。"""
        if not self.isVisible():
            return
        ed = self.ed
        if self.scope in ("one", "picked"):
            scope = "picked" if len(getattr(ed, "_multi_idxs", None) or []) >= 2 else "one"
            t = self._targets_for(scope)
            if t and (scope != self.scope or t != self.targets):
                self.scope = scope
                self.refresh(t)
                return
        else:
            idx = ed.current_master_idx
            for sp in self.plans:
                if sp.idx == idx:
                    head = self._skill_items.get(id(sp))
                    if head is not None:
                        self.tree.setCurrentItem(head)
                        self.tree.scrollToItem(head)
                    self.current = sp
                    self._show_current()
                    break
        self._update_scope_btns()

    def changeEvent(self, ev):
        super().changeEvent(ev)
        if ev.type() == QEvent.ActivationChange and self.isActiveWindow() and edit_count() != self._seen_edits:
            self.refresh(self.targets, self.source)     # 視窗開著時資料被改過 → 回來時重算

    def set_all_checked(self, on: bool) -> None:
        """批次：每一招（有東西可改的）全勾／全不勾。"""
        self.tree.blockSignals(True)
        for sp in self.plans:
            head = self._skill_items.get(id(sp))
            if head is not None and sp.todo():
                head.setCheckState(0, Qt.Checked if on else Qt.Unchecked)
        self.tree.blockSignals(False)
        self._update_count()

    # ── 畫面 ──
    def _target_text(self) -> str:
        C = self.H._C
        if not self.targets:
            return (f"<span style='color:{AMBER}'>還沒選技能：在左邊清單點一招，"
                    f"或在上面「處理範圍」選一個批次範圍</span>")
        if not self.batch:
            sp = self.current
            sid = sp.pk_value if sp else (self.no_intro[0] if self.no_intro else "")
            nm = f"　{html.escape(sp.name)}" if sp and sp.name else ""
            return (f"處理：<b style='color:{BLUE}'>{html.escape(sid)}</b>{nm}　"
                    f"<span style='color:{C['txt3']}'>要一次處理很多招 → 上面選批次範圍</span>")
        return (f"<b style='color:{BLUE}'>批次 {len(self.targets)} 招</b>"
                f"　<span style='color:{C['txt3']}'>點下面的技能看它的說明拆解；每招可以勾或不勾</span>")

    def _show_current(self):
        C = self.H._C
        self.target_lbl.setText(self._target_text())
        sp = self.current
        self.cap.setText("說明文字　<span style='color:#22C55E'>■</span> 認得的詞　"
                         "<span style='color:#F59E0B'>■</span> 看不懂／要改寫"
                         + (f"　<b style='color:{C['txt']}'>{html.escape(sp.pk_value)}</b>" if sp and self.batch else ""))
        after = ""
        if sp and sp.fill is not None:
            after = (f"<div style='font-size:13px; color:{C['txt2']}; margin-top:6px'>"
                     f"<b style='color:{GREEN}'>③ 補數字後：</b>{filled_html(sp.fill.text)}</div>")
        self.tb.setHtml(f"<div style='font-size:14px; color:{C['txt']}'>{sp.intro_html if sp else ''}</div>{after}")
        self.cap2.setText("逐句拆解" + (f"　<span style='color:{AMBER}'>待確認 {len(sp.notes)} 項</span>"
                                    if sp and sp.notes else ""))
        self.bd.setHtml(f"<div style='font-size:12px; color:{C['txt']}'>{sp.breakdown_html if sp else ''}</div>")
        errs = list(self.rule_errors) + (sp.plan.errors if sp else [])
        if self.no_intro and not self.batch:
            errs.append(f"讀不到說明文字（{self.no_intro[0]}）")
        self.err.setText("⚠ " + "\n⚠ ".join(errs) if errs else "")
        self.err.setVisible(bool(errs))

    def _show_item(self, item):
        while item is not None and item.parent() is not None:
            item = item.parent()
        for sp in self.plans:
            if self._skill_items.get(id(sp)) is item and sp is not self.current:
                self.current = sp
                self._show_current()
                return

    def _section(self, parent, text: str, color: str):
        it = QTreeWidgetItem(parent, [text]) if parent is not None else QTreeWidgetItem(self.tree, [text])
        it.setForeground(0, QColor(color))
        f = QFont()
        f.setBold(True)
        it.setFont(0, f)
        it.setExpanded(True)
        return it

    def _check_item(self, parent, obj, cols, sp):
        it = QTreeWidgetItem(parent, cols)
        it.setFlags(it.flags() | Qt.ItemIsUserCheckable)
        it.setCheckState(0, Qt.Checked if obj.checked else Qt.Unchecked)
        self._items.append((it, obj, sp))
        self._by_obj[id(obj)] = it
        return it

    def _add_plan(self, parent, sp: SkillPlan):
        """一招的兩段：① 寫進資料（藍）、② 連動數字（綠）。"""
        C = self.H._C
        row_no = {idx: n + 1 for n, (idx, _r) in enumerate(sp.comp_rows)}
        p = sp.plan
        sec = self._section(parent, "① 說明 → 資料：寫進 SkillData", BLUE)
        if p.skill:
            top = QTreeWidgetItem(sec, ["技能欄位"])
            for ch in p.skill:
                self._check_item(top, ch, [ch.field, ch.old, ch.new, ""], sp)
            top.setExpanded(True)
        for cp in p.comps:
            if cp.row_idx is None:
                top = self._check_item(sec, cp, [f"＋新增 {cp.comp_id}", "", "", cp.origin], sp)
                top.setForeground(0, QColor(BLUE))
            else:
                top = QTreeWidgetItem(sec, [f"{cp.comp_id}（第 {row_no.get(cp.row_idx, '?')} 列，已有）",
                                            "", "" if cp.changes else "不用改", cp.origin])
                if not cp.changes:
                    top.setForeground(2, QColor(C["txt3"]))
            for ch in cp.changes:
                self._check_item(top, ch, [ch.field, ch.old, ch.new, ""], sp)
            top.setExpanded(True)
        if not (p.skill or p.comps):
            it = QTreeWidgetItem(sec, ["這段說明沒有組出任何東西"])
            it.setForeground(0, QColor(C["txt3"]))
        if p.intro:
            sec2 = self._section(parent, "② 說明數字 → 連動數字：寫回 SkillText", GREEN)
            for n in p.intro:
                it = self._check_item(sec2, n, [n.display, "", self.intro_preview(n), "數字"], sp)
                it.setForeground(2, QColor(GREEN))
        if sp.fill_pick is not None:
            sec3 = self._section(parent, "③ 資料 → 說明：補上沒寫的數字", GREEN)
            it = self._check_item(sec3, sp.fill_pick, [f"補上 {'、'.join(sp.fill_pick.inserted)}", "",
                                                       "說明上方看補完的樣子", "資料"], sp)
            it.setForeground(0, QColor(GREEN))
            it.setForeground(2, QColor(C["txt3"]))

    def _build_tree(self):
        C = self.H._C
        t = self.tree
        t.blockSignals(True)
        t.clear()
        self._items, self._by_obj, self._skill_items = [], {}, {}
        if not self.batch:
            if self.current is not None:
                self._add_plan(None, self.current)
            elif not self.targets:
                QTreeWidgetItem(t, ["（還沒選技能）"]).setForeground(0, QColor(C["txt3"]))
        else:
            for sp in self.plans:
                head = QTreeWidgetItem(t, [f"{sp.pk_value}　{sp.name}", "", _summary(sp), ""])
                head.setFlags(head.flags() | Qt.ItemIsUserCheckable)
                nothing = sp.todo() == 0
                head.setCheckState(0, Qt.Checked if sp.checked and not nothing else Qt.Unchecked)
                head.setForeground(0, QColor(C["txt3"] if nothing else C["txt"]))
                head.setForeground(2, QColor(C["txt3"] if nothing else BLUE))
                if sp.notes or sp.plan.errors:
                    head.setText(3, f"待確認 {len(sp.notes) + len(sp.plan.errors)}")
                    head.setForeground(3, QColor(AMBER))
                self._skill_items[id(sp)] = head
                self._add_plan(head, sp)
                head.setExpanded(False)
            for sid in self.no_intro:
                it = QTreeWidgetItem(t, [sid, "", "讀不到說明文字", ""])
                it.setForeground(0, QColor(C["txt3"]))
                it.setForeground(2, QColor(AMBER))
        t.setColumnWidth(0, 300)
        t.setColumnWidth(1, 130)
        t.setColumnWidth(2, 190)
        t.blockSignals(False)

    def intro_preview(self, num) -> str:
        """這個數字會換成的連動數字（以目前勾選計算）。"""
        for sp in self.plans:
            for n, ref in zip(sp.plan.intro, intro_refs(sp.plan, sp.comp_rows)):
                if n is num:
                    return f"{{{n.display}:{ref}}}" if ref else "（不轉換）"
        return ""

    def _sync(self):
        for it, obj, _sp in self._items:
            obj.checked = it.checkState(0) == Qt.Checked
        for sp in self.plans:
            head = self._skill_items.get(id(sp))
            if head is not None:
                sp.checked = head.checkState(0) == Qt.Checked

    def count(self) -> int:
        return sum(sp.todo() for sp in self.plans if sp.checked or not self.batch)

    def _update_count(self):
        self._sync()
        self.tree.blockSignals(True)
        for it, obj, _sp in self._items:          # 勾選變了，連動數字的「第幾個」可能跟著變
            if isinstance(obj, IntroNum):
                it.setText(2, self.intro_preview(obj))
        for sp in self.plans:
            head = self._skill_items.get(id(sp))
            if head is not None:
                head.setText(2, _summary(sp))
        self.tree.blockSignals(False)
        n = self.count()
        k = sum(1 for sp in self.plans if (sp.checked or not self.batch) and sp.todo())
        self.b_ok.setText(f"套用（{k} 招、{n} 處）" if self.batch else f"套用（{n} 處）")
        self.b_ok.setEnabled(n > 0)

    def set_checked(self, obj, on: bool):
        it = self._by_obj.get(id(obj))
        if it is not None:
            it.setCheckState(0, Qt.Checked if on else Qt.Unchecked)
        self._sync()

    def set_skill_checked(self, sp: SkillPlan, on: bool):
        head = self._skill_items.get(id(sp))
        if head is not None:
            head.setCheckState(0, Qt.Checked if on else Qt.Unchecked)
        self._sync()

    # ── 套用 ──
    def apply(self) -> tuple[int, int]:
        """套用勾選的；每招先用現在的資料重算，和預覽不一樣的略過。→ (填幾格, 新增幾個組件)。"""
        self._sync()
        ed, C = self.ed, self.H._C
        ed.flush_pending_edits()
        self._reload_rules()
        pk = skill_shape(ed.manager, ed.table_name)[0]
        tot = [0, 0, 0]
        done, stale, unwritten, n_fill = 0, [], [], 0
        cache = {}
        for sp in self.plans:
            if (self.batch and not sp.checked) or not sp.todo():
                continue
            hits = ed.df.index[ed.df[pk].astype(str) == sp.pk_value]
            fresh = build_skill_plan(ed, hits[0], self.rules, C, cache) if len(hits) else None
            if fresh is None or plan_signature(fresh) != plan_signature(sp):
                stale.append(sp.pk_value)
                continue
            for a, b in zip(_leaves(sp.plan), _leaves(fresh.plan)):
                b.checked = a.checked
            did = False
            if fresh.plan.count():
                did = True
                n_cells, n_new, n_ph, wrote = apply_skill_plan(ed, fresh)
                tot[0] += n_cells
                tot[1] += n_new
                tot[2] += n_ph
                if not wrote:
                    unwritten.append(sp.pk_value)
            if sp.fill_pick is not None and sp.fill_pick.checked:
                # ① ② 寫完後用「現在的」說明和資料再算一次；補的數字和預覽不同（資料被改過）就略過
                after = build_skill_plan(ed, hits[0], self.rules, C, {})
                if after is None or after.fill is None or after.fill.inserted != sp.fill_pick.inserted:
                    stale.append(sp.pk_value)
                elif write_intro(ed.manager, ed.table_name, after.intro_key, after.fill.text):
                    n_fill += 1
                    did = True
                else:
                    unwritten.append(sp.pk_value)
            done += did
        parts = []
        if tot[0] or tot[1] or not n_fill:
            parts.append(f"已填 {tot[0]} 格、新增 {tot[1]} 個組件")
        if tot[2]:
            parts.append(f"{tot[2]} 個說明數字改成連動數字")
        if n_fill:
            parts.append(f"補上 {n_fill} 招說明沒寫的數字")
        msg = (f"已處理 {done} 招：" if self.batch else "") + "、".join(parts)
        if unwritten:
            msg += f"；說明沒寫回（找不到文字檔）：{'、'.join(unwritten)}"
        if stale:
            msg += f"；資料在視窗開著時被改過，略過 {'、'.join(stale)}（已重新整理，請再確認）"
        self.intro_written = tot[2]
        ed.df = ed.manager.tables[ed.table_name]
        multi = getattr(ed, "_multi_idxs", None)
        if multi:
            ed._enter_multi(multi)
        elif ed.current_master_idx is not None and ed.current_master_idx in ed.df.index:
            ed._load_editor(ed.current_master_idx)
        ed._refresh_sub_tables(revalidate=True)
        ed._refresh_validation_visuals()
        ed.status_message.emit(msg, C["yellow"] if stale else C["green"])
        self.refresh(self.targets, self.source)
        rec = getattr(ed, "_hlo_reconcile", None)
        if rec is not None and rec.isVisible():
            rec.rerun()
        return tot[0], tot[1]


def open_compose(editor, targets=None, source: str = "") -> "IntroSystemWindow | None":
    """開（或叫回）說明公式化系統。targets 省略＝依清單選取自動挑範圍；沒選也開得起來。"""
    H = _host(editor)
    editor.flush_pending_edits()
    tg = selected_targets(editor) if targets is None else targets
    if len(tg) == 1 and not intro_for(editor, tg[0])[1]:
        key = intro_for(editor, tg[0])[0]
        editor.status_message.emit(f"讀不到說明文字（Intro：{key or '空白'}）", H._C["yellow"])
    path = ensure_rules_path(editor, editor.manager)
    if not path:
        return None
    win = getattr(editor, "_hlo_system", None)
    if win is None:
        rules, errs = load_rules(path)
        win = IntroSystemWindow(editor, rules, errs, targets=targets, rules_path=path, source=source)
        editor._hlo_system = win            # 保住參照，非模態視窗才不會被回收
    else:
        win.rules_path = path
        win.open_for(targets, source)
    win.show()
    win.raise_()
    win.activateWindow()
    return win


# ── 說明公式化健檢 ────────────────────────────────────────────────────────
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

    # 分頁：(屬性, 標題, 顏色, 這頁在講什麼)
    TABS = [
        ("t_drafts", "還沒有資料的技能", BLUE,
         "說明有了、SkillData 還沒有組件。可以按下面藍色按鈕一次批次填，或雙擊一列打開那一招。"),
        ("t_unmatched", "看不懂的句子", AMBER,
         "這些句子裡沒有詞庫認得的詞。到規則檔「詞庫」「組合」補詞，或把說明改寫清楚。"),
        ("t_rank", "最常看不懂的句子", AMBER,
         "同一句出現越多次，補一個詞能解決越多招，建議從上面補起。"),
        ("t_comp", "組件不一致", AMBER,
         "說明講到、資料沒有的組件；或資料有、說明沒講的組件。判斷要改說明還是改資料。"),
        ("t_diff", "數字不一致", AMBER,
         "說明寫的數字（不是連動數字）和資料不同。判斷要改說明還是改資料；規則自己的預設值不會列進來。"),
        ("t_stale", "連動數字還沒更新", AMBER,
         "說明裡的連動數字和資料不同（通常是改過資料）。按下面綠色「更新過期的數字」一次改好。"),
        ("t_narr", "純敘述句", None,
         "沒有任何認得的詞、純描述的句子（例：揮出武器）。不用處理，列出來給你確認。"),
    ]

    def __init__(self, editor, rules_path: str, navigate):
        H = _host(editor)
        super().__init__(editor)
        self.ed, self.H, self.rules_path, self.navigate = editor, H, rules_path, navigate
        C = H._C
        self.reports = []
        editor._hlo_reconcile = self           # 系統視窗套用後要叫它重算；也保住參照（非模態）
        self.setWindowTitle(f"說明公式化健檢 ─ {editor.table_name}")
        self.setStyleSheet(H.APP_QSS)
        self.setMinimumSize(980, 640)
        self.setModal(False)
        self.setWindowFlag(Qt.WindowMinMaxButtonsHint, True)
        self._seen_edits = edit_count()

        lo = QVBoxLayout(self)
        lo.setSpacing(8)
        lo.addWidget(_banner(C, AMBER, AMBER_BG, "只檢查、不改資料",
                             "用規則把每一招的說明重新讀一次，和 SkillData 比對。"
                             "要改資料或說明，按最下面的按鈕（都會先給你預覽、勾選）。"
                             "這個視窗開著也能繼續編輯；雙擊一列會跳到那一招。"))
        top = QHBoxLayout()
        self.summary = QLabel()
        self.summary.setTextFormat(Qt.RichText)
        self.summary.setStyleSheet(f"color:{C['txt']}; font-size:13px; background:transparent;")
        top.addWidget(self.summary, 1)
        self.job = QComboBox()
        self.job.setMinimumWidth(160)
        self.job.currentIndexChanged.connect(lambda *_: self._fill())
        top.addWidget(self.job)
        lo.addLayout(top)
        self.err = QLabel()
        self.err.setWordWrap(True)
        self.err.setStyleSheet(f"color:{AMBER}; font-size:12px; background:transparent;")
        lo.addWidget(self.err)

        self.t_drafts = self._mk_table(["技能ID", "名稱", "可組出的組件", "待確認／看不懂"])
        self.t_unmatched = self._mk_table(["技能ID", "名稱", "看不懂的句子"])
        self.t_rank = self._mk_table(["句子", "出現次數"])
        self.t_comp = self._mk_table(["技能ID", "名稱", "說明有、資料沒有", "資料有、說明沒講"])
        self.t_diff = self._mk_table(["技能ID", "組件", "欄位", "說明算出", "Data 現在"])
        self.t_stale = self._mk_table(["技能ID", "名稱", "說明寫", "資料值", "問題"])
        self.t_narr = self._mk_table(["技能ID", "名稱", "純敘述句（沒有任何認得的詞）"])
        self.tabs = _tabs(C)
        self._pages, self._titles = {}, {}
        for attr, title, color, desc in self.TABS:
            t = getattr(self, attr)
            page = QWidget()
            pl = QVBoxLayout(page)
            pl.setContentsMargins(0, 6, 0, 0)
            pl.setSpacing(6)
            d = QLabel(desc)
            d.setWordWrap(True)
            d.setStyleSheet(f"color:{color or C['txt3']}; font-size:12px; background:transparent;")
            pl.addWidget(d)
            pl.addWidget(t, 1)
            i = self.tabs.addTab(page, title)
            self.tabs.tabBar().setTabTextColor(i, QColor(color or C["txt3"]))
            self._pages[attr], self._titles[attr] = page, title
        lo.addWidget(self.tabs, 1)

        row = QHBoxLayout()
        b_batch = _color_btn(H, "說明 → 資料：批次填「還沒有資料的技能」", BTN_BLUE,
                             tip="把目前職業篩選下、還沒有資料的技能全部送進「說明公式化系統」，預覽勾選後套用")
        b_fill = _color_btn(H, "資料 → 說明：補上沒寫的數字", BTN_GREEN,
                            tip="說明裡沒寫數字的（例：造成傷害），照資料補成連動數字（例：造成{110%:Damage}傷害）。套用前可逐筆勾選")
        b_sync = _color_btn(H, "資料 → 說明：更新過期的數字", BTN_GREEN,
                            tip="把說明裡的連動數字全部改成資料現在的值（對不到資料的不動）")
        b_rerun = _plain_btn(H, "重新檢查", tip="規則檔或資料改過後，重新檢查一次")
        b_open = _plain_btn(H, "開規則檔", tip="在編輯器開啟詞庫與組合規則（SkillIntroRules.json）")
        b_close = _plain_btn(H, "關閉")
        for b in (b_batch, b_fill, b_sync):
            row.addWidget(b)
        row.addStretch(1)
        for b in (b_rerun, b_open, b_close):
            row.addWidget(b)
        b_batch.clicked.connect(lambda: self.send_drafts())
        b_fill.clicked.connect(lambda: self.open_fill())
        b_sync.clicked.connect(lambda: self.sync_all())
        b_rerun.clicked.connect(self.rerun)
        b_open.clicked.connect(self._open_rules)
        b_close.clicked.connect(self.close)
        lo.addLayout(row)
        self.rerun()

    def changeEvent(self, ev):
        super().changeEvent(ev)
        if ev.type() == QEvent.ActivationChange and self.isActiveWindow() and edit_count() != self._seen_edits:
            self.rerun()                    # 視窗開著時資料被改過 → 回來時重新檢查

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
        self._seen_edits = edit_count()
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

    def _reps(self):
        job = self.job.currentText()
        return [r for r in self.reports if job in ("", self.ALL_JOBS) or r.job == job]

    def _fill(self):
        from .intro_apply import unmatched_ranking
        C = self.H._C
        job = self.job.currentText()
        reps = self._reps()
        n = {k: sum(1 for r in reps if r.status == k) for k in ("ok", "partial", "none", "empty")}
        drafts = [r for r in reps if r.status == "empty"]
        suggested = sum(bool(r.missing) for r in drafts)
        s = (f"<span style='color:{GREEN}'>完全對上 {n['ok']}</span>　"
             f"<span style='color:{AMBER}'>部分對上 {n['partial']}</span>　"
             f"<span style='color:#F87171'>對不上 {n['none']}</span>　"
             f"<span style='color:{BLUE}'>還沒有資料 {n['empty']}</span>")
        if drafts:
            s += f"<span style='color:{C['txt2']}'>（可組出 {suggested}、組不出 {len(drafts) - suggested}）</span>"
        s += f"　<span style='color:{C['txt3']}'>共 {len(reps)} 招</span>"
        self.summary.setText(s)
        rows_u, rows_c, rows_d, rows_n = [], [], [], []
        for r in reps:
            nm = self._names.get(r.row_idx, "")
            rows_u += [(r, [r.skill_id, nm, x]) for x in r.unmatched]
            rows_n += [(r, [r.skill_id, nm, x]) for x in r.narrative]
            if r.status != "empty" and (r.missing or r.extra):
                rows_c.append((r, [r.skill_id, nm, _fmt_keys(r.missing), _fmt_keys(r.extra)]))
            rows_d += [(r, [r.skill_id, c, f, a, b]) for c, f, a, b in r.value_diffs]
        rows = []
        for r in drafts:
            notes = list(r.review)
            notes.extend(x for x in r.unmatched if not any(x in note for note in r.review))
            if not r.intro:
                notes.append("讀不到說明文字")
            rows.append((r, [r.skill_id, self._names.get(r.row_idx, ""),
                             _fmt_keys(r.missing) or "組不出組件，請檢查說明", "、".join(notes) or "請核對預覽"]))
        self._put(self.t_drafts, rows)
        self.t_drafts.setColumnWidth(0, 152)
        self.t_drafts.setColumnWidth(1, 120)
        self.t_drafts.setColumnWidth(2, 300)
        self._put(self.t_unmatched, rows_u)
        self._put(self.t_comp, rows_c)
        self._put(self.t_diff, rows_d)
        self._put(self.t_narr, rows_n)
        self._put(self.t_rank, [(None, [x, str(k)]) for x, k in unmatched_ranking(reps)])
        jobs = {r.skill_id: r.job for r in self.reports}
        rows_s = []
        for st in self.stale:
            if job not in ("", self.ALL_JOBS) and jobs.get(st.skill_id) != job:
                continue
            nm = self._names.get(st.row_idx, "")
            rows_s += [(st, [st.skill_id, nm, a, b, "連動數字和資料不同"]) for a, b in st.result.changes]
            rows_s += [(st, [st.skill_id, nm, "", "", e]) for e in st.result.errors]
        self._put(self.t_stale, rows_s)
        for t in (self.t_unmatched, self.t_comp, self.t_diff, self.t_rank, self.t_stale, self.t_narr):
            t.resizeColumnsToContents()
        for attr, _title, _color, _desc in self.TABS:
            t = getattr(self, attr)
            self.tabs.setTabText(self.tabs.indexOf(self._pages[attr]), f"{self._titles[attr]}（{t.rowCount()}）")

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

    def send_drafts(self):
        """目前職業篩選下還沒有資料的技能 → 說明公式化系統（批次）。"""
        ed = self.ed
        idxs = [r.row_idx for r in self._reps() if r.status == "empty" and r.intro and r.row_idx in ed.df.index]
        if not idxs:
            ed.status_message.emit("沒有還沒填資料的技能", self.H._C["green"])
            return None
        job = self.job.currentText()
        return open_compose(ed, idxs, f"健檢：還沒有資料的技能（{job}）")

    def make_fill_dialog(self):
        from .intro_fill import plan_fill_all
        rules, errs = load_rules(self.rules_path)
        items, missing = plan_fill_all(self.ed.manager, self.ed.table_name, rules)
        return FillDialog(self, items, missing, errs)

    def open_fill(self):
        dlg = self.make_fill_dialog()
        dlg.show()
        self._fill_dlg = dlg                 # 保住參照（非模態）
        return dlg

    def sync_all(self, confirm: bool = True) -> int:
        """把說明裡過期的連動數字全部改成 Data 的值。"""
        from .intro_sync import sync_all
        n = sum(1 for st in self.stale if st.result.changes)
        if not n:
            self.ed.status_message.emit("沒有過期的連動數字", self.H._C["green"])
            return 0
        if confirm:
            from PySide6.QtWidgets import QMessageBox
            ans = QMessageBox.question(self, "資料 → 說明：更新過期的數字",
                                       f"要把 {n} 招說明裡的連動數字改成資料現在的值嗎？\n"
                                       "（只改 {數字:參照} 裡的數字；改完要存 SkillText）")
            if ans != QMessageBox.Yes:
                return 0
        done = sync_all(self.ed.manager, self.ed.table_name)
        self.ed.status_message.emit(f"已更新 {done} 招說明的連動數字", self.H._C["green"])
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
        # 非模態視窗開著時，主表可能已換列或改過 ID。重新核實後才開系統視窗。
        ed = self.ed
        ed.flush_pending_edits()
        shape = skill_shape(ed.manager, ed.table_name)
        if not shape or idx not in ed.df.index or norm_cell(ed.df.at[idx, shape[0]]) != it.text():
            self.rerun()
            return
        self.navigate(ed.table_name, False, idx, None)
        if not intro_for(ed, idx)[1]:
            return
        open_compose(ed, [idx])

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
    old = getattr(editor, "_hlo_reconcile", None)
    if old is not None and old.isVisible():
        old.rerun()
        old.raise_()
        old.activateWindow()
        return
    nav = getattr(editor.window(), "navigate_to", None)
    dlg = ReconcileDialog(editor, path, nav if callable(nav) else (lambda *a: None))
    dlg.show()


# ── 資料 → 說明：補上沒寫的數字 ───────────────────────────────────────────
class FillDialog(QDialog):
    """整張表的補數字預覽：每筆一列、可勾選；另一頁列 Data 有、說明沒提到的組件。不擋編輯器。"""

    def __init__(self, rec: "ReconcileDialog", items, missing, rule_errors=()):
        super().__init__(rec)
        self.rec, self.ed, self.H = rec, rec.ed, rec.H
        self.items, self.missing, self.applied = items, missing, 0
        C = self.H._C
        self.setWindowTitle("資料 → 說明：補上沒寫的數字")
        self.setStyleSheet(self.H.APP_QSS)
        self.setMinimumSize(1000, 600)
        self.setModal(False)
        self.setWindowFlag(Qt.WindowMinMaxButtonsHint, True)
        lo = QVBoxLayout(self)
        lo.setSpacing(8)
        lo.addWidget(_banner(C, GREEN, GREEN_BG, "資料 → 說明",
                             "說明裡沒寫數字的，照資料補成連動數字（數字取代「較高的、大量…」這類程度詞）。"
                             f"會改 <b style='color:{GREEN}'>{len(items)}</b> 招說明；判斷錯的取消勾選。"
                             "不會改 SkillData。"))
        if rule_errors:
            lo.addWidget(_warn_label(C, rule_errors))
        tabs = _tabs(C)
        self.table = rec._mk_table(["補", "技能ID", "名稱", "補之前", "補之後"])
        self.table.setWordWrap(True)
        self.missing_table = rec._mk_table(["技能ID", "名稱", "說明沒提到的組件"])
        i = tabs.addTab(self.table, f"會補的說明（{len(items)}）")
        tabs.tabBar().setTabTextColor(i, QColor(GREEN))
        i = tabs.addTab(self.missing_table, f"說明沒提到、要手動補（{len(missing)}）")
        tabs.tabBar().setTabTextColor(i, QColor(AMBER))
        lo.addWidget(tabs, 1)
        self._fill_tables()
        row = QHBoxLayout()
        b_all = _plain_btn(self.H, "全選")
        b_none = _plain_btn(self.H, "全不選")
        b_cancel = _plain_btn(self.H, "取消")
        self.b_ok = _color_btn(self.H, "套用", BTN_GREEN)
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
            after.setForeground(QColor(GREEN))
            tips = [("補上：" + "、".join(it.inserted)) if it.inserted else "",
                    ("改成連動數字：" + "、".join(it.converted)) if it.converted else ""]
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
        self.b_ok.setText(f"套用（{n} 招）")
        self.b_ok.setEnabled(n > 0)

    def apply(self) -> int:
        """寫回勾選的；說明在視窗開著時被改過的略過（不拿舊預覽蓋掉）。"""
        from .intro_fill import apply_fill
        from .intro_sync import read_intro
        self._sync()
        self.ed.flush_pending_edits()
        m, table = self.ed.manager, self.ed.table_name
        changed = [it for it in self.items if it.checked and read_intro(m, table, it.intro_key) != it.before]
        for it in changed:
            it.checked = False
        n = apply_fill(m, table, self.items)
        self.applied = n
        msg = f"已補 {n} 招說明的數字（記得存檔）"
        if changed:
            msg += f"；說明在視窗開著時被改過，略過 {'、'.join(it.skill_id for it in changed)}"
        self.ed.status_message.emit(msg, self.H._C["yellow"] if changed else self.H._C["green"])
        return n

    def _ok(self):
        self.apply()
        self.accept()
        if self.applied:
            self.rec.rerun()
