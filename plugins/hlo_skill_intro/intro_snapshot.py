"""同步快照：記住上次一鍵時每個佔位符的資料值，用來判斷數字是誰改的（不碰 Qt）。

說明和資料的數字不同時：
- 只有資料變了（說明＝快照）→ 改說明（to_text）
- 只有說明變了（資料＝快照）→ 寫回資料（to_data）
- 兩邊都變、或還沒有快照 → 列出來給使用者選（ask）
"""
from __future__ import annotations

import json
import os
from dataclasses import dataclass, field

from .intro_apply import CID, IST, compose_skill, norm_cell, pair_components
from .intro_fill import _value
from .intro_placeholders import _scale, display_value, parse_ref, resolve

DEFAULT_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "intro_snapshot.json")


class SnapshotStore:
    """{資料表路徑: {技能 ID: {佔位符參照: [資料值, 組件 ID, 狀態]}}}，存成 UTF-8 JSON。"""

    def __init__(self, path: str = DEFAULT_PATH):
        self.path = path
        self.data: dict = {}
        self.error = ""                     # 快照檔讀不了：當成沒有快照（全部「問」），視窗顯示這行
        if os.path.exists(path):
            try:
                with open(path, encoding="utf-8") as f:
                    data = json.load(f)
                self.data = data if isinstance(data, dict) else {}
            except (OSError, ValueError) as e:
                self.error = f"同步快照檔讀不了，這次當成沒有快照（{os.path.basename(path)}：{e}）"

    def get(self, table_path: str, skill_id: str) -> dict[str, tuple]:
        entries = self.data.get(table_path, {}).get(skill_id, {})
        return {ref: tuple(v) for ref, v in entries.items()}

    def put(self, table_path: str, skill_id: str, entries: dict[str, tuple]) -> None:
        self.data.setdefault(table_path, {})[skill_id] = {ref: list(v) for ref, v in entries.items()}

    def save(self) -> None:
        tmp = self.path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(self.data, f, ensure_ascii=False, indent=1)
        os.replace(tmp, self.path)


def rename_refs(entries: dict, changes) -> dict:
    """佔位符重新對位後，快照的參照一起改名（一次改完：Debuff→#2、#2→#3 不會互相蓋掉）。"""
    ren = dict(changes)
    return {ren.get(r, r): v for r, v in entries.items()}


def same_number(a, b, percent: bool) -> bool:
    """說明顯示的是絕對值；百分比比到整數百分比的小數第 2 位（0.1 和 0.10001 一樣）。"""
    if a is None or b is None:
        return False
    a, b = abs(float(a)), abs(float(b))
    if percent:
        return round(a * 100, 2) == round(b * 100, 2)
    return abs(a - b) < 1e-9


def direction(text_val, data_val, snap_val, percent: bool) -> str:
    if same_number(text_val, data_val, percent):
        return "same"
    if snap_val is None:
        return "ask"
    if same_number(text_val, snap_val, percent):
        return "to_text"
    if same_number(data_val, snap_val, percent):
        return "to_data"
    return "ask"


@dataclass
class NumberDiff:
    ref: str
    display: str
    data_val: object
    direction: str
    rows: list[tuple[int, str]] = field(default_factory=list)   # 要一起改的 (子表列號, 欄位)；技能欄位列號是 -1


def _ref_row(ref, comp_rows) -> int | None:
    same = [i for i, r in comp_rows if norm_cell(r.get(CID)) == ref.target]
    return same[ref.index - 1] if 1 <= ref.index <= len(same) else None


def number_diffs(raw: str, master: dict, comp_rows: list[tuple[int, dict]], snap: dict, rules,
                 externals=None) -> list[NumberDiff]:
    """說明裡每個佔位符和資料比：數字不同的列出方向。一個數字代表好幾列（「提升A、B，持續3秒」）時，
    rows 包含每一列（組回時同欄位同值、又沒有自己數字的組件）。"""
    comps = [r for _i, r in comp_rows]
    c = compose_skill(raw or "", rules, dict(master), None)
    pairs = pair_components(c.components, comp_rows, c.zone_alt)
    own = {(n.comp, n.field + (f".{n.key}" if n.key else "")) for n in c.numbers}
    out = []
    for ph in c.placeholders:
        ref = parse_ref(ph.ref, ph.display)
        if ref is None:
            continue
        text_val = display_value(ph.display)
        data_val = resolve(ref, master, comps, externals)
        percent = _scale(ph.display) == 100.0
        snap_val = (snap.get(ph.ref) or (None,))[0]
        d = direction(text_val, data_val, snap_val, percent)
        if d == "same":
            continue
        rows: list[tuple[int, str]] = []
        fname = ref.field + (f".{ref.key}" if ref.key else "")
        if ref.is_skill:
            rows = [(-1, fname)]
        elif not (ref.count_of or ref.is_external):
            first = _ref_row(ref, comp_rows)
            if first is not None:
                rows.append((first, fname))
            hits = {n.comp for n in c.numbers if ph.plain_start <= n.start < ph.plain_end and n.comp is not None}
            for k, comp in enumerate(c.components):
                if pairs[k] is None or (pairs[k], fname) in rows or comp.get(CID) != ref.target:
                    continue
                if k in hits or ((k, fname) not in own and same_number(_value(comp, fname), text_val, percent)):
                    rows.append((pairs[k], fname))
        out.append(NumberDiff(ph.ref, ph.display, data_val, d, rows))
    return out



def snapshot_entries(raw: str, master: dict, comp_rows: list[tuple[int, dict]], externals=None) -> dict[str, tuple]:
    """套用後要記的快照：每個佔位符 → (資料值, 指到的組件 ID, 狀態)。"""
    from .intro_placeholders import strip
    comps = [r for _i, r in comp_rows]
    rows = dict(comp_rows)
    out = {}
    for ph in strip(raw or "")[1]:
        ref = parse_ref(ph.ref, ph.display)
        if ref is None:
            continue
        idx = None if ref.is_skill or ref.count_of or ref.is_external else _ref_row(ref, comp_rows)
        row = rows.get(idx, {}) if idx is not None else {}
        out[ph.ref] = (resolve(ref, master, comps, externals), norm_cell(row.get(CID)), norm_cell(row.get(IST)))
    return out


# ── 佔位符重新對位 ─────────────────────────────────────────────────────────
@dataclass
class Remap:
    text: str
    changed: list[tuple[str, str]] = field(default_factory=list)    # (舊參照, 新參照)
    broken: list[str] = field(default_factory=list)                 # 對不回去的參照（不唯一或找不到）


def remap_refs(raw: str, comps: list[dict], snap: dict) -> Remap:
    """資料多插／刪了一列，「Debuff#2」指到的已經不是快照裡那個（組件, 狀態）：
    找同（組件, 狀態）唯一的那一列改序號；找不到或不只一列就不改、列進 broken。沒有快照的不動。"""
    from .intro_placeholders import make_ref, strip
    raw = raw or ""
    res = Remap(raw)
    out, pos = [], 0
    for ph in strip(raw)[1]:
        out.append(raw[pos:ph.raw_start])
        pos = ph.raw_end
        keep = raw[ph.raw_start:ph.raw_end]
        ref = parse_ref(ph.ref, ph.display)
        was = snap.get(ph.ref)
        if ref is None or was is None or ref.is_skill or ref.count_of or ref.is_external:
            out.append(keep)
            continue
        _v, cid, st = was
        same = [c for c in comps if norm_cell(c.get(CID)) == ref.target]
        now = same[ref.index - 1] if 1 <= ref.index <= len(same) else None
        if now is not None and norm_cell(now.get(CID)) == cid and norm_cell(now.get(IST)) == st:
            out.append(keep)
            continue
        hits = [n for n, c in enumerate(same, 1) if norm_cell(c.get(IST)) == st] if cid == ref.target else []
        if len(hits) != 1:
            res.broken.append(ph.ref)
            out.append(keep)
            continue
        new_ref = make_ref(ref.target, hits[0], ref.field, ph.display, ref.key)
        res.changed.append((ph.ref, new_ref))
        out.append(f"{{{ph.display}:{new_ref}}}")
    out.append(raw[pos:])
    res.text = "".join(out)
    return res
