"""對照補齊的純邏輯（無 Qt、無 pandas）。

規則樣式用 {欄位} 代表「來源列的該欄值」，例如 ``Book_{SkillID}``。
- render：代換出字串
- reverse：把字串反推回 {欄位: 值}（對不上規則形狀 → None）
- plan_fill：依來源列算出目標表「還缺／已存在／多出來」的 ID
- render_text：文字規則代換；欄位值可先經 resolve 換成解析後的文字
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Callable

_PH = re.compile(r"\{([^{}]+)\}")


def placeholders(pattern: str) -> list[str]:
    out = []
    for m in _PH.finditer(pattern or ""):
        name = m.group(1)
        if name not in out:
            out.append(name)
    return out


def render(pattern: str, values: dict) -> str:
    def _sub(m):
        name = m.group(1)
        if name not in values:
            raise KeyError(name)
        v = values[name]
        return "" if v is None else str(v)
    return _PH.sub(_sub, pattern or "")


def _regex_for(pattern: str):
    parts, names, pos = [], {}, 0
    for m in _PH.finditer(pattern):
        parts.append(re.escape(pattern[pos:m.start()]))
        name = m.group(1)
        if name in names:
            parts.append(f"(?P={names[name]})")
        else:
            g = f"g{len(names)}"
            names[name] = g
            parts.append(f"(?P<{g}>.+?)")
        pos = m.end()
    parts.append(re.escape(pattern[pos:]))
    return re.compile("".join(parts), re.S), names


def reverse(pattern: str, text: str) -> dict | None:
    rx, names = _regex_for(pattern or "")
    m = rx.fullmatch(str(text))
    if m is None:
        return None
    return {name: m.group(g) for name, g in names.items()}


@dataclass
class FillItem:
    new_id: str
    src_id: str          # 來源列在規則用到欄位的值（多欄以 "/" 連接）
    src_row: dict


@dataclass
class FillPlan:
    missing: list = field(default_factory=list)
    existing: list = field(default_factory=list)
    extra: list = field(default_factory=list)
    skipped_blank: int = 0
    base_src: dict | None = None
    errors: list = field(default_factory=list)


def _blank(v) -> bool:
    return v is None or (isinstance(v, str) and not v.strip()) or (isinstance(v, float) and v != v)


def plan_fill(id_pattern: str, source_rows: list, target_ids: list, base_pk: str) -> FillPlan:
    plan = FillPlan()
    names = placeholders(id_pattern)
    keys = set()
    for r in source_rows:
        keys.update(r.keys())
    plan.errors = [n for n in names if source_rows and n not in keys]
    if not names:
        plan.errors.append("新 ID 那格至少要放入一個來源的值（例如 {SkillID}）")
    plan.base_src = reverse(id_pattern, base_pk) if base_pk else None
    if plan.errors:
        return plan

    targets = [str(t) for t in target_ids]
    tset = set(targets)
    produced = set()
    for r in source_rows:
        if any(_blank(r.get(n)) for n in names):
            plan.skipped_blank += 1
            continue
        new_id = render(id_pattern, r)
        if new_id in produced:
            continue
        produced.add(new_id)
        if new_id in tset:
            plan.existing.append(new_id)
        else:
            plan.missing.append(FillItem(new_id, "/".join(str(r.get(n)) for n in names), dict(r)))
    plan.extra = [t for t in targets
                  if t not in produced and reverse(id_pattern, t) is not None]
    return plan


def render_text(pattern: str, src_row: dict,
                resolve: Callable[[str, str], str | None]) -> tuple[str, bool]:
    fallback = False

    def _sub(m):
        nonlocal fallback
        col = m.group(1)
        raw = src_row.get(col, "")
        raw = "" if _blank(raw) else str(raw)
        txt = resolve(col, raw) if raw else None
        if txt is None or txt == "":
            if raw:
                fallback = True
            return raw
        return str(txt)
    return _PH.sub(_sub, pattern or ""), fallback
