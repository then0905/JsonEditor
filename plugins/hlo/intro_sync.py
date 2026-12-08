"""HLO 擴充：改 SkillData 的值時，自動更新說明（SkillText）裡對應的 {顯示:參照}。

靠編輯器資料層的掛載點 ``manager.hooks["cell_changed"]``（json_data_manager.update_cell）。
寫回文字走編輯器既有的跨檔文字服務 ``hooks["text_store"]``（文字檔沒開會在背景開成分頁）。
"""
from __future__ import annotations

import os
from dataclasses import dataclass

from .intro_apply import norm_cell, skill_data, skill_shape
from .intro_placeholders import SyncResult, sync_text


def _intro_src(manager, table: str):
    cc = ((manager.config.get(table, {}) or {}).get("columns", {}) or {}).get("Intro") or {}
    src = cc.get("text_ref") or {}
    jp = (src.get("json_path") or "").strip()
    if not jp or not manager.json_path:
        return None
    ab = jp if os.path.isabs(jp) else os.path.join(os.path.dirname(manager.json_path), jp)
    return ab, (src.get("key_col") or "TextID"), (src.get("val_col") or "TextContent")


def read_intro(manager, table: str, key: str) -> str:
    src = _intro_src(manager, table)
    if src is None or not key:
        return ""
    ab, kc, vc = src
    return manager.get_ref_text(ab, kc, key, vc) or ""


def write_intro(manager, table: str, key: str, text: str) -> bool:
    src = _intro_src(manager, table)
    store = manager.hooks.get("text_store")
    if src is None or store is None or not key:
        return False
    ab, kc, vc = src
    return bool(store.set_text(ab, kc, key, vc, text, source=manager.json_path))


def sync_skill(manager, table: str, pk_value: str) -> SyncResult | None:
    """依 Data 更新這筆技能說明裡的數字；有改到才寫回。說明沒有佔位符回 None。"""
    master, comps = skill_data(manager, table, pk_value)
    if master is None:
        return None
    key = norm_cell(master.get("Intro"))
    raw = read_intro(manager, table, key)
    if "{" not in raw:
        return None
    res = sync_text(raw, master, comps)
    if res.changes:
        write_intro(manager, table, key, res.text)
    return res


def on_cell_changed(manager, table: str, row_idx, col: str, _value) -> None:
    master_t = table.split(".")[0]
    shape = skill_shape(manager, master_t)
    if shape is None or col == "Intro":
        return
    pk, sub, fk = shape
    if table == master_t:
        df, key_col = manager.tables[master_t], pk
    elif table == f"{master_t}.{sub}":
        df, key_col = manager.sub_tables[table], fk
    else:
        return
    if row_idx not in df.index or key_col not in df.columns:
        return
    sync_skill(manager, master_t, norm_cell(df.at[row_idx, key_col]))


def install(manager) -> None:
    """把同步掛到 manager 的 cell_changed（重複呼叫不會掛兩次）。"""
    lst = manager.hooks.setdefault("cell_changed", [])
    if on_cell_changed not in lst:
        lst.append(on_cell_changed)


@dataclass
class StaleSkill:
    skill_id: str
    row_idx: int
    intro_key: str
    result: SyncResult              # changes＝說明數字和 Data 不同；errors＝佔位符對不到資料


def stale_skills(manager, table: str) -> list[StaleSkill]:
    shape = skill_shape(manager, table)
    if shape is None:
        return []
    pk, sub, fk = shape
    df = manager.tables[table]
    sdf = manager.sub_tables[f"{table}.{sub}"]
    by_skill = {}
    for _i, r in sdf.iterrows():
        by_skill.setdefault(str(r.get(fk)), []).append(dict(r))
    out = []
    for i, row in df.iterrows():
        m = dict(row)
        key = norm_cell(m.get("Intro"))
        raw = read_intro(manager, table, key)
        if "{" not in raw:
            continue
        res = sync_text(raw, m, by_skill.get(str(m.get(pk)), []))
        if res.changes or res.errors:
            out.append(StaleSkill(norm_cell(m.get(pk)), int(i), key, res))
    return out


def sync_all(manager, table: str) -> int:
    """把所有過期的說明數字改成 Data 的值；回傳改了幾筆說明。對不到資料的佔位符不動。"""
    n = 0
    for s in stale_skills(manager, table):
        if s.result.changes and write_intro(manager, table, s.intro_key, s.result.text):
            n += 1
    return n
