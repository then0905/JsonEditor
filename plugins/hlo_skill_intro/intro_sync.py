"""HLO 擴充：改 SkillData 的值時，自動更新說明（SkillText）裡對應的 {顯示:參照}。

由插件主機的 ``api.on_cell_changed`` 呼叫（見 __init__.register）。
寫回文字走編輯器既有的跨檔文字服務 ``hooks["text_store"]``（文字檔沒開會在背景開成分頁）。
"""
from __future__ import annotations

import os
from dataclasses import dataclass

from .intro_apply import norm_cell, other_sub_lists, skill_data, skill_shape
from .intro_placeholders import SyncResult, sync_text

_RULES_CACHE: dict = {}
_TABLE_CACHE: dict = {}


def _current_rules(manager):
    """這個編輯器設定的規則檔（依檔案時間快取）；讀不到回 None。"""
    from .intro_rules import load_rules
    from .settings import rules_path
    try:
        path = rules_path(manager)
        mt = os.path.getmtime(path) if path else None
    except (OSError, AttributeError, TypeError):
        return None
    if not path:
        return None
    hit = _RULES_CACHE.get(path)
    if hit is None or hit[0] != mt:
        rules, _errs = load_rules(path)
        hit = _RULES_CACHE[path] = (mt, rules)
    return hit[1]


def _table_values(path: str, key_col: str, val_col: str) -> dict:
    import json
    try:
        mt = os.path.getmtime(path)
    except OSError:
        return {}
    ck = (os.path.normcase(path), key_col, val_col)
    hit = _TABLE_CACHE.get(ck)
    if hit is None or hit[0] != mt:
        try:
            with open(path, encoding="utf-8-sig") as f:
                rows = json.load(f)
        except (OSError, ValueError):
            rows = []
        vals = {str(r.get(key_col)).strip(): r.get(val_col) for r in rows if isinstance(r, dict)} \
            if isinstance(rows, list) else {}
        hit = _TABLE_CACHE[ck] = (mt, vals)
    return hit[1]


def external_lookup(manager, rules=None):
    """→ externals(前綴, 主鍵)：照規則檔「外部數值」表讀別的 JSON（設定.TrapInstallTime → GameSetting.json）。
    讀的是存檔後的檔案內容。"""
    rules = rules if rules is not None else _current_rules(manager)
    srcs = {e.prefix: e for e in (rules.externals if rules is not None else [])}
    base = os.path.dirname(getattr(manager, "json_path", None) or "")

    def look(prefix: str, key: str):
        e = srcs.get(prefix)
        if e is None:
            return None
        path = e.file if os.path.isabs(e.file) else os.path.join(base, e.file)
        return _table_values(path, e.key_col, e.val_col).get(key)
    return look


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
    res = sync_text(raw, master, comps, external_lookup(manager))
    if res.changes:
        write_intro(manager, table, key, res.text)
    return res


_EDITS = [0]


def edit_count() -> int:
    """編輯器裡改過幾格（任何表）。開著的視窗用它判斷資料是不是被改過、要不要重算。"""
    return _EDITS[0]


def on_cell_changed(manager, table: str, row_idx, col: str, _value) -> None:
    _EDITS[0] += 1
    master_t = table.split(".")[0]
    shape = skill_shape(manager, master_t)
    if shape is None or col == "Intro":
        return
    pk, sub, fk = shape
    if table == master_t:
        df, key_col = manager.tables[master_t], pk
    elif table == f"{master_t}.{sub}":
        df, key_col = manager.sub_tables[table], fk
    elif table.startswith(master_t + ".") and table in manager.sub_tables:
        # 其他子表（ExtraCostList）：說明的「技能.ExtraCostList.Arrow」會用到
        subs_cfg = (manager.config.get(master_t, {}) or {}).get("sub_tables", {}) or {}
        name = table[len(master_t) + 1:]
        df, key_col = manager.sub_tables[table], (subs_cfg.get(name, {}) or {}).get("foreign_key") or pk
    else:
        return
    if row_idx not in df.index or key_col not in df.columns:
        return
    sync_skill(manager, master_t, norm_cell(df.at[row_idx, key_col]))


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
    ext = external_lookup(manager)
    lists = other_sub_lists(manager, table)
    for i, row in df.iterrows():
        m = dict(row)
        m.update(lists.get(str(m.get(pk)), {}))
        key = norm_cell(m.get("Intro"))
        raw = read_intro(manager, table, key)
        if "{" not in raw:
            continue
        res = sync_text(raw, m, by_skill.get(str(m.get(pk)), []), ext)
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
