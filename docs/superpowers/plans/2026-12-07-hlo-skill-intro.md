# HLO 擴充：從技能說明組出 SkillData Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 在 JsonEditor 加 HLO 擴充：SkillData 選一筆可「從說明組出」組件與看得出的數字（只補不蓋），並能「說明對帳」整表比對規則缺什麼；規則是可用 JsonEditor 編的資料檔。

**Architecture:** 純邏輯放 `plugins/hlo/intro_rules.py`（比對＋組出，無 Qt／pandas）與 `plugins/hlo/intro_apply.py`（只補不蓋配對、寫回 manager、對帳），UI 放 `plugins/hlo/intro_ui.py`。`plugins/__init__.py` 提供 `actions_for(editor)`，`main.py` 動作列只多一個迴圈向它要按鈕。

**Tech Stack:** Python 3、PySide6、pandas；測試沿用 repo 慣例（純 python assert 檔，各自 `__main__` 執行器）。

**Spec:** `docs/superpowers/specs/2026-12-07-hlo-skill-intro-design.md`

## Global Constraints

- 不用 AI、不連網；不猜「較高／稍微」的倍率；不改說明文字。
- 套用只補不蓋：不覆寫已有值（不同的列出、預設不勾）、不刪任何既有組件。
- 規則檔格式：母表欄 `RuleID / Category / Pattern / Priority / Note`，子表 `Actions` 欄 `Kind / Target / Field / Value`。
- Kind ∈ `新增組件`／`設定欄位`／`加入清單`；Target ∈ `本規則組件`／`全部組件`／`第一個組件`／`技能`。
- `{名稱}` 抓阿拉伯數字或 一～十、兩；緊接 `%` 時 ÷100。
- 比對：Priority 大的先；空白依 Pattern 長度（長的先）；被吃掉的文字不能再比；同規則可多次比中；組件順序＝比中位置先後；`全部組件`／`第一個組件` 動作在所有組件長出後才做。
- 對帳切段：`，、。；,;` 與「並」。
- 規則檔路徑存全域 config `_full_config["_plugins"]["hlo"]["rules_path"]`。
- 擴充按鈕只在「有 Intro（text_ref）欄＋SkillOperationDataList 子表」的表出現，不寫死檔名。
- 新用到的 Qt 控件要有 APP_QSS 暗色樣式；按鈕用 `_mk_btn`；圖示只用 `_TI_HEX` 既有名稱（組出用 `pencil`、對帳用 `note`）。
- 所有使用者看得到的文字用繁體中文。
- 分支：從目前 HEAD 開 `feature/hlo-skill-intro`；工作區裡未 commit 的使用說明檔案不要加進本計畫的 commit。

## Review Focus

1. 說明讀不到（Intro 空白、text_ref 指不到、文字檔沒開）→ 提示訊息，不當掉、不寫任何東西。（Task 6 測）
2. 規則檔有壞規則（JSON 壞、`本規則組件` 前沒 `新增組件`、Kind/Target 打錯、Pattern 含 `( + ?` 等符號）→ 該條列為錯誤，其他規則照常運作。（Task 1 測）
3. 同一技能有多個同種組件（MultipleDamage ×2、兩個同 InfluenceStatus 的 ContinuanceBuff）→ 依序一對一配對，不重複配到同一列。（Task 3 測）
4. 清單欄（ConditionOR）已有項目 → 只追加沒有的、不重複；空白時直接填。（Task 3 測）
5. 沒選任何技能／目前選取被過濾掉 → 按鈕給提示、不動資料。（Task 6 測）

---

### Task 1: 規則載入與片語比對

**Files:**
- Create: `plugins/__init__.py`（先空檔，Task 5 補內容）、`plugins/hlo/__init__.py`（空）、`plugins/hlo/intro_rules.py`
- Test: `tests/test_intro_rules.py`

**Interfaces:**
- Produces:
  - `KINDS = ("新增組件", "設定欄位", "加入清單")`、`TARGETS = ("本規則組件", "全部組件", "第一個組件", "技能")`
  - `@dataclass Action(kind: str, target: str, field: str, value: str)`
  - `@dataclass Rule(rule_id: str, category: str, pattern: str, priority: int | None, note: str, actions: list[Action], regex: re.Pattern, percent: dict[str, bool], order: int)`
  - `@dataclass Match(rule: Rule, start: int, end: int, values: dict[str, int | float])`
  - `parse_number(s: str) -> int | float | None`
  - `rules_from_rows(rows: list[dict]) -> tuple[list[Rule], list[str]]`（規則、錯誤訊息；回傳的規則已依比對順序排好）
  - `load_rules(path: str) -> tuple[list[Rule], list[str]]`
  - `find_matches(text: str, rules: list[Rule]) -> list[Match]`（不重疊、依 start 排序）

- [ ] **Step 1: 開分支**

Run: `cd "D:/HLO/excel工具/JsonEditor" && git switch -c feature/hlo-skill-intro`
Expected: `Switched to a new branch 'feature/hlo-skill-intro'`

- [ ] **Step 2: 寫失敗測試** `tests/test_intro_rules.py`（檔頭、sys.path、`__main__` 執行器照 `tests/test_fill_rules.py`）

```python
from plugins.hlo.intro_rules import parse_number, rules_from_rows, load_rules, find_matches

def R(rid, pat, acts, pri=None):
    return {"RuleID": rid, "Category": "", "Pattern": pat, "Priority": pri, "Note": "",
            "Actions": [dict(zip(("Kind", "Target", "Field", "Value"), a)) for a in acts]}

def test_parse_number():
    assert parse_number("3") == 3 and parse_number("2.5") == 2.5
    assert parse_number("三") == 3 and parse_number("兩") == 2 and parse_number("十") == 10
    assert parse_number("十五") == 15 and parse_number("二十") == 20 and parse_number("二十五") == 25
    assert parse_number("abc") is None

def test_placeholder_and_percent():
    rules, errs = rules_from_rows([R("a", "緩速{x}%", [("新增組件", "本規則組件", "", "Debuff")]),
                                   R("b", "最多{N}名", [("設定欄位", "全部組件", "TargetCount", "{N}")])])
    assert errs == []
    ms = find_matches("最多五名，緩速15%", rules)
    assert [(m.rule.rule_id, m.values) for m in ms] == [("b", {"N": 5}), ("a", {"x": 0.15})]

def test_longer_rule_wins_and_no_double_count():
    rules, _ = rules_from_rows([R("s", "暈眩", [("新增組件", "本規則組件", "", "CrowdControl")]),
                                R("l", "附帶{秒}秒暈眩", [("新增組件", "本規則組件", "", "CrowdControl")])])
    ms = find_matches("並附帶1秒暈眩", rules)
    assert [m.rule.rule_id for m in ms] == ["l"] and ms[0].values == {"秒": 1}

def test_priority_beats_length():
    rules, _ = rules_from_rows([R("long", "神聖屬性的砍擊", [("新增組件", "本規則組件", "", "Damage")]),
                                R("hi", "神聖屬性", [("新增組件", "本規則組件", "", "ElementDamage")], pri=10)])
    assert [m.rule.rule_id for m in find_matches("神聖屬性的砍擊", rules)] == ["hi"]

def test_same_rule_matches_twice():
    rules, _ = rules_from_rows([R("d", "持續{秒}秒", [("設定欄位", "全部組件", "EffectDurationTime", "{秒}")])])
    assert [m.values["秒"] for m in find_matches("持續2秒，再持續3秒", rules)] == [2, 3]

def test_bad_rules_reported_others_work():
    rules, errs = rules_from_rows([
        R("ok", "暈眩", [("新增組件", "本規則組件", "", "CrowdControl")]),
        R("noadd", "出血", [("設定欄位", "本規則組件", "InfluenceStatus", "Bleeding")]),
        R("kind", "緩速", [("刪除組件", "本規則組件", "", "")]),
        R("tgt", "冰凍", [("新增組件", "某處", "", "CrowdControl")]),
        R("dup", "{a}到{a}", [("設定欄位", "技能", "X", "{a}")]),
        R("sym", "(按住)+", [("新增組件", "本規則組件", "", "Channeled")]),
    ])
    assert {r.rule_id for r in rules} == {"ok", "sym"}
    assert len(errs) == 4
    assert {tag for tag in ("noadd", "kind", "tgt", "dup") if any(tag in e for e in errs)} == {"noadd", "kind", "tgt", "dup"}
    assert [m.rule.rule_id for m in find_matches("(按住)+", rules)] == ["sym"]

def test_load_rules_bad_json(tmp=None):
    import tempfile, os
    p = os.path.join(tempfile.mkdtemp(), "r.json")
    open(p, "w", encoding="utf-8").write("{壞")
    rules, errs = load_rules(p)
    assert rules == [] and len(errs) == 1
    assert load_rules(p + ".none")[1]      # 找不到檔 → 有錯誤訊息
```

- [ ] **Step 3: 跑測試確認失敗**

Run: `cd "D:/HLO/excel工具/JsonEditor" && ./.venv/Scripts/python.exe tests/test_intro_rules.py`
Expected: `ModuleNotFoundError: No module named 'plugins'`

- [ ] **Step 4: 實作 `plugins/hlo/intro_rules.py`**

- `{名稱}` 換成 `(?P<gK>\d+(?:\.\d+)?|[零一二兩三四五六七八九十]+)`，其餘文字 `re.escape`；`{名稱}%` 記在 `percent`，抓到值 ÷100 後 `round(…, 6)`。
- 錯誤訊息格式：`規則 <RuleID>：<原因>`（原因：Kind 不認得、Target 不認得、`本規則組件` 前沒有 `新增組件`、同名 `{名稱}` 重複、Pattern 空白）。
- 排序鍵：`(-(priority or 0), -len(pattern), order)`。
- `find_matches`：依排序逐條 `finditer`，用已佔用區間判斷重疊，最後依 `start` 排序。
- 中文數字：`十X`、`X十`、`X十Y`、單字；`兩`＝2。

- [ ] **Step 5: 跑測試確認通過**

Run: 同 Step 3
Expected: `7/7 passed`

- [ ] **Step 6: Commit**

```bash
git add plugins/__init__.py plugins/hlo/__init__.py plugins/hlo/intro_rules.py tests/test_intro_rules.py
git commit -m "HLO 擴充：技能說明規則載入與片語比對"
```

---

### Task 2: 從說明組出結果（compose）

**Files:**
- Modify: `plugins/hlo/intro_rules.py`
- Test: `tests/test_intro_rules.py`（追加）

**Interfaces:**
- Consumes: Task 1 的 `Rule / Match / find_matches`
- Produces:
  - `@dataclass Composed(skill_fields: dict[str, object], components: list[dict[str, object]], origins: list[str], matches: list[Match], unmatched: list[tuple[int, int, str]])`
    - 每個組件 dict 必有 `"SkillComponentID"`；`加入清單` 的欄位值是 `list[str]`；整格是單一 `{名稱}` 的值保留數字型別，其餘為字串。
    - `origins[i]` ＝ 長出第 i 個組件的 RuleID。
  - `segments(text: str) -> list[tuple[int, int, str]]`（去頭尾空白、空段略過）
  - `compose(text: str, rules: list[Rule]) -> Composed`

- [ ] **Step 1: 追加失敗測試**

```python
from plugins.hlo.intro_rules import compose, segments

BASE = [
    R("tgt", "最多{N}名", [("設定欄位", "全部組件", "TargetCount", "{N}")]),
    R("dmg", "造成", [("新增組件", "本規則組件", "", "Damage"), ("設定欄位", "全部組件", "EffectReceive", "-1")]),
    R("slow", "緩速命中目標移動速度{x}%", [("新增組件", "本規則組件", "", "Debuff"),
                                     ("設定欄位", "本規則組件", "InfluenceStatus", "SpeedSlow"),
                                     ("設定欄位", "本規則組件", "EffectValue", "{x}")]),
    R("dur", "持續{秒}秒", [("設定欄位", "全部組件", "EffectDurationTime", "{秒}")]),
    R("shield", "裝備盾牌", [("加入清單", "第一個組件", "ConditionOR", "EquipWeapon_HeavyShield")]),
    R("jump", "跳躍至指定地點", [("新增組件", "本規則組件", "", "Lunge"), ("設定欄位", "技能", "Type", "Circle")]),
]

def test_compose_order_targets_values():
    rules, _ = rules_from_rows(BASE)
    c = compose("跳躍至指定地點，並對最多五名造成傷害，並緩速命中目標移動速度15%，持續2.5秒", rules)
    assert [x["SkillComponentID"] for x in c.components] == ["Lunge", "Damage", "Debuff"]
    assert c.origins == ["jump", "dmg", "slow"]
    assert all(x["TargetCount"] == 5 for x in c.components)
    assert c.components[2]["EffectValue"] == 0.15 and c.components[2]["InfluenceStatus"] == "SpeedSlow"
    assert all(x["EffectDurationTime"] == 2.5 for x in c.components)
    assert c.skill_fields == {"Type": "Circle"}

def test_compose_list_field_on_first_component():
    rules, _ = rules_from_rows(BASE)
    c = compose("裝備盾牌才可以使用，對最多一名造成傷害", rules)
    assert c.components[0]["ConditionOR"] == ["EquipWeapon_HeavyShield"]

def test_segments_and_unmatched():
    assert [s[2] for s in segments("對一個敵對目標，並附帶暈眩。 ")] == ["對一個敵對目標", "附帶暈眩"]
    rules, _ = rules_from_rows(BASE)
    c = compose("造成傷害，召喚一隻狼", rules)
    assert [u[2] for u in c.unmatched] == ["召喚一隻狼"]
```

- [ ] **Step 2: 跑測試確認失敗**

Run: `cd "D:/HLO/excel工具/JsonEditor" && ./.venv/Scripts/python.exe tests/test_intro_rules.py`
Expected: `ImportError: cannot import name 'compose'`

- [ ] **Step 3: 實作 `segments` 與 `compose`**

依 match 順序逐條執行動作：`新增組件` 在該 match 底下開新組件（記 origin）；`本規則組件` 指該 match 最後一個新增的組件；`技能` 寫 `skill_fields`；`全部組件`／`第一個組件` 的動作收集起來，所有 match 處理完後依序套用。`加入清單` 追加且不重複。`unmatched`＝與任何 match 區間都沒交集的句段。

- [ ] **Step 4: 跑測試確認通過**

Run: 同 Step 2
Expected: `10/10 passed`

- [ ] **Step 5: Commit**

```bash
git add plugins/hlo/intro_rules.py tests/test_intro_rules.py
git commit -m "HLO 擴充：從說明組出組件與技能欄位"
```

---

### Task 3: 只補不蓋的套用（plan_apply / apply_plan）

**Files:**
- Create: `plugins/hlo/intro_apply.py`
- Test: `tests/test_intro_apply.py`

**Interfaces:**
- Consumes: Task 2 的 `Composed`
- Produces:
  - `norm_cell(v) -> str`（None/NaN→""、list→`", ".join`、整數值 float→`"2"`）
  - `same_value(a, b) -> bool`（都能轉數字比數值；含逗號的比項目集合；其餘比字串）
  - `@dataclass Change(field: str, old: str, new: str, checked: bool)`
  - `@dataclass CompPlan(comp_id: str, row_idx: int | None, changes: list[Change], origin: str, checked: bool = True)`（`row_idx is None`＝新增）
  - `@dataclass ApplyPlan(skill: list[Change], comps: list[CompPlan], errors: list[str])`
  - `skill_shape(manager, table: str) -> tuple[str, str, str] | None` → `(pk_key, "SkillOperationDataList", fk)`；條件：`config[table]["columns"]["Intro"]["type"] == "text_ref"` 且 `f"{table}.SkillOperationDataList" in manager.sub_tables`；fk 取子表設定 `foreign_key`，沒有就用 pk。
  - `plan_apply(master: dict, comp_rows: list[tuple[int, dict]], composed: Composed, master_cols: set[str], sub_cols: set[str]) -> ApplyPlan`
  - `apply_plan(manager, table: str, pk_value: str, plan: ApplyPlan) -> tuple[int, int]`（改了幾格、新增幾個組件）

- [ ] **Step 1: 寫失敗測試**（用暫存資料夾寫 SkillData.json＋SkillText.json，`JsonDataManager` 載入後把 Intro 設成 text_ref，搭法照 `tests/test_fill_ui.py` 的 `Env`，但不需要 Qt）

```python
def test_plan_fills_blank_keeps_filled():
    # master Type="" Distance="1"；composed.skill_fields={"Type":"Circle","Distance":3}
    # → Type Change(checked=True)；Distance Change(old="1", new="3", checked=False)

def test_pairs_same_components_in_order():
    # 既有列：Damage(row 10)、MultipleDamage(row 11)、MultipleDamage(row 12)
    # composed：Damage, MultipleDamage, MultipleDamage, Debuff(Bleeding)
    # → row_idx 依序 10, 11, 12, None；Debuff 是新增

def test_list_field_appends_without_duplicates():
    # 既有 ConditionOR "EquipWeapon_A"；composed ["EquipWeapon_A","EquipWeapon_B"]
    # → Change(old="EquipWeapon_A", new="EquipWeapon_A, EquipWeapon_B", checked=True)
    # 既有已含兩者 → 沒有這個 Change

def test_same_value_numeric_and_list():
    assert same_value("2", 2.0) and same_value("0.15", 0.15) and not same_value("1", "2")
    assert same_value("A, B", ["B", "A"])

def test_unknown_field_goes_to_errors():
    # composed 組件含 "NoSuchCol" → plan.errors 有一筆含 "NoSuchCol"，其餘照常

def test_apply_writes_and_inserts_after_skill_rows():
    # apply_plan 後：母表空格被填、不同值且未勾的沒變；新組件插在該技能最後一列之後，FK=該技能
    # 既有組件列數不減；manager.dirty is True；回傳 (改格數, 新增數) 與實際一致

def test_skill_shape():
    # 有 Intro text_ref + 子表 → ("SkillID","SkillOperationDataList","SkillID")；Intro 改成 string → None
```

每個測試寫完整 assert（上面註解即預期值）。

- [ ] **Step 2: 跑測試確認失敗**

Run: `cd "D:/HLO/excel工具/JsonEditor" && ./.venv/Scripts/python.exe tests/test_intro_apply.py`
Expected: `ModuleNotFoundError: No module named 'plugins.hlo.intro_apply'`

- [ ] **Step 3: 實作 `plugins/hlo/intro_apply.py`**

配對鍵 `(SkillComponentID, InfluenceStatus 或 "")`，每列只用一次、取列順序中第一個未用的。既有格寫入走 `manager.update_cell(…)`（母表用 table、子表用 `f"{table}.SkillOperationDataList"`）；新組件列其他欄位為 `""`、FK＝pk_value，用 `pd.concat` 插在該技能最後一列之後（沒有就接在表尾），之後 `manager.dirty = True` 並 `manager._build_search_index(sub_full, df)`（包 try，同 `fill_apply.apply`）。

- [ ] **Step 4: 跑測試確認通過**

Run: 同 Step 2
Expected: `7/7 passed`

- [ ] **Step 5: Commit**

```bash
git add plugins/hlo/intro_apply.py tests/test_intro_apply.py
git commit -m "HLO 擴充：組出結果只補不蓋地寫回技能"
```

---

### Task 4: 對帳引擎

**Files:**
- Modify: `plugins/hlo/intro_apply.py`
- Test: `tests/test_intro_apply.py`（追加）

**Interfaces:**
- Consumes: Task 2 `compose`、Task 3 `same_value / norm_cell / skill_shape`
- Produces:
  - `@dataclass SkillReport(skill_id: str, job: str, row_idx: int, intro: str, unmatched: list[str], missing: list[tuple[str, str]], extra: list[tuple[str, str]], value_diffs: list[tuple[str, str, str, str]], status: str)`
    - `missing`＝組出有、實際沒有的 (組件, InfluenceStatus)；`extra`＝實際有、說明沒講的；`value_diffs`＝(組件鍵文字, 欄位, 規則值, 實際值)，只比規則有設的欄位、且只比配對到的組件。
    - `status`：三種問題都空 → `"ok"`；組出的組件鍵與實際完全沒交集（且實際有組件）→ `"none"`；其他 → `"partial"`。
  - `collect_skills(manager, table: str, resolve_intro: Callable[[str], str]) -> list[tuple[int, dict, list[tuple[int, dict]], str]]`（row_idx、母列、組件列、說明文字）
  - `reconcile(items, rules) -> list[SkillReport]`（items 為 `collect_skills` 的回傳）
  - `unmatched_ranking(reports: list[SkillReport]) -> list[tuple[str, int]]`（次數多的先、同次數依文字）

- [ ] **Step 1: 追加失敗測試**

```python
def test_reconcile_statuses():
    # 三筆技能：A 說明與組件完全一致 → "ok"；B 少一個 Debuff、多一個 Utility → "partial"，
    # missing==[("Debuff","SpeedSlow")]、extra==[("Utility","RemoveAllCC")]；
    # C 說明完全沒規則比中、實際有 Damage → "none"，unmatched 為整段說明

def test_value_diff_only_for_rule_fields():
    # 規則設 TargetCount={N}（說明寫五名），實際 3 → value_diffs 含 ("Damage","TargetCount","5","3")；
    # EffectValue 規則沒設 → 不比

def test_unmatched_ranking():
    # 兩筆說明都有「召喚一隻狼」、一筆有「吸血」→ [("召喚一隻狼",2),("吸血",1)]
```

- [ ] **Step 2: 跑測試確認失敗**

Run: `cd "D:/HLO/excel工具/JsonEditor" && ./.venv/Scripts/python.exe tests/test_intro_apply.py`
Expected: `ImportError: cannot import name 'reconcile'`

- [ ] **Step 3: 實作** `collect_skills / reconcile / unmatched_ranking`（配對沿用 Task 3 的配對函式，抽成 `pair_components(composed_comps, comp_rows) -> list[int | None]` 共用）。

- [ ] **Step 4: 跑測試確認通過**

Run: 同 Step 2
Expected: `10/10 passed`

- [ ] **Step 5: Commit**

```bash
git add plugins/hlo/intro_apply.py tests/test_intro_apply.py
git commit -m "HLO 擴充：說明對帳引擎"
```

---

### Task 5: 擴充掛載點、規則檔路徑設定

**Files:**
- Modify: `plugins/__init__.py`、`main.py:3535-3555`（動作按鈕迴圈之後）
- Create: `plugins/hlo/settings.py`
- Test: `tests/test_intro_ui.py`（新檔，offscreen；檔頭照 `tests/test_fill_ui.py`）

**Interfaces:**
- Produces:
  - `plugins.actions_for(editor) -> list[tuple[str, str, str, Callable[[], None]]]`（文字、圖示名、提示、函式）；目前只問 `plugins.hlo`，任何例外吞掉並回傳 `[]`（擴充壞掉不能讓編輯器開不了表）。
  - `plugins.hlo.actions_for(editor)`：`skill_shape(...)` 為 None → `[]`；否則 `[("從說明組出", "pencil", "讀這筆的說明文字，自動組出組件與看得出的數字（只補空格）", …), ("說明對帳", "note", "用規則把每一筆說明重組一次，和實際資料比對", …)]`
  - `settings.rules_path(manager) -> str | None`：讀 `_full_config["_plugins"]["hlo"]["rules_path"]`；沒有時依序找 `os.path.join(os.path.dirname(__file__), "SkillIntroRules.json")`、`REPO_RULES = r"D:\HLO\excel工具\JsonEditor\plugins\hlo\SkillIntroRules.json"`，第一個存在的寫回 config 並回傳；都沒有回傳 None。
  - `settings.set_rules_path(manager, path: str) -> None`（寫入並 `manager.save_config()`）
  - `settings.ensure_rules_path(parent, manager) -> str | None`：`rules_path` 為 None 時跳 `QFileDialog.getOpenFileName`（或另存新檔建立空規則 `[]`），選了就存。

- [ ] **Step 1: 寫失敗測試**

```python
def test_buttons_only_on_skill_shape():
    # Env 建 SkillData（Intro text_ref＋SkillOperationDataList）與 Item 表
    # TableEditor("SkillData") 的 _action_btns 文字含 "從說明組出"、"說明對帳"；TableEditor("Item") 不含

def test_plugin_exception_does_not_break_editor():
    # monkeypatch plugins.hlo.actions_for 拋例外 → TableEditor 照常建立、沒有擴充按鈕

def test_rules_path_saved_globally():
    # set_rules_path 後 manager._full_config["_plugins"]["hlo"]["rules_path"] == 路徑，
    # 另一份 JsonDataManager（共用同 config 檔）讀得到
```

- [ ] **Step 2: 跑測試確認失敗**

Run: `cd "D:/HLO/excel工具/JsonEditor" && QT_QPA_PLATFORM=offscreen ./.venv/Scripts/python.exe tests/test_intro_ui.py`
Expected: FAIL（按鈕不存在／`plugins.actions_for` 不存在）

- [ ] **Step 3: 實作**

`main.py`：在動作按鈕 for 迴圈之後，對 `plugins.actions_for(self)` 每一項用同樣方式 `_mk_btn(text, "", icon=icon)`、高 32、加進 `blo` 與 `self._action_btns`（窄版只留圖示的邏輯就會自動套上）。`main.py` 頂端 `import plugins`。`plugins/hlo/__init__.py` 的 `actions_for` 對 UI 函式延後 import（`from .intro_ui import open_compose, open_reconcile`）。

- [ ] **Step 4: 跑測試確認通過**

Run: 同 Step 2
Expected: `3/3 passed`；另跑 `QT_QPA_PLATFORM=offscreen ./.venv/Scripts/python.exe tests/test_fill_ui.py` 仍全過。

- [ ] **Step 5: Commit**

```bash
git add plugins main.py tests/test_intro_ui.py
git commit -m "HLO 擴充：動作列掛載點與規則檔路徑設定"
```

---

### Task 6: 「從說明組出」預覽對話框

**Files:**
- Create: `plugins/hlo/intro_ui.py`
- Test: `tests/test_intro_ui.py`（追加）

**Interfaces:**
- Consumes: Task 1–3、Task 5 `ensure_rules_path`
- Produces:
  - `open_compose(editor) -> None`
  - `class ComposeDialog(QDialog)`：`__init__(self, editor, rules: list[Rule], rule_errors: list[str])`；屬性 `plan: ApplyPlan`；方法 `apply() -> tuple[int, int]`（依勾選套用，之後 editor 重新整理）。

- [ ] **Step 1: 追加失敗測試**

```python
def test_compose_no_selection_message():
    # editor.current_master_idx = None → open_compose 不開對話框、status_message 發出含「先選一筆技能」的訊息、資料不變

def test_compose_blank_intro_message():
    # 選取技能的 Intro 讀不到文字 → status_message 含「讀不到說明」，資料不變

def test_compose_dialog_apply_respects_checks():
    # 說明「對最多三名造成傷害，附帶1秒暈眩」，技能原有 Damage 組件且 TargetCount=1
    # 對話框：TargetCount 那列預設不勾、CrowdControl 為新增
    # 勾起 TargetCount 後 apply → (1, 1)；子表 Damage.TargetCount=="3"、多一列 CrowdControl EffectDurationTime=="1"
    # editor._field_panel 與子表面板已刷新（子表 model 列數 == 2）

def test_compose_dialog_highlights():
    # dialog 的說明顯示區 HTML 含比中片語的綠底 span 與沒認出句段的黃底 span
```

- [ ] **Step 2: 跑測試確認失敗**

Run: `cd "D:/HLO/excel工具/JsonEditor" && QT_QPA_PLATFORM=offscreen ./.venv/Scripts/python.exe tests/test_intro_ui.py`
Expected: FAIL（`intro_ui` 不存在）

- [ ] **Step 3: 實作**

- `open_compose`：`editor.flush_pending_edits()`；沒選或選取不在 `editor.df.index` → `editor.status_message.emit("先選一筆技能", <既有錯誤訊息用的 _C 顏色>)`；用 `editor._resolve_textref("Intro", 值)` 取文字，結果空白或等於 key 本身 → 「讀不到說明文字（Intro：<key>）」；`ensure_rules_path` 取不到 → 結束；`load_rules` 有錯誤時對話框頂端黃字列出（不擋使用）。
- 版面：上方 `QTextBrowser` 顯示說明（比中綠底、沒認出黃底，`title` 屬性放 RuleID）；中間兩個區塊「技能欄位」「組件」各一個 `QTreeWidget`（欄：✓、組件／欄位、現在、→ 會填成、來源規則），新增的組件標「＋新增」；底部「套用（N 處）」主按鈕＋取消。
- 套用後：`editor.df = editor.manager.tables[editor.table_name]`、`editor._load_editor(idx)`、`editor._refresh_sub_tables(revalidate=True)`、`editor._refresh_validation_visuals()`、status 訊息「已填 N 格、新增 M 個組件」。
- QTextBrowser／QTreeWidget 若 APP_QSS 尚未涵蓋，補暗色樣式。

- [ ] **Step 4: 跑測試確認通過**

Run: 同 Step 2
Expected: `7/7 passed`

- [ ] **Step 5: Commit**

```bash
git add plugins/hlo/intro_ui.py main.py tests/test_intro_ui.py
git commit -m "HLO 擴充：從說明組出預覽對話框"
```

---

### Task 7: 「說明對帳」報告視窗

**Files:**
- Modify: `plugins/hlo/intro_ui.py`
- Test: `tests/test_intro_ui.py`（追加）

**Interfaces:**
- Consumes: Task 4 `collect_skills / reconcile / unmatched_ranking`
- Produces:
  - `open_reconcile(editor) -> None`
  - `class ReconcileDialog(QDialog)`：`__init__(self, editor, rules_path: str, navigate: Callable[[str, bool, int, str | None], None])`；方法 `rerun() -> None`；屬性 `reports: list[SkillReport]`。
  - `open_reconcile` 傳入的 `navigate` ＝ `editor.window().navigate_to`（沒有就 no-op）。

- [ ] **Step 1: 追加失敗測試**

```python
def test_reconcile_dialog_summary_and_tabs():
    # 3 筆技能（ok / partial / none 各一）→ 摘要標籤文字含「完全對上 1」「部分對上 1」「對不上 1」
    # 三個分頁列數：沒認出的句段 / 組件對不上 / 數值不同 各與 reports 一致；排行表第一列為最常出現的句段

def test_reconcile_dialog_double_click_navigates():
    # 雙擊「組件對不上」第一列 → navigate 收到 ("SkillData", False, 該技能 row_idx, None)

def test_reconcile_job_filter_and_rerun():
    # 職業下拉選 "Mage" → 各分頁只剩 Mage 的列；改規則檔（加一條規則）後 rerun() → 對應句段從「沒認出」消失
```

- [ ] **Step 2: 跑測試確認失敗**

Run: `cd "D:/HLO/excel工具/JsonEditor" && QT_QPA_PLATFORM=offscreen ./.venv/Scripts/python.exe tests/test_intro_ui.py`
Expected: FAIL（`ReconcileDialog` 不存在）

- [ ] **Step 3: 實作**

摘要列＋職業下拉；`QTabWidget` 四頁：「沒認出的句段」（技能ID、名稱、句段）、「出現次數排行」（句段、次數）、「組件對不上」（技能ID、名稱、少了、多了）、「數值不同」（技能ID、組件、欄位、規則值、實際值）。底部按鈕「開規則檔」（`editor.window()._load_path(rules_path)`，沒有該方法就略過）、「重新對帳」（`rerun`）。名稱用 Name 欄的 text_ref 解析。非模態視窗（`show()`），讓使用者能邊看邊改。

- [ ] **Step 4: 跑測試確認通過**

Run: 同 Step 2
Expected: `10/10 passed`

- [ ] **Step 5: Commit**

```bash
git add plugins/hlo/intro_ui.py tests/test_intro_ui.py
git commit -m "HLO 擴充：說明對帳報告視窗"
```

---

### Task 8: 種子規則＋真實資料對帳

**Files:**
- Create: `plugins/hlo/SkillIntroRules.json`
- Create: `tests/test_intro_real_data.py`（真實資料煙霧測試；檔案不存在時印 SKIP 並視為通過）

**Interfaces:**
- Consumes: Task 1–4

- [ ] **Step 1: 寫煙霧測試** — 載 `D:\HLO\HLO_IdleGame\Assets\Resources\Json\SkillData.json`（Intro 以 SkillText.json 解析），用 `plugins/hlo/SkillIntroRules.json` 跑 `reconcile`：
  - `load_rules` 錯誤數 == 0
  - 581 筆全部有報告、整體耗時 < 5 秒
  - 印出 ok／partial／none 筆數、`missing` 與 `extra` 都空的筆數、排行前 20 句段

- [ ] **Step 2: 跑測試確認失敗**

Run: `cd "D:/HLO/excel工具/JsonEditor" && ./.venv/Scripts/python.exe tests/test_intro_real_data.py`
Expected: FAIL（規則檔不存在）

- [ ] **Step 3: 寫種子規則** — 從現有資料整理（只讀不改遊戲 JSON）：目標數、持續秒數、各種控制（暈眩、緩速、冰凍、禁錮、壓制、嘲諷…）、屬性傷害、出血／中毒等減益、提升／降低屬性的增減益、裝備條件、戰鬥狀態、跳躍／衝鋒、多次打擊、按住持續施放、升級某技能。每條規則的 `Category` 要填。反覆跑 Step 1 的測試，依排行補規則。

- [ ] **Step 4: 跑測試確認通過**

Run: 同 Step 2
Expected: 規則錯誤 0、581 筆、< 5 秒；把 ok／partial／none 與「組件種類完全對上」的筆數記進 ledger，最終回報給使用者（不為了衝數字寫只對單一技能的規則）。

- [ ] **Step 5: Commit**

```bash
git add plugins/hlo/SkillIntroRules.json tests/test_intro_real_data.py
git commit -m "HLO 擴充：種子規則與真實資料對帳測試"
```

---

### Task 9: 實機截圖驗證、文件

**Files:**
- Modify: `CLAUDE.md`（檔案地圖加 `plugins/`、擴充掛載點說明、規則檔路徑存全域 config）
- Modify: `docs/使用說明/JsonEditor使用說明.md`（新增一節「HLO 擴充：從說明組出／說明對帳」，含開啟路徑、點擊路徑紅框圖、操作步驟、規則檔欄位說明）
- Create: `docs/使用說明/img/g91_intro_compose.png`、`docs/使用說明/img/g92_intro_reconcile.png`

- [ ] **Step 1: 截圖** — `QT_QPA_PLATFORM=windows` 載真實 SkillData，選 Berserker_2 開預覽、開對帳視窗，`grab()` 存圖；用 scratchpad 的 `doc_guides.py` 的 `annotate/panel/stitch` 加紅框編號。打開圖片確認：暗色樣式（無亮白控件）、綠／黃底可讀、文字沒被截斷。
- [ ] **Step 2: 寫文件** — 使用說明新節放在第 8 章之後，並在目錄與第 10 章「我想…」表加對應列。
- [ ] **Step 3: 全測試**

Run: `cd "D:/HLO/excel工具/JsonEditor" && for f in tests/test_*.py; do QT_QPA_PLATFORM=offscreen ./.venv/Scripts/python.exe "$f" > /dev/null || echo "FAIL $f"; done`
Expected: 沒有任何 `FAIL` 行

- [ ] **Step 4: Commit**

```bash
git add CLAUDE.md docs/使用說明/img/g91_intro_compose.png docs/使用說明/img/g92_intro_reconcile.png docs/superpowers/specs/2026-12-07-hlo-skill-intro-design.md docs/superpowers/plans/2026-12-07-hlo-skill-intro.md
git commit -m "HLO 擴充：文件與截圖"
```

使用說明 md 在工作區還有上一輪沒 commit 的改動，這裡**不加進 commit**，留給使用者決定何時一起 commit。

- [ ] **Step 5: 部署前停下** — 重新打包（`JsonEditor.bat`）會覆蓋部署版，必須先請使用者關掉正在執行的 JsonEditor.exe，取得同意後才跑。
