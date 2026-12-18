# 技能說明擴充：從資料寫出說明（一鍵雙向）實作計畫

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal：** 「說明公式化系統」一鍵時，有資料沒說明的技能由詞庫反查寫出說明（數字是佔位符）；兩邊都有時補上資料有、說明沒提到的效果句，數字不一致照快照判斷方向。

**Architecture：** 新增 `intro_write.py`（反查詞庫、組句、組回驗證）與 `intro_snapshot.py`（同步快照、方向判斷、佔位符重新對位），都不碰 Qt。數字一律交給現有 `fill_intro` 放；「寫得對不對」一律用現有 `reconcile` 組回比對。`intro_ui.build_skill_plan` 依「有沒有說明／資料」分流，預覽與套用沿用現在的勾選樹。

**Tech Stack：** Python 3（JsonEditor `.venv`）、PySide6（只有 UI 那一項）、純 assert 測試腳本。

**Spec：** `docs/superpowers/specs/2026-12-17-intro-from-data-design.md`

## Global Constraints

- 已經寫好的故事、敘事句不可移除或修改。一鍵只能：把數字換成佔位符、改佔位符裡的數字、在句尾補效果句。測試：一鍵前後所有非數字文字一字不差（補句除外）。
- 說明在 SkillText.json（`write_intro`），資料在 SkillData.json；擴充不寫死技能 ID，技能名稱照同職業名稱找（`{技能}`）。
- 數值沒填（0 或空白）時說明照寫 0。
- 百分比比對取到整數百分比的小數第 2 位，換算後一樣就算相同。
- 每一筆寫回資料都在預覽列「欄位：舊值 → 新值」，勾選才寫入。
- 兩邊都變的數字列出來給使用者選，預設不勾。
- 佔位符指的組件對不上時先重新對位；還對不上就列出來、不寫入。
- 一個數字代表好幾列資料時，那幾列一起改。
- 快照存在擴充資料夾（不進遊戲 repo）。
- 測試照現有寫法：`tests/test_*.py` 純 assert，新測試放在 `if __name__ == "__main__":` 之前。
- 改完同步到桌面部署版 `C:\Users\USER\Desktop\JsonEditor\JsonEditor\plugins\hlo_skill_intro\`，用 `cmp` 確認。JsonEditor repo 不提交，除非使用者說要。

## Review Focus

1. **補句後原文被動到**：資料有 3 個效果、說明只提 2 個時，補句只能接在最後；原句的標點、空白、全形字都不能變。→ Task 4 測試用 Berserker 類真資料比對前後去掉數字的文字。
2. **同一招重複按一鍵**：第二次按不能再補一次同樣的句子、也不能把佔位符再包一層。→ Task 4、Task 6 各有「連按兩次結果相同」測試。
3. **沒有快照的舊技能**：第一次跑時兩邊數字不同，不能自己挑方向。→ Task 5 測試沒快照時回 `ask`。
4. **Intro 欄位空白的新技能**：擴充不產生 key（編輯器的複製／範本新增會處理）。→ Task 7 測試它被列進「寫不出」、不寫任何東西。
5. **寫不出來的效果**：不能寫半句或亂句，要列進「寫不出」附原因，其他效果照寫。→ Task 3 測試。

---

### Task 1：用字統計（人最常用哪種說法）

**Files:**
- Create: `plugins/hlo_skill_intro/intro_write.py`
- Test: `tests/test_intro_write.py`（新檔，照 `test_intro_fill.py` 的開頭與 `__main__` 寫法）

**Interfaces:**
- Produces: `word_usage(texts: list[str], rules: RuleSet) -> dict[int, int]`（`Word.order` → 在這些說明裡被拆出的次數）

- [ ] **Step 1：寫失敗測試** `test_word_usage_counts_tokens`：兩個詞「提升」「提高」都是動作；說明 `["提升攻擊", "提升防禦", "提高速度"]` → 「提升」的 order 計 2、「提高」計 1。
- [ ] **Step 2：跑** `.venv/Scripts/python.exe tests/test_intro_write.py` → FAIL（ImportError）。
- [ ] **Step 3：實作**：每段說明用 `intro_placeholders.strip` 去掉佔位符，再用 `tokenize(text, rules, areas=area_names(text, rules))` 拆詞，數 `tok.word.order`。
- [ ] **Step 4：跑測試** → PASS。

### Task 2：一列組件反查候選寫法

**Files:**
- Modify: `plugins/hlo_skill_intro/intro_write.py`
- Test: `tests/test_intro_write.py`

**Interfaces:**
- Consumes: `word_usage`
- Produces: `candidates(comp: dict, rules: RuleSet, master: dict, usage: dict[int, int]) -> list[str]`：這一列組件的句子骨架（不含數字），照 usage 由多到少排。

- [ ] **Step 1：寫失敗測試**
  - `test_candidates_effect_word`：詞「緩速」效果 `Debuff:SpeedSlow`；組件 `{Debuff, SpeedSlow}` → 候選含「緩速」。
  - `test_candidates_combo_fills_needs`：組合「增益」Needs `提升|提高;@屬性`，詞「近距離物理攻擊」屬性 `MeleeATK`；組件 `{PassiveBuff, MeleeATK}`；usage「提高」>「提升」→ 第一個候選是「提高近距離物理攻擊」，第二個是「提升近距離物理攻擊」。
  - `test_candidates_extra_must_match`：效果詞 Extra `ConditionOR+=HeavyDamage_true`；資料沒有這個條件 → 不在候選。
  - `test_candidates_skill_slot_uses_name`：詞「消耗所有{技能}」Extra 帶 `{技能}`；母列 `SKILLS_KEY` 有 `{"雷擊": {"Mage_3"}}`、資料 Bonus 是 `Mage_3` → 候選「消耗所有雷擊」。
  - `test_candidates_job_word`：「依職業」詞「攻擊力」`MeleeATK=MeleeATK；RemoteATK=RemoteATK`，母列 `ATTACK_KEY` 為 MeleeATK、組件 `PassiveBuff:MeleeATK` → 候選含「提升攻擊力」。
- [ ] **Step 2：跑** → FAIL。
- [ ] **Step 3：實作**：效果詞看 `Value`（組件或 組件:狀態）＋`Extra` 每個欄位都要和資料相符；組合看 `component`／`status`（`@詞類` 從那個詞類挑 Value＝狀態的詞），Needs 每段挑一個詞，`a|b` 兩個都產生候選。有 `{N}`／`{x}` 的詞去掉數字部分（數字交給 Task 3 的 `fill_intro`）。`要改寫`、`待補`、`忽略` 詞類不當候選。
- [ ] **Step 4：跑** → PASS。

### Task 3：整招寫出說明＋組回驗證

**Files:**
- Modify: `plugins/hlo_skill_intro/intro_write.py`
- Test: `tests/test_intro_write.py`

**Interfaces:**
- Consumes: `candidates`、`intro_fill.fill_intro`、`intro_apply.reconcile`
- Produces:
  - `@dataclass WriteResult: text: str; unwritten: list[str]`（unwritten 每筆「組件(狀態)：原因」）
  - `write_from_data(master: dict, comp_rows: list[tuple[int, dict]], rules: RuleSet, catalog: dict, usage: dict[int, int], externals=None) -> WriteResult`
  - `sentence_for(master, comp_rows, k: int, rules, catalog, usage, externals=None) -> str | None`（第 k 列組件的一句；Task 4 用）

- [ ] **Step 1：寫失敗測試**
  - `test_write_damage_and_buff`：Damage 1.25、PassiveBuff MeleeATK Rate 0.1 持續 5 秒 → 文字是「造成{125%:Damage}傷害，提升{10%:PassiveBuff}近距離物理攻擊，持續{5秒:PassiveBuff}」這種形狀，且 `reconcile([(0, master, comp_rows, text)], rules)[0].status == "ok"`。
  - `test_write_zero_value_shows_zero`：EffectValue 空白 → 文字出現 `{0%:Damage}`。
  - `test_write_target_and_condition_prefix`：TargetCount 1、ConditionOR `Heavy_Shield` → 句首是條件詞（「裝備重盾時，」），接著目標詞。
  - `test_write_multi_hit`：Damage＋2 個 MultipleDamage → 出現「最多{3次:組件數.Damage+MultipleDamage}」。
  - `test_write_unknown_component_listed`：一列 `Utility:Record`（詞庫沒有）→ `unwritten` 有這列，其他效果照寫，文字裡沒有半句。
  - `test_write_picks_first_roundtrip_candidate`：第一個候選組回會變成別的組件時，改用下一個。
- [ ] **Step 2：跑** → FAIL。
- [ ] **Step 3：實作**：照組件順序一列一句（觸發、條件、目標放句首，句子用「，」接）。每列依序試 `candidates`：骨架接上後跑 `fill_intro` 放數字，再 `reconcile` 只看「到這列為止」的組件有沒有全部對上；第一個對上的就用，全部不行就記進 `unwritten`、不寫這列。觸發與條件句首用 `條件`／`效果:EventTrigger` 詞反查（同 Task 2 規則）。
- [ ] **Step 4：跑** → PASS，且 `test_intro_fill.py`、`test_intro_apply.py`、`test_intro_rules.py` 全過。

### Task 4：兩邊都有時在句尾補效果句（原文不動）

**Files:**
- Modify: `plugins/hlo_skill_intro/intro_write.py`
- Test: `tests/test_intro_write.py`

**Interfaces:**
- Consumes: `sentence_for`、`compose_skill`、`pair_components`、`_inert_rows`
- Produces:
  - `@dataclass AppendResult: text: str; added: list[str]; unwritten: list[str]`
  - `append_missing(raw: str, master, comp_rows, rules, catalog, usage, externals=None) -> AppendResult`

- [ ] **Step 1：寫失敗測試**
  - `test_append_keeps_story_text`：說明「揮出巨大的雙手劍，造成{125%:Damage}傷害」＋資料多一列 Debuff SpeedSlow → 新文字以原文**整段**開頭（`text.startswith(raw)`），後面接「。」＋緩速句；`added` 一筆。
  - `test_append_twice_is_noop`：拿上一步結果再跑一次 → `added == []`、文字不變。
  - `test_append_skips_inert_rows`：資料多的是觸發前空的 PassiveBuff → 不補。
  - `test_append_story_text_unchanged`：去掉佔位符與數字後，新文字的前 `len(去數字原文)` 個字和原文一字不差。
- [ ] **Step 2：跑** → FAIL。
- [ ] **Step 3：實作**：`compose_skill(raw…)` → `pair_components` 找出沒對到、也不在 `_inert_rows` 的資料列；每列 `sentence_for`，接在原文後面（原文結尾沒有句號就補「。」）。寫不出的進 `unwritten`。
- [ ] **Step 4：跑** → PASS。

### Task 5：同步快照與數字方向

**Files:**
- Create: `plugins/hlo_skill_intro/intro_snapshot.py`
- Test: `tests/test_intro_snapshot.py`（新檔）

**Interfaces:**
- Produces:
  - `class SnapshotStore(path: str)`：`get(table_path: str, skill_id: str) -> dict[str, tuple[str, str, str]]`（佔位符參照 → (資料值, 組件ID, 狀態)）、`put(table_path, skill_id, entries)`、`save()`。檔案預設 `plugins/hlo_skill_intro/intro_snapshot.json`，UTF-8。
  - `same_number(a, b, percent: bool) -> bool`（百分比取到整數百分比小數第 2 位）
  - `direction(text_val, data_val, snap_val, percent: bool) -> str`：`"same"`／`"to_text"`（只有資料變）／`"to_data"`（只有說明變）／`"ask"`（兩邊都變或沒快照）
  - `@dataclass NumberDiff: ref: str; display: str; data_val; direction: str; rows: list[tuple[int, str]]`（rows＝要一起改的 (子表列號, 欄位)）
  - `number_diffs(raw, master, comp_rows, snap: dict, rules, externals=None) -> list[NumberDiff]`

- [ ] **Step 1：寫失敗測試**
  - `test_direction_rules`：(說明 1.3, 資料 1.25, 快照 1.25) → `to_data`；(1.25, 1.3, 1.25) → `to_text`；(1.3, 1.4, 1.25) → `ask`；(1.3, 1.4, None) → `ask`；(1.25, 1.25, *) → `same`。
  - `test_percent_rounding`：`same_number(0.1, 0.10001, True)` 為真；`same_number(0.1, 0.11, True)` 為假。
  - `test_shared_number_updates_all_rows`：「提升A與B，持續{3秒:PassiveBuff}」兩列 PassiveBuff 都 3 秒；說明改 4 秒、快照 3 → 一筆 `to_data`，`rows` 有兩列的 EffectDurationTime。
  - `test_snapshot_roundtrip_file`：put → save → 新 `SnapshotStore` 讀回一樣。
- [ ] **Step 2：跑** → FAIL。
- [ ] **Step 3：實作**：`number_diffs` 用 `strip` 拿到佔位符、`resolve` 拿資料值；`rows` 用 `compose_skill` 的 `numbers` 找同一段文字位置指到的所有組件列（`pair_components` 對到子表列號）。
- [ ] **Step 4：跑** → PASS。

### Task 6：佔位符重新對位

**Files:**
- Modify: `plugins/hlo_skill_intro/intro_snapshot.py`
- Test: `tests/test_intro_snapshot.py`

**Interfaces:**
- Produces: `@dataclass Remap: text: str; changed: list[tuple[str, str]]; broken: list[str]`；`remap_refs(raw: str, comps: list[dict], snap: dict) -> Remap`

- [ ] **Step 1：寫失敗測試**
  - `test_remap_after_insert`：快照 `Debuff#2` 指 (Debuff, Stun)；資料在前面多插一列 Debuff 後 Stun 變第 3 個 → 文字變 `Debuff#3`，`changed` 一筆。
  - `test_remap_ambiguous_is_broken`：兩列都是 Debuff Stun → 不改，`broken` 列出。
  - `test_remap_no_snapshot_keeps_text`：沒有快照 → 文字不變。
  - `test_remap_twice_is_noop`。
- [ ] **Step 2：跑** → FAIL。
- [ ] **Step 3：實作**：參照指到的列 (組件, 狀態) 和快照不同時，找同 (組件, 狀態) 唯一的一列改序號（用 `make_ref`）；不唯一或找不到進 `broken`。
- [ ] **Step 4：跑** → PASS。

### Task 7：系統視窗一鍵分流（預覽＋套用）

**Files:**
- Modify: `plugins/hlo_skill_intro/intro_ui.py`（`SkillPlan`、`build_skill_plan`、`IntroSystemWindow.refresh／_add_plan／apply`、`unfilled_targets`）
- Test: `tests/test_intro_ui.py`

**Interfaces:**
- Consumes: Task 1–6 全部
- Produces: `SkillPlan` 新欄位 `mode: str`（`"to_data"`／`"to_text"`／`"both"`）、`written: WriteResult | None`、`appended: AppendResult | None`、`numbers: list[NumberDiff]`、`remap: Remap | None`

- [ ] **Step 1：寫失敗測試**（offscreen，照現有 `test_intro_ui.py` 建 editor 的寫法）
  - `test_one_click_three_modes`：同時選到「只有說明」「只有資料」「兩邊都有、資料多一列」三招 → 三個 `mode` 各自正確；套用後「只有資料」那招的說明寫進 SkillText 且含佔位符；「兩邊都有」那招說明以原文開頭、多一句。
  - `test_blank_intro_key_listed`：Intro 欄空白 → 不產生 key、不寫任何東西，列進「寫不出」並註明「沒有說明 key，請用編輯器的複製／從範本新增建立」。
  - `test_ask_numbers_default_unchecked`：`direction == "ask"` 的數字在樹上預設不勾，勾了才寫。
  - `test_apply_saves_snapshot`：套用後快照有這招每個佔位符的值。
- [ ] **Step 2：跑** `QT_QPA_PLATFORM=offscreen .venv/Scripts/python.exe tests/test_intro_ui.py` → FAIL。
- [ ] **Step 3：實作**：`build_skill_plan` 不再對「沒說明」回 None（兩邊都沒有才回 None）。預覽樹每筆寫回資料照「欄位：舊值 → 新值」顯示；`to_text` 的數字直接更新說明。`apply` 照現在的「重算比對 signature、不同就略過」流程，最後寫快照。`no_intro` 清單改名為「兩邊都沒有」。
- [ ] **Step 4：跑** → PASS，`test_intro_ui.py` 其他測試照過。

### Task 8：健檢三顆按鈕改走一鍵

**Files:**
- Modify: `plugins/hlo_skill_intro/intro_ui.py`（`ReconcileDialog` 的 `b_fill`、`b_sync` 與對應 `_fill`／`_sync`）
- Test: `tests/test_intro_ui.py`

**Interfaces:**
- Consumes: `open_compose(editor, targets, source)`

- [ ] **Step 1：寫失敗測試** `test_health_buttons_open_system_window`：按「補上沒寫的數字」「更新過期的數字」都打開 `IntroSystemWindow`，targets 是對應的技能。
- [ ] **Step 2：跑** → FAIL。
- [ ] **Step 3：實作**：兩顆按鈕改成算出目標技能後呼叫 `open_compose`；舊的獨立對話框移除（`_fill_tables` 等只服務它們的程式一併刪）。
- [ ] **Step 4：跑** → PASS。

### Task 9：驗收（真資料）＋部署

**Files:**
- Create: `tests/test_intro_write_real.py`（照 `test_intro_real_data.py`，找不到遊戲資料就 SKIP，只讀不寫）

- [ ] **Step 1：寫腳本**：267 招有資料的，只給資料跑 `write_from_data`，再 `reconcile` 組回；印「完全對上 N/267」與每招對不上的原因；`--side 10` 印 10 招人工說明與產生說明並排。
- [ ] **Step 2：跑** `.venv/Scripts/python.exe tests/test_intro_write_real.py --side 10`。Expected：完全對上 ≥ 241 招（9 成）。不到就逐項看是詞庫缺詞還是產生器問題，補完重跑。
- [ ] **Step 3：回歸**：placeholders、sync、apply、fill、rules、ui、context、real_data 全跑；real_data 仍是 267 招全部對上。
- [ ] **Step 4：部署**：`cp` 改過的 `.py` 到桌面部署版擴充資料夾，`cmp` 確認一致。

---

## 和設計文件不同的地方（我的判斷，請確認）

- 設計文件驗收第 3 條「314 招跑一次」：那 314 招目前都沒有資料，這次只驗戰法前 267 招（使用者 12-17：確定戰法前的 OK 就好）。
- Intro 欄位空白時的 key：擴充不產生。編輯器的「複製／從範本新增／對照補齊」已經會把 `TM_舊ID_Intro` 換成新 ID 並建立文字（`copy_rename.py`），擴充只列出空白的招（使用者 12-17 指出編輯器已有此功能）。
- 「兩邊都變」的數字預設不勾；勾「寫回資料」或「改說明」其中一個才動（使用者 12-17：好）。
