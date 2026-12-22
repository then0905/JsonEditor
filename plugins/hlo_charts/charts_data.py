"""HLO 圖表：讀「目前檔案同資料夾」的資料表（無 Qt、只讀）。

讀不到或格式不對的檔案不會丟例外，記在 missing／broken，由畫面告訴使用者少了哪個檔。
"""
from __future__ import annotations

import json
import os

TABLES = ("LvAndExp", "Monster", "DropItem", "Item", "Armor", "Weapon", "CardDraw", "CardBonus",
          "SkillData", "GameSetting")
TEXTS = ("MonsterText", "ItemText", "ArmorText", "WeaponText", "JobText", "SkillText")
PAGE_OF = {"LvAndExp": "growth", "Monster": "growth", "DropItem": "drop", "Item": "drop",
           "Armor": "forge", "Weapon": "forge", "CardDraw": "card", "CardBonus": "card", "SkillData": "shape"}
# 每張表：（ID 欄, 名稱欄）；名稱欄的值是文字表的 key
ID_NAME = {"Monster": ("MonsterCodeID", "Name"), "Item": ("CodeID", "Name"), "Armor": ("CodeID", "Name"),
           "Weapon": ("CodeID", "Name"), "SkillData": ("SkillID", "Name")}
CATALOG = (("道具", "Item"), ("武器", "Weapon"), ("防具", "Armor"))
CARD_TEXT_PREFIX = "TM_"


def handles(table: str) -> bool:
    return table in PAGE_OF


def page_for(table: str) -> str:
    return PAGE_OF.get(table, "growth")


def _read(path: str):
    with open(path, encoding="utf-8-sig") as f:
        return json.load(f)


class Data:
    def __init__(self, folder: str):
        self.folder = folder
        self.missing: list[str] = []
        self.broken: dict[str, str] = {}
        self._tables: dict[str, list] = {}
        self._text: dict[str, str] = {}
        self._names: dict[str, str] = {}

    def table(self, name: str) -> list:
        return self._tables.get(name, [])

    def missing_of(self, *names) -> list[str]:
        return [n for n in names if n in self.missing or n in self.broken]

    def text(self, key) -> str:
        return self._text.get(str(key), "")

    def name(self, ident) -> str:
        """ID 的中文名稱；查不到就回 ID 本身。"""
        return self._names.get(str(ident)) or str(ident)

    def label(self, ident) -> str:
        n = self.name(ident)
        return f"{n}（{ident}）" if n != str(ident) else str(ident)

    def catalog(self) -> dict[str, list]:
        return {cat: [str(r.get("CodeID", "")) for r in self.table(tb)] for cat, tb in CATALOG}

    def known_ids(self) -> set:
        return {i for ids in self.catalog().values() for i in ids}

    def setting(self, key: str):
        for r in self.table("GameSetting"):
            if str(r.get("GameSettingID")) == key:
                try:
                    return float(r.get("GameSettingValue"))
                except (TypeError, ValueError):
                    return None
        return None


def load(folder: str) -> Data:
    d = Data(folder)
    for name in TABLES:
        path = os.path.join(folder, name + ".json")
        if not os.path.isfile(path):
            d.missing.append(name)
            continue
        try:
            rows = _read(path)
            if not isinstance(rows, list):
                raise ValueError("最外層不是陣列")
            d._tables[name] = [r for r in rows if isinstance(r, dict)]
        except Exception as e:
            d.broken[name] = f"{type(e).__name__}: {e}"
    for name in TEXTS:
        path = os.path.join(folder, name + ".json")
        if not os.path.isfile(path):
            continue
        try:
            for r in _read(path):
                if isinstance(r, dict) and "TextID" in r:
                    d._text[str(r["TextID"])] = " ".join(str(r.get("TextContent", "")).split())   # 名稱裡的換行收成一行
        except Exception:
            pass                                  # 文字表壞了只是顯示 ID，不擋圖表
    for tb, (id_col, name_col) in ID_NAME.items():
        for r in d.table(tb):
            t = d.text(r.get(name_col, ""))
            if t:
                d._names.setdefault(str(r.get(id_col, "")), t)
    for r in d.table("CardDraw") + d.table("CardBonus"):
        cid = str(r.get("CardID", ""))
        t = d.text(CARD_TEXT_PREFIX + cid)
        if t:
            d._names.setdefault(cid, t)
    return d
