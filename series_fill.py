"""照規律填一整欄：純邏輯（無 Qt、不認得任何表名或欄名）。

規律＝「從 起始值 開始，每列 加上／乘以 某個數，小數取幾位」。
四捨五入一律「五就進位」（不用 Python 內建 round 的四捨六入五成雙），小數 0 位時給整數。
"""
from __future__ import annotations

import math
from dataclasses import dataclass
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation

OPS = ("add", "mul")
NUMERIC_TYPES = ("int", "float")
LOOSE_TYPES = ("", "string")          # 沒設定型別的欄：看實際的值是不是全是數字
DEFAULT = (0, "add", 1, 0)


def parse_number(v):
    """能當數字的回傳 int／float，否則 None（空白、文字、bool、nan、inf 都不算）。"""
    if isinstance(v, bool) or v is None:
        return None
    try:
        d = Decimal(str(v).strip())
    except (InvalidOperation, ValueError):
        return None
    if not d.is_finite():
        return None
    return int(d) if d == d.to_integral_value() else float(d)


def _dec(v) -> Decimal:
    return Decimal(str(v))


def _round(d: Decimal, decimals: int):
    q = d.quantize(Decimal(1).scaleb(-decimals), rounding=ROUND_HALF_UP)
    return int(q) if decimals == 0 else float(q)


def series(start, op: str, step, count: int, decimals: int) -> list:
    """count 個值：第 i 個 = 起始 + i×step（add）或 起始 × step^i（mul）。"""
    if op not in OPS:
        raise ValueError(f"不認得的算法：{op}")
    if count < 0 or decimals < 0:
        raise ValueError("列數和小數位數不能是負的")
    s, k = _dec(start), _dec(step)
    out, cur = [], s
    for _ in range(count):
        out.append(_round(cur, decimals))
        cur = cur + k if op == "add" else cur * k
    return out


@dataclass
class Pair:
    old: object
    new: object
    changed: bool


def plan(current, start, op: str, step, decimals: int) -> list[Pair]:
    """每一列的（現在的值、要改成的值、有沒有變）。「2.50」和 2.5 算同一個數。"""
    new = series(start, op, step, len(current), decimals)
    out = []
    for old, n in zip(current, new):
        cur = parse_number(old)
        out.append(Pair(old, n, cur is None or not math.isclose(cur, n, rel_tol=0, abs_tol=1e-12)))
    return out


def numeric_columns(df, cols_cfg: dict | None, exclude=()) -> list[str]:
    """可以照規律填的欄：設定是 int／float 的；沒設定型別的，要有值而且每個值都是數字。"""
    cfg, skip, out = cols_cfg or {}, set(exclude), []
    for col in df.columns:
        if col in skip:
            continue
        typ = str((cfg.get(col) or {}).get("type") or "")
        if typ in NUMERIC_TYPES:
            out.append(col)
        elif typ in LOOSE_TYPES:
            vals = [v for v in df[col].tolist() if str(v).strip() != ""]
            if vals and all(parse_number(v) is not None for v in vals):
                out.append(col)
    return out


def _places(d: Decimal) -> int:
    return max(0, -d.normalize().as_tuple().exponent)


def guess(current) -> tuple:
    """從現有的前兩個值猜（起始、算法、每列加多少、小數位數），給對話框當預設；看不出來用預設值。"""
    nums = [parse_number(v) for v in current[:2]]
    if not nums or nums[0] is None:
        return DEFAULT
    a = _dec(nums[0])
    k = _dec(nums[1]) - a if len(nums) > 1 and nums[1] is not None else Decimal(0)
    return (parse_number(a), "add", parse_number(k), max(_places(a), _places(k)))


def fmt(v) -> str:
    return str(v)
