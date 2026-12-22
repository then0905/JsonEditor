"""照規律填一整欄：純邏輯（無 Qt）。

用法：  .venv/Scripts/python.exe tests/test_series_fill.py
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pandas as pd  # noqa: E402

from series_fill import series, plan, numeric_columns, guess, parse_number, fmt  # noqa: E402


def test_series_add():
    assert series(1, "add", 1, 5, 0) == [1, 2, 3, 4, 5]
    assert series(90, "add", -5, 4, 0) == [90, 85, 80, 75]
    assert series(0.5, "add", 0.25, 3, 2) == [0.5, 0.75, 1.0]


def test_series_mul():
    assert series(100, "mul", 1.5, 4, 0) == [100, 150, 225, 338]      # 337.5 四捨五入進位
    assert series(1, "mul", 1.1, 3, 2) == [1.0, 1.1, 1.21]


def test_series_rounds_half_up_not_bankers():
    assert series(0.5, "add", 1, 3, 0) == [1, 2, 3]                    # 0.5→1、1.5→2、2.5→3
    assert series(2.675, "add", 0, 1, 2) == [2.68]                     # 浮點誤差不會變 2.67


def test_series_zero_decimals_gives_int():
    out = series(1, "add", 1, 2, 0)
    assert all(isinstance(v, int) for v in out)
    assert all(isinstance(v, float) for v in series(1, "add", 1, 2, 1))


def test_series_bad_input():
    for bad in [(1, "pow", 1, 3, 0), (1, "add", 1, -1, 0), (1, "add", 1, 3, -1)]:
        try:
            series(*bad)
        except ValueError:
            continue
        raise AssertionError(f"{bad} 應該報錯")
    assert series(1, "add", 1, 0, 0) == []


def test_plan_pairs_old_and_new_and_marks_changed():
    p = plan(["1", "2", "", "9"], 1, "add", 1, 0)
    assert [(x.old, x.new, x.changed) for x in p] == [("1", 1, False), ("2", 2, False), ("", 3, True), ("9", 4, True)]
    p = plan([1.0, "2.50"], 1, "add", 1.5, 1)
    assert [(x.new, x.changed) for x in p] == [(1.0, False), (2.5, False)]   # 2.50 和 2.5 是同一個數


def test_parse_number():
    assert parse_number("12") == 12 and parse_number(" -1.5 ") == -1.5 and parse_number(3) == 3
    for bad in ("", None, "abc", "1,2", "True", True, "nan", "inf"):
        assert parse_number(bad) is None, bad


def test_numeric_columns_uses_config_type_first():
    df = pd.DataFrame({"FK": ["a", "a"], "Lv": ["1", "2"], "Rate": ["", ""], "Name": ["x", "y"],
                       "Flag": ["True", "False"], "Mix": ["1", "abc"], "Loose": ["1.5", ""]})
    cfg = {"Rate": {"type": "float"}, "Flag": {"type": "bool"}, "Name": {"type": "string"}, "Lv": {"type": "int"}}
    assert numeric_columns(df, cfg, exclude=("FK",)) == ["Lv", "Rate", "Loose"]
    # 沒設定型別：有值而且全部是數字才算；全空、混文字、bool、enum／array／text_ref 都不算
    cfg2 = {"Lv": {"type": "enum"}, "Loose": {"type": "array"}}
    assert numeric_columns(df, cfg2, exclude=("FK",)) == []


def test_numeric_columns_excluded_pk_fk_never_listed():
    df = pd.DataFrame({"ID": ["1", "2"], "V": ["3", "4"]})
    assert numeric_columns(df, {}, exclude=("ID",)) == ["V"]


def test_guess_from_existing_values():
    assert guess(["1", "2", "3"]) == (1, "add", 1, 0)
    assert guess(["90.0", "85.0"]) == (90, "add", -5, 0)
    assert guess(["0.5", "0.75"]) == (0.5, "add", 0.25, 2)
    assert guess(["7"]) == (7, "add", 0, 0)
    assert guess(["", "abc"]) == (0, "add", 1, 0)                      # 看不出來 → 預設
    assert guess(["", "4", "6"]) == (0, "add", 1, 0)                   # 第一列是空的 → 預設


def test_fmt():
    assert fmt(3) == "3" and fmt(2.5) == "2.5" and fmt(2.0) == "2.0"


if __name__ == "__main__":
    tests = [v for k, v in dict(globals()).items() if k.startswith("test_") and callable(v)]
    failed = 0
    for fn in tests:
        try:
            fn(); print(f"  PASS  {fn.__name__}")
        except Exception as e:
            failed += 1
            import traceback
            print(f"  FAIL  {fn.__name__}: {e!r}"); traceback.print_exc()
    print(f"\n{len(tests) - failed}/{len(tests)} passed")
    sys.exit(1 if failed else 0)
