"""條件過濾純邏輯（無 Qt）。

用法：  .venv/Scripts/python.exe tests/test_row_filter.py
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from row_filter import split_multi, match, value_counts  # noqa: E402


def test_split_multi():
    assert split_multi("MeleeATK, SingleTarget") == ["MeleeATK", "SingleTarget"]
    assert split_multi(["a", "b"]) == ["a", "b"]
    assert split_multi("") == [] and split_multi(None) == []


def test_match():
    rows = [{"Type": "A", "Tags": "x,y"}, {"Type": "B", "Tags": "y"}, {"Type": "A", "Tags": ""}]
    assert [match(r, [("Type", "A", False)]) for r in rows] == [True, False, True]
    assert [match(r, [("Tags", "y", True)]) for r in rows] == [True, True, False]
    assert [match(r, [("Type", "A", False), ("Tags", "x", True)]) for r in rows] == [True, False, False]
    assert match(rows[0], []) is True
    assert match({"Lv": 1}, [("Lv", "1", False)]) is True          # 數字欄用字串比對
    assert match({}, [("Nope", "1", False)]) is False


def test_value_counts():
    assert value_counts(["x,y", "y", ""], True) == [("y", 2), ("x", 1)]
    assert value_counts(["b", "a", "b", "a", "c"], False) == [("a", 2), ("b", 2), ("c", 1)]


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
