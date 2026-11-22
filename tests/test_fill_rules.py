"""對照補齊規則引擎（無 Qt）。

用法：  .venv/Scripts/python.exe tests/test_fill_rules.py
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from fill_rules import placeholders, render, reverse, plan_fill, render_text  # noqa: E402


def test_placeholders_and_render():
    assert placeholders("SkillBook_{SkillID}") == ["SkillID"]
    assert placeholders("{A}_{B}_{A}") == ["A", "B"]
    assert render("SkillBook_{SkillID}", {"SkillID": "Sword_2"}) == "SkillBook_Sword_2"
    try:
        render("X_{Nope}", {})
        raise AssertionError("expected KeyError")
    except KeyError as e:
        assert e.args[0] == "Nope"


def test_reverse():
    assert reverse("SkillBook_{SkillID}", "SkillBook_Sword_2") == {"SkillID": "Sword_2"}
    assert reverse("SkillBook_{SkillID}", "Potion_Hp_01") is None
    assert reverse("{A}_{B}", "x_y_z") is not None          # 多群組不拋例外
    assert reverse("Book_{X}", "Book_M.(1)") == {"X": "M.(1)"}


def test_plan_fill_classifies():
    src = [{"SkillID": "Sword_1"}, {"SkillID": "Sword_2"}, {"SkillID": ""}, {"SkillID": "M.(1)"}]
    p = plan_fill("SkillBook_{SkillID}", src,
                  ["SkillBook_Sword_1", "SkillBook_Old_9", "Potion_1"], "SkillBook_Sword_01")
    assert [i.new_id for i in p.missing] == ["SkillBook_Sword_2", "SkillBook_M.(1)"]
    assert [i.src_id for i in p.missing] == ["Sword_2", "M.(1)"]
    assert p.missing[0].src_row == {"SkillID": "Sword_2"}
    assert p.existing == ["SkillBook_Sword_1"] and p.extra == ["SkillBook_Old_9"]
    assert p.skipped_blank == 1 and p.base_src == {"SkillID": "Sword_01"}
    assert p.errors == []


def test_plan_fill_missing_field_error():
    src = [{"SkillID": "Sword_1"}]
    p = plan_fill("X_{Nope}", src, [], "X_1")
    assert p.errors == ["Nope"] and p.missing == []


def test_plan_fill_base_not_matching():
    p = plan_fill("Book_{SkillID}", [{"SkillID": "S1"}], [], "Potion_01")
    assert p.base_src is None and [i.new_id for i in p.missing] == ["Book_S1"]


def test_render_text():
    txt, fb = render_text("{Name}技能書", {"Name": "TM_S1"},
                          lambda c, v: "重擊" if v == "TM_S1" else None)
    assert (txt, fb) == ("重擊技能書", False)
    assert render_text("{Name}書", {"Name": "TM_S9"}, lambda c, v: None) == ("TM_S9書", True)
    assert render_text("固定文字", {}, lambda c, v: None) == ("固定文字", False)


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
