"""配色表（offscreen Qt）。

用法：  QT_QPA_PLATFORM=offscreen .venv/Scripts/python.exe tests/test_theme_ui.py
"""
import os
import re
import sys

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from test_copy_rename_ui import Env, M, app  # noqa: E402

NEW = {"bg": "#16171B", "panel": "#1D1E24", "card": "#24262D", "cardH": "#2A2C35",
       "accent": "#7C8CF8", "txt": "#E4E5E9", "txt2": "#8A8E99", "txt3": "#6F7380",
       "green": "#10B981", "yellow": "#EAB308", "red": "#EF4444"}
OLD_HEX = ["#0F0F1A", "#14141F", "#17172A", "#1E1E32", "#252540", "#1C1C30", "#12121F",
           "#2A2A40", "#3A3A54", "#6366F1", "#5558E0", "#0ea371", "#8B5CF6"]


def test_palette_values():
    for k, v in NEW.items():
        assert M._C[k].upper() == v.upper(), (k, M._C[k])
    print("  PASS  test_palette_values")


def test_no_old_hex_left_in_main():
    src = open(M.__file__, encoding="utf-8").read()
    # _CAT（分類色）是另一組，不在這次範圍：先把那一段拿掉再掃
    src = re.sub(r"_CAT = \[.*?\n\]", "", src, flags=re.S)
    left = [h for h in OLD_HEX if h.lower() in src.lower()]
    assert not left, left
    print("  PASS  test_no_old_hex_left_in_main")


def _lum(hex_):
    r, g, b = (int(hex_[i:i + 2], 16) / 255 for i in (1, 3, 5))
    f = lambda c: c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b)


def _contrast(a, b):
    la, lb = sorted((_lum(a), _lum(b)), reverse=True)
    return (la + 0.05) / (lb + 0.05)


def test_text_and_status_readable_on_card():
    for k in ("txt", "txt2", "green", "yellow", "red", "accent"):
        assert _contrast(M._C[k], M._C["card"]) >= 4.0, (k, _contrast(M._C[k], M._C["card"]))
    assert _contrast(M._C["txt3"], M._C["card"]) >= 3.0
    print("  PASS  test_text_and_status_readable_on_card")


if __name__ == "__main__":
    tests = [v for k, v in dict(globals()).items() if k.startswith("test_") and callable(v)]
    failed = 0
    for fn in tests:
        try:
            fn()
        except Exception as e:
            failed += 1
            import traceback
            print(f"  FAIL  {fn.__name__}: {e}")
            traceback.print_exc()
    print(f"\n{len(tests) - failed}/{len(tests)} passed")
    sys.exit(1 if failed else 0)
