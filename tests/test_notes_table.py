"""筆記表格操作測試：複製／剪下／貼上、整列上下移、整欄左右移（offscreen Qt）。

用法：  QT_QPA_PLATFORM=offscreen .venv/Scripts/python.exe tests/test_notes_table.py
"""
import os
import sys

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from PySide6.QtWidgets import QApplication, QTableWidgetSelectionRange

app = QApplication.instance() or QApplication([])

import main as M


def make_table(content, headers):
    note = {"id": "t", "type": "table", "headers": headers, "content": content}
    return M.NotePage(note)


def _select_rows(p, top, bottom):
    p._tbl.setCurrentCell(top, 0)
    p._tbl.clearSelection()
    p._tbl.setRangeSelected(
        QTableWidgetSelectionRange(top, 0, bottom, p._tbl.columnCount() - 1), True)


def _select_cols(p, left, right):
    p._tbl.setCurrentCell(0, left)
    p._tbl.clearSelection()
    p._tbl.setRangeSelected(
        QTableWidgetSelectionRange(0, left, p._tbl.rowCount() - 1, right), True)


def _sel_rows(p):
    rows = set()
    for rng in p._tbl.selectedRanges():
        rows.update(range(rng.topRow(), rng.bottomRow() + 1))
    return sorted(rows)


def _sel_cols(p):
    cols = set()
    for rng in p._tbl.selectedRanges():
        cols.update(range(rng.leftColumn(), rng.rightColumn() + 1))
    return sorted(cols)


def test_move_row_down():
    p = make_table([["a1", "b1"], ["a2", "b2"], ["a3", "b3"]], ["A", "B"])
    _select_rows(p, 0, 0)
    p._move_row_down()
    assert p.to_data()["content"] == [["a2", "b2"], ["a1", "b1"], ["a3", "b3"]], p.to_data()
    assert _sel_rows(p) == [1], _sel_rows(p)
    print("ok move_row_down")


def test_move_row_up():
    p = make_table([["a1", "b1"], ["a2", "b2"], ["a3", "b3"]], ["A", "B"])
    _select_rows(p, 2, 2)
    p._move_row_up()
    assert p.to_data()["content"] == [["a1", "b1"], ["a3", "b3"], ["a2", "b2"]], p.to_data()
    print("ok move_row_up")


def test_move_row_block_multi():
    p = make_table([["r0"], ["r1"], ["r2"], ["r3"]], ["A"])
    _select_rows(p, 1, 2)           # block r1, r2
    p._move_row_down()              # -> r0, r3, r1, r2 ; block follows to rows 2..3
    assert [r[0] for r in p.to_data()["content"]] == ["r0", "r3", "r1", "r2"], p.to_data()
    assert _sel_rows(p) == [2, 3], _sel_rows(p)
    print("ok move_row_block_multi")


def test_move_row_boundary():
    p = make_table([["a"], ["b"]], ["A"])
    _select_rows(p, 0, 0)
    p._move_row_up()                # already at top -> no-op
    assert [r[0] for r in p.to_data()["content"]] == ["a", "b"], p.to_data()
    print("ok move_row_boundary")


def test_move_col_right_with_header():
    p = make_table([["a1", "b1"], ["a2", "b2"]], ["A", "B"])
    _select_cols(p, 0, 0)
    p._move_col_right()
    d = p.to_data()
    assert d["headers"] == ["B", "A"], d
    assert d["content"] == [["b1", "a1"], ["b2", "a2"]], d
    assert _sel_cols(p) == [1], _sel_cols(p)
    print("ok move_col_right_with_header")


def test_move_col_left_multi():
    p = make_table([["a", "b", "c", "d"]], ["A", "B", "C", "D"])
    _select_cols(p, 2, 3)           # block C, D
    p._move_col_left()              # -> A, C, D, B
    d = p.to_data()
    assert d["headers"] == ["A", "C", "D", "B"], d
    assert d["content"] == [["a", "c", "d", "b"]], d
    assert _sel_cols(p) == [1, 2], _sel_cols(p)
    print("ok move_col_left_multi")


def test_copy_selection_tsv():
    p = make_table([["a1", "b1"], ["a2", "b2"]], ["A", "B"])
    _select_rows(p, 0, 1)
    p._copy_selection()
    assert QApplication.clipboard().text() == "a1\tb1\na2\tb2", repr(QApplication.clipboard().text())
    print("ok copy_selection_tsv")


def test_cut_selection():
    p = make_table([["a1", "b1"], ["a2", "b2"]], ["A", "B"])
    _select_rows(p, 0, 0)
    p._cut_selection()
    assert QApplication.clipboard().text() == "a1\tb1", repr(QApplication.clipboard().text())
    assert p.to_data()["content"] == [["", ""], ["a2", "b2"]], p.to_data()
    print("ok cut_selection")


def test_paste_clipboard():
    p = make_table([["", ""], ["", ""]], ["A", "B"])
    QApplication.clipboard().setText("x\ty\nz\tw")
    p._tbl.setCurrentCell(0, 0)
    p._paste_clipboard()
    assert p.to_data()["content"] == [["x", "y"], ["z", "w"]], p.to_data()
    print("ok paste_clipboard")


def test_copy_whole_col():
    p = make_table([["a1", "b1"], ["a2", "b2"]], ["A", "B"])
    p._copy_whole_col(1)
    assert QApplication.clipboard().text() == "b1\nb2", repr(QApplication.clipboard().text())
    print("ok copy_whole_col")


def test_copy_whole_row():
    p = make_table([["a1", "b1"], ["a2", "b2"]], ["A", "B"])
    p._copy_whole_row(1)
    assert QApplication.clipboard().text() == "a2\tb2", repr(QApplication.clipboard().text())
    print("ok copy_whole_row")


if __name__ == "__main__":
    test_move_row_down()
    test_move_row_up()
    test_move_row_block_multi()
    test_move_row_boundary()
    test_move_col_right_with_header()
    test_move_col_left_multi()
    test_copy_selection_tsv()
    test_cut_selection()
    test_paste_clipboard()
    test_copy_whole_col()
    test_copy_whole_row()
    print("ALL PASS")
