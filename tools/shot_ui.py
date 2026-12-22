"""介面截圖工具（開發用，Windows）：開主視窗、載入指定 JSON、選「全部」分類的第 N 筆，存 PNG。

用法：
    python tools/shot_ui.py <json 路徑> <輸出資料夾> [第幾筆=0]
        [--size 900x650]      視窗大小（預設 1600x950）
        [--split <第二個 json>]  再開一個檔並打開分割視窗（第二個檔在左、第一個檔在右）
        [--name <檔名>]        輸出檔名（預設 <表名>，不含 .png）
        [--time]              不截圖，量載入與切筆的秒數

設定檔用輸出資料夾裡的 config.json（沒有就由資料層自己建），不會讀寫 repo 根目錄或部署版的設定；
結束時用 os._exit，不儲存任何資料檔。視窗不會出現在螢幕上（--time 也一樣）。
只用主程式改版前後都有的東西，所以可以整支複製到舊版工作樹執行。
"""
import argparse
import os
import sys
import time

os.environ["QT_QPA_PLATFORM"] = "windows"
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from PySide6.QtCore import QEvent, Qt  # noqa: E402
from PySide6.QtWidgets import QApplication  # noqa: E402

SWITCHES = 50


def pump(times=1):
    for _ in range(times):
        QApplication.processEvents()
        QApplication.sendPostedEvents(None, QEvent.DeferredDelete)


def load(win, path, timeout=60.0):
    """開檔並等背景載入完成、第一個資料表的編輯器建好；回傳那個編輯器。"""
    before = len(win._docs)
    win._load_path(path)
    end = time.time() + timeout
    while len(win._docs) == before or current_editor(win._docs[-1]) is None:
        if time.time() > end:
            raise SystemExit(f"載入逾時：{path}")
        pump()
        time.sleep(0.001)
    return current_editor(win._docs[-1])


def show_record(M, editor, n):
    """切到「全部」分類並選第 n 筆。"""
    editor.current_cls_val = M._ALL_GROUPS
    editor._load_cls_list()
    editor._load_item_list()
    count = editor._card_list.count()
    if count:
        editor._card_list.setCurrentRow(min(n, count - 1))


def current_editor(doc):
    return doc.editors.get(doc.tab_widget.tabText(doc.tab_widget.currentIndex()))


def open_window(M, size):
    win = M.App()
    win.setAttribute(Qt.WA_DontShowOnScreen)    # 照樣排版與繪製，但不打擾桌面、不受螢幕大小限制
    win.resize(*size)
    win.show()
    pump(5)
    return win


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("json")
    ap.add_argument("out")
    ap.add_argument("record", nargs="?", type=int, default=0)
    ap.add_argument("--size", default="1600x950")
    ap.add_argument("--split")
    ap.add_argument("--name")
    ap.add_argument("--time", action="store_true")
    args = ap.parse_args()

    path = os.path.abspath(args.json)
    split = os.path.abspath(args.split) if args.split else None
    size = tuple(int(v) for v in args.size.lower().split("x"))
    out = os.path.abspath(args.out)
    os.makedirs(out, exist_ok=True)
    os.chdir(out)                               # 資料層用相對路徑 config.json

    app = QApplication(sys.argv[:1])
    import main as M
    app.setStyle("Fusion")
    app.setStyleSheet(M.APP_QSS)
    win = open_window(M, size)

    start = time.perf_counter()
    editor = load(win, path)
    show_record(M, editor, args.record)
    pump(1)
    loaded = time.perf_counter() - start

    if args.time:
        rows = len(editor.df)
        for repaint in (False, True):
            start = time.perf_counter()
            for i in range(SWITCHES):
                editor._load_editor(editor.df.index[(i + 1) % rows])
                pump()
                if repaint:
                    win.grab()
            spent = time.perf_counter() - start
            if not repaint:
                print(f"載入到清單完成：{loaded:.3f} 秒")
                print(f"切換 {SWITCHES} 筆：{spent:.3f} 秒")
            else:
                print(f"切換 {SWITCHES} 筆（每筆整窗重繪）：{spent:.3f} 秒")
    else:
        if split:
            show_record(M, load(win, split), args.record)
            pump(5)
            win.toggle_split(True)
        pump(30)
        name = args.name or os.path.splitext(os.path.basename(path))[0]
        target = os.path.join(out, name + ".png")
        if not win.grab().save(target):
            raise SystemExit(f"存圖失敗：{target}")
        print(f"{target}  {win.width()}x{win.height()}")

    sys.stdout.flush()
    os._exit(0)                                 # 不走關窗流程：不詢問、不儲存


if __name__ == "__main__":
    main()
