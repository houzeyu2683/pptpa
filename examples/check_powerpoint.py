"""檢查這台電腦的 PowerPoint 能不能正常修改（不會呼叫模型，也不會碰其他簡報）。

在專案資料夾執行：py -3.12 examples/check_powerpoint.py
"""
import shutil
import sys
import tempfile
import traceback
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from pptpa.deck import connect, diff  # noqa: E402

failed = 0


def check(name, ok, detail=""):
    global failed
    failed += not ok
    print(("通過" if ok else "失敗"), name, detail)


def fonts(tr):
    return [(tr.Runs(i).Text.strip(), tr.Runs(i).Font.Size, bool(tr.Runs(i).Font.Bold), bool(tr.Runs(i).Font.Italic))
            for i in range(1, tr.Runs().Count + 1)]


def main():
    path = Path(tempfile.mkdtemp()) / "pptpa_check.pptx"
    shutil.copy(ROOT / "examples" / "demo.pptx", path)
    deck = connect(path)
    try:
        before = deck.items()
        print("PowerPoint 版本", deck.app.Version)
        print(deck.describe())
        check("讀取", len(deck.slide_ids()) == 2 and deck.find("2/2/r2c2").text == "60%")

        deck.new_undo_step()
        warn = deck.set_text("1/2", ["狀態：已完成", "修好登入 bug", "確認規格 😀", "新增第三點"])
        f = fonts(deck.find("1/2").range)
        check("文字框：混合格式保留", f[0][1:] == (20, True, False) and f[1][1:] == (20, False, False), str(f[:2]))
        check("文字框：新增項目沿用格式", all(x[1:] == (16, False, True) for x in f[2:]), str(f[2:]))
        check("文字框：沒有多餘警告", warn is None, str(warn))
        deck.set_text("2/2/r2c2", ["90%"])
        deck.set_text("1/notes", ["改過的備忘稿"])
        check("自動跳到修改的頁面", deck.active_slide() in (1, 2), str(deck.active_slide()))
        changes = diff(before, deck.items())
        check("列出修改", {c.target for c in changes} == {"1/2", "2/2/r2c2", "1/notes"}, str([c.target for c in changes]))
        check("超出文字框會警告", bool(deck.set_text("2/1", ["很長的標題" * 60])))
        deck.set_text("2/1", ["進度表"])
        done, skipped = deck.revert(changes)
        check("復原", done == 3 and not skipped and not diff(before, deck.items()))
    except Exception:
        check("執行", False)
        traceback.print_exc()
    finally:
        deck.pres.Saved = True  # 只關閉這份暫存的測試檔，不影響其他簡報
        deck.pres.Close()
        shutil.rmtree(path.parent, ignore_errors=True)
    print("全部通過" if not failed else f"{failed} 項失敗，請把以上輸出貼給 Claude")


if __name__ == "__main__":
    main()
