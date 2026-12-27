"""直接讀寫 PowerPoint 裡開著的簡報（Windows COM）。只換文字，沒有任何改樣式的功能。

位置 (target) 的寫法：
    "2/3"       第 2 頁的第 3 個項目
    "2/4/r1c2"  第 2 頁第 4 個項目（表格）的第 1 列第 2 欄
    "2/notes"   第 2 頁的備忘稿
"""
from __future__ import annotations

import functools
import re
import time
from dataclasses import dataclass
from difflib import SequenceMatcher
from pathlib import Path

try:
    import win32com.client
    from pywintypes import com_error
except ImportError:  # 非 Windows：只能跑測試
    win32com = None

    class com_error(Exception):
        pass

BR = "\v"  # 段落內換行（Shift+Enter）
GROUP, PICTURE = 6, 13  # MsoShapeType
PH_BODY, PH_SLIDE_NUMBER, PH_DATE = 2, 13, 16  # PpPlaceholderType


class DeckError(Exception):
    """可以直接顯示給使用者或模型看的錯誤。"""


@dataclass
class Item:
    target: str
    key: tuple  # 比對用，不受頁碼變動影響
    label: str
    slide: int
    paragraphs: list[str]
    range: object = None  # PowerPoint TextRange；None 代表不能修改
    shape: object = None

    @property
    def editable(self) -> bool:
        return self.range is not None

    @property
    def text(self) -> str:
        return "\n".join(self.paragraphs)


@dataclass
class Change:
    key: tuple
    target: str
    label: str
    slide: int
    before: str
    after: str


# ---------- 計算最小修改 ----------

def text_edits(old: list[str], new: list[str]) -> list[tuple[int, int, str]]:
    """把 old 變成 new 所需的 (起點, 刪除長度, 插入文字)，以 \\r 連接段落計算位置。

    只動有差異的字，其餘的字完全不碰，格式才會留著。結果必須由後往前套用。
    """
    starts, pos = [], 0
    for p in old:
        starts.append(pos)
        pos += len(p) + 1
    total = pos - 1
    edits = []
    for op, i1, i2, j1, j2 in SequenceMatcher(None, old, new, autojunk=False).get_opcodes():
        if op == "equal":
            continue
        paired = min(i2 - i1, j2 - j1)
        for k in range(paired):
            a, b = old[i1 + k], new[j1 + k]
            for o, a1, a2, b1, b2 in SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
                if o != "equal":
                    edits.append((starts[i1 + k] + a1, a2 - a1, b[b1:b2]))
        extra = new[j1 + paired:j2]
        if extra:
            last = i1 + paired - 1
            if last >= 0:
                edits.append((starts[last] + len(old[last]), 0, "\r" + "\r".join(extra)))
            else:
                edits.append((0, 0, "\r".join(extra) + "\r"))
        if i1 + paired < i2:
            first = i1 + paired
            if i2 < len(old):
                edits.append((starts[first], starts[i2] - starts[first], ""))
            else:
                edits.append((starts[first] - 1, total - starts[first] + 1, ""))
    return edits


def _u16(s: str) -> int:
    """PowerPoint 以 UTF-16 計算字數，emoji 算兩個。"""
    return len(s.encode("utf-16-le")) // 2


def apply_edits(tr, old: list[str], new: list[str]) -> None:
    cur = "\r".join(old)
    for pos, length, ins in reversed(text_edits(old, new)):
        def chars(a, b):
            return tr.Characters(_u16(cur[:a]) + 1, _u16(cur[a:b]))

        if not cur:
            tr.Text = ins
        elif length and ins:
            chars(pos, pos + length).Text = ins
        elif length:
            chars(pos, pos + length).Delete()
        elif pos == 0 or (cur[pos - 1] == "\r" and pos < len(cur) and cur[pos] != "\r"):
            chars(pos, pos + 1).InsertBefore(ins)  # 段落開頭：沿用後一個字的格式
        else:
            chars(pos - 1, pos).InsertAfter(ins)  # 其他：沿用前一個字的格式
        cur = cur[:pos] + ins + cur[pos + length:]


def _split(text: str | None) -> list[str]:
    return (text or "").replace("\r\n", "\r").replace("\n", "\r").split("\r")


def _styles(tr) -> set:
    out = set()
    if not tr.Text:
        return out
    runs = tr.Runs()
    for i in range(1, runs.Count + 1):
        f = tr.Runs(i).Font
        out.add(("字型", f.Name, f.NameFarEast, f.Size, f.Bold, f.Italic, f.Underline, f.Color.RGB))
    paras = tr.Paragraphs()
    for i in range(1, paras.Count + 1):
        p = tr.Paragraphs(i)
        out.add(("段落", p.IndentLevel, p.ParagraphFormat.Alignment, p.ParagraphFormat.Bullet.Visible))
    return out


# ---------- PowerPoint ----------

def _guard(fn):
    @functools.wraps(fn)
    def wrapped(*a, **k):
        try:
            return fn(*a, **k)
        except (com_error, AttributeError) as e:
            raise DeckError("PowerPoint 沒有回應或拒絕操作。請確認簡報還開著、沒有跳出對話框、"
                            f"不是唯讀或受保護的檢視（{e}）") from e
    return wrapped


@_guard
def connect(path: Path | None = None) -> "Deck | None":
    """連到 PowerPoint。沒給路徑就用目前開著的簡報；沒有開著的回傳 None。"""
    if win32com is None:
        raise DeckError("需要在 Windows 上執行，並安裝 pywin32（container 裡不能用）")
    app = win32com.client.dynamic.Dispatch("PowerPoint.Application")
    return _pick(app, path)


def _pick(app, path: Path | None) -> "Deck | None":
    if path is None:
        return Deck(app, app.ActivePresentation) if app.Windows.Count else None
    path = Path(path).resolve()
    if not path.is_file():
        raise DeckError(f"找不到檔案：{path}")
    for i in range(1, app.Presentations.Count + 1):
        pres = app.Presentations.Item(i)
        full = pres.FullName
        same_cloud = full.lower().startswith("http") and pres.Name.lower() == path.name.lower()
        if full.lower() == str(path).lower() or same_cloud:
            return Deck(app, pres)
    app.Visible = True
    return Deck(app, app.Presentations.Open(str(path)))


class Deck:
    def __init__(self, app, pres):
        self.app, self.pres = app, pres
        self.name = pres.Name
        self.warnings: list[str] = []

    def _ready(self):
        """PowerPoint 忙碌時（例如正在輸入）稍等再試。"""
        for n in range(6):
            try:
                return self.pres.Slides.Count
            except (com_error, AttributeError):
                if n == 5:
                    raise
                time.sleep(0.3)

    @property
    @_guard
    def slide_count(self) -> int:
        return self._ready()

    @_guard
    def slide_ids(self) -> list[int]:
        return [self.pres.Slides.Item(i).SlideID for i in range(1, self._ready() + 1)]

    @_guard
    def active_slide(self) -> int | None:
        try:
            return self.pres.Windows.Item(1).View.Slide.SlideIndex
        except (com_error, AttributeError):
            return None  # 例如在瀏覽模式或沒有選取頁面

    def show(self, slide: int) -> None:
        """讓 PowerPoint 跳到這一頁。做不到也不影響修改。"""
        try:
            self.pres.Windows.Item(1).View.GotoSlide(slide)
        except (com_error, AttributeError):
            pass

    def new_undo_step(self) -> None:
        """讓接下來的修改在 PowerPoint 裡和先前的操作分開復原。"""
        try:
            self.app.StartNewUndoEntry()
        except (com_error, AttributeError):
            pass

    @_guard
    def items(self, slide_no: int | None = None) -> list[Item]:
        count = self._ready()
        out = []
        for no in range(1, count + 1) if slide_no is None else [slide_no]:
            if 1 <= no <= count:
                out += self._slide_items(no, self.pres.Slides.Item(no))
        return out

    def _slide_items(self, no, slide) -> list[Item]:
        out, sid = [], slide.SlideID
        shapes = []
        for i in range(1, slide.Shapes.Count + 1):
            sh = slide.Shapes.Item(i)
            if sh.Type == GROUP:
                shapes += [sh.GroupItems.Item(j) for j in range(1, sh.GroupItems.Count + 1)]
            else:
                shapes.append(sh)
        for n, sh in enumerate(shapes, 1):
            key, target, name = (sid, sh.Id), f"{no}/{n}", sh.Name
            if sh.HasTable:
                seen = set()
                for r in range(1, sh.Table.Rows.Count + 1):
                    for c in range(1, sh.Table.Columns.Count + 1):
                        cell = sh.Table.Cell(r, c)
                        if cell.Merged:  # 合併的儲存格每一格都會回傳同樣內容，只留第一格
                            spot = (round(cell.Shape.Left), round(cell.Shape.Top))
                            if spot in seen:
                                continue
                            seen.add(spot)
                        tr = cell.Shape.TextFrame.TextRange
                        out.append(Item(f"{target}/r{r}c{c}", key + (r, c), f"{name} 第{r}列第{c}欄",
                                        no, _split(tr.Text), tr, cell.Shape))
            elif sh.HasTextFrame:
                tr = sh.TextFrame.TextRange
                auto = sh.Type == 14 and sh.PlaceholderFormat.Type in (PH_SLIDE_NUMBER, PH_DATE)
                out.append(Item(target, key, name + ("（自動欄位，不能修改）" if auto else ""), no,
                                _split(tr.Text), None if auto else tr, sh))
            else:
                kind = "圖表" if sh.HasChart else "圖片" if sh.Type == PICTURE else "其他物件"
                out.append(Item(target, key, name, no, [f"[{kind}，不能修改]"]))
        if slide.HasNotesPage:
            holders = slide.NotesPage.Shapes.Placeholders
            for i in range(1, holders.Count + 1):
                sh = holders.Item(i)
                if sh.PlaceholderFormat.Type == PH_BODY:
                    tr = sh.TextFrame.TextRange
                    out.append(Item(f"{no}/notes", (sid, "notes"), "備忘稿", no, _split(tr.Text), tr))
                    break
        return out

    def find(self, target: str) -> Item:
        target = target.strip()
        m = re.match(r"(\d+)/", target)
        for it in self.items(int(m[1])) if m else []:
            if it.target == target:
                return it
        raise DeckError(f"找不到位置 {target!r}，請用 read_slide 查看有哪些位置")

    def set_text(self, target: str, paragraphs: list[str]) -> str | None:
        """改寫一格文字。回傳警告或 None。"""
        return self._write(self.find(target), paragraphs)

    @_guard
    def _write(self, it: Item, paragraphs: list[str]) -> str | None:
        if not it.editable:
            raise DeckError(f"{it.target} 不能修改")
        new = [clean(x) for p in paragraphs for x in _split(str(p))] or [""]
        if new == it.paragraphs:
            return None
        tr, sh = it.range, it.shape
        styles = _styles(tr)
        height = sh.Height if sh is not None else 0
        if it.slide != self.active_slide():
            self.show(it.slide)
        apply_edits(tr, it.paragraphs, new)
        if _split(tr.Text) != new:
            raise DeckError(f"{it.target} 寫入後的文字和預期不同，請在 PowerPoint 檢查這一格，可按 Ctrl+Z 復原")

        warns = []
        if styles and (extra := _styles(tr) - styles):
            what = "、".join(sorted({e[0] for e in extra}))
            warns.append(f"{what}格式和原本不同（可能是 PowerPoint 自動縮小文字）")
        if sh is not None:
            if sh.Height > height + 1:
                warns.append("文字變多，框或列被撐高了")
            elif tr.BoundHeight > sh.Height + 1:
                warns.append("文字超出文字框")
        return f"{it.target}（{it.label}）" + "；".join(warns) + "，請考慮精簡" if warns else None

    def replace_text(self, find: str, replace: str, slide: int | None = None) -> list[str]:
        if not find:
            raise DeckError("要尋找的文字不能是空的")
        hits, self.warnings = [], []
        for it in self.items(slide):
            if it.editable and any(find in p for p in it.paragraphs):
                warn = self._write(it, [p.replace(find, replace) for p in it.paragraphs])
                hits.append(it.target)
                if warn:
                    self.warnings.append(warn)
        return hits

    def revert(self, changes: list[Change]) -> tuple[int, list[str]]:
        """把文字改回修改前。之後又被改過的位置不動，回傳 (復原數, 略過的位置)。"""
        now, done, skipped = {i.key: i for i in self.items()}, 0, []
        for c in changes:
            it = now.get(c.key)
            if it is None or it.text != c.after:
                skipped.append(c.target)
            else:
                self._write(it, c.before.split("\n"))
                done += 1
        return done, skipped

    def describe(self, slide_no: int | None = None) -> str:
        out, cur = [], None
        for it in self.items(slide_no):
            if it.slide != cur:
                cur = it.slide
                out.append(f"## 第 {cur} 頁")
            out.append(f"[{it.target}] {it.label}")
            out += [f"  | {p.replace(BR, ' ⏎ ')}" for p in it.paragraphs]
        return "\n".join(out)


def clean(s: str) -> str:
    """移除控制字元。"""
    return "".join(c for c in s if c in "\t\v" or (ord(c) >= 32 and not 0xD800 <= ord(c) <= 0xDFFF))


def diff(old: list[Item], new: list[Item]) -> list[Change]:
    a, b = {i.key: i for i in old}, {i.key: i for i in new}
    out = [Change(i.key, i.target, i.label, i.slide, a[i.key].text if i.key in a else "", i.text)
           for i in new if i.key not in a or a[i.key].text != i.text]
    out += [Change(i.key, i.target, i.label + "（已刪除）", i.slide, i.text, "")
            for i in old if i.key not in b]
    return [c for c in out if c.before != c.after]
