"""模擬 PowerPoint 物件模型中用到的部分。每個字帶一個樣式，用來檢查格式有沒有保留。"""
from types import SimpleNamespace as NS


class Range:
    def __init__(self, body, a=0, b=None):
        self.body, self.a, self._b = body, a, b

    @property
    def b(self):
        return len(self.body.chars) if self._b is None else self._b

    @property
    def Text(self):
        raw = b"".join(c for c, _ in self.body.chars[self.a:self.b])
        return raw.decode("utf-16-le")

    def _put(self, a, b, text, style):
        raw = text.encode("utf-16-le")
        self.body.chars[a:b] = [(raw[i:i + 2], style) for i in range(0, len(raw), 2)]

    @Text.setter
    def Text(self, t):
        cs = self.body.chars
        self._put(self.a, self.b, t, cs[self.a][1] if self.a < len(cs) else self.body.default)

    def Characters(self, start, length):
        assert start >= 1 and length >= 1 and start - 1 + length <= len(self.body.chars)
        return Range(self.body, start - 1, start - 1 + length)

    def Delete(self): self.body.chars[self.a:self.b] = []
    def InsertAfter(self, t): self._put(self.b, self.b, t, self.body.chars[self.b - 1][1])
    def InsertBefore(self, t): self._put(self.a, self.a, t, self.body.chars[self.a][1])

    def Runs(self, i=None):
        styles = list(dict.fromkeys(s for _, s in self.body.chars))
        if i is None:
            return NS(Count=len(styles))
        return NS(Font=NS(Name=styles[i - 1], NameFarEast="", Size=18, Bold=0, Italic=0, Underline=0, Color=NS(RGB=0)))

    def Paragraphs(self, i=None):
        if i is None:
            return NS(Count=self.Text.count("\r") + 1)
        return NS(IndentLevel=1, ParagraphFormat=NS(Alignment=1, Bullet=NS(Visible=0)))

    @property
    def BoundHeight(self): return 20 * (self.Text.count("\r") + 1)


class Coll(list):
    @property
    def Count(self): return len(self)
    def Item(self, i): return self[i - 1]


def body(*pieces):
    b = NS(chars=[], default="預設")
    for text, style in pieces:
        r = Range(b)
        r._put(len(b.chars), len(b.chars), text, style)
    return b


def shape(id, name, *pieces, **kw):
    d = dict(Id=id, Name=name, Type=17, HasTable=0, HasTextFrame=-1, HasChart=0, Height=100, Left=0, Top=id,
             TextFrame=NS(TextRange=Range(body(*pieces))))
    return NS(**{**d, **kw})


def presentation():
    cells = [[shape(0, "", (t, "表格")) for t in row] for row in (("項目", "進度"), ("登入", "60%"))]
    table = NS(Rows=NS(Count=2), Columns=NS(Count=2), Cell=lambda r, c: NS(Merged=0, Shape=cells[r - 1][c - 1]))
    note = shape(9, "備忘", ("提到時程", "備忘"), PlaceholderFormat=NS(Type=2))
    slides = Coll([
        NS(SlideID=256, HasNotesPage=-1, NotesPage=NS(Shapes=NS(Placeholders=Coll([note]))), Shapes=Coll([
            shape(2, "標題", ("每日工作報告", "標題")),
            shape(3, "完成事項", ("狀態：", "粗體"), ("進行中\r", "一般"), ("整理需求\r撰寫文件", "斜體")),
            shape(4, "頁碼", ("1", "x"), Type=14, PlaceholderFormat=NS(Type=13))])),
        NS(SlideID=257, HasNotesPage=0, Shapes=Coll([
            shape(2, "標題", ("進度表", "標題")),
            NS(Id=3, Name="進度", Type=19, HasTable=-1, HasTextFrame=0, Table=table),
            NS(Id=4, Name="圖", Type=3, HasTable=0, HasTextFrame=0, HasChart=-1)]))])
    view = NS(Slide=NS(SlideIndex=1))
    view.GotoSlide = lambda n: setattr(view.Slide, "SlideIndex", n)
    return NS(Name="demo.pptx", FullName=r"C:\demo.pptx", Slides=slides, Windows=Coll([NS(View=view)]))


def app(pres):
    return NS(StartNewUndoEntry=lambda: None, Presentations=Coll([pres]), Windows=Coll([1]), ActivePresentation=pres)
