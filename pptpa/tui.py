from __future__ import annotations

import asyncio
from pathlib import Path

from rich.text import Text
from textual import on, work
from textual.app import App, ComposeResult
from textual.binding import Binding
from textual.containers import Horizontal, Vertical, VerticalScroll
from textual.screen import ModalScreen
from textual.widgets import Footer, Header, Input, Label, ListItem, ListView, RichLog, Static, TextArea

from .agent import Agent, AgentError
from .deck import BR, Change, Deck, DeckError, Item, connect, diff

HELP = """直接輸入指令，例如：把今天的工作內容填進第 2 頁：修好登入 bug、跟客戶確認規格
修改會直接出現在開著的 PowerPoint，不會自動存檔；滿意後在 PowerPoint 按 Ctrl+S
手動微調：在中間選一格按 Enter，或直接在 PowerPoint 改
/undo 復原上一次　/open 檔名 換一份　/model 名稱 換模型　/help 說明　Esc 停止執行"""


class EditScreen(ModalScreen):
    BINDINGS = [Binding("ctrl+s", "save", "儲存", priority=True), Binding("escape", "cancel", "取消", priority=True)]

    def __init__(self, item: Item):
        super().__init__()
        self.item = item

    def compose(self) -> ComposeResult:
        with Vertical(id="dialog"):
            yield Label(Text(f"{self.item.target}　{self.item.label}　（每行一個段落）"))
            yield TextArea(self.item.text.replace(BR, "⏎"))
            yield Label("Ctrl+S 儲存　Esc 取消　⏎ 代表段落內換行")

    def on_mount(self):
        self.query_one(TextArea).focus()

    def action_save(self):
        self.dismiss(self.query_one(TextArea).text.replace("⏎", BR))

    def action_cancel(self):
        self.dismiss(None)


class PickScreen(ModalScreen):
    BINDINGS = [Binding("escape", "app.quit", "離開")]

    def __init__(self, files: list[Path]):
        super().__init__()
        self.files = files

    def compose(self) -> ComposeResult:
        with Vertical(id="dialog"):
            yield Label("選擇要開啟的簡報（Enter 開啟，Esc 離開）")
            yield ListView(*[ListItem(Label(Text(p.name))) for p in self.files])

    def on_mount(self):
        self.query_one(ListView).focus()

    @on(ListView.Selected)
    def picked(self, e: ListView.Selected):
        e.stop()
        self.dismiss(self.files[self.query_one(ListView).index])


class PptApp(App):
    TITLE = "PPT Agent"
    CSS = """
    #slides { width: 24; border: round $primary; }
    #middle { width: 3fr; }
    #right { width: 2fr; }
    #content { height: 3fr; border: round $primary; }
    #changes { height: 2fr; border: round $success; padding: 0 1; }
    #chat { height: 1fr; border: round $primary; padding: 0 1; }
    #content ListItem { padding: 0 1; height: auto; }
    #content Label { width: 1fr; }
    .changed { border-left: thick $success; }
    EditScreen, PickScreen { align: center middle; }
    #dialog { width: 80%; height: 70%; border: thick $primary; background: $surface; padding: 1; }
    #dialog TextArea, #dialog ListView { height: 1fr; }
    """
    BINDINGS = [
        Binding("ctrl+z", "undo", "復原"),
        Binding("f5", "reload", "重新讀取"),
        Binding("escape", "stop", "停止"),
        Binding("ctrl+q", "quit", "離開"),
    ]

    def __init__(self, path: Path | None = None, agent: Agent | None = None,
                 folder: Path | None = None, connect=connect):
        super().__init__()
        self.start_path, self.folder = path, folder or Path.cwd()
        self.agent = agent or Agent()
        self.connect = connect
        self.deck: Deck | None = None
        self.items: list[Item] = []
        self.shown_items: list[Item] = []
        self.slide_ids: list[int] = []
        self.changes: list[Change] = []
        self.undo_stack: list[list[Change]] = []
        self.slide = 1
        self.busy = False
        self.manual_note = ""

    def compose(self) -> ComposeResult:
        yield Header()
        with Horizontal():
            yield ListView(id="slides")
            with Vertical(id="middle"):
                yield ListView(id="content")
                with VerticalScroll(id="changes"):
                    yield Static("還沒有修改", id="changes_text")
            with Vertical(id="right"):
                yield RichLog(id="chat", wrap=True, min_width=10)
                yield Input(placeholder="輸入指令，/help 看說明", id="prompt")
        yield Footer()

    def on_mount(self):
        for wid, title in (("slides", "頁面"), ("content", "內容（Enter 手動修改）"),
                           ("changes", "最近一次修改"), ("chat", "對話")):
            self.query_one(f"#{wid}").border_title = title
        self.say(HELP, "dim")
        self.set_interval(1.5, self.poll)
        self.start()
        self.query_one("#prompt").focus()

    @work(group="view")
    async def start(self):
        if await self.attach(self.start_path) or self.start_path:
            return
        files = sorted(p for p in self.folder.glob("*.pptx") if not p.name.startswith("~$"))
        if files:
            self.push_screen(PickScreen(files), self.open_deck)
        else:
            self.say("PowerPoint 沒有開啟簡報，這個資料夾也沒有 .pptx。請用 /open 檔名", "yellow")

    # ---------- 顯示 ----------

    def say(self, text: str, style: str = ""):
        self.query_one("#chat", RichLog).write(Text(text, style=style), expand=True)

    async def refresh_view(self):
        self.sub_title = f"{self.deck.name}　|　{self.agent.model}"
        changed_slides = {c.slide for c in self.changes}
        slides = self.query_one("#slides", ListView)
        titles: dict[int, str] = {}
        for it in self.items:
            if it.slide not in titles or (not titles[it.slide] and it.editable):
                titles[it.slide] = it.paragraphs[0].strip() if it.editable and it.paragraphs else ""
        self.slide = max(1, min(self.slide, len(self.slide_ids)))
        await slides.clear()
        await slides.extend([ListItem(Label(Text(
            f"{'●' if n in changed_slides else ' '}{n} {titles.get(n, '')}",
            style="green" if n in changed_slides else "", no_wrap=True, overflow="ellipsis")))
            for n in range(1, len(self.slide_ids) + 1)])
        slides.index = self.slide - 1
        await self.show_slide()
        self.show_changes()

    async def show_slide(self):
        view = self.query_one("#content", ListView)
        changed = {c.key for c in self.changes}
        rows = []
        self.shown_items = [i for i in self.items if i.slide == self.slide]
        for it in self.shown_items:
            t = Text(f"{it.target} {it.label}\n", style="bold cyan" if it.editable else "dim")
            t.append("\n".join(it.paragraphs).replace(BR, "⏎") or "（空白）",
                     style="not bold default" if it.text else "dim")
            rows.append(ListItem(Label(t), classes="changed" if it.key in changed else ""))
        await view.clear()
        await view.extend(rows)

    def show_changes(self):
        t = Text()
        for c in self.changes:
            t.append(f"第 {c.slide} 頁　{c.label}　[{c.target}]\n", style="bold")
            old, new = c.before.split("\n") if c.before else [], c.after.split("\n") if c.after else []
            for line in old:
                if line not in new:
                    t.append(f"- {line.replace(BR, '⏎')}\n", style="red")
            for line in new:
                t.append(f"{' ' if line in old else '+'} {line.replace(BR, '⏎')}\n",
                         style="dim" if line in old else "green")
        self.query_one("#changes_text", Static).update(t if self.changes else "沒有修改")
        self.query_one("#changes").border_title = f"最近一次修改（{len(self.changes)} 處）"

    # ---------- PowerPoint ----------

    def rescan(self):
        ids, items = self.deck.slide_ids(), self.deck.items()
        self.slide_ids, self.items = ids, items

    async def attach(self, path: Path | None) -> bool:
        previous = self.deck
        try:
            deck = self.connect(path)
            if deck is None:
                return False
            self.deck = deck
            self.rescan()
        except DeckError as e:
            self.deck = previous
            self.say(f"開啟失敗：{e}", "red")
            return False
        self.changes, self.undo_stack, self.agent.history = [], [], []
        self.slide, self.manual_note = 1, ""
        self.say(f"已連到 PowerPoint：{self.deck.name}，共 {len(self.slide_ids)} 頁", "green")
        await self.refresh_view()
        return True

    @work(group="view")
    async def open_deck(self, path: Path):
        await self.attach(path)

    async def sync(self) -> bool:
        """讀進使用者直接在 PowerPoint 做的修改。"""
        old, old_ids = self.items, self.slide_ids
        self.rescan()
        changes = diff(old, self.items)
        if changes:
            self.changes, self.slide = changes, changes[0].slide
            self.manual_note = "使用者剛才手動修改過：" + "、".join(c.target for c in changes[:20])
        if changes or old_ids != self.slide_ids:
            await self.refresh_view()
        return bool(changes)

    async def finish(self, before: list[Item]):
        """顯示這次實際改了什麼，並記下來供復原。"""
        self.rescan()
        self.changes = diff(before, self.items)
        if self.changes:
            self.undo_stack.append(self.changes)
            self.slide = self.changes[0].slide
            self.say(f"改了 {len(self.changes)} 處，尚未存檔", "green")
        else:
            self.say("沒有任何文字變動", "dim")
        await self.refresh_view()

    async def poll(self):
        """只檢查使用者正在看的頁面，避免一直讀整份簡報。"""
        if not self.deck or self.busy or len(self.screen_stack) > 1:
            return
        try:
            changed = self.deck.slide_ids() != self.slide_ids
            for no in {self.deck.active_slide(), self.slide} - {None}:
                known = {i.key: i.text for i in self.items if i.slide == no}
                changed = changed or {i.key: i.text for i in self.deck.items(no)} != known
            if changed:
                await self.sync()
        except DeckError:
            pass  # PowerPoint 忙碌中，下次再看

    # ---------- 操作 ----------

    @on(ListView.Highlighted, "#slides")
    async def slide_changed(self, e: ListView.Highlighted):
        index = self.query_one("#slides", ListView).index
        if index is not None and index + 1 != self.slide:
            self.slide = index + 1
            await self.show_slide()

    @on(ListView.Selected, "#content")
    def edit_item(self, e: ListView.Selected):
        index = self.query_one("#content", ListView).index
        if self.busy or index is None:
            return
        item = self.shown_items[index]
        if not item.editable:
            self.say("這個項目不是文字，請用 PowerPoint 修改", "yellow")
            return

        async def done(text: str | None):
            if text is None or text == item.text:
                return
            try:
                if await self.sync() and any(c.key == item.key for c in self.changes):
                    raise DeckError("這一格剛在 PowerPoint 被改過，已重新讀取，請再改一次")
                target = next((i.target for i in self.items if i.key == item.key), None)
                if target is None:
                    raise DeckError("這一格已經不在簡報裡")
                before = self.items
                self.deck.new_undo_step()
                warn = self.deck.set_text(target, text.split("\n"))
                await self.finish(before)
                self.manual_note = f"使用者剛才手動修改過：{target}"
                if warn:
                    self.say(f"提醒：{warn}", "yellow")
            except DeckError as e:
                self.say(f"修改失敗：{e}", "red")

        self.push_screen(EditScreen(item), done)

    @on(Input.Submitted, "#prompt")
    def submitted(self, e: Input.Submitted):
        text = e.value.strip()
        if not text:
            return
        if self.busy:
            self.notify("還在執行，按 Esc 可以停止", severity="warning")
            return
        e.input.value = ""
        cmd, _, arg = text.partition(" ")
        arg = arg.strip()
        if cmd == "/help":
            self.say(HELP, "dim")
        elif cmd == "/undo":
            self.action_undo()
        elif cmd == "/open" and arg:
            self.open_deck(self.folder / arg)
        elif cmd == "/model" and arg:
            self.agent.model = arg
            self.say(f"模型改為 {arg}", "green")
            if self.deck:
                self.sub_title = f"{self.deck.name}　|　{arg}"
        elif cmd.startswith("/"):
            self.say("不認得的指令，輸入 /help 看說明", "yellow")
        elif not self.deck:
            self.say("請先用 /open 檔名 開啟簡報", "yellow")
        else:
            self.busy = True
            self.run_agent(text)

    @work(group="agent", exclusive=True)
    async def run_agent(self, text: str):
        self.say(f"\n你：{text}", "bold")
        before = None
        try:
            await self.sync()
            before = self.items
            self.deck.new_undo_step()
            self.say("處理中…", "dim")
            answer = await self.agent.run(self.deck, text, self.manual_note,
                                          lambda s: self.say(f"  · {s}", "dim"))
            self.manual_note = ""
            self.say(f"Agent：{answer}")
        except (AgentError, DeckError) as e:
            self.say(f"失敗：{e}", "red")
        except asyncio.CancelledError:
            self.say("已停止", "yellow")
        # 失敗或停止時，已經改到 PowerPoint 的部分也照樣列出來，可以 /undo
        try:
            if before is not None:
                await self.finish(before)
        except DeckError as e:
            self.say(str(e), "red")
        finally:
            self.busy = False

    def action_stop(self):
        if self.busy:
            self.workers.cancel_group(self, "agent")

    @work(group="view")
    async def action_undo(self):
        if not self.deck or self.busy:
            return
        if not self.undo_stack:
            self.say("沒有可以復原的修改", "yellow")
            return
        try:
            await self.sync()
            before = self.items
            self.deck.new_undo_step()
            done, skipped = self.deck.revert(self.undo_stack[-1])
            self.undo_stack.pop()
            self.rescan()
        except DeckError as e:
            self.say(f"復原失敗：{e}", "red")
            return
        self.changes = diff(before, self.items)
        await self.refresh_view()
        self.say(f"已復原 {done} 處", "green")
        if skipped:
            self.say(f"之後又被改過，保留不動：{'、'.join(skipped)}", "yellow")

    @work(group="view")
    async def action_reload(self):
        if self.deck and not self.busy:
            try:
                await self.sync()
                self.say("已重新讀取", "dim")
            except DeckError as e:
                self.say(f"讀取失敗：{e}", "red")
