import json

import httpx
import pytest
from fake_ppt import app as fake_app, presentation
from textual.widgets import Input, TextArea

from pptpa.agent import Agent
from pptpa.deck import Deck, DeckError
from pptpa.tui import EditScreen, PptApp


def scripted(*replies):
    """假的模型服務，依序回覆。"""
    seen, it = [], iter(replies)

    def handler(req):
        seen.append(json.loads(req.content))
        r = next(it)
        if isinstance(r, int):
            return httpx.Response(r, json={"error": {"message": "bad"}})
        if isinstance(r, str):
            return httpx.Response(200, json={"choices": [{"message": {"content": r}}]})
        calls = [{"id": f"c{n}", "type": "function", "function": {"name": f, "arguments": json.dumps(a)}}
                 for n, (f, a) in enumerate(r)]
        return httpx.Response(200, json={"choices": [{"message": {"content": None, "tool_calls": calls}}]})

    return httpx.MockTransport(handler), seen


@pytest.fixture
def deck(monkeypatch):
    monkeypatch.setenv("OPENROUTER_API_KEY", "test")
    monkeypatch.delenv("PPTPA_MODEL", raising=False)
    monkeypatch.delenv("PPTPA_BASE_URL", raising=False)
    p = presentation()
    return Deck(fake_app(p), p)


async def settle(app, pilot):
    await pilot.pause()
    await app.workers.wait_for_complete()
    await pilot.pause()


async def send(app, pilot, text):
    app.query_one(Input).value = text
    app.query_one(Input).focus()
    await pilot.press("enter")
    await settle(app, pilot)


async def test_full_flow(deck):
    transport, seen = scripted(
        [("set_text", {"target": "2/2/r2c2", "paragraphs": ["80%"]}), ("set_text", {"target": "2/3", "paragraphs": ["x"]})],
        "改好了",
        [("set_text", {"target": "2/2/r2c2", "paragraphs": ["90%"]})], 500)
    app = PptApp(None, Agent(transport), connect=lambda p: deck)
    async with app.run_test(size=(140, 40)) as pilot:
        await settle(app, pilot)
        await send(app, pilot, "登入改 80%")
        assert [(c.before, c.after) for c in app.changes] == [("60%", "80%")]
        assert app.slide == deck.active_slide() == 2
        assert "錯誤" in seen[1]["messages"][-1]["content"]  # 圖表不能改，錯誤有回給模型

        # 在 TUI 改字，PowerPoint 的文字直接變
        app.query_one("#content").focus()
        app.query_one("#content").index = 0
        await pilot.press("enter")
        await pilot.pause()
        assert isinstance(app.screen, EditScreen)
        app.screen.query_one(TextArea).text = "本週進度"
        await pilot.press("ctrl+s")
        await settle(app, pilot)
        assert deck.pres.Slides[1].Shapes[0].TextFrame.TextRange.Text == "本週進度"

        # 在 PowerPoint 改字，TUI 自動跟上
        deck.show(1)
        deck.pres.Slides[0].Shapes[0].TextFrame.TextRange.Text = "手動標題"
        await app.poll()
        assert [c.after for c in app.changes] == ["手動標題"]

        # 中途失敗：已改的部分有列出，而且可以復原
        await send(app, pilot, "再改")
        assert "手動標題" in seen[2]["messages"][-1]["content"]
        assert [c.after for c in app.changes] == ["90%"] and not app.busy
        for _ in range(3):
            await send(app, pilot, "/undo")
        assert deck.find("2/2/r2c2").text == "60%" and deck.find("2/1").text == "進度表"
        assert deck.find("1/1").text == "手動標題"  # 手動修改不受影響


async def test_stop_keeps_app_usable(deck):
    import asyncio

    async def hang(req):
        await asyncio.sleep(60)
    app = PptApp(None, Agent(httpx.MockTransport(hang)), connect=lambda p: deck)
    async with app.run_test(size=(140, 40)) as pilot:
        await settle(app, pilot)
        app.query_one(Input).value = "改"
        await pilot.press("enter")
        await pilot.pause()
        assert app.busy
        await pilot.press("escape")
        await pilot.pause(0.3)
        assert not app.busy


async def test_picker_and_failed_open(deck, tmp_path):
    (tmp_path / "a.pptx").touch()

    def connect(path):
        if path is None:
            return None
        if path.name != "a.pptx":
            raise DeckError("找不到檔案")
        return deck
    app = PptApp(None, Agent(scripted()[0]), folder=tmp_path, connect=connect)
    async with app.run_test(size=(140, 40)) as pilot:
        await settle(app, pilot)
        await pilot.press("enter")
        await settle(app, pilot)
        assert app.deck is deck
        await send(app, pilot, "/open 不存在.pptx")
        assert app.deck is deck
