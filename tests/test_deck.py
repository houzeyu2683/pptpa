import random

import pytest
from fake_ppt import Range, app, body, presentation

from pptpa import deck as D
from pptpa.deck import Deck, DeckError, apply_edits, diff


@pytest.fixture
def deck():
    p = presentation()
    return Deck(app(p), p)


def styled(it):
    out = []
    for c, s in it.range.body.chars:
        if out and out[-1][1] == s:
            out[-1][0] += c
        else:
            out.append([c, s])
    return [(c.decode("utf-16-le"), s) for c, s in out]


def test_mixed_format_kept(deck):
    deck.set_text("1/2", ["狀態：已完成", "整理需求", "撰寫文件"])
    assert styled(deck.find("1/2")) == [("狀態：", "粗體"), ("已完成\r", "一般"), ("整理需求\r撰寫文件", "斜體")]


def test_added_items_copy_format(deck):
    deck.set_text("1/2", ["狀態：進行中", "修好 bug", "確認規格", "做月報", "第四項"])
    assert styled(deck.find("1/2"))[2] == ("修好 bug\r確認規格\r做月報\r第四項", "斜體")


def test_random_edits_reach_expected_text():
    rnd = random.Random(1)
    words = ["", "a", "ab", "工作", "😀好", "x\vy", "工作內容"]
    for _ in range(5000):
        old = [rnd.choice(words) for _ in range(rnd.randint(1, 5))]
        new = [rnd.choice(words) for _ in range(rnd.randint(1, 5))]
        tr = Range(body(("\r".join(old), "s")))
        apply_edits(tr, old, new)
        assert tr.Text == "\r".join(new), (old, new)


def test_table_notes_replace_undo(deck):
    before = deck.items()
    deck.set_text("2/2/r2c2", ["80%"])
    deck.set_text("1/notes", ["新備忘"])
    assert deck.replace_text("登入", "登入功能") == ["2/2/r2c1"]
    changes = diff(before, deck.items())
    assert {c.target: (c.before, c.after) for c in changes} == {
        "2/2/r2c2": ("60%", "80%"), "1/notes": ("提到時程", "新備忘"), "2/2/r2c1": ("登入", "登入功能")}
    deck.set_text("1/notes", ["又被改過"])
    assert deck.revert(changes) == (2, ["1/notes"])
    assert deck.find("2/2/r2c2").text == "60%" and deck.find("1/notes").text == "又被改過"


def test_locked_items(deck):
    for t in ("2/3", "1/3", "9/9", "abc"):
        with pytest.raises(DeckError):
            deck.set_text(t, ["x"])


def test_overflow_warning_and_jump(deck):
    assert "超出" in deck.set_text("1/2", ["a"] * 8)
    assert deck.set_text("1/2", ["a"]) is None
    deck.set_text("2/1", ["新標題"])
    assert deck.active_slide() == 2


def test_com_error_becomes_deck_error(deck, monkeypatch):
    monkeypatch.setattr(D.time, "sleep", lambda s: None)

    class Dead:
        @property
        def Count(self):
            raise D.com_error("closed")
    deck.pres.Slides = Dead()
    with pytest.raises(DeckError):
        deck.items()
