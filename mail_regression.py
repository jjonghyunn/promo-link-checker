"""python3 mail_regression.py — 브라우저와 Outlook 없이 임시 폴더에서만 실행."""
import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import MagicMock, patch

import promo_change_mail as change

with patch.dict(sys.modules, {"playwright": MagicMock(), "playwright.sync_api": MagicMock()}):
    checker, _ = change.load_checker()


class FirstMail(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        checker.OUTPUT_DIR = Path(folder.name)
        self.state = {}
        self.jobs = {("uk", "home")}
        self.row = dict(sitecode="uk", page="home", capture="hero.jpg", links="https://example.org/a")
        self.record(["a", "b"], True)
        self.day = self.state["uk|home"]["a"]["1"]["first_seen"]

    def record(self, keys, first):
        items = [dict(key=k, fp="1", kind="new", design={}) for k in keys]
        checker.record_capture(self.state, dict(self.row, new_elements=json.dumps(items)), first)

    def changes(self):
        return [r["link"] for r in change.collect(self.state, {self.day}, {}, False).get("uk", [])]

    @patch.object(checker, "send_first_hit_mail", side_effect=[False, True])
    def test_retry(self, send):
        self.assertFalse(checker.deliver_pending(self.state, self.jobs, []))
        self.state = checker.load_capture_state()
        self.assertFalse(checker.deliver_pending(self.state, {("uk", "offer")}, []))
        self.assertEqual(self.changes(), ["a", "b"])
        self.record(["c"], False)
        self.assertTrue(checker.deliver_pending(self.state, self.jobs, []))
        self.state = checker.load_capture_state()
        self.assertEqual(self.changes(), ["c"])
        self.assertFalse(checker.deliver_pending(self.state, self.jobs, []))
        self.assertEqual(send.call_count, 2)
        self.assertEqual(send.call_args.kwargs["detected"], {"uk": self.day})
        self.assertEqual(send.call_args.args[0]["uk"][0]["links"], self.row["links"])

    @patch.object(checker, "send_first_hit_mail")
    def test_disabled_and_legacy(self, send):
        self.state = {}
        self.record(["c"], False)
        self.assertEqual(self.changes(), ["c"])
        del self.state["uk|home"]["c"]["1"]["first_mail"]
        self.assertEqual(self.changes(), [])
        self.assertFalse(checker.deliver_pending(self.state, self.jobs, []))
        send.assert_not_called()


class AreaCompare(unittest.TestCase):
    """같은 자리 카드 비교: 새로 걸린 캠페인 링크는 신규, 원래 캠페인 링크면 디자인변경, 못 찾은 요소는 표에 남는다."""

    def test_kinds(self):
        link = "https://example.org/x/offer/campaign/"

        def card(n, href, img, text, panel=1):
            return dict(n=n, panel=panel, link=href, img=img, title=text, text=text)

        def page(*cards):
            return [dict(i=0, type="tabs", head="H", tabs=["A", "B"], cards=list(cards))]

        def row(i, img, text=""):
            return dict(id=i, page="offer", link=checker.element_key(link), kind="changed",
                        design=dict(images=[img], text=text), review=["x"])

        same = card(0, link, "main.jpg", "main banner", 0)
        was = page(same, card(1, "https://example.org/x/tv/", "tv.jpg", "old tv"), card(2, link, "k.jpg", "old text"))
        now = page(same, card(1, link + "?tab=tv", "new.jpg", "new tv"), card(2, link, "k2.jpg", "new text"),
                   card(3, link, "z.jpg", "brand new card"))
        rows = [row("tv", "new.jpg"), row("text", "k2.jpg"), row("added", "", "brand new card"), row("menu", "menu.png")]
        with patch.object(checker, "KEYWORDS", "campaign"):
            areas = change._area_diff(checker, was, now, rows)
            shown = change._mark_rows(checker, "uk", areas, rows)
        self.assertEqual(shown, {"tv", "text", "added"})
        self.assertEqual([r["kind"] for r in rows], ["new", "changed", "new", "changed"])
        self.assertEqual([r["review"] for r in rows], [[], [], [], ["x"]])

    def test_no_capture_folder(self):
        with patch.object(change, "AREA_WAS_SOURCES", {}):
            self.assertEqual(change._area_was_files("uk", "offer", 0), [])


if __name__ == "__main__":
    unittest.main()
