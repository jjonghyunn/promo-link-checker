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


if __name__ == "__main__":
    unittest.main()
