import argparse
import contextlib
import io
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock

from costco_invoice import official_url, read_orders, run, statuses


class QueueTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.state = Path(tmp.name) / "local.sqlite3"
        self.csv = Path(tmp.name) / "orders.csv"
        self.url = "https://www.costco.com.cn/ims-mobile/mobile-check?demo=1"
        self.csv.write_text(f"order_id,amount,invoice_url\norder1,12.34,{self.url}\n", encoding="utf-8")

    def invoke(self, replies=(), apply=False, resolve=None, browser=None):
        args = argparse.Namespace(csv=self.csv, apply=apply, resolve=resolve, state=self.state)
        with contextlib.redirect_stdout(io.StringIO()) as output:
            fn = Mock(return_value=True) if browser is None else browser
            result = run(args, ask=Mock(side_effect=replies), open_page=fn)
        self.assertNotIn(self.url, output.getvalue())
        return result, fn

    def test_preview_no_side_effects(self):
        result, fn = self.invoke()
        self.assertEqual(result, 0)
        self.assertFalse(self.state.exists())
        fn.assert_not_called()

    def test_no_action_without_confirmation(self):
        _, fn = self.invoke(("NO",), apply=True)
        fn.assert_not_called()
        self.assertFalse(self.state.exists())

    def test_completed_not_reopened(self):
        _, fn = self.invoke(("YES", "o", "DONE"), apply=True)
        fn.assert_called_once_with(self.url, new=2)
        self.assertEqual(statuses(self.state), {"order1": "done"})
        self.invoke(apply=True)[1].assert_not_called()

    def test_uncertain_requires_resolution(self):
        self.invoke(("YES", "o", ""), apply=True)
        self.assertEqual(statuses(self.state), {"order1": "review"})
        self.invoke(apply=True)[1].assert_not_called()
        self.invoke(("YES",), resolve=("order1", "retry"))
        self.assertEqual(statuses(self.state), {})

    def test_failed_browser_still_requires_review(self):
        browser = Mock(return_value=False)
        self.invoke(("YES", "o"), apply=True, browser=browser)
        self.assertEqual(statuses(self.state), {"order1": "review"})

    def test_duplicate_and_reject_other_hosts(self):
        self.assertTrue(official_url(self.url))
        self.assertFalse(official_url(self.url.replace("www.costco.com.cn", "www.costco.com.cn.example.org")))
        self.assertFalse(official_url(self.url.replace("www.costco.com.cn", "user@www.costco.com.cn")))
        self.assertFalse(official_url(self.url.replace("https:", "http:")))
        self.assertFalse(official_url(self.url + "#bad"))
        with self.csv.open("a", encoding="utf-8") as stream:
            stream.write(f"order2,12.34,{self.url}\n")
        with self.assertRaisesRegex(ValueError, "重复"):
            read_orders(self.csv)


if __name__ == "__main__":
    unittest.main()
