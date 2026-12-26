import argparse
import contextlib
import io
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock

from costco_invoice import official_url, read_orders, run, statuses
from invoice_profile import InvoiceProfile, read_profile, save_profile


class QueueTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.state = Path(tmp.name) / "local.sqlite3"
        self.csv = Path(tmp.name) / "orders.csv"
        self.url = "https://www.costco.com.cn/ims-mobile/mobile-check?demo=1"
        self.csv.write_text(f"order_id,amount,invoice_url\norder1,12.34,{self.url}\n", encoding="utf-8")

    def invoke(self, replies=(), apply=False, resolve=None, browser=None):
        args = argparse.Namespace(csv=self.csv, apply=apply, resolve=resolve, state=self.state,
                                  profile=self.state.with_name('profile.json'), login=False, configure=False)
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

    def test_login_opens_official_origin_without_marking_order(self):
        fn = Mock(return_value=True)
        args = argparse.Namespace(csv=self.csv, state=self.state, login=True, configure=False,
                                  profile=self.state.with_name("profile.json"))
        self.assertEqual(run(args, open_page=fn), 0)
        fn.assert_called_once_with(self.url, new=2)
        self.assertFalse(self.state.exists())

    def test_configure_and_copy_panel_during_review(self):
        path = self.state.with_name("profile.json")
        args = argparse.Namespace(csv=self.csv, state=self.state, profile=path, login=False,
                                  configure=True, resolve=None, apply=True)
        run(args, ask=Mock(side_effect=("2", "示例企业", "123456789012345", "billing@example.com", "YES")))
        profile = read_profile(path)
        self.assertEqual(profile.email, "billing@example.com")
        self.assertFalse(self.state.exists())
        args.configure = False
        fn, show = Mock(return_value=True), Mock()
        run(args, ask=Mock(side_effect=("YES", "o", "P", "DONE")), open_page=fn, show_profile=show)
        show.assert_called_once_with(profile)
        self.assertEqual(statuses(self.state), {"order1": "done"})

    def test_profile_invalid_email_keeps_existing(self):
        path = self.state.with_name("profile.json")
        save_profile(path, InvoiceProfile("个人", "示例", "", "old@example.com"))
        args = argparse.Namespace(state=self.state, profile=path, configure=True)
        with self.assertRaisesRegex(ValueError, "邮箱"):
            run(args, ask=Mock(side_effect=("1", "示例", "invalid")))
        self.assertEqual(read_profile(path).email, "old@example.com")


if __name__ == "__main__":
    unittest.main()
