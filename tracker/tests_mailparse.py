import unittest
from tracker.mailparse import analyse, strip_quoted


class MailParse(unittest.TestCase):
    def one(self, body, subject=""):
        return analyse(subject, body)

    def test_simple_approval(self):
        r = self.one("Hi, PO-NG010035963 has been approved.")
        self.assertEqual((r[0]["po"], r[0]["decision"], r[0]["confidence"]), ("PO-NG010035963", "approved", "high"))

    def test_decline(self):
        self.assertEqual(self.one("We have declined PO-NG040034668.")[0]["decision"], "declined")

    def test_not_approved_is_decline(self):
        self.assertEqual(self.one("PO-NG040034668 is not approved.")[0]["decision"], "declined")

    def test_request_is_not_a_decision(self):
        self.assertEqual(self.one("Please approve PO-NG010035963 today.")[0]["decision"], "unclear")
        self.assertEqual(self.one("PO-NG010035963 is pending approval.")[0]["decision"], "unclear")

    def test_quoted_thread_ignored(self):
        body = "Noted, will check.\n\nFrom: Boss\nSent: Monday\nPO-NG010035963 has been approved."
        self.assertEqual(self.one(body), [])  # the only PO is in the quoted thread

    def test_two_pos_different_decisions(self):
        r = {x["po"]: x["decision"] for x in self.one("PO-NG010035963 approved. PO-NG040034668 declined.")}
        self.assertEqual(r, {"PO-NG010035963": "approved", "PO-NG040034668": "declined"})

    def test_generic_decision_is_low_confidence(self):
        r = self.one("Approved.\nPO-NG010035963\nPO-NG040034668")
        self.assertTrue(all(x["decision"] == "approved" and x["confidence"] == "low" for x in r))

    def test_contradiction_is_unclear(self):
        r = self.one("PO-NG010035963 approved. Sorry, PO-NG010035963 declined.")
        self.assertEqual(r[0]["decision"], "unclear")

    def test_po_in_subject_only(self):
        r = self.one("Approved.", subject="RE: PO-NG010035963")
        self.assertEqual((r[0]["po"], r[0]["decision"], r[0]["confidence"]), ("PO-NG010035963", "approved", "low"))

    def test_po_with_suffix(self):
        self.assertEqual(self.one("PO-NG010032717-1 approved")[0]["po"], "PO-NG010032717-1")

    def test_strip_quoted(self):
        self.assertEqual(strip_quoted("ok\n> old stuff"), "ok")


if __name__ == "__main__":
    unittest.main()
