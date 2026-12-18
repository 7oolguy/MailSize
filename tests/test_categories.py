"""Offline tests for the category rules: python3 -m pytest tests/ (or python3 tests/test_categories.py)."""
import sys, os
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from mailsize.categories import (EmailInfo, classify, NON_MAIL, MEETINGS, AUTOMATED, INTERNAL, EXTERNAL,
                                 TAG_ATTACHMENTS, TAG_LARGE)

ME, ORG = "pat@contoso.com", {"contoso.com"}

def c(**kw):
    return classify(EmailInfo(**kw), ME, ORG)

def test_rules():
    assert c(message_class="IPM.Schedule.Meeting.Request", sender_smtp="x@gmail.com")[0] == MEETINGS
    for cls in ("IPM.Appointment", "IPM.Contact", "IPM.DistList", "IPM.Task", "IPM.StickyNote", "IPM.Activity"):
        assert c(message_class=cls)[0] == NON_MAIL, cls
    assert c(message_class="IPM.TaskRequest", sender_smtp="ana@contoso.com")[0] == INTERNAL  # a task *email*
    assert c(sender_smtp="news@shop.com", headers="Received: x\r\nList-Unsubscribe: <mailto:u@shop.com>\r\n")[0] == AUTOMATED
    assert c(sender_smtp="no-reply@github.com")[0] == AUTOMATED
    assert c(sender_smtp="noreply+abc@x.com")[0] == AUTOMATED
    assert c(sender_smtp="joe@x.com", headers="Auto-Submitted: auto-replied\r\n")[0] == AUTOMATED
    assert c(sender_smtp="joe@x.com", headers="Auto-Submitted: no\r\n")[0] == EXTERNAL
    assert c(message_class="REPORT.IPM.Note.NDR", sender_smtp="")[0] == AUTOMATED
    assert c(sender_smtp="ana@contoso.com")[0] == INTERNAL
    assert c(sender_smtp="ana@sp.contoso.com")[0] == INTERNAL
    assert c(sender_smtp="", sender_is_exchange=True)[0] == INTERNAL
    assert c(sender_smtp="ana@fakecontoso.com")[0] == EXTERNAL
    assert c(sender_smtp=ME, recipients_smtp=["a@contoso.com"])[0] == INTERNAL
    assert c(sender_smtp=ME, recipients_smtp=["a@contoso.com", "b@gmail.com"])[0] == EXTERNAL
    assert c(sender_smtp="info@partner.com")[0] == EXTERNAL  # info@ is often a real person/team
    cat, tags = c(sender_smtp="a@b.com", real_attachments=2, size=11 * 1024 * 1024)
    assert tags == [TAG_ATTACHMENTS, TAG_LARGE]

if __name__ == "__main__":
    test_rules(); print("categories ok")
