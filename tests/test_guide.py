"""The IT request text: placeholder when empty, address everywhere it's needed, grant and revoke steps."""
import os
import sys
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from mailsize.guide import it_request_text, URL_CLASSIC_OUTLOOK, URL_INSTALL_M365


def test_request():
    t = it_request_text("  pat@contoso.com ")
    assert t.count("pat@contoso.com") == 4, t.count("pat@contoso.com")   # intro, EAC path, add, remove
    assert "Add-MailboxPermission -Identity pat@contoso.com" in t and "Remove-MailboxPermission" in t
    assert "<meu email>" in it_request_text("")
    # Both buttons must open official Microsoft Support articles, never anything else.
    assert all(u.startswith("https://support.microsoft.com/") for u in (URL_CLASSIC_OUTLOOK, URL_INSTALL_M365))


if __name__ == "__main__":
    test_request(); print("guide ok")
