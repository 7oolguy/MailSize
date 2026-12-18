"""The help window's links: only official Microsoft Support articles."""
import os
import sys
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from mailsize.guide import URL_CLASSIC_OUTLOOK, URL_INSTALL_M365


def test_links():
    # Both buttons must open official Microsoft Support articles, never anything else.
    assert all(u.startswith("https://support.microsoft.com/") for u in (URL_CLASSIC_OUTLOOK, URL_INSTALL_M365))


if __name__ == "__main__":
    test_links(); print("guide ok")
