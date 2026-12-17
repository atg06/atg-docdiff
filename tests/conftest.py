import os
import sys

import pytest

sys.path.insert(0, os.path.dirname(__file__))


@pytest.fixture(autouse=True)
def _docdiff_english(monkeypatch):  # OZ-046: old tests expect English output
    from docdiff import i18n

    monkeypatch.setenv("DOCDIFF_LANG", "en")
    i18n._lang = None
    yield
    i18n._lang = None
