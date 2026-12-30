"""Tests ensuring strict parity between ES and EN locale files and code usage."""

from __future__ import annotations

import re
from pathlib import Path

from receivables.i18n import Translator

PLACEHOLDER_RE = re.compile(r"\{([a-zA-Z0-9_]+)(?::[^}]+)?\}")
T_CALL_RE = re.compile(r'\.t\(\s*["\']([a-zA-Z0-9_.-]+)["\']')


def test_locale_keys_and_placeholders_match() -> None:
    """ES and EN locales must have identical keys and identical placeholders."""
    es = Translator("es")
    en = Translator("en")
    assert es.keys() == en.keys()

    for key in es.keys():
        es_ph = set(PLACEHOLDER_RE.findall(es._messages[key]))
        en_ph = set(PLACEHOLDER_RE.findall(en._messages[key]))
        assert es_ph == en_ph, f"Placeholder mismatch for key '{key}': {es_ph} vs {en_ph}"


def test_all_code_translation_keys_exist() -> None:
    """Every .t('...') call in receivables/ must exist in both locales."""
    es_keys = Translator("es").keys()
    pkg_dir = Path(__file__).resolve().parent.parent / "receivables"
    for py_file in pkg_dir.rglob("*.py"):
        content = py_file.read_text(encoding="utf-8")
        for match in T_CALL_RE.finditer(content):
            key = match.group(1)
            assert key in es_keys, f"Missing locale key '{key}' referenced in {py_file.name}"