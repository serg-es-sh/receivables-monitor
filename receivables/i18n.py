"""Localization helper loading YAML dictionaries for ES and EN."""

from __future__ import annotations

from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any

import yaml

LOCALES_DIR = Path(__file__).resolve().parent.parent / "locales"
SUPPORTED_LOCALES = ("es", "en")


class Translator:
    """Key-based translator with locale-aware number formatting."""

    def __init__(self, locale: str = "es") -> None:
        """Load translation strings for the requested locale.

        Args:
            locale: Language code ('es' or 'en').

        Raises:
            ValueError: If the locale is not supported.
        """
        if locale not in SUPPORTED_LOCALES:
            raise ValueError(f"Unsupported locale: {locale}")
        self.locale = locale
        path = LOCALES_DIR / f"{locale}.yaml"
        with path.open("r", encoding="utf-8") as fh:
            raw: dict[str, Any] = yaml.safe_load(fh) or {}
        self._messages: dict[str, str] = self._flatten(raw)

    @staticmethod
    def _flatten(data: dict[str, Any], prefix: str = "") -> dict[str, str]:
        """Flatten nested YAML mappings into dot-separated keys."""
        out: dict[str, str] = {}
        for key, value in data.items():
            full_key = f"{prefix}.{key}" if prefix else str(key)
            if isinstance(value, dict):
                out.update(Translator._flatten(value, full_key))
            else:
                out[full_key] = str(value)
        return out

    def t(self, key: str, **kwargs: Any) -> str:
        """Translate a dot-separated key and format placeholders.

        Args:
            key: Dot-separated translation key.
            **kwargs: Placeholder values for str.format.

        Returns:
            Localized string.
        """
        template = self._messages[key]
        return template.format(**kwargs) if kwargs else template

    def format_eur(self, amount: Decimal, decimals: int = 2) -> str:
        """Format a Decimal EUR amount with locale thousands/decimal separators.

        Args:
            amount: Monetary amount as Decimal.
            decimals: Number of decimal places (0 or 2).

        Returns:
            Formatted string, e.g. '2.310,50 €' (es) or '€2,310.50' (en).
        """
        quant = Decimal("1") if decimals == 0 else Decimal("0.01")
        rounded = amount.quantize(quant, rounding=ROUND_HALF_UP)
        raw = f"{rounded:,.{decimals}f}"
        if self.locale == "es":
            formatted = raw.replace(",", "_").replace(".", ",").replace("_", ".")
            return f"{formatted} €"
        return f"€{raw}"

    def format_pct(self, value: Decimal, decimals: int = 1) -> str:
        """Format a Decimal percentage with locale decimal separator.

        Args:
            value: Percentage value (e.g. Decimal('28.5')).
            decimals: Number of decimal places.

        Returns:
            Formatted string, e.g. '28,5%' (es) or '28.5%' (en).
        """
        quant = Decimal("1") if decimals == 0 else Decimal(f"0.{'0' * (decimals - 1)}1")
        rounded = value.quantize(quant, rounding=ROUND_HALF_UP)
        raw = f"{rounded:.{decimals}f}"
        if self.locale == "es":
            raw = raw.replace(".", ",")
        return f"{raw}%"

    def keys(self) -> set[str]:
        """Return all available translation keys."""
        return set(self._messages.keys())