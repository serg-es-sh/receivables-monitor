"""Tests for demo data generator reproducibility and working calendar."""

from __future__ import annotations

from datetime import date
from pathlib import Path

from generate_demo import generate_demo_data, is_working_day, shift_to_working_day


def test_working_calendar_skips_weekends_and_holidays() -> None:
    """Working calendar skips Saturday, Sunday, fixed and floating holidays."""
    fixed = {"01-01", "12-25"}
    floating = {date(2026, 4, 3)}
    assert not is_working_day(date(2026, 4, 3), fixed, floating)  # Good Friday
    assert not is_working_day(date(2026, 4, 4), fixed, floating)  # Saturday
    assert shift_to_working_day(date(2026, 4, 3), fixed, floating, direction=1) == date(2026, 4, 6)


def test_generator_is_deterministic(tmp_path: Path) -> None:
    """Two runs with the same seed produce byte-identical JSON and identical totals."""
    run1_dir = tmp_path / "run1"
    run2_dir = tmp_path / "run2"
    s1 = generate_demo_data(output_dir=run1_dir)
    s2 = generate_demo_data(output_dir=run2_dir)

    assert s1["invoices_count"] == s2["invoices_count"]
    assert s1["credit_notes_count"] == s2["credit_notes_count"]
    assert s1["total_pending_eur"] == s2["total_pending_eur"]
    assert s1["total_credits_eur"] == s2["total_credits_eur"]
    assert (run1_dir / "mock_holded_data.json").read_bytes() == (
        run2_dir / "mock_holded_data.json"
    ).read_bytes()