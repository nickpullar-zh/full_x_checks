"""Tests for BaseStrategy.build_comparison_summary (Summary sheet for GB / AP / Conditions)."""
import pandas as pd
from strategies.base_strategy import BaseStrategy

b = BaseStrategy.build_comparison_summary


def _val(s, section, measure):
    r = s[(s.Section == section) & (s.Measure == measure)]
    return int(r.Count.iloc[0])


def test_counts_and_order():
    df = pd.DataFrame({"Result": ["Not in FIP", "Matched", "Matched"], "Known Exception": ["", "x", None]})
    s = b(df, "Result", [("Rows", 3)], order=("Matched", "Not in FIP"))
    assert list(s.Measure[1:4]) == ["Matched", "Not in FIP", "Total"] or list(s.Measure)[:2] == ["Rows", "Matched"]
    assert _val(s, "Result (Result)", "Matched") == 2
    assert _val(s, "Result (Result)", "Not in FIP") == 1
    assert _val(s, "Result (Result)", "Total") == 3
    assert _val(s, "Known exceptions", "Rows annotated with a known exception") == 1


def test_unexpected_value_listed_and_by():
    df = pd.DataFrame({"Match": ["Match", "MisMatch", "Other"], "Event": ["W", "W", "E"]})
    s = b(df, "Match", [], order=("Match", "MisMatch"), by="Event")
    assert _val(s, "Result (Match)", "Other") == 1
    assert _val(s, "By Event", "W - MisMatch") == 1
    assert "Known exceptions" not in set(s.Section)


if __name__ == "__main__":
    test_counts_and_order(); test_unexpected_value_listed_and_by(); print("ok")
