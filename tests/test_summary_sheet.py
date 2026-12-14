"""Tests for the X-Checks Summary sheet."""
import pandas as pd
from strategies.x_checks.summary_sheet import build_summary


def _df():
    c = ["Formula Match", "Formula Match (Excl)", "Variables Match", "Variables Match (Builder)"]
    rows = [
        ["Match"] * 4,
        ["Match", "MisMatch", "Match", "Match"],
        ["Match", "MisMatch (Excepted)", "Match", "Match"],
        ["Not Found", "MisMatch", "Not Found", "Not Found"],
    ]
    return pd.DataFrame(rows, columns=c)


def _get(s, section_start, measure_start):
    r = s[s.Section.str.startswith(section_start) & s.Measure.str.startswith(measure_start)]
    return int(r.Count.iloc[0])


def test_overall_counts_add_up():
    s = build_summary(10, 6, 5, _df())
    assert _get(s, "Volumes", "EBX cross") == 10
    assert _get(s, "Volumes", "X-Checks found") == 5
    assert _get(s, "Overall", "Match - all") == 1
    assert _get(s, "Overall", "Match - only") == 1
    assert _get(s, "Overall", "MisMatch") == 1
    assert _get(s, "Overall", "Not Found") == 1
    assert _get(s, "Overall", "Total") == 4


def test_per_column_counts():
    s = build_summary(4, 4, 4, _df())
    r = s[(s.Section == "By comparison: Formula Match (Excl)") & (s.Measure == "MisMatch")]
    assert int(r.Count.iloc[0]) == 2
    r = s[(s.Section == "By comparison: Formula Match") & (s.Measure == "Not Found")]
    assert int(r.Count.iloc[0]) == 1


if __name__ == "__main__":
    test_overall_counts_add_up(); test_per_column_counts(); print("ok")
