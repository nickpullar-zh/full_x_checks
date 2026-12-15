"""Visible 'most complete' columns, hidden originals, hidden MisMatched Data sheet."""
import pandas as pd
from openpyxl import Workbook
from strategies.x_checks.compare import add_complete_columns, hide_original_columns, VISIBLE_COLS

_ORIG = ["X-Check No.", "Formula Match", "EBX Formula", "FIP Formula", "Formula Match (Excl)",
         "EBX Formula (Excl)", "FIP Formula (Excl)", "Variables Match", "EBX Variables",
         "FIP Variables", "Variables Match (Builder)", "FIP Variable (Builder)"]


def _df():
    # AS642_00 shape: plain columns mismatch, complete (Excl / Builder) columns match
    row = ["AS642", "MisMatch", "VAL_YTD(L)", "VAL_YTD(Lexl.acc.type:2)", "Match",
           "VAL_YTD(Lexcl.acc.type=2)", "VAL_YTD(Lexcl.acc.type=2)", "MisMatch", "L", "Lexl", "Match", "L"]
    return pd.DataFrame([row], columns=_ORIG)


def test_visible_columns_use_complete_values():
    d = add_complete_columns(_df())
    assert list(d.columns[:7]) == ["X-Check No."] + list(VISIBLE_COLS)
    assert d.loc[0, "Result - Formula"] == "Match" and d.loc[0, "Result - Variables"] == "Match"
    assert d.loc[0, "Formula (FIP)"] == "VAL_YTD(Lexcl.acc.type=2)"
    assert all(c in d.columns for c in _ORIG)          # originals kept for the Known Exception List
    assert d.loc[0, "Formula Match"] == "MisMatch"     # and unchanged


def test_originals_hidden():
    d = add_complete_columns(_df())
    wb = Workbook(); ws = wb.active
    ws.append(list(d.columns)); ws.append(list(d.iloc[0]))
    hide_original_columns(ws)
    hidden = {c.value for c in ws[1] if ws.column_dimensions[c.column_letter].hidden}
    assert hidden == set(_ORIG) - {"X-Check No."}


if __name__ == "__main__":
    test_visible_columns_use_complete_values(); test_originals_hidden(); print("ok")
