"""EBX formula terms follow the Excel order; each operator stays with its own variable."""
import pandas as pd
from strategies.x_checks.ebx_extraction import extract_ebx
from strategies.x_checks.compare import _same_terms_other_order, _compare_formulas

_COLS = ['X-Check No.', 'Account No.', 'SubA No.', 'Operator (X-Check Term)', 'Operator 1', 'Limit 1',
         'Operator 2', 'Limit 2', 'Absolute (result)']


def _df(rows, absolute=''):
    return pd.DataFrame([[x, a, s, o, '>=', -100, '<=', 100, absolute] for x, a, s, o in rows], columns=_COLS)


def _f(rows):
    return extract_ebx(_df(rows, 'X'))[0]['EBX Formula']


def test_sub_plus_then_blank_minus():       # LE140_17
    assert _f([('T', '20601', '78A', '+'), ('T', '42731', '', '-')]) == \
        "ABS(VAL_YTD(20601ToM78A)-VAL_YTD(42731))<=CONST(100,'USD','E')"


def test_leading_minus_gets_plus_first():
    assert _f([('T', '20002', '', '-'), ('T', '20001', '', '+')]).startswith("ABS(VAL_YTD(20001)-VAL_YTD(20002))")


def test_excel_order_kept():
    assert _f([('T', '20002', '78A', '+'), ('T', '20001', '', '+'), ('T', '20003', '', '-')]).startswith(
        "ABS(VAL_YTD(20002ToM78A)+VAL_YTD(20001)-VAL_YTD(20003))")


def test_variables_follow_formula_order():
    v = extract_ebx(_df([('T', '20601', '78A', '+'), ('T', '42731', '', '-')], 'X'))[0]['EBX Variables']
    assert v.index('20601') < v.index('42731')


def test_compare_term_order_only():
    a = "ABS(VAL_YTD(S)-VAL_YTD(F)-VAL_YTD(G))<=0"
    b = "ABS(VAL_YTD(S)-VAL_YTD(G)-VAL_YTD(F))<=0"
    assert _same_terms_other_order(b, a) == a and _compare_formulas(b, a)[0]
    assert not _compare_formulas("VAL_YTD(20001)-VAL_YTD(20002)<=0", "VAL_YTD(20002)-VAL_YTD(20001)<=0")[0]


if __name__ == "__main__":
    for k, f in list(globals().items()):
        if k.startswith("test_"): f()
    print("ok")
