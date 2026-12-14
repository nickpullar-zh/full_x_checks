"""One-off Q4 2026 LC override list: listed X-Checks use LC_YTD/CONST_LC regardless of Category."""
import pandas as pd

from strategies.x_checks.ebx_extraction import extract_ebx, LC_OVERRIDE_X_CHECKS

_COLS = ['X-Check No.', 'Account No.', 'SubA No.', 'Operator (X-Check Term)', 'Absolute (result)',
         'Category', 'Operator 1', 'Operator 2', 'Limit 1', 'Limit 2', '%', 'Exclude Account Type',
         'Version Spanning Validation', 'Ending Balance Prior Year']


def _ebx(xc):
    return extract_ebx(pd.DataFrame([[xc, '12602', '', '+', '', 'Other', '<=', '', '100', '', '', '', '', '']],
                                    columns=_COLS))[0]


def test_list_size():
    assert len(LC_OVERRIDE_X_CHECKS) == 40


def test_listed_x_check_uses_lc():
    f = _ebx('S834_00')['EBX Formula']
    assert 'LC_YTD(12602)' in f and 'CONST_LC(' in f


def test_unlisted_x_check_unchanged():
    f = _ebx('S999_00')['EBX Formula']
    assert 'VAL_YTD(12602)' in f and 'LC_YTD' not in f.replace('VAL_YTD', '')
