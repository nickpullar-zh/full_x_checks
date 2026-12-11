"""Version (column M / FIP 'Version' line) is appended as 'v<number>' to the END of variable names."""
import pandas as pd

from strategies.x_checks.ebx_extraction import extract_ebx
from strategies.x_checks.fip_extraction import _clean_text, _get_x_check_information
from strategies.x_checks.variable_builder import build_variables_string

_COLS = ['X-Check No.', 'Account No.', 'SubA No.', 'Operator (X-Check Term)', 'Absolute (result)',
         'Category', 'Operator 1', 'Operator 2', 'Limit 1', 'Limit 2', '%', 'Exclude Account Type',
         'Version Spanning Validation', 'Ending Balance Prior Year']

_FIP_BLOCK = """|   | |--  Characteristic Sel Opt Attributes Node Characteristic From  To                                              ||
|   | |  12602 v800                                                                                                    ||
|   | ||                                                                                                               ||
|   | ||-  FS Account    @20@                                   12602 Hold. in aff comp- Common (voting) stock        ||
|   | ||-  Version        @20@                                   800   SST Upload                                      ||
|   | ||-  Posting Level  @20@                                   00    Reported Data: Entry                            ||
"""


def _ebx(rows):
    return extract_ebx(pd.DataFrame(rows, columns=_COLS))[0]


def test_ebx_same_account_two_versions():
    r = _ebx([['A800_00', '12602', '', '+', '', '', '=', '', '0', '', '', '', 800, ''],
              ['A800_00', '12602', '', '-', '', '', '=', '', '0', '', '', '', 100, '']])
    assert r['EBX Formula'] == 'VAL_YTD(12602v800)-VAL_YTD(12602v100)=0'
    assert 'Name:12602v800;FS Account:12602;' in r['EBX Variables']
    assert 'Name:12602v100;FS Account:12602;' in r['EBX Variables']


def test_ebx_no_version_unchanged():
    r = _ebx([['X1', '12602', '', '+', '', '', '=', '', '0', '', '', '', '', '']])
    assert r['EBX Formula'] == 'VAL_YTD(12602)=0'


def test_ebx_version_goes_after_movement_type():
    r = _ebx([['X1', '12602', '660', '+', '', '', '=', '', '0', '', '', '', 100, '']])
    assert r['EBX Formula'] == 'VAL_YTD(12602ToM660v100)=0'


def test_fip_version_line_captured_and_builder_suffix():
    d = _get_x_check_information(_clean_text(_FIP_BLOCK))
    var = d['Variables'][0]
    assert var['Version'] == '800'
    out = build_variables_string([{'fs_accounts': var['FSAccounts'], 'movement_types': var['MovementTypes'],
                                   'version': var['Version']}])
    assert out == 'Name:12602v800;FS Account:12602;Movement Types:<blank>'
