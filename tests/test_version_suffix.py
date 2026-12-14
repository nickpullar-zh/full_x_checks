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


_FIP_TWO_VERSIONS = """|   | |--  Characteristic Sel Opt Attributes Node Characteristic From  To                                              ||
|   | |  16957                                                                                                         ||
|   | ||                                                                                                               ||
|   | ||-  FS Account    @20@                                   16957 Buildings Held for own use - Cost gross         ||
|   | ||-  Version        @20@                                   811   SST Consolidation                               ||
|   | |  S16957                                                                                                        ||
|   | ||                                                                                                               ||
|   | ||-  FS Account    @20@                                   S16957 MV Buildings Held for Own Use                  ||
|   | ||-  Version        @20@                                   100   Legal Upload ZIG                                ||
"""


def test_fip_formula_and_variables_carry_version():
    from strategies.x_checks.fip_extraction import _build_versioned_formula, _build_excl_formula
    formula = "ABS(LC_YTD(16957)-LC_YTD(S16957))<=CONST_LC(100,'USD','E')"
    variables = {
        0: {'Variable': '16957', 'Version': '811', 'ExclAccountTypes': [], 'FSAccounts': ['16957'], 'MovementTypes': []},
        1: {'Variable': 'S16957', 'Version': '100', 'ExclAccountTypes': [], 'FSAccounts': ['S16957'], 'MovementTypes': []},
    }
    want = "ABS(LC_YTD(16957v811)-LC_YTD(S16957v100))<=CONST_LC(100,'USD','E')"
    assert _build_versioned_formula(formula, variables) == want
    assert _build_excl_formula(formula, variables) == want


def test_fip_no_version_formula_unchanged():
    from strategies.x_checks.fip_extraction import _build_versioned_formula
    f = "VAL_YTD(16957)=0"
    v = {0: {'Variable': '16957', 'ExclAccountTypes': []}}
    assert _build_versioned_formula(f, v) == f


def test_fip_version_goes_after_excl_text_even_without_tom():
    from strategies.x_checks.fip_extraction import _build_excl_formula
    v = {0: {'Variable': 'LSLI_21025ffexl.acc.type:2', 'Version': '800', 'ExclAccountTypes': ['2']}}
    assert _build_excl_formula('VAL_YTD(LSLI_21025ffexl.acc.type:2)=0', v) == 'VAL_YTD(LSLI_21025ffexcl.acc.type=2v800)=0'


def test_fip_version_not_doubled_when_already_typed_in_name():
    from strategies.x_checks.fip_extraction import _build_versioned_formula
    v = {0: {'Variable': '12602v800', 'Version': '800', 'ExclAccountTypes': []},
         1: {'Variable': '12602v100', 'Version': '811', 'ExclAccountTypes': []}}
    assert _build_versioned_formula('VAL_YTD(12602v800)-VAL_YTD(12602v100)=0', v) == \
        'VAL_YTD(12602v800)-VAL_YTD(12602v100v811)=0'
