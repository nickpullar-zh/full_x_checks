"""Pre-written excl text in FIP variable names (incl. the 'exl' typo) is replaced, not appended to."""
import sys, pathlib
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent.parent))
from strategies.x_checks.fip_extraction import _canonical_var_name, _build_excl_formula


def test_exl_typo_is_stripped():
    assert _canonical_var_name('LSLI_21025ffexl.acc.type:2', ['2']) == 'LSLI_21025ffexcl.acc.type=2'


def test_excl_text_is_stripped():
    assert _canonical_var_name('LSLI_21025ffexcl.acc.type:2', ['2']) == 'LSLI_21025ffexcl.acc.type=2'


def test_tom_preserved_after_typo():
    assert _canonical_var_name('X1exl.acc.type:2ToM660', ['2']) == 'X1excl.acc.type=2ToM660'


def test_no_excl_text_unchanged_suffix():
    assert _canonical_var_name('ACC1ff', ['2']) == 'ACC1ffexcl.acc.type=2'


def test_formula_has_single_suffix():
    f = "ABS(VAL_YTD(LSLI_21025ffexl.acc.type:2)-VAL_YTD(S60603))<=CONST(5,'USD','E')"
    out = _build_excl_formula(f, {0: {'Variable': 'LSLI_21025ffexl.acc.type:2', 'ExclAccountTypes': ['2']}})
    assert out.count('excl.acc.type') == 1 and 'exl' not in out


def test_other_misspellings_are_stripped():
    for bad in ('ecxl.acc.type:2', 'exlc.acc.type:2', 'exc.acc.type:2', 'ex l. acc. type: 2',
                'EXCL.ACC.TYPE:2', 'excl.accType:2', 'acc.type:2', 'exl'):
        assert _canonical_var_name('LSLI_21025ff' + bad, ['2']) == 'LSLI_21025ffexcl.acc.type=2', bad


def test_legit_name_endings_not_swallowed():
    assert _canonical_var_name('21441non-lifeLOBsexl.acc.type:2', ['2']) == '21441non-lifeLOBsexcl.acc.type=2'
    assert _canonical_var_name('LEVEL_1ff', ['2']) == 'LEVEL_1ffexcl.acc.type=2'
    assert _canonical_var_name('LEVEL_1ff', []) == 'LEVEL_1ff'


def test_no_types_strips_text():
    assert _canonical_var_name('A1ffexl.acc.type:2', []) == 'A1ff'


if __name__ == '__main__':
    for n, fn in list(globals().items()):
        if n.startswith('test_'):
            fn(); print('PASS', n)
