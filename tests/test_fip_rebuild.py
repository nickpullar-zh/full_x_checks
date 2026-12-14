"""FIP Formula (Excl) is rebuilt from structured FIP fields, not edited from the typed name."""
from strategies.x_checks.fip_extraction import _build_excl_formula
from strategies.x_checks.variable_builder import build_variable_name, excl_suffix


def _var(name, accts, types=(), excl=(), version=''):
    return {'Variable': name, 'FSAccounts': list(accts), 'MovementTypes': list(types),
            'ExclAccountTypes': list(excl), 'Version': version}


def test_excl_position_fixed_when_typed_after_tom():
    # typed name has the excl text AFTER ToM; EBX order is account, excl, ToM
    v = {0: _var('BSNToM354ffexl.acc.type:2', ['BSN'], ['354', '355'], ['2'])}
    st = {}
    out = _build_excl_formula('LC_YTD(BSNToM354ffexl.acc.type:2)', v, st)
    assert out == 'LC_YTD(BSNexcl.acc.type=2ToM354ff)'
    assert st['names_rebuilt'] == 1


def test_eccentric_typed_names_give_same_result():
    names = ['SN_20470excl.acc.type:2,9', 'SN_20470 exl. acc. type:9,2', 'SN_20470ecxl.acc.type 2,9', 'SN_20470']
    outs = {_build_excl_formula('VAL_YTD(%s)' % n, {0: _var(n, ['SN_20470'], excl=['9', '2'])}) for n in names}
    assert outs == {'VAL_YTD(SN_20470excl.acc.type=2,9)'}


def test_numeric_sort_and_ff_and_version():
    assert excl_suffix(['12', '2', '4']) == 'excl.acc.type=2,4,12'
    assert build_variable_name(['A', 'B'], ['1', '2'], '800', ['2']) == 'Affexcl.acc.type=2ToM1ffv800'


def test_no_excl_unchanged():
    assert build_variable_name(['A246'], [], '') == 'A246'


def test_fallback_when_no_accounts():
    st = {}
    out = _build_excl_formula('VAL_YTD(LSLI_21025ffexl.acc.type:2)=0',
                              {0: {'Variable': 'LSLI_21025ffexl.acc.type:2', 'ExclAccountTypes': ['2']}}, st)
    assert out == 'VAL_YTD(LSLI_21025ffexcl.acc.type=2)=0'
    assert not st


def test_no_count_when_already_same():
    st = {}
    _build_excl_formula('VAL_YTD(A1ffexcl.acc.type:2)', {0: _var('A1ffexcl.acc.type:2', ['A1', 'A2'], excl=['2'])}, st)
    assert not st


if __name__ == '__main__':
    for k, f in list(globals().items()):
        if k.startswith('test_'):
            f(); print('ok', k)
