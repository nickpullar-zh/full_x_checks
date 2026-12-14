"""SubAssignments lookup: movement text in variable names comes from the GCoA 'SubA Type'."""
import tempfile
from pathlib import Path

import pandas as pd

from strategies.x_checks.subassignments import (
    SubAssignmentTypes, load_subassignment_types, movement_prefix)
from strategies.x_checks.variable_builder import build_variable_name


def _types():
    return SubAssignmentTypes({'10': 'TOM', '20': 'ALC', '30': 'VAR', '40': 'MAT', '50': 'REX'})


def test_prefix_per_type():
    t = _types()
    assert [t.prefix(k) for k in '10 20 30 40 50'.split()] == ['ToM', 'ALC', 'VAR', 'MAT', 'REX']


def test_missing_key_falls_back_and_is_recorded():
    t = _types()
    assert t.prefix('99') == 'ToM'
    assert t.missing == {'99'} and '10' not in t.missing


def test_no_lookup_gives_tom():
    assert movement_prefix(None, '20') == 'ToM'


def test_numeric_key_with_point_zero():
    t = _types()
    assert t.prefix('20.0') == 'ALC'


def test_variable_name_uses_subtype():
    t = _types()
    assert build_variable_name(['ACC1'], ['20'], subtypes=t) == 'ACC1ALC20'
    assert build_variable_name(['ACC1'], ['10'], subtypes=t) == 'ACC1ToM10'
    assert build_variable_name(['ACC1'], ['20'], excl_types=['2'], subtypes=t) == 'ACC1excl.acc.type=2ALC20'
    assert build_variable_name(['ACC1'], ['20']) == 'ACC1ToM20'


def test_load_and_missing_sheet():
    with tempfile.TemporaryDirectory() as d:
        p = Path(d) / 'g.xlsx'
        with pd.ExcelWriter(p) as w:
            pd.DataFrame({'Key': ['1', '1', '2'], 'SubA Type': ['TOM', 'TOM', 'VAR']}).to_excel(
                w, sheet_name='SubAssignments', index=False)
        t = load_subassignment_types(p)
        assert t.prefix('1') == 'ToM' and t.prefix('2') == 'VAR'
        q = Path(d) / 'h.xlsx'
        pd.DataFrame({'a': [1]}).to_excel(q, sheet_name='Other', index=False)
        try:
            load_subassignment_types(q)
        except Exception as e:
            assert 'SubAssignments' in str(e)
        else:
            raise AssertionError('expected error')


def test_fip_movement_text_comes_from_fip_name_not_gcoa():
    from strategies.x_checks.fip_extraction import typed_movement_text, _structured_name
    v = {'Variable': 'S16957ff excl.acc.type=2 varH35', 'FSAccounts': ['S16957'],
         'MovementTypes': ['H35'], 'ExclAccountTypes': ['2'], 'Version': ''}
    assert typed_movement_text(v) == 'VAR'
    assert _structured_name(v) == 'S16957excl.acc.type=2VARH35'
    assert typed_movement_text({'Variable': 'ACC1TOM10', 'FSAccounts': ['ACC1']}) == 'ToM'
    assert typed_movement_text({'Variable': 'ACC1', 'FSAccounts': ['ACC1']}) == 'ToM'
    # letters inside the account must not be taken as movement text
    assert typed_movement_text({'Variable': 'MAT123ALC9', 'FSAccounts': ['MAT123']}) == 'ALC'
