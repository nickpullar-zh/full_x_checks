"""FIP sanity check: selected accounts / movements must be consistent with the Formula String."""
from strategies.x_checks.fip_extraction import _clean_text, _get_x_check_information, _verify_against_formula


def _block(formula, name, lines):
    return _clean_text(
        "|-|\n|Formula String |\n|" + formula + " |\n0 |\n-|\nSelections |\n|-|\nMedium Txt |\n"
        "|-Characteristic Sel Opt Attributes Node Characteristic From To |\n|-|\n"
        + name + " |\n|\n" + "".join(l + "\n" for l in lines) + "-|\n")


def test_good_selection_untouched():
    sanity = []
    r = _get_x_check_information(_block("VAL_YTD(29201ff)<=0", "29201ff", [
        "|-FS Account @20@ 29201 R/E", "|-FS Account @20@ 29212 Curr"]), None, sanity)
    assert r['Variables'][0]['FSAccounts'] == ['29201', '29212'] and sanity == []


def test_wrong_account_is_reported_not_changed():
    # A wrong pick (CHF) not in the formula is reported with the candidate; never replaced.
    var = {'Variable': '29201ff', 'FSAccounts': ['CHF'], 'MovementTypes': [],
           'Lines': ['|-FS Account @20@ 29201 R/E', '|-Group Currency @20@ CHF Swiss']}
    sanity = []
    _verify_against_formula(var, 'VAL_YTD(29201ff)<=0', sanity)
    assert var['FSAccounts'] == ['CHF'] and sanity[0][0] == 'unverified' and '29201' in sanity[0][1]


def test_unrepairable_is_reported_not_hidden():
    var = {'Variable': 'XX', 'FSAccounts': ['ABC'], 'MovementTypes': [], 'Lines': ['|-FS Account @20@ ABC t']}
    sanity = []
    _verify_against_formula(var, 'VAL_YTD(29201ff)<=0', sanity)
    assert var['FSAccounts'] == ['ABC'] and sanity[0][0] == 'unverified'


def test_typed_movement_missing_is_reported_not_added():
    var = {'Variable': '16001ffToM014', 'FSAccounts': ['16001'], 'MovementTypes': ['020'],
           'Lines': ['|-FS Account @20@ 16001 x', '|-Movement Type @20@ 014 y']}
    sanity = []
    _verify_against_formula(var, 'VAL_YTD(16001ffToM014)', sanity)
    assert var['MovementTypes'] == ['020'] and sanity[0][0] == 'unverified' and 'present in its lines' in sanity[0][1]


def test_ff_group_only_needs_first_account_in_formula():
    var = {'Variable': '28831ff', 'FSAccounts': ['28831', '29031'], 'MovementTypes': [],
           'Lines': []}
    sanity = []
    _verify_against_formula(var, 'LC_YTD(28831ff)', sanity)
    assert sanity == []
