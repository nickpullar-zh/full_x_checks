"""EBX 'Exclude Account Type' cell with several types gives every type in the suffix."""
from strategies.x_checks.ebx_extraction import _get_excl_acc_type_suffix as g


def _s(v):
    return g({'Exclude Account Type': v})


def test_multiple_types_all_included_sorted():   # AS202_00
    assert _s('1 - 3rd, 12 - 3rd + linked, 4 - Linked, 6 - Unit linked ') == 'excl.acc.type=1,4,6,12'
    assert _s('6 - Unit linked, 4 - Linked, 1 - 3rd') == 'excl.acc.type=1,4,6'


def test_single_plain_and_blank():
    assert _s('2 - Affiliated') == 'excl.acc.type=2'
    assert _s('1,4') == 'excl.acc.type=1,4'
    assert _s('2') == 'excl.acc.type=2'
    assert _s('') == '' and _s('nan') == ''


def test_long_list():
    v = ('1 - 3rd, 11 - 3rd + affiliated, 12 - 3rd + linked, 13 - 3rd + unit linked, 14 - 3rd + affiliated + linked, '
         '15 - 3rd + affiliated + linked + unit linked, 16 - 3rd + linked + unit linked, 17 - Affiliated + linked, '
         '4 - Linked, 6 - Unit linked, 9 - IC Difference')
    assert _s(v) == 'excl.acc.type=1,4,6,9,11,12,13,14,15,16,17'


if __name__ == "__main__":
    for k, f in list(globals().items()):
        if k.startswith("test_"): f()
    print("ok")
