from strategies.x_checks.ebx_extraction import _insert_excl_suffix


def test_excl_before_version_without_movement():
    # move_pos is the length of the name before the version suffix
    name = "LSAS_11520" + "v600"
    assert _insert_excl_suffix(name, "excl.acc.type=2", len("LSAS_11520")) == "LSAS_11520excl.acc.type=2v600"
