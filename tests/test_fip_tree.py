from strategies.conditions.fip import resolve, walk

TREE = {("M1", "A"): ["B"], ("M1", "B"): ["Q"], ("M2", "B"): ["Z"],
        ("M1", "X"): ["Y"], ("M1", "Y"): ["X"]}

def test_two_levels():
    assert resolve(TREE, "A", "Q") == [("M1", ["A", "B", "Q"])]

def test_other_mk_not_followed():
    assert resolve(TREE, "A", "Z") == []

def test_cycle_terminates():
    assert resolve(TREE, "X", "Q") == []

def test_top_nodes():
    assert walk(TREE, "A")[1] == ["Q"]
