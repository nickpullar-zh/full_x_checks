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


def test_case_insensitive_compare():
    import pandas as pd
    from strategies.conditions.fip import process_fip
    from strategies.conditions.compare import compare
    from strategies.conditions.extract import CONDITION_COLS
    raw = pd.DataFrame([["1", "MK1", "t", "L179_00", "t", "X", "CON_LOBLIF", "c"],
                        ["1", "MK1", "t", "P_00", "t", "X", "CON_Par", "c"],
                        ["1", "MK1", "t", "CON_PAR", "t", "X", "Q4", "c"]])
    fip = process_fip(raw)
    wk = pd.DataFrame([{c + " (Concat)": "" for c in CONDITION_COLS}] * 2)
    wk.loc[0, CONDITION_COLS[0] + " (Concat)"] = "L179_00|CON_LoBLIF"
    wk.loc[1, CONDITION_COLS[0] + " (Concat)"] = "p_00|q4"
    df, _ = compare(wk, fip)
    assert list(df["Comparison"]) == ["Matched", "Matched"]
