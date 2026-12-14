"""Tests for BaseStrategy._apply_tables (results sheets -> Excel tables)."""
import openpyxl
from strategies.base_strategy import BaseStrategy


class _Stub:
    def __init__(self):
        self.log = []

    def log_step(self, log, f, step, count=0):
        log.append((f, step, count))


def _run(wb, summaries=None):
    s = _Stub()
    BaseStrategy._apply_tables(s, wb, summaries)
    return s


def _wb():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Comparison"
    ws.append(["A", "B", "A", None])
    ws.append([1, 2, 3, 4])
    ws.auto_filter.ref = "A1:D2"
    ws2 = wb.create_sheet("Cond \u2014 Comparison")
    ws2.append(["x"])
    ws2.append([1])
    ws3 = wb.create_sheet("Cond - Comparison")
    ws3.append(["x"])
    ws3.append([1])
    wb.create_sheet("Empty").append(["h"])
    ws5 = wb.create_sheet("Summ")
    for r in (["s1"], ["s2"], [], ["h1", "h2"], [1, 2]):
        ws5.append(r)
    return wb


def test_tables_created_and_valid():
    wb = _wb()
    s = _run(wb, {"Summ": [1]})
    assert set(wb["Comparison"].tables) and wb["Comparison"].auto_filter.ref is None
    assert [c.value for c in wb["Comparison"][1]] == ["A", "B", "A_2", "Column4"]
    assert not wb["Empty"].tables
    names = [t for ws in wb for t in ws.tables]
    assert len(names) == len(set(n.lower() for n in names)) == 4
    assert wb["Summ"].tables[list(wb["Summ"].tables)[0]].ref == "A4:B5"
    assert any("renamed" in x[1] for x in s.log)


def test_roundtrip(tmp_path=None):
    import tempfile, os
    wb = _wb()
    _run(wb, {"Summ": [1]})
    p = os.path.join(tempfile.mkdtemp(), "t.xlsx")
    wb.save(p)
    wb2 = openpyxl.load_workbook(p)
    assert len(wb2["Comparison"].tables) == 1


if __name__ == "__main__":
    test_tables_created_and_valid(); test_roundtrip(); print("ok")
