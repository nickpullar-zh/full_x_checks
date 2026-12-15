from strategies.x_checks.fip_extraction import _is_various_line, _various_value


def test_various_line_is_movement_not_account():
    line = "|--  Various              @20@     H06        Disposal during the Current Year - other        ||  |"
    assert _is_various_line(line)
    assert _various_value(line) == "H06"
    assert not _is_various_line("|-FS Account @20@ S23030DE Health Ins. |")
