from strategies.x_checks.fip_extraction import _should_skip_line


def test_group_currency_line_skipped():
    assert _should_skip_line("|-Group Currency @20@ CHF Swiss Franc |")
    assert not _should_skip_line("|-FS Account @6Z@ FS Account LSAS_11520 Res. for loss |")
