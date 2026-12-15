from strategies.x_checks.fip_extraction import _classify_line, _clean_text, _get_x_check_information


def test_classify_known_lines():
    c = _classify_line
    assert c("|-FS Account @20@ 16001 RE Receivable -credit impair allow-3rd |") == ('account', '16001')
    assert c("|-FS Account @6Z@ FS Account IAN_00031 FVOCI Debt securities |") == ('account', 'IAN_00031')
    assert c("|-FS Account @2A@ Account Type 2 affiliated |") == ('excl', '2')
    assert c("|-Movement Type @20@ 014 Transf.to ass acct |") == ('movement', '014')
    assert c("|-Maturity @20@ 705 Positive Fair value |") == ('movement', '705')
    assert c("|-Ass. / liab.category @20@ 330 Equity Securities |") == ('movement', '330')
    assert c("|-Various @20@ H34 Comm&Ren.Distr.Prtn |") == ('movement', 'H34')


def test_classify_never_reads_other_lines_as_account():
    c = _classify_line
    for line in ("|-Posting period @26@ 0 15 |", "|-Reporting Unit @20@ 10040 ZIG AG |",
                 "|-Group Currency @20@ CHF Swiss Franc |", "|-Doc Type @2A@ 50 PL01 Hyper |",
                 "|-GAAP @20@ SST Swiss Solvency Test |", "|-Segment @28@ * |",
                 "|-Version @20@ 811 SST Consolidation |", "|-Line of Business @20@ H380 038000 Acc |"):
        assert c(line)[0] == 'ignored', line
    assert c("|-Brand New Thing @20@ XYZ some text |")[0] == 'unknown'
    assert c("|-FS Account @9X@ weird |")[0] == 'unknown'
    assert c("29201ff PY")[0] == 'none'


def test_block_with_posting_period_and_unknown():
    raw = """L019_00 L019_00 L019_00: Check
|-Details
Formula |
|-|
|Formula String |
|P_VAL_PER( 29201ff PY , ' 0' , ' 1' ) -VAL_YTD( 29201 ) = |
0 |
-|
Selections |
|-|
Medium Txt |
|-Characteristic Sel Opt Attributes Node Characteristic From To |
|-|
29201ff PY |
|
|-FS Account @20@ 29201 R/E |
|-FS Account @20@ 29212 Curr Y |
|-Segment @28@ * |
|-Posting period @26@ 0 15 |
|-Mystery @20@ ZZ thing |
|
29201 |
|
|-FS Account @20@ 29201 R/E |
|-Segment @28@ * |
-|
"""
    unknown = []
    r = _get_x_check_information(_clean_text(raw), unknown)
    v = r['Variables']
    assert v[0]['FSAccounts'] == ['29201', '29212']
    assert v[1]['FSAccounts'] == ['29201']
    assert len(unknown) == 1 and 'Mystery' in unknown[0]
