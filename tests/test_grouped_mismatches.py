"""Grouped Mismatches: categorisation of MisMatched Data rows and sheet formatting."""
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

from strategies.x_checks.grouped_mismatches import (
    build_grouped_mismatches, format_grouped_sheets, GROUPED_SHEET, CATEGORIES_SHEET,
)


def _row(xc, ebx, fip, ebx_x=None, fip_x=None, fm='MisMatch', xm='MisMatch', ebx_v='', fip_b=''):
    return {'X-Check No.': xc, 'Formula Match': fm, 'Formula Match (Excl)': xm, 'Variables Match': 'Match',
            'EBX Formula': ebx, 'FIP Formula': fip, 'EBX Formula (Excl)': ebx_x or ebx,
            'FIP Formula (Excl)': fip_x or fip, 'EBX Variables': ebx_v, 'FIP Variable (Builder)': fip_b}


def _cats(rows):
    g = build_grouped_mismatches(pd.DataFrame(rows))
    d = g[GROUPED_SHEET]
    return dict(zip(d['X-Check No.'], d['Category'])), g


def test_sign_reversed():
    c, _ = _cats([_row('A1', 'ABS(VAL_YTD(1)+VAL_YTD(2))<=0', 'ABS(VAL_YTD(2)-VAL_YTD(1))<=0')])
    assert c['A1'].startswith('Operator differs')


def test_lc_only():
    c, _ = _cats([_row('A2', 'ABS(VAL_YTD(1))<=CONST(100)', 'ABS(LC_YTD(1))<=CONST_LC(100)')])
    assert c['A2'].startswith('Local currency')


def test_version_differs():
    c, _ = _cats([_row('A3', 'ABS(VAL_YTD(1v800))<=0', 'ABS(VAL_YTD(1v811))<=0')])
    assert c['A3'].startswith('Version differs')


def test_excl_text_only():
    c, _ = _cats([_row('A4', 'VAL_YTD(1)=0', 'VAL_YTD(1exl.acc.type:2)=0', fm='MisMatch', xm='Match')])
    assert c['A4'].startswith('Pre-written exclusion')


def test_summary_totals_and_order():
    rows = [_row('A1', 'ABS(VAL_YTD(1)+VAL_YTD(2))<=0', 'ABS(VAL_YTD(2)-VAL_YTD(1))<=0'),
            _row('A2', 'ABS(VAL_YTD(1)+VAL_YTD(2))<=0', 'ABS(VAL_YTD(2)-VAL_YTD(1))<=0'),
            _row('A3', 'ABS(VAL_YTD(1))<=CONST(100)', 'ABS(LC_YTD(1))<=CONST_LC(100)')]
    _, g = _cats(rows)
    s = g[CATEGORIES_SHEET]
    assert list(s['Rows'][:-1]) == [2, 1] and s['Rows'].iloc[-1] == 3
    assert len(g[GROUPED_SHEET]) == 3


def test_empty_returns_nothing():
    assert build_grouped_mismatches(pd.DataFrame()) == {}


def test_format_sheets():
    _, g = _cats([_row('A1', 'ABS(VAL_YTD(1)+VAL_YTD(2))<=0', 'ABS(VAL_YTD(2)-VAL_YTD(1))<=0')])
    wb = Workbook()
    for name, df in g.items():
        ws = wb.create_sheet(name)
        ws.append(list(df.columns))
        for r in df.itertuples(index=False):
            ws.append(list(r))
    format_grouped_sheets(wb, PatternFill('solid', fgColor='2167AE'), Font(bold=True))
    assert wb[GROUPED_SHEET].freeze_panes == 'A2' and wb[GROUPED_SHEET].column_dimensions['B'].width == 44


def test_movement_text_differs():
    for i, (e, f) in enumerate([('ToM', 'VAR'), ('ALC', 'ToM'), ('MAT', 'REX')]):
        c, _ = _cats([_row(f'M{i}', f'ABS(VAL_YTD(ACC1{e}10))<=0', f'ABS(VAL_YTD(ACC1{f}10))<=0')])
        assert c[f'M{i}'].startswith('Movement text differs'), (e, f, c)


def test_movement_number_differs_is_not_text_category():
    c, _ = _cats([_row('N1', 'ABS(VAL_YTD(ACC1ToM10))<=0', 'ABS(VAL_YTD(ACC1ToM20))<=0')])
    assert c['N1'].startswith('Movement type differs')
