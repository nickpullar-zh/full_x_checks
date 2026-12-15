"""
Grouped Mismatches

Categorises every X-Check still mismatched on the most complete build (Excl / Builder results) by the nature of the
difference between the EBX and FIP formulas, and produces two DataFrames:

- 'Grouped Mismatches'  : one row per mismatched X-Check, ordered by category
- 'Mismatch Categories' : one row per category, with why it happens and a suggested action

The categorisation is heuristic (derived by comparing the formula / variable strings),
so the reasons are inferred and should be confirmed against the source.
"""

import difflib
import re
from collections import defaultdict

import pandas as pd

GROUPED_SHEET = "Grouped Mismatches"
CATEGORIES_SHEET = "Mismatch Categories"

_EXCL = re.compile(r'exc?l\.acc\.type[:=]([\d,]*)')
_METRIC = re.compile(r"(?:(?P<op>[+\-])\s*)?(?P<m>VAL_YTD|LC_YTD|QU_YTD|P_VAL_PER)\((?P<v>[^)]*)\)")
_VERSION = re.compile(r'v\d{3}')

# Category key -> (name, why it happens, suggested action)
CATEGORY_TEXT = {
    'sign': (
        "Operator differs: EBX adds, FIP subtracts (operands reversed)",
        "The same accounts/variables appear on both sides, but EBX builds 'A + B' where the FIP check is "
        "written 'B - A'. Inside ABS() |A+B| is not equal to |B-A|, so this is a real difference in meaning, "
        "not just ordering.",
        "Check the sign / operator column of the cross-check publication against the FIP check. Either the "
        "publication sign or the FIP definition is wrong - review at source."),
    'variables': (
        "Variables differ although the formulas match",
        "The complete formulas (exclusions, versions, movement text) agree, but the variable definitions "
        "(FS accounts / movement types) differ between EBX and FIP.",
        "Check the FS account and movement type lists of the variables in the publication against FIP."),
    'prefix': (
        "GAAP prefix names in FIP (IFRSN / SLST) vs version suffix in EBX",
        "FIP variables use the older prefix naming (e.g. IFRSN..., SLST...) whereas EBX expresses the same "
        "thing as a version suffix from column M. Prefix mode was removed in v1.2.0, so these cannot match by "
        "name.",
        "Decide whether FIP is to be migrated to Version lines. Until then these are naming-convention "
        "differences, not logic differences."),
    'ver_diff': (
        "Version differs between EBX (column M) and FIP (Version line)",
        "Both sides carry a version for the same variable but not the same one, e.g. EBX takes 800 from "
        "column M while the FIP Version characteristic says 811.",
        "Confirm which version is intended and correct the publication (column M) or the FIP characteristic. "
        "A systematic gap across a family of X-Checks usually means one source is stale."),
    'lc+version': (
        "Local currency (LC_YTD) in FIP vs VAL_YTD in EBX, and version only on one side",
        "FIP uses LC_YTD / CONST_LC while EBX uses VAL_YTD / CONST, and one side carries a version suffix "
        "the other does not.",
        "Confirm the currency basis and the Version line / column M for these X-Checks."),
    'prefix_ver': (
        "Version suffix on one side only",
        "EBX adds a version from column M but the FIP check has no Version line (or vice versa).",
        "Add the Version characteristic to the FIP check, or clear column M."),
    'lc': (
        "Local currency (LC_YTD / CONST_LC) in FIP vs VAL_YTD / CONST in EBX",
        "Only the metric differs: one side uses LC_YTD and CONST_LC (local currency) while the other produces "
        "VAL_YTD / CONST.",
        "Check the currency / metric setting for these X-Checks in the publication versus the FIP "
        "characteristic (or add them to the LC override list if appropriate)."),
    'extra_and': (
        "FIP check has an extra AND condition that EBX does not produce",
        "FIP formulas contain a second condition (e.g. '... AND QU_YTD(...)<>0') while EBX only produces a "
        "single condition.",
        "Compound conditions are not generated from the publication. Check whether the publication has the "
        "second condition or whether the tool needs to support AND conditions."),
    'excl_list': (
        "Exclusion account-type list differs / is positioned differently",
        "Raw formulas match apart from exclusion text, but the Excl variants differ: FIP lists different "
        "account types than EBX, or places the exclusion text at a different position in the name.",
        "List case: the FIP Account Type rows contain different types than the publication's 'exclude account "
        "type' - find which is current. Position case: cosmetic (naming order)."),
    'var': (
        "Movement text differs (e.g. FIP 'VAR' vs EBX 'ToM')",
        "Variable names differ only in the movement text (ToM, ALC, VAR, MAT, REX, VLT, GRC). EBX takes it "
        "from the GCoA SubAssignments 'SubA Type'; FIP takes it from the typed FIP variable name.",
        "Genuine difference: check the Sub Assignment's SubA Type in the GCoA against the movement text "
        "typed in the FIP variable."),
    'xchar': (
        "FIP variable carries an extra characteristic that EBX does not capture",
        "FIP names include an extra suffix (e.g. LoBH### or category...) that is not in the publication row.",
        "Check whether the publication needs an extra characteristic column / value for these X-Checks."),
    'malformed': (
        "FIP variable name contains a typed '+' (malformed name)",
        "A FIP variable joins an account type list and a second account with '+'. The Excl formula in FIP "
        "ends up without the second account.",
        "Fix the FIP variable (typed text)."),
    'movement': (
        "Movement type differs",
        "One variable has a different movement type (the number after the movement text) in EBX and FIP.",
        "Genuine data difference - check the movement type in the publication row against FIP."),
    'terms': (
        "Term missing, extra or duplicated on one side",
        "The set of variables differs between EBX and FIP (a term is missing, extra or repeated).",
        "Genuine differences: check the FIP definitions versus the publication."),
    'py': (
        "Prior-year period function in FIP (P_VAL_PER ...PY) vs VAL_YTD in EBX",
        "FIP compares a prior-year period amount while EBX builds the current-year amount.",
        "The publication does not carry the prior-year element - needs a data / rule review or tool support."),
    'thr': (
        "Tolerance differs / ABS missing",
        "FIP uses a tolerance (e.g. CONST(0,5,...)) with no ABS(), EBX produces ABS(...)<=0.",
        "Check the limit / tolerance in the publication."),
    'order': (
        "Operand order differs only",
        "Same terms, same signs, different order. Mathematically equivalent.",
        "None - equivalent; order differences are not normalised in the raw match."),
}

_PRIORITY = ['variables', 'excl_place', 'excl_list', 'malformed', 'prefix', 'version_both', 'version',
             'lc', 'extra_and', 'var', 'sign', 'py', 'xchar', 'thr', 'movement', 'terms', 'order']

_FLAG_LABELS = {
    'lc': 'LC vs VAL', 'version': 'version suffix', 'version_both': 'version', 'order': 'operand order',
    'thr': 'tolerance', 'terms': 'terms', 'var': 'movement text',
    'prefix': 'GAAP prefix', 'extra_and': 'extra AND',
}


def _s(value) -> str:
    """Cell value as a clean string ('' for None / NaN)."""
    if value is None or (isinstance(value, float) and value != value):
        return ''
    text = str(value)
    return '' if text == 'nan' else text


# Movement text that can sit in a variable name (EBX: GCoA SubA Type; FIP: typed in the name).
_MOVE_TEXT = re.compile(r'ToM|ALC|VAR|MAT|REX|VLT|GRC')


def _strip_excl(s):
    return _EXCL.sub('', s or '')


def _excl_lists(s):
    return _EXCL.findall(s or '')


def _terms(s):
    out = []
    for m in _METRIC.finditer(s):
        out.append((m['op'] or '+', _VERSION.sub('', m['v'])))
    return out


def _tok(s):
    return re.findall(r"[A-Za-z_][A-Za-z_0-9.=:]*|\d+(?:\.\d+)?|[^\sA-Za-z_0-9]", s or '')


def _diff_text(a, b):
    ta, tb = _tok(a), _tok(b)
    parts = []
    for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(None, ta, tb, autojunk=False).get_opcodes():
        if tag == 'equal':
            continue
        left, right = ''.join(ta[i1:i2]), ''.join(tb[j1:j2])
        parts.append(f"{left or '(none)'} -> {right or '(none)'}")
    return '; '.join(parts)


def _versions(s):
    return set(_VERSION.findall(s or ''))


def _flags(r: dict) -> list:
    ee, fe = r['EBX Formula (Excl)'], r['FIP Formula (Excl)']
    ff = r['FIP Formula']
    fm, xm = r['Formula Match'], r['Formula Match (Excl)']
    se, sf = _strip_excl(ee), _strip_excl(fe)
    le, lf = _excl_lists(ee), _excl_lists(fe)
    flags = []
    lc = ('LC_YTD' in ee) != ('LC_YTD' in fe)
    ve, vf = _versions(ee), _versions(fe)
    prefix = bool(re.search(r'IFRSN|SLST', fe)) and not re.search(r'IFRSN|SLST', ee)
    extra_and = 'AND' in fe and 'AND' not in ee
    norm = lambda s: _VERSION.sub('', s.replace('LC_YTD', 'VAL_YTD').replace('CONST_LC', 'CONST'))
    te, tf = _terms(norm(se)), _terms(norm(sf))
    sig_same = sorted(te) == sorted(tf)
    order = sig_same and te != tf
    vset_same = sorted(v for _, v in te) == sorted(v for _, v in tf)
    sign = vset_same and not sig_same and not (
        sorted((('+' if s == '-' else '-'), v) for s, v in te) == sorted(tf))
    mv_norm = lambda t: sorted((s_, _MOVE_TEXT.sub('MV', v)) for s_, v in t)
    var = (not vset_same and mv_norm(te) == mv_norm(tf)
           and sorted(v for _, v in te) != sorted(v for _, v in tf))
    thr = ("CONST(0,5" in fe) and ("CONST(0,5" not in ee)

    if xm == 'Match':
        flags.append('variables')   # complete formula matches, so the difference is in the variables
    other_struct = lc or ve != vf or thr or prefix
    excl_diff = ((se == sf or (sorted(te) == sorted(tf) and not other_struct))
                 and ee != fe and xm == 'MisMatch' and bool(le or lf))
    if excl_diff and le != lf:
        flags.append('excl_list')
    elif excl_diff and le == lf:
        flags.append('excl_place')
    if prefix:
        flags.append('prefix')
    if lc:
        flags.append('lc')
    if ve != vf:
        flags.append('version_both' if (ve and vf) else 'version')
    if extra_and:
        flags.append('extra_and')
    if var:
        flags.append('var')
    if 'P_VAL_PER' in fe and 'P_VAL_PER' not in ee:
        flags.append('py')
    if sign:
        flags.append('sign')
    if order:
        flags.append('order')
    if thr:
        flags.append('thr')
    if 'category' in fe and 'category' not in ee:
        flags.append('xchar')
    if re.search(r'LoBH\d+', fe) and not re.search(r'LoBH\d+', ee):
        flags.append('xchar')
    if re.search(r'type[:=][\d,]*\+', ff):
        flags.append('malformed')
    strip_tom = lambda t: [(s, re.sub(r'(?:' + _MOVE_TEXT.pattern + r')\w*', '', v)) for s, v in t]
    if not vset_same and 'var' not in flags and sorted(strip_tom(te)) == sorted(strip_tom(tf)):
        flags.append('movement')
    elif (not vset_same and not prefix and not extra_and and 'xchar' not in flags
          and 'py' not in flags and 'malformed' not in flags):
        flags.append('terms')
    return flags


def _primary(flags: list) -> str:
    prim = next((p for p in _PRIORITY if p in flags), 'terms')
    if prim == 'version' and 'lc' in flags:
        prim = 'lc+version'
    elif prim == 'version':
        prim = 'prefix_ver'
    elif prim == 'version_both':
        prim = 'ver_diff'
    elif prim == 'excl_place':
        prim = 'excl_list'
    return prim


def _classify(row: dict) -> tuple:
    """Returns (category_key, specific_difference_text, other_differences_text)."""
    flags = _flags(row)
    prim = _primary(flags)
    ev = tuple(sorted(_VERSION.findall(row['EBX Variables'])))
    fv = tuple(sorted(_VERSION.findall(row['FIP Variable (Builder)'])))
    if prim in ('lc+version', 'ver_diff', 'lc', 'prefix_ver') and ev and fv and ev != fv:
        prim = 'ver_diff'
    others = [_FLAG_LABELS.get(f, f) for f in flags
              if f not in (prim, 'lc+version', 'excl_place')
              and not (prim == 'lc+version' and f in ('lc', 'version'))
              and not (prim == 'ver_diff' and f in ('version', 'version_both'))]
    return prim, _diff_text(row['EBX Formula (Excl)'], row['FIP Formula (Excl)']), ', '.join(dict.fromkeys(others))


_REQUIRED = ['X-Check No.', 'Formula Match', 'Formula Match (Excl)', 'Variables Match', 'Variables Match (Builder)',
             'EBX Formula', 'FIP Formula', 'EBX Formula (Excl)', 'FIP Formula (Excl)',
             'EBX Variables', 'FIP Variable (Builder)']

_DETAIL_COLS = ['#', 'Category', 'Rows in Category', 'X-Check No.', 'Formula Match', 'Variables Match',
                'Specific Difference (EBX -> FIP)', 'Other Differences Present',
                'EBX Formula', 'FIP Formula', 'Difference Explanation']
_SUMMARY_COLS = ['#', 'Category', 'Rows', 'Why It Happens', 'Suggested Action', 'X-Checks']


def build_grouped_mismatches(df_mismatched: pd.DataFrame) -> dict:
    """
    Returns {sheet_name: DataFrame} for the Grouped Mismatches and Mismatch Categories
    sheets, or {} when there are no mismatched rows (or required columns are missing).
    """
    if df_mismatched is None or df_mismatched.empty:
        return {}
    if any(c not in df_mismatched.columns for c in _REQUIRED):
        return {}

    # 'Known Exception' (the KEL reason) is optional; it feeds 'Difference Explanation'.
    cols = _REQUIRED + (['Known Exception'] if 'Known Exception' in df_mismatched.columns else [])
    rows = [{c: _s(r[c]) for c in cols} for _, r in df_mismatched.iterrows()]
    groups = defaultdict(list)
    for r in rows:
        key, diff, other = _classify(r)
        groups[key].append((r, diff, other))
    assert sum(len(v) for v in groups.values()) == len(rows)

    order = sorted(groups, key=lambda k: (-len(groups[k]), k))
    catno = {k: i for i, k in enumerate(order, 1)}

    detail = []
    for k in order:
        for r, diff, other in sorted(groups[k], key=lambda x: x[0]['X-Check No.']):
            detail.append([catno[k], CATEGORY_TEXT[k][0], len(groups[k]), r['X-Check No.'],
                           r['Formula Match (Excl)'], r['Variables Match (Builder)'],
                           diff, other,
                           r['EBX Formula (Excl)'], r['FIP Formula (Excl)'],
                           r.get('Known Exception', '')])

    summary = []
    for k in order:
        name, why, action = CATEGORY_TEXT[k]
        ids = ', '.join(r['X-Check No.'] for r, _, _ in sorted(groups[k], key=lambda x: x[0]['X-Check No.']))
        summary.append([catno[k], name, len(groups[k]), why, action, ids])
    summary.append(['', 'Total', len(rows), '', '', ''])

    return {
        CATEGORIES_SHEET: pd.DataFrame(summary, columns=_SUMMARY_COLS),
        GROUPED_SHEET: pd.DataFrame(detail, columns=_DETAIL_COLS),
    }


def format_grouped_sheets(workbook, fill, font, tab_colour=None):
    """Wrap text, set column widths, style headers and add filters on the two sheets."""
    from openpyxl.styles import Alignment
    from openpyxl.utils import get_column_letter

    widths = {
        GROUPED_SHEET: [5, 44, 9, 12, 14, 14, 55, 28, 70, 70, 40],
        CATEGORIES_SHEET: [5, 44, 7, 70, 60, 60],
    }
    wrap_cols = {
        GROUPED_SHEET: {2, 7, 8, 9, 10, 11},
        CATEGORIES_SHEET: {2, 4, 5, 6},
    }
    for name in (CATEGORIES_SHEET, GROUPED_SHEET):
        if name not in workbook.sheetnames:
            continue
        ws = workbook[name]
        for i, w in enumerate(widths[name], 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        for cell in ws[1]:
            cell.fill, cell.font = fill, font
            cell.alignment = Alignment(wrap_text=True, vertical='center')
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical='top', wrap_text=cell.column in wrap_cols[name])
        ws.freeze_panes = 'A2'
        ws.auto_filter.ref = ws.dimensions
