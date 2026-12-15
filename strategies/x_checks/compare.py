"""
X-Checks Comparison

Compares EBX and FIP extraction results by X-Check No..
Returns a list of row dicts ready to be turned into a DataFrame and written
to Excel via BaseStrategy.write_excel_output().

Columns produced:
    X-Check No., Formula Match,
    EBX Formula, FIP Formula,
    Variables Match, EBX Variables, FIP Variables,
    Variables Match (Builder), FIP Variable (Builder)

Variables Match (Builder) compares EBX Variables against FIP Variable (Builder),
providing a fallback check when the primary variables comparison does not match.
"""

import re


def compare(ebx_results: list[dict], fip_results: list[dict]) -> list[dict]:
    """
    Compares EBX and FIP extraction results.

    For each X-Check:
    - Compares formulas (with variable-reorder fallback)
    - Compares variables: primary (EBX vs FIP) and builder fallback (EBX vs FIP Builder)

    X-Checks present in only one file are included with 'Not Found' for the
    missing side.
    """
    rows = []
    # Keep first occurrence per X-Check — matches old Compare_Files.py behaviour (EBXFile.index[...][0])
    ebx_by_xcheck = {}
    for r in ebx_results:
        if r['X-Check No.'] not in ebx_by_xcheck:
            ebx_by_xcheck[r['X-Check No.']] = r
    matched_xchecks = set()

    for fip in fip_results:
        xcheck      = fip['X-Check No.']
        fip_formula = fip['FIP Formula'].replace('TOM', 'ToM')
        fip_vars    = fip['FIP Variables']
        fip_builder = fip.get('FIP Variable (Builder)', '')

        if xcheck not in ebx_by_xcheck:
            rows.append(_not_found_row(
                xcheck,
                ebx_formula='Not Found', fip_formula=fip_formula,
                ebx_vars='Not Found',    fip_vars=fip_vars,
                fip_builder=fip_builder,
                missing_side='EBX',
            ))
            continue

        matched_xchecks.add(xcheck)
        ebx = ebx_by_xcheck[xcheck]

        ebx_formula = ebx['EBX Formula']
        ebx_vars    = ebx['EBX Variables']

        formula_match, normalised_fip_formula = _compare_formulas(fip_formula, ebx_formula)

        fip_formula_excl = fip.get('FIP Formula (Excl)', fip_formula).replace('TOM', 'ToM')
        ebx_formula_excl = ebx.get('EBX Formula (Excl)', ebx_formula)
        # Fallback: literal FIP first, constructed FIP (Excl) second — both vs EBX (Excl)
        excl_match_literal, _      = _compare_formulas(normalised_fip_formula, ebx_formula_excl)
        excl_match_constructed, _  = _compare_formulas(fip_formula_excl,       ebx_formula_excl)
        excl_match = excl_match_literal or excl_match_constructed

        # Variables (Builder) fallback: literal FIP Variables first, then constructed Builder
        vars_match_builder = (
            _compare_variables(fip_vars,    ebx_vars)
            or _compare_variables(fip_builder, ebx_vars)
        )

        rows.append({
            'X-Check No.':            xcheck,
            'Formula Match':             'Match' if formula_match else 'MisMatch',
            'EBX Formula':               ebx_formula,
            'FIP Formula':               normalised_fip_formula,
            'Formula Match (Excl)':      'Match' if excl_match else 'MisMatch',
            'EBX Formula (Excl)':        ebx_formula_excl,
            'FIP Formula (Excl)':        fip_formula_excl,
            'Variables Match':           'Match' if _compare_variables(fip_vars, ebx_vars) else 'MisMatch',
            'EBX Variables':             ebx_vars,
            'FIP Variables':             fip_vars,
            'Variables Match (Builder)': 'Match' if vars_match_builder else 'MisMatch',
            'FIP Variable (Builder)':    fip_builder,
        })

    for ebx in ebx_results:
        xcheck = ebx['X-Check No.']
        if xcheck not in matched_xchecks:
            rows.append(_not_found_row(
                xcheck,
                ebx_formula=ebx['EBX Formula'], fip_formula='Not Found',
                ebx_vars=ebx['EBX Variables'],  fip_vars='Not Found',
                fip_builder='Not Found',
                missing_side='FIP',
            ))

    return rows


def _not_found_row(
    xcheck: str,
    ebx_formula: str, fip_formula: str,
    ebx_vars: str,    fip_vars: str,
    fip_builder: str,
    missing_side: str,
) -> dict:
    return {
        'X-Check No.':            xcheck,
        'Formula Match':             'Not Found',
        'EBX Formula':               ebx_formula,
        'FIP Formula':               fip_formula,
        'Formula Match (Excl)':      'Not Found',
        'EBX Formula (Excl)':        ebx_formula,
        'FIP Formula (Excl)':        fip_formula,
        'Variables Match':           'Not Found',
        'EBX Variables':             ebx_vars,
        'FIP Variables':             fip_vars,
        'Variables Match (Builder)': 'Not Found',
        'FIP Variable (Builder)':    fip_builder,
    }


def _compare_formulas(fip_formula: str, ebx_formula: str) -> tuple[bool, str]:
    """
    Returns (match, normalised_fip_formula).

    Attempts to reorder FIP variables to align with EBX variable order before
    comparing. The normalised formula (post-reorder attempt) is returned so the
    caller can store it in the output, matching the behaviour of the original
    Compare_Files.py which wrote the modified formula to the output file.
    """
    if fip_formula.lower() == ebx_formula.lower():
        return True, fip_formula

    fip_vars = re.findall(r'VAL_YTD\((.*?)\)', fip_formula)
    ebx_vars = re.findall(r'VAL_YTD\((.*?)\)', ebx_formula)

    # Addition-only formula: reorder FIP variables to match EBX order
    if ')-V' not in fip_formula and sorted(fip_vars) == sorted(ebx_vars) and '+' in fip_formula:
        bracket_vars = re.findall(r'\(VAL_YTD\((.*?)\)\)', fip_formula)
        if not bracket_vars:
            bracket_vars = re.findall(r'VAL_YTD\((.*?)\)', fip_formula)
        if bracket_vars:
            new_fip = '+'.join(f'VAL_YTD({v})' for v in ebx_vars)
            fip_formula = fip_formula.replace('VAL_YTD(' + str(bracket_vars[0]) + ')', new_fip, 1)

    # Single-minus formula: reorder FIP variables to match EBX order
    elif fip_formula.count(')-V') == 1 and sorted(fip_vars) == sorted(ebx_vars):
        bracket_vars = re.findall(
            r'(VAL_YTD\((.*?)\))',
            fip_formula.replace('P_VAL_PER', 'VAL_YTD').replace(",'0','1'", '')
        )
        if bracket_vars and len(ebx_vars) >= 2:
            new_fip = f'VAL_YTD({ebx_vars[0]})-VAL_YTD({ebx_vars[1]})'
            fip_formula = fip_formula.replace('VAL_YTD(' + str(bracket_vars[0]) + ')', new_fip, 1)

    if fip_formula.lower() != ebx_formula.lower():
        reordered = _same_terms_other_order(fip_formula, ebx_formula)
        if reordered:
            return True, reordered

    return fip_formula.lower() == ebx_formula.lower(), fip_formula


_TERM_RE = re.compile(r"([+-]?)((?:VAL_YTD|QU_YTD|LC_YTD)\([^)]*\)|P_VAL_PER\([^)]*\))")


def _same_terms_other_order(fip_formula: str, ebx_formula: str) -> str:
    """
    Returns the EBX formula when both formulas have the same signed terms and the same
    surrounding text (ABS, comparator, limit) and differ only in the order of the terms.
    Each term keeps its own sign, so the value is identical. Returns '' otherwise.
    """
    def split(f):
        terms = [(s or '+', v.lower()) for s, v in _TERM_RE.findall(f)]
        return terms, _TERM_RE.sub('#', f).lower()
    ft, fs = split(fip_formula)
    et, es = split(ebx_formula)
    if len(ft) > 1 and fs.replace('+', '').replace('-', '') == es.replace('+', '').replace('-', '') \
            and sorted(ft) == sorted(et):
        return ebx_formula
    return ''


def _compare_variables(fip_vars: str, ebx_vars: str) -> bool:
    """Returns True if the variable sets match (order-insensitive, case-insensitive)."""
    fip_parts = [v for v in fip_vars.lower().split('|') if v]
    ebx_parts = [v for v in ebx_vars.lower().split('|') if v]
    return sorted(fip_parts) == sorted(ebx_parts)


# --- Presentation: one "most complete" set of columns shown to the user -------------------
# The original columns (plain, (Excl), (Builder)) are kept - hidden in the workbook - because
# the Known Exception List fingerprints them. These visible columns are copies of the most
# complete build of each result.
RESULT_FORMULA = "Result - Formula"
RESULT_VARIABLES = "Result - Variables"
RESULT_COLS = (RESULT_FORMULA, RESULT_VARIABLES)
VISIBLE_COLS = (RESULT_FORMULA, "Formula (EBX)", "Formula (FIP)",
                RESULT_VARIABLES, "Variables (EBX)", "Variables (FIP)")
_COMPLETE_SOURCE = {
    RESULT_FORMULA: "Formula Match (Excl)",
    "Formula (EBX)": "EBX Formula (Excl)",
    "Formula (FIP)": "FIP Formula (Excl)",
    RESULT_VARIABLES: "Variables Match (Builder)",
    "Variables (EBX)": "EBX Variables",
    "Variables (FIP)": "FIP Variable (Builder)",
}


def add_complete_columns(df):
    """
    Returns df with the six visible 'most complete' columns placed right after 'X-Check No.'
    (then 'Known Exception' if present), followed by the original columns unchanged.
    """
    df = df.copy()
    for new, src in _COMPLETE_SOURCE.items():
        df[new] = df[src]
    front = ["X-Check No."] + list(VISIBLE_COLS)
    if "Known Exception" in df.columns:
        front.append("Known Exception")
    return df[front + [c for c in df.columns if c not in front]]


def hide_original_columns(ws):
    """Hides every column of a sheet that is not one of the visible presentation columns."""
    from openpyxl.utils import get_column_letter
    keep = {"X-Check No.", "Known Exception", *VISIBLE_COLS}
    for cell in ws[1]:
        if cell.value is not None and cell.value not in keep:
            ws.column_dimensions[get_column_letter(cell.column)].hidden = True
