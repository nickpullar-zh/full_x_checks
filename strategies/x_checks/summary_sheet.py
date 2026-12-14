"""
Summary sheet for the X-Checks Comparison workbook.

One flat table (Section | Measure | Count) so it converts cleanly to an Excel table:
  1. Volumes: EBX cross checks, formulas extracted from EBX, X-Checks found in FIP, X-Checks compared.
  2. Overall result: every compared X-Check counted ONCE (counts add up to the total).
     Not Found beats MisMatch beats Matched (with exceptions) beats Match.
  3. Per match column: how many X-Checks are Match / MisMatch / MisMatch (Excepted) / Not Found.
"""
import pandas as pd

SUMMARY_SHEET = "Summary"
MATCH_COLS = ("Formula Match", "Formula Match (Excl)", "Variables Match", "Variables Match (Builder)")
_ORDER = ("Match", "MisMatch (Excepted)", "MisMatch", "Not Found")


def build_summary(n_ebx_checks: int, n_ebx_formulas: int, n_fip_found: int,
                  df_comparison: pd.DataFrame) -> pd.DataFrame:
    cols = [c for c in MATCH_COLS if c in df_comparison.columns]
    total = len(df_comparison)

    def any_col(values):
        mask = pd.Series(False, index=df_comparison.index)
        for c in cols:
            mask |= df_comparison[c].isin(values)
        return mask

    not_found = any_col({"Not Found"})
    mismatch = any_col({"MisMatch"}) & ~not_found
    excepted = any_col({"MisMatch (Excepted)"}) & ~not_found & ~mismatch
    matched = ~(not_found | mismatch | excepted)

    rows = [
        ("Volumes", "EBX cross checks (distinct X-Check No. in the publication file)", n_ebx_checks),
        ("Volumes", "EBX X-Checks with a formula extracted", n_ebx_formulas),
        ("Volumes", "X-Checks found in the FIP file", n_fip_found),
        ("Volumes", "X-Checks compared", total),
        ("Overall result (each X-Check counted once)", "Match - all four comparisons match", int(matched.sum())),
        ("Overall result (each X-Check counted once)", "Match - only known exceptions differ", int(excepted.sum())),
        ("Overall result (each X-Check counted once)", "MisMatch - at least one comparison differs (none Not Found)", int(mismatch.sum())),
        ("Overall result (each X-Check counted once)", "Not Found - at least one comparison has no FIP match", int(not_found.sum())),
        ("Overall result (each X-Check counted once)", "Total", total),
    ]
    for c in cols:
        counts = df_comparison[c].value_counts()
        extra = [v for v in counts.index if v not in _ORDER]
        for v in list(_ORDER) + extra:
            rows.append((f"By comparison: {c}", v, int(counts.get(v, 0))))
    return pd.DataFrame(rows, columns=["Section", "Measure", "Count"])
