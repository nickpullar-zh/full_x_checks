"""
Compare X-Check|Condition pairs from the publication working sheet
against the FIP Concatenated key set.

Output format matches the reference workbook (Q2 2026 Final Cross Checks Summary):
  EBX Data    — XCheck|ConditionValue key from the publication
  FIP Data    — matching FIP key (same value when found, blank when not found)
  Comparison  — True / False

One row per pair (not one row per X-Check).
"""

import pandas as pd
from strategies.conditions.extract import CONDITION_COLS
from strategies.conditions.fip import CONCAT_COL

DESC_COL = "Mechanical Difference Description"


def compare(working_df: pd.DataFrame, fip_df: pd.DataFrame,
            include_fip_only: bool = False) -> tuple[pd.DataFrame, dict]:
    """
    Args:
        working_df  — output of extract_conditions(); contains X-Check No. and
                      5 concat columns named "<condition_col> (Concat)"
        fip_df      — output of process_fip(); contains a "Concatenated" column

    Returns:
        results_df  — columns: EBX Data, FIP Data, Comparison, Condition Column (one row per pair)
        include_fip_only — also report FIP keys that no publication row produced
                      ("FIP Only", blank EBX Data). Full-file runs only: in differences
                      mode the publication holds just the changed cells.
        summary     — {"Total Pairs": n, "Matched (TRUE)": n, "Not Matched (FALSE)": n}
    """
    fip_keys: set[str] = set(
        fip_df[CONCAT_COL].dropna().astype(str).str.strip()
    ) - {""}

    # X-Check -> conditions FIP holds for it, to say why a key did not match.
    fip_conds: dict[str, list[str]] = {}
    if "Normal X-Check No" in fip_df.columns and "Condition No" in fip_df.columns:
        for xc, cond in zip(fip_df["Normal X-Check No"].astype(str).str.strip(),
                            fip_df["Condition No"].astype(str).str.strip()):
            if xc and cond:
                fip_conds.setdefault(xc, [])
                if cond not in fip_conds[xc]:
                    fip_conds[xc].append(cond)

    def _describe(key: str) -> str:
        xc = key.partition("|")[0]
        if xc not in fip_conds:
            return "X-Check number not in FIP"
        return "ValidRule not in FIP (FIP has: " + ", ".join(sorted(fip_conds[xc])) + ")"

    result_rows = []
    ebx_keys: set[str] = set()
    matched = 0
    not_matched = 0

    for _, row in working_df.iterrows():
        for cond_col in CONDITION_COLS:
            concat_col = cond_col + " (Concat)"
            ebx_val = str(row.get(concat_col, "")).strip()

            if not ebx_val:
                continue  # no condition value for this X-Check/column — skip

            ebx_keys.add(ebx_val)
            found = ebx_val in fip_keys
            result_rows.append({
                "EBX Data":   ebx_val,
                "FIP Data":   ebx_val if found else "",
                "Comparison": "Matched" if found else "Not Matched",
                "Condition Column": cond_col,
                DESC_COL: "" if found else _describe(ebx_val),
            })
            if found:
                matched += 1
            else:
                not_matched += 1

    # Keys in FIP that the publication does not produce at all (reverse direction).
    fip_only = 0
    if include_fip_only:
        # Other publication keys count too, so a key is FIP-only only if no
        # condition column of any X-Check yields it.
        for _, row in working_df.iterrows():
            for cond_col in CONDITION_COLS:
                v = str(row.get(cond_col + " (Concat)", "")).strip()
                if v:
                    ebx_keys.add(v)
        for key in sorted(fip_keys - ebx_keys):
            result_rows.append({
                "EBX Data": "", "FIP Data": key,
                "Comparison": "FIP Only", "Condition Column": "",
                DESC_COL: "Key in FIP but not in the publication",
            })
            fip_only += 1

    results_df = pd.DataFrame(result_rows, columns=["EBX Data", "FIP Data", "Comparison", "Condition Column", DESC_COL])
    results_df["FIP Data"] = results_df["FIP Data"].fillna("")

    summary = {
        "Total Pairs": matched + not_matched,
        "Matched": matched,
        "Not Matched": not_matched,
    }
    if include_fip_only:
        summary["FIP Only"] = fip_only

    return results_df, summary
