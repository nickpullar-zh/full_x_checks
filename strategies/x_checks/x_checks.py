import os
import pandas as pd
from strategies.base_strategy import BaseStrategy, UploadTaskConfig
from .ebx_extraction import extract_ebx, LC_OVERRIDE_X_CHECKS
from .fip_extraction import extract_fip
from .compare import compare, add_complete_columns, hide_original_columns, RESULT_COLS
from .subassignments import load_subassignment_types, SHEET_NAME as SUBASSIGN_SHEET
from .x_check_no_selection import select_x_check_nos
from .summary_sheet import build_summary, SUMMARY_SHEET
from .grouped_mismatches import (
    build_grouped_mismatches, format_grouped_sheets, GROUPED_SHEET, CATEGORIES_SHEET,
)


class XChecks(BaseStrategy):

    TAB_COLOUR        = "70AD47"  # Green
    TAB_COLOUR_PASTEL = "D9EAD3"

    def __init__(self, config: UploadTaskConfig):
        super().__init__(config)

    def process(self, loaded_files: dict, files: dict):
        self.log_step(self.log, "System", "Starting X-Checks processing", 0)

        # 0. X-Check No Selection — write the list of changed X-Check Nos to a .txt
        #    file the user can paste into FIP. Only runs when "Process only differences"
        #    is enabled. Returns the in-scope list so the Comparison can be filtered.
        in_scope: list[str] = []
        if files.get("process_only_differences", False):
            in_scope = self._write_x_check_no_list(loaded_files, files) or []

        # 1. GCoA workbook (required): QU accounts and the SubAssignments (movement type) lookup
        from exceptions import FileLoadError
        gcoa_df = loaded_files.get("GCoA Publication File")
        gcoa_path = (files.get("files") or {}).get("GCoA Publication File")
        if gcoa_df is None or not gcoa_path:
            raise FileLoadError("The GCoA Publication File is required. Please select it and try again.")
        qu_mask = gcoa_df["Data type"].astype(str).str.strip() == "QU"
        qu_accounts = set(gcoa_df.loc[qu_mask, "Account ID"].astype(str).str.strip())
        self.log_step(self.log, "GCoA", "QU accounts loaded", len(qu_accounts))
        subtypes = load_subassignment_types(gcoa_path)
        self.log_step(self.log, "GCoA", f"Sub Assignments loaded from '{SUBASSIGN_SHEET}' sheet", len(subtypes.mapping))

        # 2. Extract EBX
        self.log_step(self.log, "EBX", "Extracting from publication file...", 0)
        ebx_results = extract_ebx(
            loaded_files["X-Checks Publication File"],
            qu_accounts=qu_accounts,
            apply_prior_year_balance=files.get("apply_prior_year_balance", False),
            subtypes=subtypes,
        )
        self.log_step(self.log, "EBX", "X-Checks extracted", len(ebx_results))
        n_lc = sum(1 for r in ebx_results if r["X-Check No."] in LC_OVERRIDE_X_CHECKS)
        self.log_step(self.log, "EBX", "X-Checks forced to LC_YTD (one-off override list)", n_lc)

        # 3. Extract FIP — x_check_list from all unique X-Check No. values in the raw file,
        #    matching old FIPExtraction.py which used the EBX file directly rather than
        #    extraction results (ensures X-Checks with no Account No. rows are still searched in FIP)
        ebx_df = loaded_files["X-Checks Publication File"]
        if "X-Check No." not in ebx_df.columns:
            self.log_step(self.log, "EBX", "Required column 'X-Check No.' not found — aborting", 0)
            return
        x_check_list = sorted(set(
            str(x) for x in ebx_df["X-Check No."].tolist()
            if str(x) not in ("nan", "", "NaN", "None")
        ))
        self.log_step(self.log, "FIP", "Extracting from FIP text...", len(x_check_list))
        fip_stats = {}
        fip_results = extract_fip(loaded_files["FIP File"], x_check_list, fip_stats)
        self.log_step(self.log, "FIP", "X-Checks extracted", len(fip_results))
        self.log_step(self.log, "FIP", "Variable names rebuilt from FIP fields (differ from typed text name)",
                      fip_stats.get("names_rebuilt", 0))
        if fip_stats.get("unknown_lines"):
            self.log_step(self.log, "FIP",
                          "FIP characteristic lines NOT recognised (ignored): "
                          + "; ".join(fip_stats["unknown_examples"][:5]),
                          fip_stats["unknown_lines"])
        if fip_stats.get("sanity_unverified"):
            self.log_step(self.log, "FIP",
                          "FIP accounts/movements could NOT be confirmed in the Formula String (report only, values unchanged): "
                          + "; ".join(fip_stats["sanity_unverified_examples"][:5]),
                          fip_stats["sanity_unverified"])

        # Every movement type must resolve to a SubA Type in the GCoA; any that do not are
        # named in the log and fall back to 'ToM' (so this is never a silent substitution).
        self.log_step(self.log, "GCoA", "Movement types resolved to a SubA Type", len(subtypes.found))
        if subtypes.missing:
            self.log_step(self.log, "GCoA",
                          "Movement types NOT found in SubAssignments (treated as ToM): "
                          + ", ".join(sorted(subtypes.missing)), len(subtypes.missing))

        # 4. Compare and sort — matches old Compare_Files.py "All Data" sheet sort order
        self.log_step(self.log, "Comparison", "Comparing EBX and FIP...", 0)
        comparison_rows = compare(ebx_results, fip_results)
        if not comparison_rows:
            self.log_step(self.log, "Comparison", "No X-Checks to compare — aborting output", 0)
            return
        df_comparison = pd.DataFrame(comparison_rows)
        df_comparison = df_comparison.sort_values("X-Check No.").reset_index(drop=True)

        # 4b. When "Process only differences" is on, filter Comparison to in-scope rows only.
        # in_scope was already computed (and the .txt written) at step 0 above.
        if files.get("process_only_differences", False) and in_scope:
            df_comparison = df_comparison[
                df_comparison["X-Check No."].isin(in_scope)
            ].reset_index(drop=True)

        # 5. Apply known exceptions if file was provided
        _XC_FINGERPRINT = [
            "X-Check No.", "EBX Formula", "FIP Formula",
            "EBX Formula (Excl)", "FIP Formula (Excl)",
            "EBX Variables", "FIP Variables", "FIP Variable (Builder)",
        ]
        result = self._annotate_known_exceptions(
            df_comparison, files["files"].get("Known Exception List"),
            sheet_name="X-Checks", fingerprint_columns=_XC_FINGERPRINT
        )
        if result is False:
            return
        df_comparison = result

        # 6. Build filtered views of the Comparison
        # Original four match columns: used for the (hidden) MisMatched Data sheet, as before.
        ORIG_MATCH_COLS = ("Formula Match", "Formula Match (Excl)", "Variables Match", "Variables Match (Builder)")
        # Visible, most complete result columns (copies of the Excl / Builder results)
        df_comparison = add_complete_columns(df_comparison)

        def _any_col(df, values, cols):
            """True for rows where ANY of `cols` contains one of `values`."""
            mask = pd.Series(False, index=df.index)
            for col in cols:
                if col in df.columns:
                    mask |= df[col].isin(values)
            return mask

        def _all_col(df, values, cols):
            """True for rows where ALL of `cols` contain one of `values`."""
            mask = pd.Series(True, index=df.index)
            for col in cols:
                if col in df.columns:
                    mask &= df[col].isin(values)
            return mask

        # Matched: every visible result is "Match" or "MisMatch (Excepted)"
        df_matched    = df_comparison[_all_col(df_comparison, {"Match", "MisMatch (Excepted)"}, RESULT_COLS)].reset_index(drop=True)
        # MisMatched Data (hidden sheet, unchanged logic): any of the original four columns differs
        df_mismatched = df_comparison[_any_col(df_comparison, {"MisMatch", "MisMatch (Excepted)"}, ORIG_MATCH_COLS)].reset_index(drop=True)
        # Still mismatched on the most complete build: input to Grouped Mismatches
        df_complete_mismatch = df_comparison[_any_col(df_comparison, {"MisMatch", "MisMatch (Excepted)"}, RESULT_COLS)].reset_index(drop=True)
        # Not Found: any visible result is "Not Found"
        df_not_found  = df_comparison[_any_col(df_comparison, {"Not Found"}, RESULT_COLS)].reset_index(drop=True)

        # FIP parsed results as a DataFrame
        df_fip = pd.DataFrame(fip_results)

        # 6b. Categorise the mismatches (Grouped Mismatches + Mismatch Categories sheets)
        grouped = build_grouped_mismatches(df_complete_mismatch)
        if grouped:
            self.log_step(self.log, "Comparison", "Mismatches grouped into categories",
                          len(grouped[CATEGORIES_SHEET]) - 1)

        # 7. Write Excel output
        from collections import OrderedDict
        df_summary = build_summary(len(x_check_list), len(ebx_results), len(fip_results), df_comparison)
        self.log_step(self.log, "Comparison", "Summary sheet built", len(df_summary))
        sheets = OrderedDict([
            (SUMMARY_SHEET,    df_summary),
            ("EBX Data",       ebx_df),
            ("FIP Data",       df_fip),
            ("Comparison",     df_comparison),
            ("Matched Data",   df_matched),
            ("MisMatched Data",df_mismatched),
        ])
        if grouped:
            sheets[GROUPED_SHEET] = grouped[GROUPED_SHEET]
            sheets[CATEGORIES_SHEET] = grouped[CATEGORIES_SHEET]
        sheets["Not Found Data"] = df_not_found
        self.write_excel_output(
            output_path=self.build_output_path(
                files["output_directory"], "Comparison", files["timestamp"]
            ),
            sheets=sheets,
            log=self.log,
        )
        return True

    def _write_x_check_no_list(self, loaded_files: dict, files: dict) -> list[str]:
        """
        Runs the full Cross Checks All selection pipeline (Status / Type of Change /
        Exclude Z-Core / yellow Category) and writes the surviving X-Check Nos to
        <timestamp>_X-Check_Nos.txt in the output directory, one per line.

        Returns the in-scope X-Check Nos list so the caller can filter the Comparison.
        Operates on a copy of the EBX DataFrame; the loaded df is unchanged.
        """
        ebx_df = loaded_files.get("X-Checks Publication File")
        if ebx_df is None:
            self.log_step(self.log, "X-Check No Selection", "Skipped — EBX not loaded", 0)
            return []

        ebx_path = files["files"].get("X-Checks Publication File")
        ebx_sheet = files["sheet_names"].get("X-Checks Publication File")
        if not ebx_path or not ebx_sheet:
            self.log_step(self.log, "X-Check No Selection",
                          "Skipped — EBX file path or sheet not provided", 0)
            return []

        x_check_nos = select_x_check_nos(ebx_df, ebx_path, ebx_sheet)
        if not x_check_nos:
            self.log_step(self.log, "X-Check No Selection",
                          "No X-Check Nos in scope after pipeline", 0)
            return []

        out_path = self.build_output_path(
            files["output_directory"], "X-Check_Nos", files["timestamp"], extension=".txt"
        )
        with open(out_path, "w", encoding="utf-8") as f:
            f.write("\n".join(x_check_nos))
        self.log_step(self.log, "X-Check No Selection",
                      f"Wrote {os.path.basename(out_path)}", len(x_check_nos),
                      notes=out_path)
        return x_check_nos

    def apply_output_formatting(self, workbook):
        if "Comparison" not in workbook.sheetnames:
            return
        ws = workbook["Comparison"]

        COMPARISON_COLS = RESULT_COLS   # the visible, most complete results drive the colouring

        header_values = [cell.value for cell in ws[1]]

        def _col(name):
            return header_values.index(name) + 1 if name in header_values else None

        xc_col_idx  = _col("X-Check No.")
        kel_col_idx = _col("Known Exception")
        cmp_col_idxs = [_col(c) for c in COMPARISON_COLS if _col(c) is not None]

        for row in ws.iter_rows(min_row=2, min_col=1, max_col=ws.max_column):

            # Is there a valid Known Exception annotation on this row?
            kel_val = ""
            if kel_col_idx:
                raw = row[kel_col_idx - 1].value
                kel_val = str(raw).strip() if raw and str(raw).strip() not in ("", "nan") else ""

            has_excepted  = False   # any MisMatch turned Excepted
            has_mismatch  = False   # any MisMatch remaining (not excepted)
            has_not_found = False

            # Style each comparison cell; rewrite MisMatch → MisMatch (Excepted) when KEL present
            for idx in cmp_col_idxs:
                cell = row[idx - 1]
                val  = str(cell.value).strip() if cell.value is not None else ""

                if val == "MisMatch" and kel_val:
                    cell.value = "MisMatch (Excepted)"
                    cell.fill  = self.FILL_BLUE
                    cell.font  = self.FONT_BLUE
                    has_excepted = True
                elif val == "MisMatch":
                    cell.fill = self.FILL_RED
                    cell.font = self.FONT_RED
                    has_mismatch = True
                elif val == "Not Found":
                    cell.fill = self.FILL_ORANGE
                    cell.font = self.FONT_ORANGE
                    has_not_found = True
                elif val == "Match":
                    cell.fill = self.FILL_GREEN
                    cell.font = self.FONT_GREEN
                elif val == "MisMatch (Excepted)":
                    # Already written (e.g. re-formatting after reload)
                    cell.fill = self.FILL_BLUE
                    cell.font = self.FONT_BLUE
                    has_excepted = True

            # Style Known Exception cell
            if kel_col_idx and kel_val:
                kel_cell = row[kel_col_idx - 1]
                kel_cell.fill = self.FILL_BLUE
                kel_cell.font = self.FONT_BLUE

            # Style X-Check No. cell to reflect overall row result
            if xc_col_idx:
                xc_cell = row[xc_col_idx - 1]
                if has_mismatch:
                    # Any un-excepted MisMatch → red (red beats Not Found)
                    xc_cell.fill = self.FILL_RED
                    xc_cell.font = self.FONT_RED
                elif has_excepted and not has_mismatch and not has_not_found:
                    # All mismatches are excepted, nothing else bad → blue
                    xc_cell.fill = self.FILL_BLUE
                    xc_cell.font = self.FONT_BLUE
                elif has_not_found:
                    xc_cell.fill = self.FILL_ORANGE
                    xc_cell.font = self.FONT_ORANGE
                else:
                    # All Match (possibly with Excepted on some cols — show blue)
                    if has_excepted:
                        xc_cell.fill = self.FILL_BLUE
                        xc_cell.font = self.FONT_BLUE
                    else:
                        xc_cell.fill = self.FILL_GREEN
                        xc_cell.font = self.FONT_GREEN

        # Grouped Mismatches / Mismatch Categories (present only when there were mismatches)
        from openpyxl.styles import Font, PatternFill
        format_grouped_sheets(
            workbook,
            fill=PatternFill("solid", fgColor="2167AE"),
            font=Font(bold=True, color="FFFFFF"),
        )

        # Original (plain / Excl / Builder) columns stay for the Known Exception List: hide them.
        for name in ("Comparison", "Matched Data", "Not Found Data"):
            if name in workbook.sheetnames:
                hide_original_columns(workbook[name])
        # MisMatched Data keeps the original four-column logic but is not shown to the user.
        if "MisMatched Data" in workbook.sheetnames:
            workbook["MisMatched Data"].sheet_state = "hidden"

        self._apply_tab_colours(workbook)
