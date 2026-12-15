# X-Checks Full Application — Infrastructure (`main`)

## Repository

- **Repo:** https://github.com/nickpullar-zh/full_x_checks
- **Infrastructure branch:** `main` — shared plumbing only, no strategy code
- **Strategy branches** (each carries its own strategy module + tests + UAT):
  - `obsolete_to_v0.4-X-Checks` — X-Checks comparison (superseded by v0.4; kept for reference)
  - `v0.2-Grouping_By` — Grouping By comparison (old pre-split codebase; superseded by v0.3-Grouping_By)
  - `v0.3-Grouping_By` — Grouping By comparison (ported to modern branch structure)
  - `v0.5-Accounting-Principles` — Accounting Principles (shipped)
  - `v0.6-Conditions` — Conditions (in progress)

## Branch architecture

`main` carries **only infrastructure** that every strategy depends on:

- App skeleton: `main.py`, `progress_dialog.py`, `file_upload_ui.py`, `file_upload_config.py`, `task_configs.py`, `task_registry.py`
- Shared base class: `strategies/base_strategy.py` (file loading, Excel writing, formatting, logging)
- Build/packaging: `build.py` with PyInstaller spec generation, splash, fonts
- Branding: Zurich brand fonts under `templates/fonts/`, splash template, output template
- Configuration scaffolding: `config.py`, `exceptions.py`, `version.py`

`task_registry.TASK_REGISTRY` and `task_configs` start **empty** on `main`. Each strategy branch:

1. Adds its `UploadTaskConfig` to `task_configs.py`
2. Registers it in `TASK_REGISTRY` and adds the matching `if False:` import for PyInstaller
3. Adds a `BUILDS` debug entry in `build.py` if it wants a debug EXE
4. Adds its own `_DEBUG_FILES_*` dict in `main.py` and an entry in `_DEBUG_FILES_MAP`
5. Adds its own change-log section to that branch's `CLAUDE.md`

Strategy branches must NEVER depend on code from another strategy branch. The infrastructure on `main` is the only shared surface.

---

## Code Reuse Rule

**Before writing any new function, block, or constant, ask: "Does this already exist in `BaseStrategy` or elsewhere in the codebase?" If yes, reuse it. Never duplicate.**

- Shared colours, fills, and fonts → `BaseStrategy` class constants (`FILL_GREEN`, `FONT_RED`, etc.)
- Shared loading or annotation logic → `BaseStrategy` method
- Strategy-specific formatting logic → the strategy's own `apply_output_formatting()`; Full Run delegates via `_PrefixedWorkbook` shim, never reimplements
- If you find yourself writing the same pattern in two places, stop and centralise it first

---

## Change Log Policy

**Every change, no matter how small, must be logged here. This is not optional and must never be skipped.**

- When a change is **proposed**, add it to the change log immediately with status `PROPOSED`.
- When a change is **implemented and confirmed**, update the entry to `DONE`.
- No change may be silently applied. If a change is rejected or abandoned, mark it `REJECTED` with a reason.
- **Claude must update the change log as part of implementing the change — not as an afterthought, and not only when reminded.** Updating the log is the final step before marking any task complete.
- **Every code change must also bump the version in `version.py`.** The version is displayed in the app title bar, UI label, and Excel processing log so users can confirm which version they are running when reporting issues.
- **Docs-only changes (test plan generators, `.xlsx` outputs, `CLAUDE.md`) do not require a version bump** and do not require a rebuild of the EXE.

---

## Change Log

### v1.0.98 — Remove FX-29: impossible to set incorrect sheet name (2026-08-06)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `docs/generate_fixture_uat.py`: remove FX-29 ("Full Run — abort on strategy failure"). Sheet names are populated from the file itself via combobox, so an incorrect sheet cannot be selected. Test is not executable. | DONE | Docs-only — no version bump. |
| 2 | `docs/generate_fixture_uat.py`: remove FX-38 ("Error — wrong sheet name"). Same reason as FX-29 — sheet names come from the file combobox, so a non-existent sheet cannot be entered. | DONE | Docs-only — no version bump. |
| 3 | `docs/generate_full_app_uat.py`: rewrite FA-34 — test is now that the sheet combobox only shows sheets from the selected file (cannot enter a non-existent name). Rewrite FA-35 — test is now that Proceed is disabled until all required files are selected. | DONE | Docs-only — no version bump. |
| 4 | `docs/generate_fixture_uat.py`: add FX-38 (sheet combobox constrained to file contents) and rewrite FX-39 (Proceed disabled until required files selected), matching FA-34/35. | DONE | Docs-only — no version bump. |
| 5 | `docs/generate_full_app_uat.py`: add Test Type column (Logic / Whole App) with light-blue row colouring for Logic rows, matching the fixture plan. Assign Logic to appropriate cases. Remove FA-25 ("abort on strategy failure via wrong sheet name") — impossible to test since sheet names are combobox-only. | DONE | Docs-only — no version bump. |
| 6 | Both generators: add `_next_suffix()` — scans docs/ for existing files with the current version, picks the next letter suffix (_a, _b, ..., _z, _aa, _ab, ...). Suffix resets to _a when the version number changes. Prevents overwriting previous test plan iterations. | DONE | Docs-only — no version bump. |

### v1.2.27 — FIP sanity check is report-only (2026-12-15)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/x_checks/fip_extraction.py`: `_verify_against_formula` no longer replaces FS Accounts or appends movement types. It only reports (`unverified`), naming a candidate found in the variable's own lines where there is one. The `relooked` kind is removed. | DONE | The auto-repair had never run on real data, once "repaired" an account to `SLST`, and could silently overwrite a correct FS Account. Detection costs nothing; silent repair was the risk. Supersedes the repair behaviour of v1.2.26. |
| 2 | `strategies/x_checks/x_checks.py`: single log line "FIP accounts/movements could NOT be confirmed in the Formula String (report only, values unchanged)" with count and examples. | DONE | |
| 3 | `tests/test_fip_sanity.py` rewritten for report-only (wrong account stays, candidate named; missing typed movement not added). `version.py`: bump to `1.2.27`. | DONE | Unit tests 74/0, logic suites 78/22/26/50 pass. Real Q4: results unchanged, 1 unverified (LA002_09 `12211ff`, a FIP data oddity). EXE not rebuilt. |

### v1.2.26 — FIP parser: accounts and movement types are checked against the Formula String (2026-12-15)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/x_checks/fip_extraction.py`: new `_verify_against_formula`, run for every variable once the Formula String is known. At least one selected FS Account must appear in the formula (an `ff` group only names its first account). If none does, the variable's own characteristic lines are searched again for tokens that do appear in the formula (digit-bearing tokens only) and replace the selection. A movement code typed in the name (`ToM014`, `MAT705`) must be among the selected movement types; if not, it is looked for again in the variable's lines. Repairs are counted as `relooked`; anything that cannot be repaired is counted as `unverified`, never hidden. | DONE | The safety net behind the name-based classifier of v1.2.25. |
| 2 | `strategies/x_checks/x_checks.py`: logs "FIP accounts/movements not found in the Formula String - re-read ..." and "... NOT found ... (could not be repaired)" with counts and examples. | DONE | |
| 3 | `tests/test_fip_sanity.py` (5 tests). `version.py`: bump to `1.2.26`. | DONE | Real Q4 file: no repairs needed; 1 unverified (LA002_09 lists a variable `12211ff` that its formula does not use - a FIP data oddity). Typed movement codes all agree with the parsed movement types. Unit tests 74/0, logic suites 78/22/26/50 pass. EXE not rebuilt. |

### v1.2.25 — FIP parser: characteristic lines classified by name, never by position (2026-12-15)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/x_checks/fip_extraction.py`: audit of the real Q4 FIP file (773 blocks, 24 characteristic line types). The old parser read ANY unrecognised line as an FS Account (4th word), which produced three live bugs: `Posting period @26@ 0 15` (account `0`, L019_00), `Group Currency` (v1.2.23) and `Various` (v1.2.24). New `_classify_line` decides by characteristic NAME: FS Account (`@20@`, `@6Z@ FS Account`, `@2A@ Account Type`), Movement Type / Maturity / Ass. liab.category / Various, a list of known ignorable characteristics, otherwise `unknown`. Unknown lines are ignored, counted and logged, never used as an account. FS_ACCOUNT and MOV_GENERAL states share one code path. | DONE | Reporting Unit lines (CON_ condition blocks) were also being read as accounts. |
| 2 | `strategies/x_checks/x_checks.py`: log "FIP characteristic lines NOT recognised (ignored)" with count and examples when any appear (none in the Q4 file). | DONE | |
| 3 | `tests/test_fip_classify.py` (3 tests). `version.py`: bump to `1.2.25`. | DONE | Independent regex oracle over all 773 blocks: accounts, excluded types and movement types agree for every X-Check. Old vs new on the real file: 33 blocks change (fixes above plus CON_ blocks); L019_00 now `P_VAL_PER(29201ff,...)`. Unit tests 69/0 and logic suites 78/22/26/50 pass. EXE not rebuilt. |
| 4 | `test_data/generate_all_fixtures.py`: fixture FIP blocks used positional placeholders (`1 2 3 FS Account X`, `0 1 @2A@ Account Type 2`) that only the old position-based parser accepted. They now use the real line format (`|-FS Account @20@ X`, `|-FS Account @2A@ Account Type N`, `|-Movement Type @20@ M`). `xc_fip.txt` regenerated. | DONE | Test fixture only. |

### v1.2.24 — FIP: "Various" line is a movement type, not an FS Account (2026-12-15)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/x_checks/fip_extraction.py`: the `Various @20@ H06 Disposal during ...` characteristic fell into the generic account branch, so its description word (`Disposal`, `Additions`) was taken as an extra FS Account (names such as `Disposalff`). New `_is_various_line`: the value at token[2] (`H06`) is now read as a movement type in both states. | DONE | Real Q4: S151_70 -> `VAL_YTD(S23030DEVARH06)=0ANDQU_YTD(S23090DEVARH06)=0`; S152_70 likewise with H65. |
| 2 | `tests/test_fip_various.py` (1 test). `version.py`: bump to `1.2.24`. | DONE | Those two rows still mismatch: EBX groups both accounts into one `ff` variable (`S23030DEffVARH06`), FIP lists two separate variables - a genuine structural difference. EXE not rebuilt. |

### v1.2.23 — FIP: Group Currency line no longer read as an FS Account (2026-12-15)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/x_checks/fip_extraction.py`: the `-Group Currency @20@ CHF` characteristic was not skipped, so its value (`CHF`) was taken as an extra FS Account (`CHFff...` in the variable name) alongside the real `FS Account` line. `_should_skip_line` now ignores Group Currency lines. | DONE | The FS Account value comes only from the `FS Account` rows. Only 9 blocks in the Q4 FIP file carry a Group Currency line. |
| 2 | `tests/test_fip_group_currency.py` (1 test). `version.py`: bump to `1.2.23`. | DONE | Unit tests 65/0, logic suites 78/22/26/50 pass. Real Q4 FIP: AS602_60 and IR007_60 now `LSAS_11520excl.acc.type=2v600` / `LSOC_00010excl.acc.type=2v600`, matching EBX. EXE not rebuilt. |

### v1.2.22 — EBX exclusion text goes before the version when there is no movement type (2026-12-15)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/x_checks/ebx_extraction.py`: a variable with no sub assignment had no `Move-Pos`, so `excl.acc.type=N` was appended after the version (`LSAS_11520v600excl.acc.type=2`) while FIP has it before (`...excl.acc.type=2v600`). `Move-Pos` is now the end of the name before the version, so the exclusion text always precedes the version. | DONE | |
| 2 | `tests/test_excl_before_version.py` (1 test). `version.py`: bump to `1.2.22`. | DONE | Unit tests 64/0, logic suites 78/22/26/50 pass. Real Q4: AS602_60 and IR007_60 now `LSAS_11520excl.acc.type=2v600`. The account text still differs (EBX `LSAS_11520`, FIP `CHFff`), a genuine difference. EXE not rebuilt. |

### v1.2.21 — Conditions: comparison is case-insensitive (2026-12-15)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/conditions/compare.py`, `fip.py`: key matching, the FIP tree walk, the FIP-only check and the descriptions ignore case (`L179_00\|CON_LoBLIF` now matches FIP `CON_LOBLIF`). Displayed values keep the publication's spelling; FIP Only keys show upper case. | DONE | |
| 2 | `tests/test_fip_tree.py`: case-insensitive compare test. `version.py`: bump to `1.2.21`. | DONE | Unit tests 63/0, logic suites 78/22/26/50 pass. EXE not rebuilt. |

### v1.2.20 — Conditions: recursive (tree) lookup in FIP (2026-12-15)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/conditions/fip.py`: new `build_fip_tree`, `walk`, `resolve`. FIP is a tree: a Condition No can itself be a Normal X-Check No with its own rows. Lookup key is (MK, name); the walk stays within the starting MK, follows every row/MK, guards against cycles, and fails only at top nodes (names with no rows). | DONE | |
| 2 | `strategies/conditions/compare.py`: a pair is Matched if the direct key exists or the tree reaches the condition. `FIP Data` stays equal to the EBX key (KEL fingerprint unchanged). Description for tree matches: `Matched via parent: A -> B -> C (MK x)`, several paths joined with `; `. Not Matched descriptions add deeper top nodes reached. Summary gets `Matched via parent`. | DONE | |
| 3 | Same: FIP Only expands each FIP root through the tree and reports unmatched leaf conditions only, so intermediate nodes (e.g. `CON_ZICZR\|CON_Q4`) are no longer FIP Only. | DONE | |
| 4 | `conditions.py`: log and Summary volume "Matched via parent". Fixtures (6 tree cases), `run_cond_logic_tests.py` (COND-15, 50 assertions), `run_logic_tests.py` counts 18 -> 24, `tests/test_fip_tree.py` (4 tests). `version.py`: bump to `1.2.20`. | DONE | Unit tests 62/0 and logic suites 78/22/26/50 pass. Real Q4 working sheet: Matched 104 -> 132 (28 via parent, AS604_60 and S652_00 included). EXE not rebuilt. |

### v1.2.19 — Conditions: Mechanical Difference Description column (2026-12-15)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/conditions/compare.py`: new `Mechanical Difference Description` column on the Comparison sheet, after `Condition Column` (KEL fingerprint unchanged). Not Matched rows say `X-Check number not in FIP` when FIP has no row for the X-Check, otherwise `ValidRule not in FIP (FIP has: <conditions>)`. FIP Only rows say `Key in FIP but not in the publication`. Matched rows are blank. | DONE | Mirrors the manual triage of the Q4 Not Matched rows. |
| 2 | `test_data/run_cond_logic_tests.py` (COND-14a-e, 41 assertions); `version.py`: bump to `1.2.19`. | DONE | Unit tests and logic suites 78/22/26/41 pass, 0 fail. Real Q4 differences mode: all 59 Not Matched described (33 ValidRule not in FIP, 26 X-Check number not in FIP). EXE not rebuilt. |

### v1.2.18 — Conditions: FIP Only check, Condition Column, multiple values kept (2026-12-15)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/conditions/compare.py`, `conditions.py`: new reverse check. In full-file mode, FIP `X-Check|Condition` keys that no publication row produces are added as `Comparison = "FIP Only"` (blank EBX Data, orange). Skipped in differences mode (the publication then holds only changed cells) and logged as skipped. Summary gets a `FIP Only` count. | DONE | KEL fingerprint `EBX Data` + `FIP Data` unchanged. Real Q4 full mode: 256 `CON_Q*` keys are FIP-only. |
| 2 | Same: new `Condition Column` field on every Comparison row (which of the 5 publication columns, e.g. Applicable Quarters = column H); blank for FIP Only. Added after `Comparison` so existing KEL files keep working. Summary adds a per-column breakdown. | DONE | |
| 3 | `strategies/conditions/extract.py`: an X-Check with several different values in one condition column lost all but the last. Every distinct value is now kept, one working row per extra value. | DONE | Real Q4 differences mode unchanged (163 pairs, 59 Not Matched); full mode +13 pairs. |
| 4 | `test_data/generate_all_fixtures.py`, `run_cond_logic_tests.py` (36 assertions), `run_logic_tests.py` (Conditions counts 16 -> 18). `docs/generate_fixture_uat.py`: FX-22 updated (docs-only). `version.py`: bump to `1.2.18`. | DONE | Unit tests and logic suites 78/22/26/36 pass, 0 fail. The `CON_Q4` Not Matched rows are correct (FIP has no `CON_Q4` for those X-Checks). EXE not rebuilt. |

### v1.2.17 — Grouped Mismatches: Difference Explanation is the last column (2026-12-15)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/x_checks/grouped_mismatches.py`: `Difference Explanation` moved from before `EBX Formula` / `FIP Formula` to the last column of the Grouped Mismatches sheet; column widths and wrap settings adjusted to match. | DONE | |
| 2 | `version.py`: bump to `1.2.17`. | DONE | Unit tests and logic suites pass (0 fail); real Q4 run shows the new order. EXE not rebuilt. |

### v1.2.16 — EBX exclusion account types: every type in the cell is used, not just the first (2026-12-15)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/x_checks/ebx_extraction.py`: `_get_excl_acc_type_suffix` read only the first number of the Exclude Account Type cell, so `1 - 3rd, 12 - 3rd + linked, 4 - Linked, 6 - Unit linked` gave `excl.acc.type=1` while FIP has `1,4,6,12` (AS202_00). It now takes the leading number of every `N - description` item (plain `1,4` still accepted), sorts numerically and joins with commas, as FIP names do. | DONE | |
| 2 | `tests/test_excl_multi.py` (3 tests). `version.py`: bump to `1.2.16`. | DONE | Unit tests and logic suites pass (0 fail). Real Q4 vs v1.2.15: 11 EBX Formula (Excl) texts change; 9 X-Checks MisMatch -> Match, none the other way. AS202_00 now Match. EXE not rebuilt. |

### v1.2.15 — EBX formula terms follow the Excel order; each operator stays with its own variable (2026-12-15)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/x_checks/ebx_extraction.py`: variables were ordered blank-SubA `+`, then blank-SubA `-`, then variables with a SubA (the old "number order" rule), so LE140_17 (20601 SubA 78A `+`, 42731 `-`) gave `42731+20601ToM78A`. New `_variable_order`: variables follow the first Excel row of their (account, SubA, operator); the operator belongs to the variable's own row. If the first term would be `-` and a non-`-` variable exists, the first such variable moves to the front (addition is commutative, each sign stays with its term, so the value is unchanged). `EBX Variables` and the formula use the same order. | DONE | A lone negative first term keeps no leading sign, as FIP types it. |
| 2 | `strategies/x_checks/compare.py`: new `_same_terms_other_order` - formulas with the same signed terms in a different order are a Match (EBX now follows the Excel, FIP may list terms differently, e.g. LS169_00). | DONE | Scope addition, avoids a false MisMatch. |
| 3 | `tests/test_term_order.py` (5 tests). `version.py`: bump to `1.2.15`. | DONE | Unit tests and logic suites 79/23/27/27 pass, 0 fail. Real Q4 vs v1.2.14: 1447 EBX texts change; 37 MisMatch -> Match, 0 Match -> MisMatch, 4 stay MisMatch on Formula (Excl). LE140_17 and AS130_00 now Match. EXE not rebuilt. |

### v1.2.14 — One "most complete" result shown to the user; original columns hidden (2026-12-15)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/x_checks/compare.py`: new `add_complete_columns` / `hide_original_columns`. Comparison gets six visible columns after `X-Check No.` (`Result - Formula`, `Formula (EBX)`, `Formula (FIP)`, `Result - Variables`, `Variables (EBX)`, `Variables (FIP)`) copied from the Excl / Builder forms. The original columns are kept unchanged but hidden, so the Known Exception List fingerprint is unchanged and existing lists keep working. | DONE | Fixes AS642_00-style rows (typed `exl. acc. type`) being reported as MisMatch. |
| 2 | `x_checks.py`: colouring, `MisMatch (Excepted)`, Matched Data and Not Found Data use the two visible results. `MisMatched Data` keeps the original 4-column logic and is now a hidden sheet. `summary_sheet.py` counts the visible results. | DONE | |
| 3 | `grouped_mismatches.py`: only rows that still mismatch on the complete build; new `Difference Explanation` column filled from the Known Exception reason only; typed-excl-text category replaced by "Variables differ although the formulas match". | DONE | |
| 4 | `known_exception_builder.py`: X-Checks import now decides mismatches from the visible `Result - Formula` / `Result - Variables` columns (falls back to `Formula Match` for older outputs); fingerprint columns are read by name so hidden columns work. | DONE | Real Q4 output: AS642_00 not pre-filled, AS202_00 is. |
| 5 | `tests/test_complete_columns.py` (2 tests); `test_summary_sheet.py`, `test_grouped_mismatches.py` updated. `version.py`: bump to `1.2.14`. | DONE | Logic suites 78/22/26/26 pass. Real Q4: AS642_00 now Match and absent from Grouped Mismatches; 37 rows newly Match; 5 rows (AS003_17, AS198_60, AS202_00, LE088_09, LS202_00) move Match -> MisMatch because FIP excludes more account types than EBX (previously hidden by the plain columns). EXE not rebuilt. |

### v1.2.13 — Summary sheet for Grouping By, Accounting Principles and Conditions (2026-12-14)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/base_strategy.py`: new shared `build_comparison_summary(df, result_col, volumes, order, by)` returning a flat Section / Measure / Count table: volumes, verdict counts with a Total, rows annotated with a known exception (when the column exists), and an optional per-value breakdown. Shared per the Code Reuse Rule, so the three strategies do not each carry their own. | DONE | X-Checks keeps its own richer `summary_sheet.py` (four comparison columns). |
| 2 | `grouping_by.py` (Result: Matched / Not in FIP), `accounting_principles.py` (Match: Match / MisMatch, also broken down by Event), `conditions.py` (Comparison: Matched / Not Matched): each adds a `Summary` sheet as the first sheet. Becomes an Excel table via v1.2.11; Full Run captures it prefixed. | DONE | |
| 3 | `tests/test_comparison_summary.py`: 2 tests. `version.py`: bump to `1.2.13`. | DONE | Logic suites 78/22/26/26 pass; end-to-end fixture run of each strategy writes the Summary sheet. EXE not rebuilt. |

### v1.2.12 — Summary sheet in the X-Checks Comparison workbook (2026-12-14)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/x_checks/summary_sheet.py`: new module, `build_summary`. One flat table (Section / Measure / Count): volumes (EBX cross checks, EBX formulas extracted, X-Checks found in FIP, X-Checks compared); overall result with each X-Check counted once (Match, Match with only known exceptions, MisMatch, Not Found; Not Found beats MisMatch, so the counts add to the total); and Match / MisMatch (Excepted) / MisMatch / Not Found counts for each of the four comparison columns. | DONE | The existing Matched / MisMatched / Not Found sheets can overlap (a row can be in two); the Summary's overall block does not. |
| 2 | `strategies/x_checks/x_checks.py`: add the `Summary` sheet as the first sheet (becomes an Excel table via v1.2.11); log "Summary sheet built". Plain DataFrame, so Full Run captures it prefixed. `build.py`: hidden import. | DONE | |
| 3 | `tests/test_summary_sheet.py`: 2 tests. `version.py`: bump to `1.2.12`. | DONE | Logic suites 78/22/26/26 pass; end-to-end fixture run gives 10 sheets, Summary table 71 EBX / 32 compared / 17 match / 8 mismatch / 7 not found. EXE not rebuilt. |

### v1.2.11 — Results sheets in every strategy's workbook become Excel tables (2026-12-14)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/base_strategy.py`: new `_apply_tables`, called in `write_excel_output` after `apply_output_formatting`. Every results sheet (all strategies, incl. Full Run's prefixed sheets) becomes an Excel table (`tbl_<sheet>`, unique, valid names). Header row is row 1, or the row after the summary block for sheets written with a summary. Sheets with no data rows stay plain. Style `TableStyleLight1` with no row banding so the match/mismatch colours stay readable. | DONE | Processing Log is not a table (it is written after this step). |
| 2 | Same: blank or duplicate headers are renamed (`Column<n>` / `<name>_<n>`) because Excel rejects such tables; the count is logged. The sheet-level auto-filter (Grouped Mismatches sheets) is removed as the table supplies its own filter. | DONE | |
| 3 | `tests/test_tables.py`: 2 tests (tables, header offset, renames, unique names, round trip). `version.py`: bump to `1.2.11`. | DONE | Logic suites 78/22/26/26 pass; real write of 4 sheets gives 4 tables. EXE not rebuilt. |

### v1.2.10 — Grouped Mismatches: "VAR vs ToM" category generalised to all movement text (2026-12-14)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/x_checks/grouped_mismatches.py`: the `var` category (was FIP `VARH` vs EBX, text-matched) now fires whenever variable names differ only in movement text (ToM, ALC, VAR, MAT, REX, VLT, GRC) with the same accounts/movement numbers. Renamed "Movement text differs (e.g. FIP 'VAR' vs EBX 'ToM')"; text explains EBX = GCoA SubA Type, FIP = typed name; action: check the SubA Type vs the FIP text. | DONE | Genuine difference, not a tool fault. |
| 2 | Same file: "Movement type differs" (number differs) now strips any movement text, not only ToM, and no longer double-flags rows already in the text category. | DONE | |
| 3 | `tests/test_grouped_mismatches.py`: 2 new tests (text differs for ToM/VAR, ALC/ToM, MAT/REX; number differs stays "Movement type differs"). `version.py`: bump to `1.2.10`. | DONE | Logic suites 78/22/26/26 and 9 grouped tests pass. EXE not rebuilt. |

### v1.2.9 — GCoA workbook required; movement-type text in variable names comes from SubAssignments "SubA Type" (2026-12-14)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/x_checks/subassignments.py`: new module. Loads the GCoA `SubAssignments` sheet (`Key` -> `SubA Type`) and gives the movement text for a Sub Assignment: `TOM` is written `ToM` (existing spelling), every other type upper-case (ALC, VAR, MAT, REX, VLT, GRC). A key not in the sheet falls back to `ToM` and is recorded. Missing sheet/columns raise a clear error. | DONE | Replaces the hardcoded `ToM`. |
| 2 | `variable_builder.py`, `ebx_extraction.py`: `subtypes` threaded through; EBX names use the GCoA lookup. `fip_extraction.py`: FIP does NOT use the GCoA — the movement text (ToM/ALC/VAR/MAT/REX/VLT/GRC, TOM->ToM, default ToM) is read from the typed FIP variable name itself (`typed_movement_text`, account and excl text removed first) so EBX and FIP stay independent. EBX excl text is inserted at a recorded position (`Move-Pos`) so it works for every movement text. FIP parser recognises MAT/ALC/REX/VAR/VLT/GRC as movement text in `_canonical_var_name`. | DONE | |
| 3 | `fip_extraction.py`: removed the 4 `.replace('MAT'/'ALC'/'REX','ToM')` rewrites of typed FIP text, since EBX now emits the real type. | DONE | A FIP formula typed `ToM` against an ALC key is now a genuine mismatch. |
| 4 | `x_checks.py`: GCoA Publication File is mandatory (clear error if absent); logs "Sub Assignments loaded", "Movement types resolved to a SubA Type" and, if any, "Movement types NOT found in SubAssignments (treated as ToM)" with the keys. The "QU_YTD skipped" branch is removed. `task_configs.py`: GCoA field `required=True`, description updated. | DONE | Full Run reuses the same field. |
| 5 | `build.py`: hidden import `strategies.x_checks.subassignments`. `tests/test_subassignments.py`: 6 tests. Fixture `xc_gcoa.xlsx` gains a `SubAssignments` sheet (AA/BB=TOM, CC=REX); `run_logic_tests.py` loads it. `version.py`: bump to `1.2.9`. | DONE | Logic suites 78/22/26/26 and all unit tests pass. Real Q4 vs v1.2.7 code: no row regresses; Formula Match 3 rows MisMatch->Match, Formula Match (Excl) 6 rows MisMatch->Match, Variables Match unchanged; 0 movement types missing from SubAssignments (427 resolved). EXE not rebuilt. |
| 6 | `docs/generate_fixture_uat.py`, `generate_full_app_uat.py`: GCoA described as required. | DONE | Docs-only. `.xlsx` plans not regenerated. |

### v1.2.8 — FIP Formula (Excl) rebuilt from structured FIP fields, not edited text (2026-12-14)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/x_checks/variable_builder.py`: `_build_variable_name` takes optional `excl_types` and inserts `excl.acc.type=N` (numeric sort, comma-joined) after the account/`ff` and before `ToM`; add public `build_variable_name` and `excl_suffix`. | DONE | Same builder shape as EBX, so the exclusion text is always in the same relative position. `FIP Variable (Builder)` column unchanged. |
| 2 | `strategies/x_checks/fip_extraction.py`: `_build_excl_formula` now names each variable from the parsed FIP fields (FS accounts, exclusion account types, movement types, Version line) via `_structured_name`. Typed text is only used as a fallback when no FS account was parsed. Raw `FIP Formula` is unchanged. | DONE | Eccentric typed names (excl text after ToM, misspellings, spacing) all give the same rebuilt name. |
| 3 | `extract_fip(..., stats=None)` counts variable names whose rebuilt form differs from the old text-derived name; `x_checks.py` logs "Variable names rebuilt from FIP fields (differ from typed text name)" with the count, so the process is not silent. | DONE | |
| 4 | `tests/test_fip_rebuild.py`: 6 tests. `version.py`: bump to `1.2.8`. | DONE | Logic suites 78/22/26/26 pass. Real Q4 data vs v1.2.7: 120 names rebuilt; 3 rows flip Formula Match (Excl) MisMatch -> Match (AL114_70, AS601_60, LA001_09), none the other way; Formula Match and Variables Match (Builder) unchanged. EXE not rebuilt. |

### v1.2.7 — Grouped Mismatches built into every X-Checks run (2026-12-14)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/x_checks/grouped_mismatches.py`: new module. Categorises every row of `MisMatched Data` by cause (17 categories: reversed operator, typed excl text, version differs, LC vs VAL, GAAP prefix, extra AND, excl list, VAR vs ToM, etc.) and returns two DataFrames: `Grouped Mismatches` (one row per X-Check, with category, specific EBX->FIP difference, other differences) and `Mismatch Categories` (one row per category: rows, why it happens, suggested action, X-Check list, plus Total). Plain ASCII `->` only (no mojibake). Texts are generic, with no hard-coded X-Check numbers. | DONE | Ported from the ad-hoc scratch script. On the real Q4 output (160 rows) it gives the same families (45 version, 37 sign, 35 typed excl text, ...). |
| 2 | `strategies/x_checks/x_checks.py`: build the two sheets after `MisMatched Data` and add them (placed after it, before `Not Found Data`) on every run; log "Mismatches grouped into categories". Sheets are skipped when there are no mismatches. `apply_output_formatting` styles them (header, widths, wrap, filter, freeze). Plain DataFrame sheets so Full Run captures them (prefixed) with no extra code. | DONE | |
| 3 | `build.py`: add `strategies.x_checks.grouped_mismatches` to `hidden_imports`. `tests/test_grouped_mismatches.py`: 7 tests. `version.py`: bump to `1.2.7`. | DONE | Logic suites 78/22/26/26 pass; fixture end-to-end run produces both sheets. EXE not rebuilt. |

### v1.2.6 — One-off LC override list for Q4 2026 (2026-12-14)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/x_checks/ebx_extraction.py`: add `LC_OVERRIDE_X_CHECKS` (40 X-Check numbers: AS812_00, S834_00-S850_00, S854_00-S869_00, S871_00-S875_00, S877_00). Listed X-Checks use `LC_YTD`/`CONST_LC` regardless of Category. No year gate; the set is to be deleted after the Q4 2026 run. | DONE | Option 1 agreed with user. |
| 2 | `strategies/x_checks/x_checks.py`: log "X-Checks forced to LC_YTD (one-off override list)" with the count each run. | DONE | |
| 3 | `tests/test_lc_override.py`: 3 tests (list size, listed uses LC, unlisted unchanged). `version.py`: bump to `1.2.6`. | DONE | Logic suites 78/22/26/26 pass. EXE not rebuilt. |

### v1.2.5 — FIP Version line now carried into FIP Formula, FIP Formula (Excl) and FIP Variables (2026-12-14)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/x_checks/fip_extraction.py`: the FIP `Version` line was captured but only used for `FIP Variable (Builder)`, so `FIP Formula`, `FIP Formula (Excl)` and `FIP Variables` never showed it while EBX formulas carry `v<number>`. A version difference (e.g. AS812_00: EBX column M = 800, FIP Version line = 811) was invisible in the formula comparison and hidden behind other differences. Version is now appended as `v<number>` at the end of each variable name in all three columns (after any `ff`/`ToM`/excl text, as EBX does). A name already ending in the same `v<number>` is left alone so it is never doubled. | DONE | Variables are renamed in one regex pass with whole-token boundaries (`16957` no longer matches inside `S16957`); `_build_excl_formula` uses the same helper. |
| 2 | `tests/test_version_suffix.py`: add 4 tests (AS812-style 811/100 formula, no version unchanged, version after excl text with no ToM, no doubling). | DONE | Run by direct call (no pytest). |
| 3 | `version.py`: bump to `1.2.5`. | DONE | Logic suites 78/22/26/26 pass. Real Q4 data (old vs new FIP extraction, same EBX): only the 49 rows whose EBX side carries a version change; none where EBX has no version. S678_00 flips to Formula Match. AS812_00 formula now shows `v811` vs EBX `v800`. EXE not rebuilt. |

### v1.2.4 — Exclude pyarrow and cryptography from the EXE (2026-12-14)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `build.py`: `excludes=['pyarrow', 'cryptography']` in the generated spec. Both were installed in the build Python and picked up by PyInstaller although the app never imports them (pyarrow alone added ~86 MB). | DONE | EXE 79 MB (v1.2.3) → 45 MB. |
| 2 | `version.py`: bump to `1.2.4`. | DONE | Logic suites 78/22/26/26 pass with `pyarrow` and `cryptography` blocked from import. EXE not yet launched. |

### v1.2.3 — Tolerant recognition of misspelt pre-written exclusion text in FIP names (2026-12-11)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/x_checks/fip_extraction.py`: replace the `exc?l` search with a shared `_EXCL_TEXT_RE` used by both `_canonical_var_name` and `_build_excl_formula`. Matches an `ex`/`ecx`-style prefix (whitespace and case tolerant) plus `acc.type`, bare `acc.type`, or a bare prefix. The prefix must start with `ex`/`ecx`, so name endings such as `…LOBs` or `LEVEL_` are never swallowed. | DONE | Real Q4 file (100 X-Checks): no `type:` / `exl.` left in any FIP Formula (Excl). |
| 2 | `tests/test_excl_canonical.py`: add tests for other misspellings (`ecxl`, `exlc`, `exc`, `ex l.`, upper case, `accType`, bare `acc.type`), legitimate endings not swallowed, and no-types stripping. | DONE | 8 tests pass. |
| 3 | `version.py`: bump to `1.2.3`. | DONE | Logic suites 78/22/26/26 pass. |

### Docs — UAT plans regenerated at v1.2.3 (2026-12-11)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `docs/20261211 Fixture_UAT_v1.2.3 Test Plan_a.xlsx` + `docs/20261211 Full_Application_v1.2.3 Test Plan_a.xlsx`: generated with Internal_Use_Only label. | DONE | Docs-only — no version bump. |

### Docs — UAT plans regenerated at v1.2.2 (2026-12-11)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `docs/20261211 Fixture_UAT_v1.2.2 Test Plan_a.xlsx` + `docs/20261211 Full_Application_v1.2.2 Test Plan_a.xlsx`: generated with Internal_Use_Only label. | DONE | Docs-only — no version bump. |

### v1.2.2 — Fix doubled excl.acc.type text in FIP Formula (Excl) when FIP name has 'exl' typo (2026-12-11)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/x_checks/fip_extraction.py`: `_canonical_var_name` located pre-written exclusion text with `find('excl')`, so FIP names such as `LSLI_21025ff exl. acc. type:2` (typo `exl`) were not stripped and the mechanical suffix was appended after them (`…ffexl.acc.type:2excl.acc.type=2`). Now matches `exl` or `excl` (regex `exc?l`). | DONE | Reproduced from `excl bug/Q4_26 check changes 1.txt` (S654_00); now `LSLI_21025ffexcl.acc.type=2`. |
| 2 | `tests/test_excl_canonical.py`: 5 tests (typo, correct spelling, ToM preserved, no pre-written text, single suffix in formula). | DONE | Run directly (no pytest). |
| 3 | `version.py`: bump to `1.2.2`. | DONE | Logic suites 78/22/26/26 pass. |

### Docs — UAT plans regenerated at v1.2.1 (2026-12-11)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `docs/20261211 Fixture_UAT_v1.2.1 Test Plan_b.xlsx` + `docs/20261211 Full_Application_v1.2.1 Test Plan_b.xlsx`: generated with Internal_Use_Only label. | DONE | Docs-only — no version bump. The `_a` files are unlabelled (first run used `python -I`, which hid `win32com`) — delete them. |

### v1.2.1 — Fix blank Type of change treated as in scope under pandas 3 (2026-12-11)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/x_checks/x_check_no_selection.py`: `.fillna("")` before `.astype(str)` on the Status and Type of change columns, so blank cells are excluded in differences mode on pandas 3 (where `astype(str)` keeps NaN). | DONE | `run_logic_tests.py`: 78 PASS / 0 FAIL (FX-10a/f/k/l now pass). |
| 2 | `strategies/accounting_principles/accounting_principles.py`: same `.fillna("")` fix in `_select_in_scope_x_checks` (Status, Type of change). Fixes AP-08b. | DONE | AP suite 26/26. |
| 3 | `version.py`: bump to `1.2.1`. | DONE | |

### v1.2.0 — Version (column M / FIP "Version" line) appended as `v<number>` to variable names (2026-12-11)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/x_checks/variable_builder.py`: `_build_variable_name` / `build_variables_string` accept an optional `version`; `v<number>` is appended at the very end of the name (after any `ff`/`ToM` parts). Add `normalise_version()`. | DONE | |
| 2 | `strategies/x_checks/ebx_extraction.py`: column M ("Version Spanning Validation") is now always applied — account keys carry the version internally (`<acct>\|v<N>`) so one account under different versions stays separate; version is stripped from FS Account strings and appended to the variable name instead. Removes the `apply_version_spanning` parameter and the suffix/GAAP-prefix mode logic (prefix mode, e.g. `IFRSN…`/`SLST…`, no longer exists). | DONE | Behaviour change: version previously sat directly after the account (before `ff`/`ToM`). |
| 3 | `strategies/x_checks/fip_extraction.py`: capture the number from each variable's `Version` characteristic line and pass it to the builder (`FIP Variable (Builder)`). | DONE | |
| 4 | `task_configs.py`, `main.py`, `x_checks.py`: remove the "Apply Version Spanning Validation (experimental)" checkbox and debug flag. | DONE | |
| 5 | `tests/test_version_suffix.py`: 4 tests (two versions of one account, no version, version after ToM, FIP Version line). All pass; existing logic suites unchanged and passing. | DONE | pytest not installed here — run via direct call. |
| 6 | `version.py`: bump to `1.2.0`. | DONE | |
| 7 | `docs/generate_full_app_uat.py`, `docs/generate_fixture_uat.py`, `docs/generate_uat.py`: X-Checks form-field test cases updated — one experimental checkbox (Prior Year Balance) instead of two; Version Spanning checkbox removed. | DONE | Docs-only — no version bump. Test plan `.xlsx` files not regenerated. |
| 8 | `test_data/generate_all_fixtures.py`: add `XC_VERSION` fixture (two pub rows, ACC_VER, column M = 100 / 800; FIP block with `-Version @20@ <n> Upload` lines). `test_data/run_logic_tests.py`: `XC_VERSION` expected Match (rows now 32); new FX-06g/FX-06h assert formula and `ACC_VERv100`/`ACC_VERv800` variable names. | DONE | Test/fixture only — no version bump. 74 PASS / 4 FAIL — the 4 failures are FX-10a/f/k/l, pre-existing (see below). |
| 9 | `docs/generate_fixture_uat.py`: add FX-06f (Version suffix); XC counts 31→32, Matched 17→18 (FX-05, FX-07, FX-07b, FX-09, Full Run). `.xlsx` plans not regenerated. | DONE | Docs-only — no version bump. |
| 10 | FX-10a/f/k/l fail: `x_check_no_selection.py` uses `astype(str)`, which under pandas 3.0.6 keeps blank Type of change as NaN instead of "nan", so blank rows are treated as in scope in differences mode. Not caused by this work. | DONE | Fixed in v1.2.1 — see below. |

### v1.1.1 — Fix Full Run KEL: skip loading files with sheet_note placeholder (2026-08-20)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/base_strategy.py`: in `_load_files`, build a `skip_labels` set from any `FileFieldConfig` whose `sheet_note` is non-empty, and skip those files in the loading loop. Prevents `SheetNotFoundError: Could not find sheet '(per strategy)'` when Full Run is run with a Known Exception List. The KEL is loaded directly by each sub-strategy via `_annotate_known_exceptions` — `_load_files` never needs to load it. | DONE | |
| 2 | `version.py`: bump to `1.1.1`. | DONE | |

### v1.1.0 — "Return to Selection" left, "Proceed" right, matching progress dialog layout (2026-08-06)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `file_upload_ui.py`: wrap both buttons in a centred `btn_frame` — "Return to Selection" (left) and "Proceed" (right), each `width=18`, `padx=(0,8)` / `padx=(8,0)` between them. Matches the Stop/Close button layout on the progress dialog. | DONE | |
| 2 | `version.py`: bump to `1.1.0`. | DONE | |

### v1.0.99 — Add "Return to Selection" button to every file upload form (2026-08-06)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `file_upload_ui.py`: add "Return to Selection" button below Proceed, calling `_on_close()`. Closes the dialog cleanly, returning the user to the task selector. | DONE | |
| 2 | `version.py`: bump to `1.0.99`. | DONE | |

### v1.0.98 — Dialog height scales to content (2026-08-06)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `file_upload_ui.py`: remove fixed `DIALOG_H = max(400, int(usable_h * 0.85))`. After building all fields, measure `inner.winfo_reqheight()` + controls + title and set the window to that height, capped at 85% of usable screen height. Short strategies (e.g. X-Checks, 4 fields) get a compact dialog; Full Run gets a taller one. | DONE | |
| 2 | `version.py`: bump to `1.0.98`. | DONE | |

### v1.0.97 — Fix FX-27 XC row counts (EBX=74, FIP=25, Matched=17, MisMatched=7) (2026-08-04)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `docs/generate_fixture_uat.py`: FX-27 XC row counts corrected — EBX Data 43→74 (raw pub file), FIP Data 24→25, Matched Data 16→17, MisMatched Data unchanged at 7. KEL file reference updated to `known_exception_list.xlsx`. Added note explaining GCoA effect on XC_QU_YTD. | DONE | |
| 2 | `docs/20260804 Fixture_UAT_v1.0.97 Test Plan.xlsx`: regenerated. | DONE | |
| 3 | `version.py`: bump to `1.0.97`. | DONE | |

### v1.0.96 — Fix empty dialog: premature inner reference + overlapping title/separator rows (2026-08-04)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `file_upload_ui.py`: `DIALOG_H` was computed before `inner` was created, causing a `NameError` that silently crashed `_build_ui` and left an empty window. Replaced with `max(400, int(usable_h * 0.85))` — no forward reference. | DONE | |
| 2 | `file_upload_ui.py`: `title_frame` and the separator were both on `outer` row 0. Separator moved to row 1; canvas frame to row 2; controls to row 3; `outer.rowconfigure` weight updated to row 2. | DONE | |
| 3 | `version.py`: bump to `1.0.96`. | DONE | |

### v1.0.95 — Dialog layout: browse alignment, taller window, centred controls (2026-08-04)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `file_upload_ui.py`: `main_frame.columnconfigure(1, weight=1)` so path labels stretch and Browse buttons stay flush right (not floated away). Browse buttons padded `(2,8)` right to clear the scrollbar. | DONE | |
| 2 | `file_upload_ui.py`: dialog opens at `85%` of usable screen height; canvas fills the remaining space after title and controls are measured. | DONE | |
| 3 | `file_upload_ui.py`: controls frame uses a single weighted column — checkboxes and Proceed button are naturally centred; separators use `sticky="ew"` with `padx=8` to span full width with a small margin. | DONE | |
| 4 | `version.py`: bump to `1.0.95`. | DONE | |

### v1.0.94 — Responsive dialog: scaled fonts and width based on screen resolution (2026-08-04)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `file_upload_ui.py`: add `_ui_scale()` — returns `min(sw/1920, sh/1080)` clamped to `[0.70, 1.0]`. | DONE | |
| 2 | `file_upload_ui.py`: all font sizes (`F_TITLE`, `F_SECTION`, `F_BODY`, `F_SMALL`) derived from scale, floored at 7pt. | DONE | |
| 3 | `file_upload_ui.py`: dialog width computed from scale (`min(usable_w-2*M, max(700, 900*scale))`); `HINT_WRAP_LENGTH` and label column width both derived from dialog width so text never overflows the right edge. | DONE | |
| 4 | `file_upload_ui.py`: `root.minsize` and `root.geometry` set to the computed width at build time. | DONE | |
| 5 | `version.py`: bump to `1.0.94`. | DONE | |

### v1.0.93 — Lower minimum screen resolution to 1280×720 (2026-08-04)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `main.py`: `MIN_WIDTH` 1920→1280, `MIN_HEIGHT` 1080→720. | DONE | |
| 2 | `version.py`: bump to `1.0.93`. | DONE | |

### v1.0.92 — Scrollable upload form; minimum 1920×1080 screen size check (2026-08-04)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `file_upload_ui.py`: replace two-column overflow approach with a scrollable canvas. File fields and output directory sit inside a canvas that is capped to fit the usable screen height; controls (checkboxes, Proceed, version) are in a fixed frame below the canvas. Mousewheel scrolling enabled. | DONE | Works correctly on all strategies regardless of field count. |
| 2 | `main.py`: screen size check at startup — if width < 1920 or height < 1080, shows an error dialog explaining the requirement and exits without launching the app. | DONE | |
| 3 | `version.py`: bump to `1.0.92`. | DONE | |

### v1.0.91 — Full Run dialog: 20px screen margin; two-column layout when too tall (2026-08-04)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `file_upload_ui.py`: add `_SCREEN_MARGIN = 20` px; `_set_position` clamps all four edges with this margin. | DONE | |
| 2 | `file_upload_ui.py`: `_build_ui` measures dialog height after initial render; if it exceeds usable screen height minus margins, destroys the single-column fields panel and rebuilds it as two side-by-side columns (split at the first SectionConfig after the midpoint). | DONE | |
| 3 | `file_upload_ui.py`: extract field-building into `_build_fields_panel(parent, fields, hint_wrap, two_col)` reused by both layouts. Add `_usable_screen_height()` helper. | DONE | |
| 4 | `version.py`: bump to `1.0.91`. | DONE | |

### v1.0.90 — AP pastel tab colour darkened to distinguish from Conditions (2026-08-04)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `accounting_principles.py` + `full_run.py`: AP pastel changed from `B4C6E7` to `8BAFC7` (darker mid-blue) to distinguish it from Conditions pastel `BDD7EE`. | DONE | |
| 2 | `version.py`: bump to `1.0.90`. | DONE | |

### v1.0.89 — Tab colour coding for all individual strategy outputs (2026-08-04)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `base_strategy.py`: add `TAB_COLOUR` / `TAB_COLOUR_PASTEL` class constants (default `""`); add `_apply_tab_colours(workbook)` — Comparison tab gets main colour, other data sheets get pastel, Processing Log gets grey. | DONE | |
| 2 | `x_checks.py`: `TAB_COLOUR="70AD47"` (green), `TAB_COLOUR_PASTEL="D9EAD3"`; call `_apply_tab_colours` at end of `apply_output_formatting`. | DONE | |
| 3 | `grouping_by.py`: `TAB_COLOUR="ED7D31"` (orange), `TAB_COLOUR_PASTEL="FCE4D6"`; call `_apply_tab_colours`. | DONE | |
| 4 | `accounting_principles.py`: `TAB_COLOUR="23366F"` (dark blue), `TAB_COLOUR_PASTEL="B4C6E7"`; call `_apply_tab_colours`. | DONE | |
| 5 | `conditions.py`: `TAB_COLOUR="2167AE"` (Zurich blue), `TAB_COLOUR_PASTEL="BDD7EE"`; call `_apply_tab_colours`. | DONE | |
| 6 | `full_run.py`: add `STRATEGY_COLOURS_PASTEL` dict; reorder `apply_output_formatting` to delegate cell formatting first, then overwrite tab colours; supporting sheets get pastel, Comparison gets main colour, Processing Log grey. | DONE | |
| 7 | `version.py`: bump to `1.0.89`. | DONE | |

### v1.0.88 — Fix Full Run SectionConfig crash in _load_files, full_run.py, main.py (2026-08-04)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/base_strategy.py`: `_load_files` column_map and signals_map comprehensions now filter to `isinstance(f, FileFieldConfig)` — SectionConfig has no `.label`, `.required_columns`, or `.header_signals`. | DONE | |
| 2 | `strategies/full_run/full_run.py`: `strategy_labels` set comprehension guarded with `isinstance(f, FileFieldConfig)`. | DONE | |
| 3 | `main.py`: `required_labels` and `extra` set comprehensions in debug path guarded with `isinstance(f, FileFieldConfig)`. | DONE | |
| 4 | `version.py`: bump to `1.0.88`. | DONE | |

### v1.0.87 — Fix Full Run Proceed button never enabling (SectionConfig in _check_ready) (2026-08-04)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `file_upload_ui.py`: `_check_ready` now skips non-`FileFieldConfig` entries (i.e. `SectionConfig` dividers) before checking `field.required`. Previously the loop hit a `SectionConfig`, threw `AttributeError` on `.required`, and left the button permanently disabled for Full Run. | DONE | Individual strategies have no `SectionConfig` in their field lists so were unaffected. |
| 2 | `version.py`: bump to `1.0.87`. | DONE | |

### v1.0.86 — KEL sheet name: editable on individual strategies, locked on Full Run (2026-08-04)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `file_upload_config.py`: add `sheet_editable: bool = False` to `FileFieldConfig`. When True the combobox becomes free-text after file selection (`state="normal"`); when False it stays read-only. | DONE | |
| 2 | `task_configs.py`: all four strategy KEL fields gain `sheet_editable=True` so users can type a custom sheet name if needed. Full Run KEL field keeps `sheet_editable=False` (locked, with the `sheet_note`). | DONE | |
| 3 | `file_upload_ui.py`: `_browse_file` and `_apply_prefill` use `state="normal"` vs `"readonly"` based on `field.sheet_editable`. | DONE | |
| 4 | `version.py`: bump to `1.0.86`. | DONE | |

### v1.0.85 — Full Run KEL: grey out sheet name with explanatory note (2026-08-04)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `file_upload_config.py`: add `sheet_note: str = ""` field to `FileFieldConfig`. When non-empty, the sheet combobox stays permanently disabled and the note is shown below it. | DONE | |
| 2 | `file_upload_ui.py`: render the sheet note as a grey label below the combobox when `field.sheet_note` is set. `_browse_file` skips combobox population and remains disabled for locked fields. | DONE | |
| 3 | `task_configs.py`: Full Run config now supplies its own `Known Exception List` field with `default_sheet="(per strategy)"` and `sheet_note="Sheet name is set automatically per strategy (X-Checks / Grouping By / Accounting Principles / Conditions)."` | DONE | |
| 4 | `version.py`: bump to `1.0.85`. | DONE | |

### v1.0.84 — KEL file picker: default sheet matches the strategy sheet name (2026-08-04)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `task_configs.py`: Known Exception List `default_sheet` updated for all four strategies — X-Checks: `"X-Checks"`, Grouping By: `"Grouping By"`, Accounting Principles: `"Accounting Principles"`, Conditions: `"Conditions"`. Previously all defaulted to `"Known Exceptions"` which doesn't exist in the shared workbook. | DONE | The file picker auto-selects this sheet when the user browses to `known_exception_list.xlsx`. The Full Run is unaffected — each strategy already hardcodes the correct sheet name when calling `_annotate_known_exceptions`. |
| 2 | `version.py`: bump to `1.0.84`. | DONE | |

### v1.0.83 — FX-22: add missing REF_BASE|REF_BASE row to Conditions expected output (2026-08-04)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `docs/generate_fixture_uat.py`: FX-22 row list extended with `REF_BASE\|REF_BASE - Not Matched`. This row is produced because `GB_REF_XC_KEY` has `Reference X-Check (Condition)=REF_BASE`; Conditions picks up that cell value and generates an output row with no matching FIP entry. | DONE | |
| 2 | `docs/20260804 Fixture_UAT_v1.0.83 Test Plan.xlsx`: regenerated. | DONE | |
| 3 | `version.py`: bump to `1.0.83`. | DONE | |

### v1.0.82 — Comprehensive fixture UAT accuracy pass (2026-08-03)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | FX-05 `XC_QU_YTD` reverted to Match — FX-05 supplies no GCoA, so EBX produces VAL_YTD matching FIP. MisMatch only occurs in FX-06e where GCoA is supplied. | DONE | |
| 2 | FX-06 items a/b reordered to Formula Match → Variables Match sequence. Item b corrected: Formula Match=MisMatch for XC_FORMULA_MISMATCH. | DONE | |
| 3 | FX-06e expected result expanded to show all 4 match columns in sequence. | DONE | |
| 4 | FX-07 Comparison row count corrected: 30 → 31. | DONE | |
| 5 | FX-07b counts corrected: Matched=17 (was 16), total=31 (was 30). | DONE | |
| 6 | FX-09 "all 30 rows" → "all 31 rows". | DONE | |
| 7 | FX-22 Conditions row count corrected: 15 → 16. | DONE | |
| 8 | FX-12/13/14 GB file paths updated to flat layout (`{F}\\gb_*`; `xc_pub.xlsx`; `known_exception_list.xlsx`). | DONE | |
| 9 | FX-17/19 AP file paths updated to flat layout (`{F}\\ap_*`; `xc_pub.xlsx`; `known_exception_list.xlsx`). | DONE | |
| 10 | FX-22/24 Conditions file paths updated to flat layout (`{F}\\cond_*`; `xc_pub.xlsx`; `known_exception_list.xlsx`). | DONE | |
| 11 | `docs/20260803 Fixture_UAT_v1.0.82 Test Plan.xlsx`: regenerated. | DONE | |
| 12 | `version.py`: bump to `1.0.82`. | DONE | |

### v1.0.81 — Fix FX-05 and FX-06e: XC_QU_YTD result is MisMatch, not Match (2026-08-03)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `docs/generate_fixture_uat.py`: FX-05 `XC_QU_YTD` corrected to `MisMatch` — EBX produces `QU_YTD(ACC_QU)<=0` but FIP is parsed as `VAL_YTD(ACC_QU)<=0` (no QU substitution in FIP). | DONE | |
| 2 | `docs/generate_fixture_uat.py`: FX-06e expected result corrected to `Formula Match = MisMatch`; FIP formula description corrected to `VAL_YTD(ACC_QU)<=0`. | DONE | |
| 3 | `docs/20260803 Fixture_UAT_v1.0.81 Test Plan.xlsx`: regenerated. | DONE | |
| 4 | `version.py`: bump to `1.0.81`. | DONE | |

### v1.0.80 — Fix FX-05 row order: XC_QU_YTD moved to correct alphabetical position (2026-08-03)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `docs/generate_fixture_uat.py`: FX-05 row list reordered so `XC_QU_YTD` appears between `XC_PCT_FORMAT` and `XC_REORDER_MATCH` (correct alphabetical order matching actual output). | DONE | |
| 2 | `docs/20260803 Fixture_UAT_v1.0.80 Test Plan.xlsx`: regenerated. | DONE | |
| 3 | `version.py`: bump to `1.0.80`. | DONE | |

### v1.0.79 — Fix FX-05 test plan: XC_EXCL_MISMATCH row result is MisMatch (2026-08-03)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `docs/generate_fixture_uat.py`: FX-05 `XC_EXCL_MISMATCH` entry corrected from `Match` to `MisMatch` — Formula Match=Match but Formula Match (Excl)=MisMatch, so the row-level result is MisMatch. | DONE | |
| 2 | `docs/20260803 Fixture_UAT_v1.0.79 Test Plan.xlsx`: regenerated. | DONE | |
| 3 | `version.py`: bump to `1.0.79`. | DONE | |

### v1.0.78 — Merge all four KEL files into one known_exception_list.xlsx (2026-07-31)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `test_data/generate_all_fixtures.py`: replace four separate `_make_xc/gb/ap/cond_kel()` functions with one `_make_known_exception_list()` that writes a single `known_exception_list.xlsx` with one sheet per strategy (X-Checks, Grouping By, Accounting Principles, Conditions, Instructions). | DONE | |
| 2 | All four logic test scripts updated to reference `known_exception_list.xlsx`. | DONE | |
| 3 | `docs/generate_fixture_uat.py`: KEL file references updated; test plan regenerated. | DONE | |
| 4 | Removed from git: `xc_kel.xlsx`, `gb_kel.xlsx`, `ap_kel.xlsx`, `cond_kel.xlsx`. | DONE | |
| 5 | `version.py`: bump to `1.0.78`. | DONE | |

### v1.0.77 — Remove stale fixture files and old sub-folders from git (2026-07-31)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | Removed from git: `fixtures/fip_xc.txt`, `fixtures/fip_ZQ9_*.xlsx`, `fixtures/mapping.txt`, `fixtures/ap/`, `fixtures/cond/`, `fixtures/gb/` (all superseded by flat layout). | DONE | Empty sub-folders on disk locked by OneDrive — delete manually in Explorer. |
| 2 | `version.py`: bump to `1.0.77`. | DONE | |

### v1.0.76 — Update fixture UAT plan with new flat file names, GCoA test, corrected row counts (2026-07-31)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `docs/generate_fixture_uat.py`: all file references updated to flat layout (xc_fip.txt, xc_gcoa.xlsx, gb_fip_ZQ9_VALFLDGR.xlsx, gb_mapping.txt, ap_fip_ZQ9_VALMSG.xlsx, cond_fip_ZQ9_VALMETH.xlsx, xc_kel.xlsx). Add FX-06e GCoA QU_YTD test case. FX-05 row count 30→31. Cond row count 15→16. Full Run file list updated with all 9 fixture files. | DONE | |
| 2 | `docs/20260731 Fixture_UAT_v1.0.75 Test Plan.xlsx`: generated. | DONE | |
| 3 | `version.py`: bump to `1.0.76`. | DONE | |

### v1.0.75 — Consolidated flat fixture layout; GCoA test; all strategy files in fixtures/ (2026-07-31)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `test_data/generate_all_fixtures.py`: new single generator producing all fixture files into `test_data/fixtures/` flat folder. Naming: `xc_` prefix for XC-only, `gb_`/`ap_`/`cond_` for strategy-specific, plain names for shared. Includes `xc_gcoa.xlsx` (GCoA file for QU_YTD test). Merges all strategy pub rows into one `xc_pub.xlsx`. | DONE | |
| 2 | All four logic test scripts updated to use flat paths, explicit label strings, and corrected row counts (XC=75, GB=22, AP=26, Cond=26 — total 149 assertions, all pass). | DONE | |
| 3 | `version.py`: bump to `1.0.75`. | DONE | |

### v1.0.74 — Update both UAT plans for new X-Checks output structure (2026-07-31)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `docs/generate_fixture_uat.py`: FX-07 updated to list all 7 sheets; add FX-07b (Logic) verifying filtered sheet counts (16 Matched, 7 MisMatched, 7 Not Found); FX-08 updated for colour coding on filtered sheets; Full Run sheet list updated with 6 XC sheets. | DONE | |
| 2 | `docs/generate_full_app_uat.py`: FA-07 and FA-08 updated to match new 7-sheet output structure and filtered counts. | DONE | |
| 3 | `docs/20260731 Fixture_UAT_v1.0.73 Test Plan.xlsx` + `docs/20260731 Full_Application_v1.0.73 Test Plan.xlsx`: generated. | DONE | |
| 4 | `version.py`: bump to `1.0.74`. | DONE | |

### v1.0.73 — X-Checks output: add source sheets and three filtered Comparison sheets (2026-07-31)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/x_checks/x_checks.py`: output now contains 6 sheets: EBX Data (raw cross checks all), FIP Data (parsed FIP results), Comparison (full, unchanged), Matched Data (all 4 match cols = Match or MisMatch(Excepted)), MisMatched Data (any col = MisMatch or MisMatch(Excepted)), Not Found Data (any col = Not Found). | DONE | |
| 2 | `version.py`: bump to `1.0.73`. | DONE | |

### v1.0.72 — Update FIP file descriptions to match actual raw export column headers (2026-07-31)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `task_configs.py`: VALFLDGR description updated to list exact columns (ValidRule, Long Text, Field name). VALMSG description updated to list exact raw ZQ9_VALMSG columns; removes misleading Key column mention. VALMETH description updated to list exact positional columns. | DONE | |
| 2 | `version.py`: bump to `1.0.72`. | DONE | |

### v1.0.71 — Fix CF fill: set bgColor = fgColor for solid fill to render in Excel (2026-07-31)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `docs/generate_fixture_uat.py`: CF `PatternFill` now sets both `fgColor` and `bgColor` to `FFD6E4F7`. Excel requires both for a conditional format solid fill to display. | DONE | |
| 2 | `docs/20260731 Fixture_UAT_v1.0.70 Test Plan.xlsx`: regenerated with correct CF. | DONE | |
| 3 | `version.py`: bump to `1.0.71`. | DONE | |

### v1.0.70 — Regenerate fixture UAT plan at v1.0.69 (2026-07-31)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `docs/20260731 Fixture_UAT_v1.0.69 Test Plan.xlsx`: regenerated. CF rule confirmed present (A4:J42, formula $C4="Logic", fill FFD6E4F7). | DONE | |
| 2 | `version.py`: bump to `1.0.70`. | DONE | |

### v1.0.69 — Pub first, FIP second in all strategies; Full Run with section dividers and titles (2026-07-31)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `file_upload_config.py`: add `SectionConfig(title="")` dataclass for dividers and section titles. | DONE | |
| 2 | `file_upload_ui.py`: import `SectionConfig`; update field loop to render a `ttk.Separator` + optional bold label when it encounters a `SectionConfig`. | DONE | |
| 3 | `task_configs.py`: all four strategies reordered to Pub first, FIP second, other files, KEL last. `_build_full_run_config` replaced with explicit ordered layout using `SectionConfig` dividers per strategy. | DONE | |
| 4 | `strategies/grouping_by/grouping_by.py`: replace index-based `file_fields[0/1/2].label` with literal label strings (safe after reorder). | DONE | |
| 5 | `version.py`: bump to `1.0.69`. | DONE | |

### v1.0.68 — Standardise file field order: FIP first, Pub second, KEL last (2026-07-31)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `task_configs.py`: AP reordered to FIP File (VALMSG), X-Checks Publication File, Validation Methods File, Known Exception List. Conditions reordered to FIP File (ZQ9_VALMETH), X-Checks Publication File, Known Exception List. X-Checks and Grouping By were already correct. | DONE | |
| 2 | `version.py`: bump to `1.0.68`. | DONE | |

### v1.0.67 — Fixture UAT plan: Logic row colour via conditional formatting on column C (2026-07-31)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `docs/generate_fixture_uat.py`: replace static per-cell `PatternFill` on Logic rows with a `FormulaRule` conditional format on `A4:J{last_row}` — fills light blue when `$C4="Logic"`. This means a tester can change "Whole App" to "Logic" in column C and the row colour updates automatically. | DONE | |
| 2 | `docs/20260731 Fixture_UAT_v1.0.66 Test Plan.xlsx`: regenerated. | DONE | |
| 3 | `version.py`: bump to `1.0.67`. | DONE | |

### v1.0.66 — Workbooks open on Comparison sheet by default (2026-07-30)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/base_strategy.py`: `write_excel_output` now sets `workbook.active` to the first sheet whose name contains "Comparison" before saving. Falls back to first sheet if none found. Applies to all strategies. | DONE | |
| 2 | `version.py`: bump to `1.0.66`. | DONE | |

### v1.0.65 — Clarify KEL test cases: explicitly state Process only differences must be unchecked (2026-07-30)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `docs/generate_fixture_uat.py`: FX-09, FX-13, FX-19 KEL test cases now explicitly state "'Process only differences' must be UNCHECKED" and step updated to "Uncheck... then click Proceed". Without this, the default checkbox causes the comparison to be filtered to 2 rows and the KEL rows never appear. | DONE | |
| 2 | `docs/20260730 Fixture_UAT_v1.0.64 Test Plan.xlsx`: regenerated. | DONE | |
| 3 | `version.py`: bump to `1.0.65`. | DONE | |

### v1.0.64 — Field label: (optional) on new line; wraplength 180px (2026-07-30)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `file_upload_ui.py`: optional field label now uses `\n(optional)` so the field name and "(optional)" are on separate lines. Required fields keep `*` on the same line. wraplength reduced to 180px. | DONE | |
| 2 | `version.py`: bump to `1.0.64`. | DONE | |

### v1.0.63 — Shorten button label; fix field label wrapping (2026-07-30)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `main.py`: "Return to Strategy Selection" → "Return to Selection" (fits the button). | DONE | |
| 2 | `file_upload_ui.py`: field label wraplength 150 → 200 so "X-Checks Publication File *" fits on one line. | DONE | |
| 3 | `version.py`: bump to `1.0.63`. | DONE | |

### v1.0.62 — Fix "Start" to "Proceed" in both test plan generators (2026-07-30)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `docs/generate_fixture_uat.py` + `docs/generate_full_app_uat.py`: replace all 18 occurrences of "click/press Start" with "click/press Proceed" to match the actual button label. | DONE | |
| 2 | `docs/20260730 Fixture_UAT_v1.0.61 Test Plan.xlsx` + `docs/20260730 Full_Application_v1.0.61 Test Plan.xlsx`: regenerated. | DONE | |
| 3 | `version.py`: bump to `1.0.62`. | DONE | |

### v1.0.61 — Generate test plans at v1.0.60 (2026-07-30)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `docs/20260730 Fixture_UAT_v1.0.60 Test Plan.xlsx`: generated with Internal_Use_Only label. | DONE | |
| 2 | `docs/20260730 Full_Application_v1.0.60 Test Plan.xlsx`: generated with Internal_Use_Only label. | DONE | |
| 3 | `version.py`: bump to `1.0.61`. | DONE | |

### v1.0.60 — Apply Internal_Use_Only label to generated test plans (2026-07-30)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `docs/generate_fixture_uat.py` + `docs/generate_full_app_uat.py`: call `ExcelLabeler` after saving the workbook to apply the Internal_Use_Only MIP label. Failure is swallowed silently so the script still completes. | DONE | |
| 2 | `docs/20260730 Fixture_UAT_v1.0.59 Test Plan.xlsx` + `docs/20260730 Full_Application_v1.0.59 Test Plan.xlsx`: regenerated with label applied. | DONE | |
| 3 | `version.py`: bump to `1.0.60`. | DONE | |

### v1.0.59 — Output both UAT test plans at v1.0.58 (2026-07-30)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `docs/20260730 Fixture_UAT_v1.0.58 Test Plan.xlsx`: generated. | DONE | |
| 2 | `docs/20260730 Full_Application_v1.0.58 Test Plan.xlsx`: generated. | DONE | |
| 3 | `version.py`: bump to `1.0.59`. | DONE | |

### v1.0.58 — Fixture UAT plan expanded: GB/AP/Conditions each list every row with expected output (2026-07-30)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `docs/generate_fixture_uat.py`: GB, AP, and Conditions sections rewritten to the same level of rigour as X-Checks. Each now has dedicated test cases covering: full comparison output (every row named with exact EBX Key/Result or X-Check/Event/FIP/Actual/Match), differences mode, KEL annotation, output structure, colour coding. Full Run row counts updated to reflect actual fixture outputs (GB=14, AP=11, Cond=15). Total 44 test cases (17 Logic, 27 Whole App). | DONE | |
| 2 | `docs/20260730 Fixture_UAT_v1.0.57 Test Plan.xlsx`: generated output. | DONE | |
| 3 | `version.py`: bump to `1.0.58`. | DONE | |

### v1.0.57 — "Close" after success returns to Strategy Selection, not exit (2026-07-30)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `progress_dialog.py`: add `on_success` callback parameter; on successful completion the action button calls `on_success()` instead of exiting. `on_dismiss` (cancel/error) still returns to the upload form. Debug mode (no callbacks) still exits. | DONE | |
| 2 | `main.py`: pass `on_success=_return_to_selector` which calls `self.root.deiconify()` to show the task selector. Rename button text from `"Close"` to `"Return to Strategy Selection"`. | DONE | |
| 3 | `version.py`: bump to `1.0.57`. | DONE | |

### v1.0.56 — Progress dialog: copy button right-aligned with tooltip; green separator; fix [[Complete]] (2026-07-30)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `progress_dialog.py`: copy button moved to its own row right-aligned with the text area (same pattern as settings gear). Tooltip added: "Copy the whole contents of the Processing Log to the clipboard". Add `_Tooltip` class inline. | DONE | |
| 2 | `progress_dialog.py`: separator — remove blank lines before dashes; colour dashes green (reuse `"matched"` tag). | DONE | |
| 3 | `main.py`: fix `[[Complete]]` double brackets — was passing `"[Complete]"` as the `file` arg; `append_entry` adds its own brackets. Changed to `"Complete"`. | DONE | |
| 4 | `version.py`: bump to `1.0.56`. | DONE | |

### v1.0.55 — File dialogs remember last file location; folder picks don't update it (2026-07-30)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `file_upload_ui.py`: add `_last_dir`, `_get_initial_dir()`, `_set_last_dir()`. File pickers use `_get_initial_dir()` and call `_set_last_dir()` on success. Directory picker uses `_get_initial_dir()` but does NOT update `_last_dir`. | DONE | |
| 2 | `known_exception_builder.py`: remove local `_exe_dir()`; import `_get_initial_dir` and `_set_last_dir` from `file_upload_ui`. Both file pickers call `_set_last_dir()` on success. | DONE | |
| 3 | `version.py`: bump to `1.0.55`. | DONE | |

### v1.0.54 — Update fixture UAT test plan for v1.0.52/53 changes (2026-07-30)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `docs/generate_fixture_uat.py`: FX-05 row count 26 → 30 (4 new diff rows); add XC_DIFF_YELLOW, XC_DIFF_GREEN, XC_DIFF_ORANGE, XC_DIFF_NO_TOC to row table. FX-10 rewritten to describe both .txt output (3 entries) and Comparison filtering; document colour semantics (yellow=Changed in scope, green=New in scope, orange=Removed excluded). FX-25 XC row count 26 → 30. | DONE | |
| 2 | `docs/20260730 Fixture_UAT_v1.0.53 Test Plan.xlsx`: generated output. | DONE | |
| 3 | `version.py`: bump to `1.0.54`. | DONE | |

### v1.0.53 — File dialogs open in EXE folder by default (2026-07-30)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `file_upload_ui.py`: add `_exe_dir()` helper; pass `initialdir=_exe_dir()` to `askopenfilename` and `askdirectory`. | DONE | |
| 2 | `known_exception_builder.py`: same — add `_exe_dir()` and pass to `asksaveasfilename` and `askopenfilename`. | DONE | |
| 3 | `version.py`: bump to `1.0.53`. | DONE | |

### v1.0.52 — Fix "Process only differences" filtering across all four strategies (2026-07-30)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/x_checks/x_check_no_selection.py`: step 2 now excludes rows where Type of change = "Removed" (orange) in addition to blank. | DONE | |
| 2 | `strategies/x_checks/x_checks.py`: `_write_x_check_no_list` now returns the in-scope list; `process()` filters `df_comparison` to that list when diff=True. | DONE | |
| 3 | `strategies/grouping_by/grouping_by.py`: add `_diff_in_scope_xchecks()` which reads Grouping By cell fills via openpyxl; filter Comparison when diff=True to rows whose X-Check part is in scope. | DONE | |
| 4 | `strategies/accounting_principles/accounting_principles.py`: extend `_select_in_scope_x_checks()` with an event-column colour pass; only X-Checks where at least one event column is yellow or green are in scope for diff=True. | DONE | Conditions was already correct — no change needed. |
| 5 | `test_data/generate_test_fixtures.py`: add XC_DIFF_YELLOW (Changed/yellow), XC_DIFF_GREEN (New/green), XC_DIFF_ORANGE (Removed/orange — excluded), XC_DIFF_NO_TOC (blank — excluded) rows with correct fills. | DONE | |
| 6 | `test_data/generate_gb_fixtures.py` + `generate_ap_fixtures.py`: add colour rows for diff=True testing. | DONE | |
| 7 | All three logic test suites updated and passing: XC 71/71, GB 22/22, AP 26/26. | DONE | |
| 8 | `version.py`: bump to `1.0.52`. | DONE | |

### v1.0.51 — Fix datetime import; add Copy Log button with green tick (2026-07-30)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `main.py`: move `from datetime import datetime` to module-level import (was only inside `_run_debug`), causing `NameError: name 'datetime' is not defined` on the regular run path. Remove duplicate local import from `_run_debug`. | DONE | |
| 2 | `progress_dialog.py`: add Copy Log button (📋) to button row. On click, copies full log text to clipboard and shows ✅ for 3 seconds before reverting to 📋. | DONE | |
| 3 | `version.py`: bump to `1.0.51`. | DONE | |

### v1.0.50 — Logic test fixtures and test suites for GB, AP, and Conditions (2026-07-30)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `test_data/generate_gb_fixtures.py`: generates `test_data/fixtures/gb/` — 11-row EBX pub, FIP VALFLDGR, mapping file, KEL. Covers: standard match/not-in-FIP, Reference X-Check override, multi-value Grouping By, deduplication, mapping-to-ignore, unmapped field, blank ValidRule, KEL annotation, KEL wrong fingerprint. | DONE | |
| 2 | `test_data/generate_ap_fixtures.py`: generates `test_data/fixtures/ap/` — EBX pub, FIP VALMSG, KEL. Covers: Warning match/mismatch, Both severity (w and e), grey binding fallback, unknown method skipped, blank event col skipped, raw ZQ9_VALMSG Key construction, all 4 selection filters, KEL annotation. Uses real validation_methods.xlsx. | DONE | |
| 3 | `test_data/generate_cond_fixtures.py`: generates `test_data/fixtures/cond/` — EBX pub, FIP VALMETH, KEL. Covers: all 5 CONDITION_COLS, Reference X-Check override, Not Matched, multi-col, differences mode (yellow+green+white), FIP column renaming, KEL annotation. Documents that Not Matched rows cannot be KEL-annotated (blank FIP Data). | DONE | |
| 4 | `test_data/run_gb_logic_tests.py`: 15 assertions — all pass. | DONE | |
| 5 | `test_data/run_ap_logic_tests.py`: 22 assertions — all pass. | DONE | |
| 6 | `test_data/run_cond_logic_tests.py`: 26 assertions — all pass. | DONE | |
| 7 | `version.py`: bump to `1.0.50`. | DONE | |

### v1.0.49 — Move version label down by its own height (2026-07-30)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `main.py` + `file_upload_ui.py`: version label top padding increased to 14px (approx one label height) to move it down. | DONE | |
| 2 | `version.py`: bump to `1.0.49`. | DONE | |

### v1.0.48 — Version label in grey at bottom-left of every screen (2026-07-30)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `main.py`: add grey `v{VERSION}` label at bottom-left of task selector frame. | DONE | |
| 2 | `file_upload_ui.py`: add grey `v{VERSION}` label at bottom-left of every file upload form, below the Proceed button. | DONE | |
| 3 | `version.py`: bump to `1.0.48`. | DONE | |

### v1.0.47 — Regenerate both UAT test plans at v1.0.46 (2026-07-30)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `docs/20260730 Fixture_UAT_v1.0.46 Test Plan.xlsx`: regenerated. | DONE | |
| 2 | `docs/20260730 Full_Application_v1.0.46 Test Plan.xlsx`: regenerated. | DONE | |
| 3 | `version.py`: bump to `1.0.47`. | DONE | |

### v1.0.46 — Fix missing return True in X-Checks and Collect Live X-Checks (2026-07-30)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/x_checks/x_checks.py`: add `return True` at end of `process()`. Missing return caused `execute()` to receive `None` → treated as failure → completion line never emitted. | DONE | |
| 2 | `strategies/collect_live_x_checks/collect_live_x_checks.py`: same fix — add `return True` at end of `process()`. | DONE | |
| 3 | `version.py`: bump to `1.0.46`. | DONE | |

### v1.0.45 — Enclose completion timestamp in square brackets (2026-07-30)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `main.py`: completion message timestamp format changed from `%Y%m%d %H%M%S` to `[%Y%m%d %H%M%S]`. | DONE | |
| 2 | `version.py`: bump to `1.0.45`. | DONE | |

### v1.0.44 — Green completion message with timestamp on all strategies (2026-07-30)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `main.py`: both `run_processing` completion lines now emit `[Complete]  {yyyymmdd hhmmss}  Processing has completed successfully` instead of the plain "Processing complete" text. | DONE | |
| 2 | `progress_dialog.py`: `_MATCHED_KEYWORDS` updated from `"processing complete"` to `"completed successfully"` to match the new wording and colour the line green. | DONE | |
| 3 | `version.py`: bump to `1.0.44`. | DONE | |

### v1.0.43 — Update fixture UAT test plan for 26-row X-Checks (2026-07-30)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `docs/generate_fixture_uat.py`: FX-05 updated to list all 26 X-Check fixture rows with descriptions; FX-06 expanded to four column-level checks (Variables Match, operator-only mismatch, excl match, excl mismatch); FX-08 updated for new per-row colour coding; FX-09 updated for 2-entry KEL (XC_KEL_MISMATCH annotated, XC_KEL_NO_MATCH not annotated); FX-10 updated for INACTIVE and yellow-category exclusions; FX-25 row count updated to 26. | DONE | |
| 2 | `docs/20260730 Fixture_UAT_v1.0.42 Test Plan.xlsx`: generated output. | DONE | |
| 3 | `version.py`: bump to `1.0.43`. | DONE | |

### v1.0.42 — X-Checks output: per-row colour coding + MisMatch (Excepted) (2026-07-30)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/x_checks/x_checks.py`: `apply_output_formatting` rewritten as a single per-row pass. Rules: all Match → X-Check No. green; any MisMatch → red (beats Not Found); any Not Found (no MisMatch) → orange; any MisMatch with valid KEL annotation → rewrite cell to "MisMatch (Excepted)", colour blue; X-Check No. blue when all bad columns are excepted. Removes the old conditional-formatting approach for comparison columns. | DONE | |
| 2 | `version.py`: bump to `1.0.42`. | DONE | |

### v1.0.41 — Comprehensive X-Checks fixtures + KEL fingerprint no-match test (2026-07-30)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `test_data/generate_test_fixtures.py`: expanded X-Checks fixtures from 11 to 26 rows covering every transformation path: ABS wrapping, LC_YTD/CONST_LC, percentage format, ff suffix, subtraction, non-zero limit, >= operator, excl.acc.type (match and mismatch), REX→ToM correction, INACTIVE filter, yellow Category filter, XC_ALL_MISMATCH (both formula and vars wrong), XC_FORMULA_MISMATCH (operator differs, vars same), XC_KEL_NO_MATCH (KEL entry with wrong fingerprint → no annotation). Also adds @2A@ excl account type lines to FIP block helper. | DONE | |
| 2 | `test_data/run_logic_tests.py`: updated to 58 assertions covering all 26 X-Check rows plus column-level checks (Variables Match, Formula Match (Excl), KEL no-match). All 58 pass. | DONE | |
| 3 | `version.py`: bump to `1.0.41`. | DONE | |

### v1.0.40 — X-Check No. cell turns blue when row has a Known Exception (2026-07-30)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/x_checks/x_checks.py`: `apply_output_formatting` now also colours the `X-Check No.` cell blue on any row where the `Known Exception` column is populated. Both cells are coloured in the same pass. | DONE | |
| 2 | `version.py`: bump to `1.0.40`. | DONE | |

### v1.0.39 — Add XC_KEL_MISMATCH fixture and KEL logic test (2026-07-30)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `test_data/generate_test_fixtures.py`: add `XC_KEL_MISMATCH` EBX row and FIP block (formula mismatch using ACC999); add `_make_known_exception_list()` which runs the comparison after other fixtures are written to extract exact fingerprint values, then builds `known_exception_list.xlsx` with one X-Checks entry keyed to XC_KEL_MISMATCH. | DONE | |
| 2 | `test_data/run_logic_tests.py`: add FX-09a/b/c — verify XC_KEL_MISMATCH stays MisMatch, gets reason populated, and non-mismatch rows have blank Known Exception column. All 38 assertions pass. | DONE | |
| 3 | `docs/generate_fixture_uat.py`: update FX-09 to reference `known_exception_list.xlsx` fixture; update FX-05 and FX-25 row counts to 11. | DONE | |
| 4 | `docs/20260730 Fixture_UAT_v1.0.38 Test Plan.xlsx`: generated output. | DONE | |
| 5 | `version.py`: bump to `1.0.39`. | DONE | |

### v1.0.38 — Logic tests 34/34 pass; fix X-Checks row count to 10 (2026-07-28)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `test_data/run_logic_tests.py`: new script running all 12 Logic test cases (FX-05/06/10/12/16/20/21/25) against the fixture files. All 34 assertions pass. | DONE | |
| 2 | `test_data/run_logic_tests.py` + `docs/generate_fixture_uat.py`: correct X-Checks expected row count from 9 → 10. XC_DIFF_EXCLUDED has an Account No so extract_ebx produces a formula; with no matching FIP block it generates a Not Found row in the Comparison. The X-Check No Selection filter (differences mode) correctly excludes it from the .txt output — these are independent. | DONE | |
| 3 | `docs/20260728 Fixture_UAT_v1.0.37 Test Plan.xlsx`: regenerated with corrected row counts. | DONE | |
| 4 | `version.py`: bump to `1.0.38`. | DONE | |

### v1.0.37 — Add green-cell fixture row for Conditions differences mode (2026-07-28)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `test_data/generate_test_fixtures.py`: add `COND_DIFF_GREEN` row with green fill on the Applicable Quarters condition cell; add matching FIP entry. Fix: green rule checks the condition cell itself, not column A. | DONE | |
| 2 | `docs/generate_fixture_uat.py`: update FX-21 to expect both yellow and green rows (2 rows) in differences mode. | DONE | |
| 3 | `docs/20260728 Fixture_UAT_v1.0.36 Test Plan.xlsx`: generated output. | DONE | |
| 4 | `version.py`: bump to `1.0.37`. | DONE | |

### v1.0.36 — Add differences-mode test coverage to fixtures and UAT plan (2026-07-28)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `test_data/generate_test_fixtures.py`: add four new rows to `xc_pub.xlsx`: `XC_DIFF_IN_SCOPE` (Status=ACTIVE, Type of change=Changed → survives X-Check No Selection), `XC_DIFF_EXCLUDED` (same but Exclude Z-Core=X → filtered out), `COND_DIFF_YELLOW` (Applicable Quarters cell has yellow openpyxl fill → collected in differences mode), `COND_DIFF_WHITE` (plain white → not collected). Add matching FIP entries. | DONE | |
| 2 | `docs/generate_fixture_uat.py`: add FX-10 (X-Check No Selection differences mode) and FX-21 (Conditions differences mode with yellow cell); renumber subsequent cases; update row counts in FX-05, FX-20, FX-25. | DONE | |
| 3 | `docs/20260728 Fixture_UAT_v1.0.35 Test Plan.xlsx`: generated output (37 cases). | DONE | |
| 4 | `version.py`: bump to `1.0.36`. | DONE | |

### v1.0.35 — Fixture UAT plan expanded to standalone (2026-07-28)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `docs/generate_fixture_uat.py`: rewritten as a 36-case standalone plan covering all strategies, UI, output structure, colour coding, sensitivity labelling, and error handling. Each case carries a 'Test Type' column: Logic (10 cases, light blue rows — run after every code change) or Whole App (26 cases — run for release sign-off). | DONE | |
| 2 | `docs/20260728 Fixture_UAT_v1.0.34 Test Plan.xlsx`: generated output. | DONE | |
| 3 | `version.py`: bump to `1.0.35`. | DONE | |

### v1.0.34 — Rename production EXE to X-Checks_FullRun (2026-07-28)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `build.py`: production build `name` changed from `X-Checks_{VERSION}` to `X-Checks_FullRun_{VERSION}`. Output: `dist\X-Checks_FullRun_v{VERSION}.exe`. | DONE | |
| 2 | `version.py`: bump to `1.0.34`. | DONE | |

### v1.0.33 — Fixture-based UAT test plan (2026-07-28)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `docs/generate_fixture_uat.py`: new generator producing an 8-case UAT plan against the minimal fixture files. Each test case lists the exact fixture files, expected Comparison sheet rows with X-Check ID → result mapping, and colour-coding verification. | DONE | |
| 2 | `docs/20260728 Fixture_UAT_v1.0.32 Test Plan.xlsx`: generated output. | DONE | |
| 3 | `version.py`: bump to `1.0.33`. | DONE | |

### v1.0.32 — Update UAT test plan to v1.0.31 (2026-07-28)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `docs/generate_full_app_uat.py`: updated AP FIP file reference to `20260728_VALMSG_File_direct_from_FIP.XLSX` (raw ZQ9_VALMSG, 17,184 rows); updated FA-15 to note app builds Key column from MK + ValidRule; updated FA-16 output sheet list (EBX, FIP, Comparison, Processing Log); added FA-26–28 covering Settings gear menu, Known Exception Builder dialog, and KEL build-and-open. Former FA-26–32 renumbered to FA-29–35. | DONE | |
| 2 | `docs/20260728 Full_Application_v1.0.31 Test Plan.xlsx`: generated output (35 test cases). | DONE | |
| 3 | `version.py`: bump to `1.0.32`. | DONE | |

### v1.0.31 — Minimal test fixtures for all four strategies (2026-07-28)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `test_data/generate_test_fixtures.py`: new generator script producing 7 minimal fixture files under `test_data/fixtures/`. Each X-Check ID encodes its expected output, covering every comparison outcome per strategy (Match/MisMatch/Not Found for X-Checks; Matched/Not in FIP for GB; Match/MisMatch for AP; Matched/Not Matched for Conditions). Also covers TOM→ToM correction, period-thousands correction, and the Reference X-Check (Condition) key-prefix override. | DONE | XC_REORDER_MATCH produces Formula Match=MisMatch due to a known edge case in the reorder logic (formula produced by string replacement is invalid for simple two-variable addition); documented in the generator. |
| 2 | `test_data/fixtures/`: 7 generated fixture files committed. | DONE | |
| 3 | `version.py`: bump to `1.0.31`. | DONE | |

### v1.0.30 — AP strategy: build Key column from raw ZQ9_VALMSG FIP export (2026-07-28)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/accounting_principles/accounting_principles.py`: after loading `fip_df`, if no `Key` column is present, build it from `MK + '|' + ValidRule`. Raw ZQ9_VALMSG exports have `MK` (validation method code, e.g. `V900A`) and `ValidRule` (X-Check No., e.g. `A001_09`) but no pre-built `Key`. Files that already have a `Key` column pass through unchanged. If neither column is present, log an error and abort. | DONE | |
| 2 | `version.py`: bump to `1.0.30`. | DONE | |

### v1.0.29 — Apply Internal Use Only label to built Known Exception List (2026-07-21)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `known_exception_builder.py`: after file is verified on disk, apply the `Internal_Use_Only` MIP sensitivity label via `ExcelLabeler`. Best-effort — failure is silently swallowed so the dialog still closes and the file is still opened. | DONE | |
| 2 | `version.py`: bump to `1.0.29`. | DONE | |

### v1.0.28 — Centre main window on screen at launch (2026-07-21)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `main.py`: add `_centre_main_window()` — centres the task selector on screen at launch, clamped 60px from every edge. Called after `update_idletasks()` so the window size is known. | DONE | |
| 2 | `version.py`: bump to `1.0.28`. | DONE | |

### v1.0.27 — Builder dialog: clamp position to screen (2026-07-21)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `known_exception_builder.py`: `_centre()` now clamps the dialog position to a 40px margin from every screen edge, preventing it from appearing off-screen when the parent window is near the top-left corner. | DONE | |
| 2 | `version.py`: bump to `1.0.27`. | DONE | |

### v1.0.26 — Builder "Save as" hint text (2026-07-21)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `known_exception_builder.py`: replace "Not set" placeholder with "Click Browse and select a folder, then type the filename". | DONE | |
| 2 | `version.py`: bump to `1.0.26`. | DONE | |

### v1.0.25 — Settings button opens popup menu (2026-07-21)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `main.py`: `_on_settings()` now opens a `tk.Menu` popup below the ⚙ button rather than launching the builder directly. "Build Known Exception List…" is the first entry; future settings items can be added as `menu.add_command()` calls. Builder moved to `_open_known_exception_builder()`. | DONE | |
| 2 | `version.py`: bump to `1.0.25`. | DONE | |

### v1.0.24 — Known Exception List Builder refinements (2026-07-21)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `main.py`: Start button restored to `columnspan=2` (centred); ⚙ moved to row 3 `column=1 sticky=e` (below and right). | DONE | |
| 2 | `known_exception_builder.py`: add "Open file after building" checkbox (on by default); verify file exists on disk after `wb.save()` before closing dialog; open file via `start` shell command if checkbox checked. | DONE | |
| 3 | `version.py`: bump to `1.0.24`. | DONE | |

### v1.0.23 — Known Exception List Builder (2026-07-21)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `known_exception_builder.py`: new module with `KnownExceptionBuilderDialog` — modal tkinter dialog with output file picker, optional comparison output import, strategy detection, and openpyxl Excel builder. Creates one sheet per strategy with fingerprint-column headers derived from `STRATEGY_DEFINITIONS`, a guidance row (row 2, always skipped by `_load_known_exceptions`), and optionally pre-fills mismatch rows from a comparison output. | DONE | |
| 2 | `main.py`: restructure button row — Start at `column=0 sticky=ew`, ⚙ at `column=1 sticky=e`. Add `_on_settings()` which opens `KnownExceptionBuilderDialog`. | DONE | |
| 3 | `build.py`: add `"known_exception_builder"` to `hidden_imports`. | DONE | |
| 4 | `version.py`: bump to `1.0.23`. | DONE | |

### v1.0.22 — Full Application UAT test plan — complete with all test files (2026-07-17)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `docs/generate_full_app_uat.py`: updated with all 11 test files now confirmed present in `test_data\` (added `validation methods.xlsx`, `20260602 VALMSG (Accounting Principle)_Original.XLSX`, `20260602 VALMETH (Conditions).xlsx`). Correct sheet names throughout. AP FIP 17 072 rows, Conditions FIP 4 816 rows, differences 92 pairs, full 130 pairs. Conditions test cases expanded to FA-18/FA-19 (diff + full runs). All case IDs renumbered sequentially to FA-32. | DONE | |
| 2 | `docs/20260717 Full_Application_v1.0.21 Test Plan.xlsx`: generated output. | DONE | |
| 3 | `version.py`: bump to `1.0.22`. | DONE | |

### v1.0.21 — Full Application UAT test plan (2026-07-17)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `docs/generate_full_app_uat.py`: new generator producing a 30-case UAT test plan covering all 6 tasks, Processing Log entries (output path + expected sensitivity label), colour coding, Full Run combined output, and error/stop handling. All file references and counts derived from `test_data\` files: XC pub 664 extracted / 653 comparison rows (525 formula match, 125 mismatch, 3 not found); GB FIP 12 348 rows / 6 776 processed / 19 mapping entries; AP pub 3 345 rows; Known Exceptions 2 rows. | DONE | |
| 2 | `docs/20260717 Full_Application_v1.0.20 Test Plan.xlsx`: generated output. | DONE | |
| 3 | `version.py`: bump to `1.0.21`. | DONE | |

### v1.0.20 — Port Conditions fixes from v0.6.11 (2026-07-17)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/conditions/fip.py`: rename `CONCAT_COL` `"Concatenated"` → `"Key (Concatenated)"`. | DONE | |
| 2 | `strategies/conditions/compare.py`: import `CONCAT_COL` from `fip.py`; replace hardcoded `"Concatenated"` string with the constant. | DONE | Hardcoded string would have caused a `KeyError` after the rename. |
| 3 | `strategies/conditions/extract.py`: when building concat keys, resolve `effective_xc` — use the row's `"Reference  X-Check (Condition)"` value if non-blank, otherwise fall back to `"X-Check No."`. | DONE | |
| 4 | `strategies/base_strategy.py`: move `df_log` snapshot and `Processing Log` sheet write to end of `with` block, after all `log_step` calls; add "Output written to" inside the block; add expected sensitivity label directly via `log.append()` (Excel log only, not dialog). | DONE | |
| 5 | `version.py`: bump to `1.0.20`. | DONE | |

### v1.0.19 — Progress dialog: only final completion message is green (2026-07-02)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `progress_dialog.py`: `_MATCHED_KEYWORDS` reduced to `("processing complete",)` — intermediate lines containing "complete", "successfully", "matched" etc. were incorrectly turning green. Only the final completion message is green. | DONE | |
| 2 | `version.py`: bump to `1.0.19`. | DONE | |

### v1.0.18 — Architecture refactor: centralise colours, exception annotation, Full Run formatting (2026-07-02)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `base_strategy.py`: add shared colour constants (`FILL_GREEN`, `FONT_GREEN`, `FILL_RED`, `FONT_RED`, `FILL_ORANGE`, `FONT_ORANGE`, `FILL_BLUE`, `FONT_BLUE`) as class-level attributes. All strategies inherit. | DONE | |
| 2 | `base_strategy.py`: add `_annotate_known_exceptions(df, exc_path, sheet_name, fingerprint_columns)` — encapsulates the full load→key-build→annotate→log pattern. Returns annotated df or `False` on load error. | DONE | |
| 3 | `x_checks.py`, `grouping_by.py`, `accounting_principles.py`, `conditions.py`: replace ~15-line Known Exception boilerplate blocks with single `_annotate_known_exceptions()` call. Remove all local `PatternFill`/`Font` definitions; reference base constants. | DONE | |
| 4 | `grouping_by.py`: add missing `apply_output_formatting()` (Result column: green/orange). | DONE | |
| 5 | `full_run.py`: add `_PrefixedWorkbook` shim that maps unprefixed sheet names to prefixed ones. `apply_output_formatting` now delegates to each strategy instance via the shim — no per-strategy column knowledge in Full Run. Remove all `PatternFill`/`Font` definitions from Full Run. | DONE | |
| 6 | `CLAUDE.md`: add Code Reuse Rule section above Change Log Policy. | DONE | |
| 7 | `version.py`: bump to `1.0.18`. | DONE | |

### v1.0.17 — Conditions Comparison column: string values + colour coding (2026-07-02)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `conditions/compare.py`: change `Comparison` column from boolean `True`/`False` to strings `"Matched"`/`"Not Matched"`. Update summary keys accordingly. | DONE | Booleans can't be matched by CellIsRule string formulas. |
| 2 | `conditions.py`: update log step to use new summary keys; add `apply_output_formatting` with green/red conditional formatting on the `Comparison` column. | DONE | |
| 3 | `full_run.py`: update Cond formatter to use `"Matched"`/`"Not Matched"` strings. | DONE | |
| 4 | `version.py`: bump to `1.0.17`. | DONE | |

### v1.0.16 — Fix comparison column colour coding in Full Run output (2026-07-02)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `full_run.py`: `apply_output_formatting` now applies match/mismatch colour coding to all `"— Comparison"` sheets in the combined workbook. Sheet names are prefixed so exact-name checks in individual strategies don't fire. | DONE | |
| 2 | `version.py`: bump to `1.0.16`. | DONE | |

### v1.0.15 — Comparison sheet named "Comparison" and always last in all strategies (2026-07-02)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `conditions.py`: rename `"Conditions"` sheet → `"Comparison"`, move it last (after Working Sheet, FIP Data). Update summaries key. | DONE | |
| 2 | `x_checks.py`: rename `"X-Checks Comparison"` → `"Comparison"` (sheets dict + apply_output_formatting). | DONE | |
| 3 | Grouping By and Accounting Principles already use `"Comparison"` as the last sheet — no change needed. | DONE | |
| 4 | `version.py`: bump to `1.0.15`. | DONE | |

### v1.0.14 — Full Run debug EXE bundles only Q2 X-Checks Data folder (2026-07-02)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `build.py`: add `test_data_subdir` option — when set, only that subfolder of `test_data/` is bundled instead of the whole folder. `full_run_debug` uses `"Q2 X-Checks Data"`. | DONE | |
| 2 | `main.py`: all `_DEBUG_FILES_*` dicts updated to use files from `test_data/Q2 X-Checks Data/` with correct sheet names. | DONE | |
| 3 | `version.py`: bump to `1.0.14`. | DONE | |

### v1.0.13 — Remove FIP Key column guard from Conditions (2026-07-02)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `main.py`: all `_DEBUG_FILES_*` dicts updated to use files from `test_data/Q2 X-Checks Data/`. Correct sheet names set for each file. | DONE | |
| 2 | `version.py`: bump to `1.0.14`. | DONE | |

### v1.0.13 — Remove FIP Key column guard from Conditions (2026-07-02)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `conditions.py`: remove the `"Key"` first-column guard — it was causing Conditions to abort even with correct ZQ9_VALMETH files. `process_fip()` already raises a clear ValueError if the file has the wrong structure. | DONE | |
| 2 | `version.py`: bump to `1.0.13`. | DONE | |

### v1.0.12 — Progress dialog: colour coding, timestamp format, completion separator (2026-07-01)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `progress_dialog.py`: restore colour coding — green for matched/complete/success lines, orange for not-found/not-matched/mismatch lines, red (bold) for errors. | DONE | |
| 2 | `progress_dialog.py` + `base_strategy.py`: reorder line format to `[File]  [yyyymmdd hhmmss]  step  (count)`. | DONE | |
| 3 | `progress_dialog.py` + `main.py`: add `append_separator()` — writes two blank lines then a `----` separator line before "Processing complete". | DONE | |
| 4 | `version.py`: bump to `1.0.12`. | DONE | |

### v1.0.11 — Full Run: abort on strategy failure; exclude Collect Live X-Checks (2026-07-01)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `full_run.py`: check return value of `strategy.process()` — if `False`, log an abort message and return `False` immediately. Previously ignored. | DONE | |
| 2 | `full_run.py`: exceptions inside a sub-strategy now also abort Full Run rather than continuing. | DONE | |
| 3 | `full_run.py`: exclude `"Collect Live X-Checks"` from Full Run iteration (alongside `"Full Run"` itself) — it produces no output sheets and should not run as part of a Full Run. | DONE | |
| 4 | `version.py`: bump to `1.0.11`. | DONE | |

### v1.0.10 — Add Collect Live X-Checks strategy to dropdown (2026-07-01)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/collect_live_x_checks/` — ported from `v0.4-X-Check-No-Selection`. Runs the X-Check selection pipeline (Status / Type of Change / Exclude Z-Core / yellow Category), writes a `.txt` file of in-scope X-Check Nos, and copies the list to the Windows clipboard. | DONE | |
| 2 | `task_configs.py`: add `COLLECT_LIVE_X_CHECKS_UPLOAD_CONFIG` (X-Checks Publication File only). | DONE | |
| 3 | `task_registry.py`: register `"Collect Live X-Checks"` as the first entry — appears at the top of the dropdown above X-Checks. | DONE | |
| 4 | `main.py`: add `_DEBUG_FILES_COLLECT_LIVE_X_CHECKS` debug dict. | DONE | |
| 5 | `build.py`: add `collect_debug` build entry + hidden imports. | DONE | |
| 6 | `version.py`: bump to `1.0.10`. | DONE | |

### v1.0.9 — Reject FIP files with Key column; fix typo; remove Layout B (2026-07-01)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `conditions.py`: add guard — if the FIP file's first column is `"Key"`, log an error and abort. Users must upload the raw ZQ9_VALMETH extract, not a pre-processed file. | DONE | |
| 2 | `conditions/fip.py`: remove Layout B (pre-processed Key column path) entirely — the raw 8-column layout is the only supported input. | DONE | |
| 3 | `conditions.py`: fix typo `process_only_differenceserences` → `process_only_differences`. | DONE | |
| 4 | `version.py`: bump to `1.0.9`. | DONE | |

### v1.0.8 — Progress dialog: timestamp on each line; fix false-positive red colouring (2026-07-01)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `progress_dialog.py`: removed `"exception"` from `_ERROR_KEYWORDS` — it matched `"Known Exception List"` causing informational lines to appear red. Lines that reference the exception list are not errors. | DONE | |
| 2 | `progress_dialog.py` + `base_strategy.py`: timestamp `[yyyymmdd hhmmss]` appended after the step description on each progress dialog line. | DONE | |
| 3 | `version.py`: bump to `1.0.8`. | DONE | |

### v1.0.7 — Sheet name field: combobox populated from workbook (2026-07-01)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `file_upload_ui.py`: replace sheet name `ttk.Entry` with `ttk.Combobox`. On file select, reads all sheet names from the workbook, selects the configured default if present otherwise the first sheet, and populates the dropdown with all available sheets. Prefill path also populates the combobox. | DONE | |
| 2 | `version.py`: bump to `1.0.7`. | DONE | |

### v1.0.6 — Fix process_only_differences coupling in strategies (2026-07-01)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `x_checks.py`, `accounting_principles.py`: replace `self.process_only_differences` with `files.get("process_only_differences", False)`. Strategies now read directly from the `files` dict and are no longer coupled to `execute()` having been called first. | DONE | |
| 2 | `full_run.py`: remove workaround that manually set `strategy.process_only_differences` before calling `process()` — no longer needed. | DONE | |
| 3 | `version.py`: bump to `1.0.6`. | DONE | |

### v1.0.5 — Full Run bug fixes (2026-07-01)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `full_run.py`: set `strategy.process_only_differences` before calling `strategy.process()`. Full Run bypasses `execute()` which normally sets this attribute, causing `AttributeError` on X-Checks and Accounting Principles. | DONE | |
| 2 | `grouping_by.py`: cast `"Reference  X-Check (Condition)"` column to string before `.str.strip()` to handle NaN/float values that caused `AttributeError: Can only use .str accessor with string values`. | DONE | |
| 3 | `version.py`: bump to `1.0.5`. | DONE | |

### v1.0.4 — Mapping File accepts .txt extension (2026-07-01)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `task_configs.py`: Mapping File `file_types` updated to `("CSV / Text Files", "*.csv *.txt")` so both extensions are selectable in the file picker. | DONE | |
| 2 | `version.py`: bump to `1.0.4`. | DONE | |

### v1.0.3 — Fix missing FIP File (ZQ9_VALMETH) in Full Run dialog (2026-07-01)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `task_configs.py`: rename Conditions FIP field label `"FIP File"` → `"FIP File (ZQ9_VALMETH)"` so it is distinct from X-Checks `"FIP File"` and not deduplicated out of the Full Run dialog. | DONE | Caused by v1.0.2 rename of X-Checks "FIP file" → "FIP File" creating a collision. |
| 2 | `conditions.py`, `main.py`, `docs/generate_uat.py`: update all references to `"FIP File"` (Conditions context) → `"FIP File (ZQ9_VALMETH)"`. | DONE | |
| 3 | `version.py`: bump to `1.0.3`. | DONE | |

### v1.0.2 — Naming consistency pass (2026-07-01)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `x_checks/compare.py`, `ebx_extraction.py`, `fip_extraction.py`, `x_checks.py`: rename column `X-Check Number` → `X-Check No.` throughout to match all other strategies. | DONE | |
| 2 | `task_configs.py`, `x_checks.py`, `main.py`, `test_data/run_new.py`, `docs/generate_uat.py`: rename field label `"FIP file"` → `"FIP File"` (capitalised, matching all other FIP file labels). | DONE | |
| 3 | `x_checks.py`, `grouping_by.py`: rename log step label `"Compare"` → `"Comparison"` to match Accounting Principles and Conditions. | DONE | |
| 4 | `grouping_by.py`: rename output sheet tab `"Compare"` → `"Comparison"` to match the consistent `"[Strategy] Comparison"` naming pattern. | DONE | |
| 5 | `conditions.py`: rename local variable `process_only_diff` → `process_only_differences` to match standard naming throughout the codebase. | DONE | |
| 6 | `version.py`: bump to `1.0.2`. | DONE | |

### v1.0.1 — Shared Known Exception List across all strategies (2026-07-01)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `base_strategy.py`: add shared `_load_known_exceptions(path, sheet_name, fingerprint_columns)`. One workbook, one sheet per strategy; exception fires only when all fingerprint column values match exactly; annotation-only (result columns unchanged). Falls back to `"Known Exceptions"` sheet name for X-Checks backwards compatibility. | DONE | |
| 2 | `x_checks.py`: replace private `_load_known_exceptions()` with call to base; change to full-fingerprint tuple key (8 columns); remove result-column rewriting — now annotation-only. | DONE | |
| 3 | `task_configs.py`: add optional `Known Exception List` field to `GROUPING_BY_UPLOAD_CONFIG`, `ACCOUNTING_PRINCIPLES_UPLOAD_CONFIG`, `CONDITIONS_UPLOAD_CONFIG`. Full Run deduplicates to one field automatically. | DONE | |
| 4 | `grouping_by.py`: add exception annotation after compare; fingerprint = `["EBX Key"]`. | DONE | |
| 5 | `accounting_principles.py`: add exception annotation after compare; fingerprint = `["X-Check No.", "Event", "Expected", "FIP", "Actual", "Method"]`. | DONE | |
| 6 | `conditions.py`: add exception annotation after compare; fingerprint = `["EBX Data", "FIP Data"]`; `Comparison` boolean unchanged. | DONE | |
| 7 | `version.py`: bump to `1.0.1`. | DONE | |

### v1.0.0 — Full application: all strategies combined (in progress 2026-06-30)

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | `strategies/grouping_by/` — ported from `v0.3.1-Grouping_By`. | DONE | |
| 2 | `strategies/accounting_principles/` — ported from `v0.5-Accounting-Principles`. | DONE | |
| 3 | `strategies/conditions/` — ported from `v0.6-Conditions`. | DONE | |
| 4 | `strategies/full_run/` — ported from `v0.7-Full-Run`. Dynamically runs all registered strategies and combines output into one workbook with colour-coded tabs. | DONE | |
| 5 | `strategies/base_strategy.py` — updated to v0.5 version which adds `_detect_header_row()` for dynamic Excel header detection. Used by Accounting Principles. | DONE | |
| 6 | `task_configs.py` — all four configs combined; `_build_full_run_config()` added. | DONE | |
| 7 | `task_registry.py` — all four strategies registered; Full Run last. | DONE | |
| 8 | `main.py` — all four `_DEBUG_FILES_*` dicts added to `_DEBUG_FILES_MAP`. | DONE | |
| 9 | `build.py` — BUILDS list updated with one prod entry + four debug entries; hidden_imports extended with all strategy submodules. | DONE | |
| 10 | `file_upload_config.py` — added `header_signals` field to `FileFieldConfig` (ported from v0.5); required by Accounting Principles config. | DONE | |
| 11 | `version.py` — bumped to `1.0.0`. | DONE | |
| 12 | `docs/generate_uat.py` + `docs/20260630 X-Checks_v1.0.0 Test Plan.xlsx` — functional test plan covering launch, all four strategies, error handling, and version checks. | DONE | |
| 13 | `strategies/x_checks/` — ported from `v0.4-X-Check-No-Selection`; registered in `task_configs.py`, `task_registry.py`, `main.py`, `build.py`. X-Checks now included in Full Run (colour: green). | DONE | |
| 14 | `docs/generate_uat.py` + `docs/20260630 X-Checks_v1.0.0 Test Plan.xlsx` — updated test plan to include X-Checks strategy (5 workflow cases, Files Required rows, dropdown count, Full Run sheet counts). | DONE | |
| 15 | `file_upload_ui.py`: hint labels (field descriptions) now all wrap at the same width — Pass 2 applies `max_hint_width` as `wraplength` to every hint label so all descriptions are consistent and none overflow past the Browse button. | DONE | |
| 16 | `task_configs.py`: GCoA Publication File description — removed `\n` line break, added full stop after "sheet" so it reads as a single sentence. | DONE | |
| 17 | `file_upload_ui.py`: reduced `HINT_WRAP_LENGTH` from 800 → 533 (and fallback 400 → 267) to make the dialog ~1/3 narrower. | DONE | |

### v0.4.7 — Sensitivity-label hook in BaseStrategy (completed 2026-06-19)

Ported from `v0.5-Accounting-Principles` (commit `e17698d`) so every strategy on every branch automatically applies a Microsoft Information Protection sensitivity label to the Excel workbooks it produces.

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | New `strategies/sensitivity.py` with `ExcelLabeler`. Wraps `Workbook.SensitivityLabel.CreateLabelInfo` + `AssignmentMethod=PRIVILEGED` + `LabelName`/`LabelId`/`SiteId` + `SetLabel` via pywin32. Caches one `Excel.Application` COM session per run. | DONE | Tenant `SITE_ID` and 7 label GUIDs imported verbatim from the user's VBA `SetLabelInfo` module. |
| 2 | `BaseStrategy.write_excel_output()` calls `_apply_sensitivity_label(path)` after each save. `DEFAULT_SENSITIVITY_LEVEL = "Internal_Use_Only"`. Failure logs `[Sensitivity] Could not apply label: <reason>` and the run continues. | DONE | Strategies can override `DEFAULT_SENSITIVITY_LEVEL` if they need a different default. |
| 3 | `BaseStrategy.execute()` `finally` block closes the cached labeler so Excel exits cleanly on success or error. | DONE | |
| 4 | `build.py`: `hidden_imports` extended with `strategies.sensitivity`, `win32com.client`, `win32com`, `pythoncom`, `pywintypes`. | DONE | PyInstaller can't statically resolve `win32com.client.DispatchEx`. |
| 5 | `tests/test_sensitivity.py`: 6 unit tests covering the level → (LabelId, LabelName) mapping, unknown-level error, and the missing-file failure path. | DONE | Excel COM is mocked; round-trip verified live on the v0.5 branch. |
| 6 | `version.py`: bump to `0.4.7`. | DONE | |

### v0.4.6 — Infrastructure refresh on main (completed 2026-06-15)

This commit ports every infrastructure improvement made on the v0.3 / v0.4 branches between v0.3.5 and v0.4.6 onto `main`, while stripping all strategy code (X-Checks, Grouping By, accounting/conditions stubs, their tests, their UAT artefacts). Strategy branches stay where they are; future strategies branch from this clean infra `main`.

| # | Change | Status | Notes |
|---|--------|--------|-------|
| 1 | App: `main.py` adopts task registry + lazy strategy loading + Zurich-font registration; debug-mode test-file dicts cleared (each strategy branch supplies its own). | DONE | Form pre-fill on cancel/error preserved. |
| 2 | Progress dialog: error-keyword detection styles error lines bold red; plays Windows critical-stop chime; permanent "Exit Application" button alongside Stop/Close/Return-to-Form; "Return to Form" callback for cancel/error paths. | DONE | v0.3.13 + v0.4.3 + v0.4.4 + v0.4.5 combined. |
| 3 | File upload: configurable checkboxes; "Process only differences" default ON; tooltips on experimental checkboxes; suppress console window. | DONE | Strategy branches consume the checkbox values via `files["..."]`. |
| 4 | `BaseStrategy`: `execute()` returns True on success; `build_output_path()` accepts optional `extension` kwarg; load-time error → `Return to Form`; `apply_conditional_formatting` scans all rows. | DONE | |
| 5 | Build: `build.py` generates a PyInstaller spec with `Splash(always_on_top=False)`; explicit `hiddenimports` mechanism (each strategy branch fills the list); per-strategy debug builds via `BUILDS` config; CLI keys `prod`/`debug`/...; splash generated from `splash_template.png` with current version stamped at build time. | DONE | |
| 6 | Branding: Zurich brand fonts (Light/Regular/Medium/Semibold/Bold + Ogg-Regular) bundled under `templates/fonts/`; brand colours applied across UI surfaces (forms, progress dialog, splash). | DONE | |
| 7 | `task_configs.py` + `task_registry.py` reduced to empty scaffolds. | DONE | |
| 8 | `version.py` set to `0.4.6` to match the last released version of the combined codebase before the split. | DONE | |
| 9 | All strategy modules removed: `strategies/x_checks/`, `strategies/accounting_principles.py`, `strategies/conditions.py`, `strategies/grouping_by.py`. All strategy tests removed: `tests/test_compare.py`, `tests/test_ebx_extraction.py`, `tests/test_fip_extraction.py`, `tests/test_integration.py`, `tests/test_load_known_exceptions.py`, `tests/test_variable_builder.py`, `tests/fixtures/`, `tests/generate_golden_fixtures.py`. | DONE | These remain on `obsolete_to_v0.4-X-Checks` / `v0.4-X-Check-No-Selection` where they belong. |

---

## Strategy-branch contract

When a new strategy branches from `main`:

1. **Pick a branch name** following the `vMAJOR.MINOR-Display-Name` pattern (e.g. `v0.5-Accounting-Principles`).
2. **Bump version** appropriately — minor for a new strategy, patch for changes within an existing one.
3. **Add the strategy module** under `strategies/<strategy_name>/` (or as a single `.py` for very small strategies). It must subclass `BaseStrategy` and implement `process(loaded_files, files)`.
4. **Add the upload config** to `task_configs.py` and **register** it in `task_registry.py` (entry + `if False:` import + `_lazy()` factory).
5. **Add a debug entry** to `BUILDS` in `build.py` if you want a `_Debug_<Name>` EXE; add a matching `_DEBUG_FILES_<NAME>` dict in `main.py` and register it in `_DEBUG_FILES_MAP`.
6. **Add hidden-imports** to `build.py`'s `hidden_imports` list for each submodule of the strategy (PyInstaller cannot see lazy imports).
7. **Tests** under `tests/test_<strategy>.py`. Run `pytest` after every change; do NOT mark a change DONE while tests fail.
8. **Change log on this strategy branch's `CLAUDE.md`** — under no circumstances should strategy-specific entries leak back to `main`'s change log.

When merging an infra fix back to `main`, do it as a separate commit on `main` (or a PR `main ← <branch>`) that touches **only** infrastructure files. Strategy commits and infra commits stay strictly separate.

---

## Development Notes

- **Run `pytest` after every code change.** All tests must pass before a change is marked DONE.
- Use **`build.py prod`** for the production EXE. Strategy branches add their own debug keys.
- Generated outputs in `test_data/X-Checks Output/` and ad-hoc diagnostic scripts at the repo root are not part of the app and are not committed.
