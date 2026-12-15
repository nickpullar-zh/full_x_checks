"""
FIP Text File Extraction

Parses the raw FIP Validation Rule text output and extracts:
- X-Check No.
- FIP Formula
- FIP Variables (pipe-delimited string of variable definitions)
"""

from enum import Enum, auto
from itertools import groupby
import re

from .subassignments import FixedMovementText
from .variable_builder import build_variables_string, build_variable_name, normalise_version


class _ParseState(Enum):
    SEARCHING   = auto()
    FORMULA     = auto()
    VARIABLE    = auto()
    FS_ACCOUNT  = auto()
    MOV_GENERAL = auto()

# FIP block delimiter constants — if the FIP export format changes, update here
_SEGMENT_END     = '|-Segment @28@ * |'      # marks end of X-Check data block
_BLOCK_END       = '-|'                       # marks end of a sub-block
_SEPARATOR       = '|-|'                       # horizontal separator row
_BLANK_LINE      = '|'                        # blank / transition line
_FORMULA_HEADER  = '|Formula String |'        # start of formula section
_VAR_HEADER      = '|-Characteristic Sel Opt Attributes Node Characteristic From To |'  # start of variable section
_FS_ACCT_BREAK   = '|-FS Account |'           # break between variable groups

# Pre-written exclusion text in FIP variable names is hand-typed and unreliable
# ('excl.acc.type:2', 'exl. acc. type:2', 'ex l.acc.type', ...). It is recognised by
# its shape: an optional ex/ecx-style prefix followed by 'acc.type', or a bare
# 'excl'-like prefix. The prefix must START with 'ex'/'ecx' so a legitimate name
# ending (e.g. '...LOBs') is never swallowed.
_EXCL_PREFIX = r'e\s*(?:c\s*x\s*l|x\s*l\s*c|x\s*(?:c\s*)?l|x\s*c)'
# Movement-type text in a variable name (SubA Type): ToM/TOM, or ALC, VAR, MAT, REX, VLT, GRC.
_MOVE_RE = re.compile(r'ToM|TOM|MAT|ALC|REX|VAR|VLT|GRC')
_EXCL_TEXT_RE = re.compile(
    rf'{_EXCL_PREFIX}\s*\.?\s*acc\s*\.?\s*type|acc\s*\.?\s*type|{_EXCL_PREFIX}',
    re.IGNORECASE,
)


def _canonical_var_name(var_name: str, types: list[str]) -> str:
    """
    Returns the canonical form of a FIP variable name. The only excl notation
    we trust is the mechanical one derived from @2A@ Account Type rows
    (excl.acc.type=N, types sorted numerically, comma-joined).

    - Any existing excl/exl text in the name is always stripped.
    - If types are present, the canonical suffix is inserted in its place
      (or appended before any ToM/TOM suffix when no excl text exists).
    - ToM/TOM movement-type suffix is preserved.
    """
    suffix = (
        'excl.acc.type=' + ','.join(str(t) for t in sorted(types, key=int))
        if types else ''
    )
    excl_match = _EXCL_TEXT_RE.search(var_name)
    if excl_match:
        base = var_name[:excl_match.start()]
        rest = var_name[excl_match.start():]
        tom_match = _MOVE_RE.search(rest)
        tom_part = rest[tom_match.start():] if tom_match else ''
        return base + suffix + tom_part

    if not suffix:
        return var_name
    tom_match = _MOVE_RE.search(var_name)
    if tom_match:
        return var_name[:tom_match.start()] + suffix + var_name[tom_match.start():]
    return var_name + suffix


def _rename_variables(formula: str, renames: dict) -> str:
    """
    Renames variables in a formula in ONE pass. A name only matches as a whole token
    (no letter/digit/underscore directly either side), so '16957' never matches inside
    'S16957' or '16957ff', and a rename is never re-renamed.
    """
    renames = {old: new for old, new in renames.items() if old and old != new}
    if not renames:
        return formula
    pattern = re.compile(
        r'(?<![A-Za-z0-9_])(?:' + '|'.join(re.escape(n) for n in sorted(renames, key=len, reverse=True))
        + r')(?![A-Za-z0-9_])'
    )
    return pattern.sub(lambda m: renames[m.group(0)], formula)


def _versioned_name(name: str, var_data: dict) -> str:
    """
    Appends 'v<number>' (FIP 'Version' line) to the very end of a variable name, as EBX does.
    Some FIP names already end with the same version typed by hand (e.g. '12602v800'); those
    are left alone so the version is never doubled.
    """
    version = normalise_version(var_data.get('Version', ''))
    if not version or name.endswith('v' + version):
        return name
    return name + 'v' + version


def _build_versioned_formula(formula: str, variables: dict) -> str:
    """FIP Formula with each variable that has a Version line renamed to <name>v<number>."""
    return _rename_variables(
        formula, {v['Variable']: _versioned_name(v['Variable'], v) for v in variables.values()}
    )


def typed_movement_text(var_data: dict) -> str:
    """
    Movement text (ToM, ALC, VAR, MAT, REX, VLT, GRC) typed in the FIP variable name itself.
    The FS account(s) and any exclusion text are removed first so letters inside them are
    never mistaken for movement text. TOM -> ToM. Defaults to 'ToM' when none is typed.
    This is deliberately NOT looked up in the GCoA: FIP must be read from the FIP file.
    """
    rest = var_data.get('Variable', '')
    for acct in sorted({a for a in var_data.get('FSAccounts', []) if a}, key=len, reverse=True):
        rest = rest.replace(acct, '', 1) if acct in rest else rest
    m = _EXCL_TEXT_RE.search(rest)
    if m:
        rest = rest[:m.start()] + re.sub(r'^[\s=\d,]*', '', rest[m.end():])
    mv = re.search(r'ToM|MAT|ALC|REX|VAR|VLT|GRC', rest, re.IGNORECASE)
    if not mv:
        return 'ToM'
    t = mv.group(0).upper()
    return 'ToM' if t == 'TOM' else t


def _structured_name(var_data: dict) -> str | None:
    """
    Variable name built purely from the parsed FIP fields (FS accounts, exclusion account
    types, movement types, version) using the same builder as EBX, so the exclusion text is
    always in the same position however the typed name was written. None when no FS account
    was parsed (the caller then falls back to the text-derived name).
    """
    accounts = [a for a in var_data.get('FSAccounts', []) if a]
    if not accounts:
        return None
    return build_variable_name(
        accounts, var_data.get('MovementTypes', []), var_data.get('Version', ''),
        var_data.get('ExclAccountTypes', []), FixedMovementText(typed_movement_text(var_data)),
    )


def _build_excl_formula(formula: str, variables: dict, stats: dict | None = None) -> str:
    """
    Builds FIP Formula (Excl). Each variable name is REBUILT from the structured FIP
    values (see _structured_name) instead of editing the typed text, so formulas match
    regardless of how the text name was written. Variables with no parsed FS account fall
    back to the text-derived canonical name. When `stats` is given, 'names_rebuilt' is
    incremented for every name whose rebuilt form differs from the text-derived one.
    """
    renames = {}
    for var_data in variables.values():
        types = var_data.get('ExclAccountTypes', [])
        var_name = var_data['Variable']
        has_excl = bool(_EXCL_TEXT_RE.search(var_name))
        canonical = _canonical_var_name(var_name, types) if (types or has_excl) else var_name
        text_name = _versioned_name(canonical, var_data)
        rebuilt = _structured_name(var_data)
        renames[var_name] = rebuilt if rebuilt else text_name
        if rebuilt and rebuilt != text_name and stats is not None:
            stats['names_rebuilt'] = stats.get('names_rebuilt', 0) + 1
    return _rename_variables(formula, renames)


def extract_fip(fip_text: str, x_check_list: list[str], stats: dict | None = None) -> list[dict]:
    """
    Main entry point. Parses FIP text and returns a list of dicts:
    [{"X-Check No.": ..., "FIP Formula": ..., "FIP Variables": ...}, ...]

    Args:
        fip_text:       The raw merged FIP text content (already in memory)
        x_check_list:   List of X-Check numbers to search for (from EBX file)
        stats:          Optional dict; 'names_rebuilt' is set to the number of variable
                        names whose structured rebuild differs from the typed text name

        (The movement text in rebuilt names is read from the FIP variable name itself,
        never from the GCoA, so FIP and EBX stay independent.)

    Returns:
        List of dicts, one per X-Check found in the FIP text
    """
    clean_lines = _clean_text(fip_text)
    results = _parse_x_checks(clean_lines, x_check_list, stats)
    return results


def _clean_text(raw_text: str) -> dict[int, str]:
    """
    Cleans the raw FIP text:
    - Removes period thousands separators between digits
    - Collapses repeated | and - characters
    - Strips leading pipe-space patterns
    - Removes empty/whitespace-only lines
    """
    counter = 0
    cleaned = {}

    for line in raw_text.splitlines():
        line = re.sub(r'(\d)\.(\d)', r'\1\2', line)
        line = _replace_multiple_occurrence(line, '-')
        line = _replace_multiple_occurrence(line, '|')
        line = line.replace('| ', '')
        line = " ".join(line.split())
        line = line.replace('- ', '-')
        if line != '' and line != '\n':
            cleaned[counter] = line
            counter += 1

    return cleaned


def _replace_multiple_occurrence(string: str, ch: str) -> str:
    """Replaces consecutive occurrences of a character with a single instance."""
    groups = groupby(string)
    new_str = ""
    for key, group in groups:
        if key == ch:
            new_str += ch
        else:
            new_str += ''.join(group)
    return new_str


def _parse_x_checks(clean_lines: dict[int, str], x_check_list: list[str], stats: dict | None = None) -> list[dict]:
    """
    Iterates through cleaned lines, finds each X-Check block,
    extracts formula and variables.
    """
    results = []
    remaining_checks = set(x_check_list)

    x_check_block = {}
    counter = 0
    message_found = False
    x_check_found = False
    evaluate_x_check_block = False
    current_x_check = ''

    for line in clean_lines.keys():
        if not evaluate_x_check_block:
            for x_check in remaining_checks:
                if x_check + ' ' + x_check + ' ' + x_check in clean_lines[line]:
                    current_x_check = x_check
                    evaluate_x_check_block = False
                    x_check_found = True
                    remaining_checks.discard(x_check)
                    break

            while x_check_found:
                try:
                    x_check_block[counter] = clean_lines[line]
                except (KeyError, IndexError):
                    break
                counter += 1

                if clean_lines[line] == _SEGMENT_END:
                    message_found = True
                if clean_lines[line] == _BLOCK_END and message_found:
                    message_found = False
                    evaluate_x_check_block = True
                    x_check_found = False
                    break
                line += 1
        else:
            unknown_lines: list[str] = []
            sanity: list = []
            returned_x_check = _get_x_check_information(x_check_block, unknown_lines, sanity)
            if sanity and stats is not None:
                for kind, text in sanity:
                    stats[f'sanity_{kind}'] = stats.get(f'sanity_{kind}', 0) + 1
                    stats.setdefault(f'sanity_{kind}_examples', []).append(f"{current_x_check}: {text}")
            if unknown_lines and stats is not None:
                stats['unknown_lines'] = stats.get('unknown_lines', 0) + len(unknown_lines)
                stats.setdefault('unknown_examples', []).extend(
                    f"{current_x_check}: {u[:60]}" for u in unknown_lines[:2])
            counter = 0
            x_check_block = {}
            evaluate_x_check_block = False

            str_output = ''
            raw_variables = []
            for value in returned_x_check['Variables'].values():
                if value['MovementTypes']:
                    movement_type = '^'.join(sorted(value['MovementTypes']))
                else:
                    movement_type = '<blank>'
                str_output += (
                    'Name:' + _versioned_name(value['Variable'], value) +
                    ';FS Account:' + '^'.join(sorted(value['FSAccounts'])) +
                    ';Movement Types:' + movement_type + '|'
                )
                raw_variables.append({
                    "fs_accounts": value['FSAccounts'],
                    "movement_types": value['MovementTypes'],
                    "version": value.get('Version', ''),
                    "movement_text": typed_movement_text(value),
                })

            results.append({
                "X-Check No.":      current_x_check,
                "FIP Formula":         _build_versioned_formula(returned_x_check['Formula'], returned_x_check['Variables']),
                "FIP Formula (Excl)":  _build_excl_formula(returned_x_check['Formula'], returned_x_check['Variables'], stats),
                "FIP Variables":       str_output[:-1],
                "FIP Variable (Builder)": build_variables_string(raw_variables),
            })

    return results


def _get_x_check_information(x_check_block: dict, unknown: list | None = None,
                             sanity: list | None = None) -> dict:
    """
    Parses a single X-Check block to extract Formula and Variables
    (with FS Accounts and Movement Types for each variable).
    """
    state            = _ParseState.SEARCHING
    str_formula      = ''
    str_variables    = ''
    arr_fs_accounts  = []
    arr_movement_types = []
    arr_excl_account_types = []
    arr_lines = []

    dict_all_data    = {'Formula': '', 'Variables': {}}
    dict_information = {'Variable': '', 'FSAccounts': [], 'MovementTypes': [], 'ExclAccountTypes': []}
    counter = 0

    for line in x_check_block:
        current = x_check_block[line]

        # Section headers reset the parse state regardless of where we are
        if current == _FORMULA_HEADER:
            state = _ParseState.FORMULA
            continue
        if current == _VAR_HEADER:
            state = _ParseState.VARIABLE
            continue

        # Version characteristic (e.g. '-Version @20@ 800 SST Upload') — keep the
        # number so the builder can append 'v<number>' to the variable name.
        if (state in (_ParseState.FS_ACCOUNT, _ParseState.MOV_GENERAL)
                and _safe_split(current, 0).lstrip('|-') == 'Version'
                and _safe_split(current, 2)):
            dict_information['Version'] = _safe_split(current, 2)

        if state == _ParseState.FORMULA:
            if current == _BLOCK_END:
                str_formula = str_formula.replace(' ', '')
                state = _ParseState.SEARCHING
            elif current != _SEPARATOR:
                str_formula += current.replace('|', '')

        elif state == _ParseState.VARIABLE:
            if current == _BLANK_LINE:
                state = _ParseState.FS_ACCOUNT
            elif current != _SEPARATOR:
                current = current
                str_variables = current.replace(' |', '').replace(' ', '')

        elif state in (_ParseState.FS_ACCOUNT, _ParseState.MOV_GENERAL):
            if current == _FS_ACCT_BREAK:
                if state == _ParseState.FS_ACCOUNT:
                    break
            elif current == _BLOCK_END or current == _BLANK_LINE:
                dict_information['Variable'] = str_variables
                dict_information['FSAccounts'] = arr_fs_accounts
                dict_information['MovementTypes'] = arr_movement_types
                dict_information['ExclAccountTypes'] = arr_excl_account_types
                dict_information['Lines'] = arr_lines
                dict_all_data['Variables'][counter] = dict_information
                counter += 1
                dict_information = {'Variable': '', 'FSAccounts': [], 'MovementTypes': [], 'ExclAccountTypes': []}
                arr_fs_accounts = []
                arr_movement_types = []
                arr_excl_account_types = []
                arr_lines = []
                if current == _BLOCK_END:
                    break
                state = _ParseState.VARIABLE
            else:
                kind, value = _classify_line(current)
                if kind != 'none':
                    arr_lines.append(current)
                if kind == 'account':
                    arr_fs_accounts.append(value)
                elif kind == 'excl':
                    arr_excl_account_types.append(value)
                elif kind == 'movement':
                    arr_movement_types.append(value)
                    state = _ParseState.MOV_GENERAL
                elif kind == 'unknown' and unknown is not None:
                    unknown.append(current)

    # Save any variable still in progress if the block ended without an explicit break
    if state in (_ParseState.FS_ACCOUNT, _ParseState.MOV_GENERAL) and arr_fs_accounts:
        dict_information['Variable'] = str_variables
        dict_information['FSAccounts'] = arr_fs_accounts
        dict_information['MovementTypes'] = arr_movement_types
        dict_information['ExclAccountTypes'] = arr_excl_account_types
        dict_information['Lines'] = arr_lines
        dict_all_data['Variables'][counter] = dict_information

    dict_all_data['Formula'] = str_formula
    for var_data in dict_all_data['Variables'].values():
        _verify_against_formula(var_data, str_formula, sanity)
    return dict_all_data


# Characteristic lines that carry no information for variable naming. Anything NOT listed here
# or handled in _classify_line is reported as 'unknown' (never silently read as an account).
_IGNORED_CHARACTERISTICS = {
    'Segment', 'Doc Type', 'GAAP', 'Version', 'Reporting Unit', 'Posting Level',
    'Posting period', 'Group Currency', 'Line of Business', 'Partner Unit', 'ConsGroup',
}
_MOVEMENT_CHARACTERISTICS = {'Movement Type', 'Maturity', 'Ass. / liab.category', 'Various'}
_CHARACTERISTIC_RE = re.compile(r'^\|?-?\s*(?P<name>.+?)\s+(?P<attr>@[0-9A-Za-z]{2}@)\s*(?P<rest>.*?)\s*\|?\s*$')


def _classify_line(line: str) -> tuple[str, str]:
    """
    Classifies one characteristic line of a variable by its characteristic NAME (never by
    token position alone) and returns (kind, value):
      'account'  - FS Account value  ('FS Account @20@ 16001 ...' or '@6Z@ FS Account X ...')
      'excl'     - excluded account type ('FS Account @2A@ Account Type 2 ...')
      'movement' - Movement Type / Maturity / Ass. / liab.category / Various value
      'ignored'  - a known characteristic that does not affect variable names
      'none'     - not a characteristic line at all
      'unknown'  - a characteristic line this parser does not know (reported, not used)
    """
    m = _CHARACTERISTIC_RE.match(line)
    if not m:
        return 'none', ''
    name, attr, rest = m.group('name').strip(), m.group('attr'), m.group('rest').split()
    if name == 'FS Account':
        if attr == '@20@' and rest:
            return 'account', rest[0]
        if attr == '@6Z@' and len(rest) >= 3 and rest[:2] == ['FS', 'Account']:
            return 'account', rest[2]
        if attr == '@6Z@' and len(rest) >= 3 and rest[:2] == ['Business', 'Account']:
            return 'account', rest[2]
        if attr == '@2A@' and len(rest) >= 3 and rest[:2] == ['Account', 'Type']:
            return 'excl', rest[2]
        return 'unknown', ''
    if name in _MOVEMENT_CHARACTERISTICS:
        return ('movement', rest[0]) if attr == '@20@' and rest else ('unknown', '')
    if name in _IGNORED_CHARACTERISTICS:
        return 'ignored', ''
    return 'unknown', ''


_NOT_AN_ACCOUNT = {'FS', 'Account', 'Business', 'Type', 'Movement', 'Segment', 'Various', 'Maturity'}
_TYPED_MOVE_RE = re.compile(r'(?:ToM|TOM|MAT|ALC|REX|VAR|VLT|GRC)([A-Z0-9]{2,4})')


def _in_formula(token: str, formula_lower: str) -> bool:
    """True when `token` appears in the formula (typed names may add a GAAP prefix, e.g. SLST)."""
    return bool(token) and token.lower() in formula_lower


def _verify_against_formula(var_data: dict, formula: str, sanity: list | None) -> None:
    """
    Sanity check (REPORT ONLY - selections are never changed): every FS Account / Movement
    Type picked for a variable should be consistent with the Formula String.
      * Accounts: at least one selected account must appear in the formula (a variable
        grouped with 'ff' only names its first account, so not every account is expected).
      * Movement types: when the typed name carries a movement code (ToM014, MAT705, ...)
        that code must be among the selected movement types.
    Anything that cannot be confirmed is appended to `sanity` as ('unverified', text),
    naming a candidate found in the variable's own lines where there is one.
    """
    f = formula.lower()
    name = var_data.get('Variable', '')
    lines = var_data.get('Lines', [])
    accounts = [a for a in var_data.get('FSAccounts', []) if a]

    if accounts and not any(_in_formula(a, f) for a in accounts):
        found = []
        for line in lines:
            for tok in re.findall(r'[A-Za-z0-9_]{3,}', line):
                if (tok not in _NOT_AN_ACCOUNT and any(c.isdigit() for c in tok) and tok not in found
                        and _classify_line(line)[0] in ('account', 'unknown')
                        and _in_formula(tok, f)):
                    found.append(tok)
        if sanity is not None:
            hint = f"; candidate in its lines: {','.join(found[:3])}" if found else ''
            sanity.append(('unverified', f"{name}: accounts {','.join(accounts[:3])} not in formula{hint}"))

    movements = var_data.get('MovementTypes', [])
    for code in _TYPED_MOVE_RE.findall(name.replace('ff', '')):
        if code.lower() in (m.lower() for m in movements):
            continue
        hit = any(tok.lower() == code.lower() for line in lines
                  for tok in re.findall(r'[A-Za-z0-9_]{2,}', line))
        if sanity is not None:
            where = 'present in its lines' if hit else 'not in its lines'
            sanity.append(('unverified', f"{name}: movement {code} typed in name but not selected ({where})"))


def _is_various_line(line: str) -> bool:
    """True for a 'Various' characteristic line (value at token[2], description after it)."""
    return line.replace('|', ' ').replace('-', ' ').split()[:1] == ['Various']


def _various_value(line: str) -> str:
    """Value of a 'Various' line: the token after 'Various' and its '@20@' marker."""
    tokens = line.replace('|', ' ').replace('-', ' ').split()
    return tokens[2] if len(tokens) > 2 else ''


def _should_skip_line(line: str) -> bool:
    """Returns True if the line contains metadata that should be ignored."""
    return (
        'Partner Unit' in line or
        'ConsGroup' in line or
        ('*' in line and 'Segment' not in line) or
        _safe_split(line, 0).__contains__('Version') or
        _safe_split(line, 0).__contains__('GAAP') or
        'Posting Level' in line or
        line.replace('|', ' ').replace('-', ' ', 1).split()[:2] == ['Group', 'Currency'] or
        'Doc Type' in line or
        'Line of Business' in line
    )


def _safe_split(line: str, index: int, default: str = '') -> str:
    """Returns token at position index, or default if the line has fewer tokens."""
    tokens = line.split()
    return tokens[index] if len(tokens) > index else default