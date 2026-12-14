"""
SubAssignment (movement type) types from the GCoA workbook.

A movement type is also called a Sub Assignment. The 'SubAssignments' sheet of the GCoA
workbook lists them: the 'Key' column holds the Sub Assignment number and the 'SubA Type'
column holds the text used in variable names (TOM, ALC, VAR, MAT, REX, VLT, GRC). That text
replaces what used to be the hardcoded 'ToM' in every variable name.

'TOM' is written 'ToM' (the established spelling in EBX and FIP names); the other types are
written as they appear in the sheet.
"""

import pandas as pd

SHEET_NAME  = "SubAssignments"
KEY_COL     = "Key"
TYPE_COL    = "SubA Type"
DEFAULT     = "ToM"          # used when no lookup is supplied or a key is not found


def normalise_key(value) -> str:
    """'306.0' -> '306'; blank / NaN -> ''."""
    s = str(value).strip()
    if s.lower() in ("", "nan", "none"):
        return ""
    return s[:-2] if s.endswith(".0") else s


def _display(sub_type: str) -> str:
    t = sub_type.strip()
    return DEFAULT if t.upper() == "TOM" else t.upper()


class SubAssignmentTypes:
    """Key -> SubA Type lookup, remembering which keys were resolved / not found."""

    def __init__(self, mapping: dict | None = None):
        self.mapping = {normalise_key(k): _display(v) for k, v in (mapping or {}).items()
                        if normalise_key(k) and str(v).strip() and str(v).strip().lower() != "nan"}
        self.found: set = set()
        self.missing: set = set()

    def prefix(self, key) -> str:
        """Text for the movement type `key` (falls back to 'ToM' and records the key as missing)."""
        k = normalise_key(key)
        t = self.mapping.get(k)
        if t is None:
            self.missing.add(k)
            return DEFAULT
        self.found.add(k)
        return t


class FixedMovementText:
    """Stand-in for SubAssignmentTypes that returns one fixed movement text for any key.
    Used on the FIP side, where the text is read from the FIP variable name itself."""

    def __init__(self, text: str):
        self.text = text

    def prefix(self, key) -> str:
        return self.text


def movement_prefix(subtypes: "SubAssignmentTypes | None", key) -> str:
    """Prefix for a movement type; plain 'ToM' when no lookup is in use."""
    return subtypes.prefix(key) if subtypes is not None else DEFAULT


def load_subassignment_types(path: str) -> SubAssignmentTypes:
    """
    Reads the 'SubAssignments' sheet of the GCoA workbook at `path`.
    Raises SheetNotFoundError / MissingColumnsError (shown to the user) if it is unusable.
    """
    import os
    from exceptions import SheetNotFoundError, MissingColumnsError

    name = os.path.basename(path)
    try:
        df = pd.read_excel(path, sheet_name=SHEET_NAME, dtype=str)
    except ValueError:
        raise SheetNotFoundError(
            f"Could not find sheet '{SHEET_NAME}' in the GCoA file '{name}'.\n\n"
            f"The GCoA workbook is required and must contain a '{SHEET_NAME}' sheet."
        )
    df.columns = [str(c).strip() for c in df.columns]
    missing = [c for c in (KEY_COL, TYPE_COL) if c not in df.columns]
    if missing:
        raise MissingColumnsError(
            f"Sheet '{SHEET_NAME}' in '{name}' is missing column(s): {', '.join(missing)}."
        )
    mapping = {}
    for key, sub_type in zip(df[KEY_COL], df[TYPE_COL]):
        k = normalise_key(key)
        if k and isinstance(sub_type, str) and sub_type.strip():
            mapping.setdefault(k, sub_type)
    return SubAssignmentTypes(mapping)
