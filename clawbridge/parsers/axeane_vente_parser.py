"""
axeane_vente_parser.py
Parses Tunisian Excel sales journals (Journal Vente) exported from Axeane Kompta.
Produces double-entry JSON payloads ready for the automation controller.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any

import openpyxl

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

JOURNAL_CODE = "VT"

# PCT account mapping
ACCOUNT_CLIENT       = "411000"
ACCOUNT_CLIENT_ALT   = "411100"
ACCOUNT_HT_19        = "707019"
ACCOUNT_HT_7         = "707007"
ACCOUNT_TVA          = "436710"
ACCOUNT_CAISSE       = "541100"
ACCOUNT_ROUNDING     = "736000"

LABEL_CLIENT  = "CLIENTS"
LABEL_HT_19   = "VT DE MARCHANDISE"
LABEL_HT_7    = "HTVA 7%"
LABEL_TVA     = "TVA collectée"
LABEL_CAISSE  = "CAISSE"
LABEL_ROUND   = "Ajustement arrondi millime"

CASH_PATTERNS = re.compile(r"\b(passage|caisse|comptant)\b", re.IGNORECASE)
SKIP_PATTERNS = re.compile(r"total\s+pour", re.IGNORECASE)

MILLIME = Decimal("0.001")
ZERO    = Decimal("0.000")


# ---------------------------------------------------------------------------
# Data structures
# ---------------------------------------------------------------------------

@dataclass
class JournalLine:
    account: str
    label: str
    debit: Decimal = ZERO
    credit: Decimal = ZERO

    def to_dict(self) -> dict[str, Any]:
        return {
            "account": self.account,
            "debit": float(self.debit),
            "credit": float(self.credit),
            "label": self.label,
        }


@dataclass
class JournalEntry:
    doc_ref: str
    date: str
    journal: str = JOURNAL_CODE
    balanced: bool = False
    lines: list[JournalLine] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "docRef": self.doc_ref,
            "date": self.date,
            "journal": self.journal,
            "balanced": self.balanced,
            "lines": [l.to_dict() for l in self.lines],
        }


# ---------------------------------------------------------------------------
# Row-level helpers
# ---------------------------------------------------------------------------

def _dec(value: Any) -> Decimal:
    """Safely convert a cell value to Decimal, defaulting to 0."""
    try:
        return Decimal(str(value)).quantize(MILLIME, rounding=ROUND_HALF_UP)
    except Exception:
        return ZERO


def _str(value: Any) -> str:
    return str(value).strip() if value is not None else ""


def _is_avoir(doc_type_cell: str) -> bool:
    return "avoir" in doc_type_cell.lower()


def _is_cash(description: str) -> bool:
    return bool(CASH_PATTERNS.search(description))


def _ht_account(tva_rate: Decimal) -> tuple[str, str]:
    """Return (account, label) for HT line based on TVA rate."""
    if tva_rate == Decimal("7"):
        return ACCOUNT_HT_7, LABEL_HT_7
    return ACCOUNT_HT_19, LABEL_HT_19


# ---------------------------------------------------------------------------
# Balance validation & rounding patch
# ---------------------------------------------------------------------------

def _validate_and_patch(entry: JournalEntry) -> None:
    total_debit  = sum(l.debit  for l in entry.lines)
    total_credit = sum(l.credit for l in entry.lines)
    diff = (total_debit - total_credit).quantize(MILLIME, rounding=ROUND_HALF_UP)

    if diff == ZERO:
        entry.balanced = True
        return

    if abs(diff) == MILLIME:
        # Apply millime correction via account 736000
        patch = JournalLine(account=ACCOUNT_ROUNDING, label=LABEL_ROUND)
        if diff > ZERO:
            # excess debit → add credit
            patch.credit = MILLIME
        else:
            # excess credit → add debit
            patch.debit = MILLIME
        entry.lines.append(patch)
        entry.balanced = True
        return

    # Imbalance exceeds tolerance — flag it, do NOT patch
    entry.balanced = False


# ---------------------------------------------------------------------------
# Document-group builder
# ---------------------------------------------------------------------------

def _build_entry(doc_ref: str, date: str, rows: list[dict]) -> JournalEntry:
    """
    Aggregate all raw rows for a single docRef into a JournalEntry.

    Expected row keys (after column mapping):
        doc_type, description, ttc, ht, tva, tva_rate
    """
    entry = JournalEntry(doc_ref=doc_ref, date=date)
    is_avoir = _is_avoir(rows[0].get("doc_type", ""))
    is_cash  = any(_is_cash(r.get("description", "")) for r in rows)

    # Aggregate HT and TVA by rate
    ht_by_rate:  dict[Decimal, Decimal] = {}
    tva_by_rate: dict[Decimal, Decimal] = {}
    ttc_total = ZERO

    for row in rows:
        rate = _dec(row.get("tva_rate", 19))
        ht_by_rate[rate]  = ht_by_rate.get(rate, ZERO)  + _dec(row.get("ht",  0))
        tva_by_rate[rate] = tva_by_rate.get(rate, ZERO) + _dec(row.get("tva", 0))
        ttc_total         = ttc_total + _dec(row.get("ttc", 0))

    # Use last non-zero TTC as the client/caisse amount
    if ttc_total == ZERO:
        ttc_total = sum(ht_by_rate.values()) + sum(tva_by_rate.values())

    client_account = ACCOUNT_CLIENT

    if not is_avoir:
        # ── FACTURE ──────────────────────────────────────────────────────
        # Debit client (or caisse)
        if is_cash:
            entry.lines.append(JournalLine(account=ACCOUNT_CAISSE, label=LABEL_CAISSE, debit=ttc_total))
        else:
            entry.lines.append(JournalLine(account=client_account, label=LABEL_CLIENT, debit=ttc_total))

        # Credit HT per rate
        for rate, ht in ht_by_rate.items():
            acc, lbl = _ht_account(rate)
            entry.lines.append(JournalLine(account=acc, label=lbl, credit=ht))

        # Credit TVA per rate (always 436710)
        for rate, tva in tva_by_rate.items():
            if tva != ZERO:
                entry.lines.append(JournalLine(account=ACCOUNT_TVA, label=LABEL_TVA, credit=tva))

    else:
        # ── AVOIR ────────────────────────────────────────────────────────
        if is_cash:
            entry.lines.append(JournalLine(account=ACCOUNT_CAISSE, label=LABEL_CAISSE, credit=ttc_total))
        else:
            entry.lines.append(JournalLine(account=client_account, label=LABEL_CLIENT, credit=ttc_total))

        for rate, ht in ht_by_rate.items():
            acc, lbl = _ht_account(rate)
            entry.lines.append(JournalLine(account=acc, label=lbl, debit=ht))

        for rate, tva in tva_by_rate.items():
            if tva != ZERO:
                entry.lines.append(JournalLine(account=ACCOUNT_TVA, label=LABEL_TVA, debit=tva))

    _validate_and_patch(entry)
    return entry


# ---------------------------------------------------------------------------
# Column auto-detection
# ---------------------------------------------------------------------------

# Maps normalised header keywords → internal field name
_HEADER_MAP = {
    "ref":          "doc_ref",
    "référence":    "doc_ref",
    "numéro":       "doc_ref",
    "numero":       "doc_ref",
    "date":         "date",
    "type":         "doc_type",
    "libellé":      "description",
    "libelle":      "description",
    "description":  "description",
    "ttc":          "ttc",
    "montant ttc":  "ttc",
    "ht":           "ht",
    "montant ht":   "ht",
    "tva":          "tva",
    "montant tva":  "tva",
    "taux":         "tva_rate",
    "taux tva":     "tva_rate",
}


def _detect_columns(header_row: tuple) -> dict[str, int]:
    """Return {field_name: col_index} from the header row."""
    mapping: dict[str, int] = {}
    for idx, cell in enumerate(header_row):
        key = _str(cell).lower().strip()
        if key in _HEADER_MAP:
            field_name = _HEADER_MAP[key]
            if field_name not in mapping:
                mapping[field_name] = idx
    return mapping


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def parse_vente_excel(file_path: str | Path) -> list[dict[str, Any]]:
    """
    Parse a Tunisian Vente Excel journal and return a list of balanced
    double-entry JSON-serialisable dicts.

    Args:
        file_path: Path to the .xlsx file exported from Axeane Kompta.

    Returns:
        List of entry dicts matching the Axeane automation payload schema.
    """
    wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
    ws = wb.active

    rows_iter = ws.iter_rows(values_only=True)

    # Find header row (first row containing a recognised keyword)
    col_map: dict[str, int] = {}
    header_row_values: tuple | None = None
    for row in rows_iter:
        col_map = _detect_columns(row)
        if col_map:
            header_row_values = row
            break

    if not col_map:
        raise ValueError(
            f"Could not detect column headers in {file_path}. "
            "Expected columns like: Référence, Date, Type, HT, TVA, TTC, Taux TVA."
        )

    def _get(row_vals: tuple, field: str, default: Any = None) -> Any:
        idx = col_map.get(field)
        if idx is None or idx >= len(row_vals):
            return default
        return row_vals[idx]

    # Group rows by doc_ref
    groups: dict[str, list[dict]] = {}
    group_dates: dict[str, str] = {}

    for row_vals in rows_iter:
        if all(v is None for v in row_vals):
            continue

        doc_ref     = _str(_get(row_vals, "doc_ref", ""))
        description = _str(_get(row_vals, "description", ""))

        # Skip subtotal / separator rows
        if not doc_ref or SKIP_PATTERNS.search(doc_ref) or SKIP_PATTERNS.search(description):
            continue

        date_val = _get(row_vals, "date", "")
        date_str = (
            date_val.strftime("%Y-%m-%d")
            if hasattr(date_val, "strftime")
            else _str(date_val)
        )

        raw_row = {
            "doc_ref":     doc_ref,
            "doc_type":    _str(_get(row_vals, "doc_type", "")),
            "description": description,
            "ttc":         _get(row_vals, "ttc",      0),
            "ht":          _get(row_vals, "ht",       0),
            "tva":         _get(row_vals, "tva",      0),
            "tva_rate":    _get(row_vals, "tva_rate", 19),
        }

        if doc_ref not in groups:
            groups[doc_ref]       = []
            group_dates[doc_ref]  = date_str

        groups[doc_ref].append(raw_row)

    wb.close()

    results: list[dict[str, Any]] = []
    for doc_ref, doc_rows in groups.items():
        entry = _build_entry(doc_ref, group_dates[doc_ref], doc_rows)
        results.append(entry.to_dict())

    return results
