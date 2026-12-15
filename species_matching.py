from __future__ import annotations

import csv
import re
import tempfile
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

import config

STATUS_VALUES = {"approved", "unapproved", "exact_match", "reject"}
TRANSLATION_COLUMNS = [
    "source_name",
    "name_type",
    "master_taxon_id",
    "master_sci_name",
    "master_com_name",
    "master_family_name",
    "status",
    "source_fields",
    "source_files",
    "occurrences_in_latest_source",
    "source_examples",
    "notes",
]
MATCH_COLUMNS = [
    "master_taxon_id",
    "master_sci_name",
    "master_com_name",
    "master_family_name",
]


def _present(value: Any) -> bool:
    """Return whether a scalar contains a nonblank value."""
    if value is None:
        return False
    try:
        return not pd.isna(value) and bool(str(value).strip())
    except (TypeError, ValueError):
        return False


def _key(value: Any) -> str | None:
    """Return a whitespace-normalized, case-insensitive name key."""
    if not _present(value):
        return None
    return " ".join(str(value).split()).casefold()


def _identifier_key(value: Any) -> str | None:
    """Normalize an identifier for comparisons without changing its display value."""
    if not _present(value):
        return None
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip().casefold()


def _is_approved(value: Any) -> bool:
    """Interpret legacy approval cells as boolean decisions."""
    return value is True or str(value).strip().casefold() in {"true", "yes", "1", "approved"}


def _normalise_status(value: Any) -> str:
    """Return a supported dictionary status, defaulting blank cells to unapproved."""
    if not _present(value):
        return "unapproved"
    status = str(value).strip().casefold()
    if status not in STATUS_VALUES:
        raise ValueError(
            f"Invalid translation status {value!r}; expected one of {sorted(STATUS_VALUES)}"
        )
    return status


def _optional_source_columns(settings: Any, source: pd.DataFrame) -> dict[str, str]:
    """Map configured source-name roles to columns that exist in the source frame."""
    columns = {
        "scientific": getattr(settings, "source_sci_name", ""),
        "common": getattr(settings, "source_com_name", ""),
        "family": getattr(settings, "source_family_name", ""),
        "alt_scientific": getattr(settings, "source_alt_sci_name", ""),
        "alt_common": getattr(settings, "source_alt_com_name", ""),
    }
    return {
        name: column
        for name, column in columns.items()
        if isinstance(column, str) and column and column in source.columns
    }


def _source_name_values(value: Any, role: str) -> list[str]:
    """Return one name, or split alternate-name cells into individual names."""
    if not _present(value):
        return []
    if role in {"alt_scientific", "alt_common"}:
        return [part.strip() for part in re.split(r"[,;|]", str(value)) if part.strip()]
    return [str(value).strip()]


def _taxon_index(master: pd.DataFrame, settings: Any) -> dict[str, pd.Series]:
    """Validate required master fields and index rows by unique, nonblank taxon ID."""
    taxon_id_column = settings.master_taxon_id
    required = {settings.master_sci_name, settings.master_com_name, taxon_id_column}
    missing = required - set(master.columns)
    if missing:
        raise KeyError(f"Master must include configured columns: {', '.join(sorted(missing))}")

    blank_rows = master.index[
        master[taxon_id_column].map(lambda value: not _present(value))
    ].tolist()
    if blank_rows:
        raise ValueError(
            f"Master contains blank taxon IDs in {taxon_id_column!r} at rows {blank_rows[:10]}"
        )

    index: dict[str, pd.Series] = {}
    for _, row in master.iterrows():
        key = _identifier_key(row.get(taxon_id_column))
        if key is None:
            continue
        if key in index:
            raise ValueError(f"Master taxon IDs in {taxon_id_column!r} must be unique")
        index[key] = row
    return index


def _build_row_index(rows: list[dict[str, Any]]) -> dict[tuple[str | None, str], int]:
    """Index translation records by normalized name/type, rejecting duplicates."""
    index: dict[tuple[str | None, str], int] = {}
    for row_index, row in enumerate(rows):
        pair = _translation_key(row)
        if pair in index:
            raise ValueError(
                f"Translation dictionary contains duplicate name/type rows for {row.get('source_name')!r}"
            )
        index[pair] = row_index
    return index


def _master_name_index(master: pd.DataFrame, column: str) -> dict[str, list[pd.Series]]:
    """Index normalized master names while preserving duplicate-name evidence."""
    index: dict[str, list[pd.Series]] = {}
    if column not in master:
        return index
    for _, row in master.iterrows():
        key = _key(row.get(column))
        if key is not None:
            index.setdefault(key, []).append(row)
    return index


def _master_indexes(master: pd.DataFrame, settings: Any) -> dict[str, Any]:
    """Build run indexes under the ``taxon``, ``scientific``, and ``common`` keys."""
    return {
        "taxon": _taxon_index(master, settings),
        "scientific": _master_name_index(master, settings.master_sci_name),
        "common": _master_name_index(master, settings.master_com_name),
    }


def _master_values(row: pd.Series | None, settings: Any) -> dict[str, Any]:
    """Return dictionary lookup fields for a master row, or blanks when unresolved."""
    if row is None:
        return dict.fromkeys(MATCH_COLUMNS, pd.NA)
    family_column = getattr(settings, "master_family_name", "")
    return {
        "master_taxon_id": row.get(settings.master_taxon_id),
        "master_sci_name": row.get(settings.master_sci_name),
        "master_com_name": row.get(settings.master_com_name),
        "master_family_name": row.get(family_column) if family_column else pd.NA,
    }


def _master_row_for_id(value: Any, taxon_index: dict[str, pd.Series]) -> pd.Series | None:
    """Resolve an identifier through the validated master index."""
    key = _identifier_key(value)
    return taxon_index.get(key) if key is not None else None


def _read_dictionary(path: Path) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Read available translations and legacy rejects sheets from a workbook."""
    if not path.exists():
        return pd.DataFrame(columns=TRANSLATION_COLUMNS), pd.DataFrame()
    with pd.ExcelFile(path) as workbook:
        translations = (
            pd.read_excel(workbook, sheet_name="translations")
            if "translations" in workbook.sheet_names
            else pd.DataFrame()
        )
        rejects = (
            pd.read_excel(workbook, sheet_name="rejects")
            if "rejects" in workbook.sheet_names
            else pd.DataFrame()
        )
    return translations, rejects


def _upgrade_translations(
    translations: pd.DataFrame,
    rejects: pd.DataFrame,
    settings: Any,
    master_indexes: dict[str, Any],
) -> pd.DataFrame:
    """Migrate legacy rows and refresh lookup fields from the current master indexes."""
    taxon_index = master_indexes["taxon"]
    master_scientific = master_indexes["scientific"]
    rows: list[dict[str, Any]] = []

    for _, old_row in translations.iterrows():
        row = {column: old_row.get(column, pd.NA) for column in TRANSLATION_COLUMNS}
        if not _present(row["master_taxon_id"]):
            old_id = old_row.get("taxon_id", pd.NA)
            if _present(old_id):
                row["master_taxon_id"] = old_id
            else:
                old_name = old_row.get("master_scientific_name", pd.NA)
                matches = master_scientific.get(_key(old_name), []) if _present(old_name) else []
                if len(matches) == 1:
                    row["master_taxon_id"] = matches[0].get(settings.master_taxon_id)

        old_status = old_row.get("status", pd.NA)
        if _present(old_status):
            row["status"] = _normalise_status(old_status)
        elif _is_approved(old_row.get("approved", False)):
            row["status"] = "approved"
        else:
            row["status"] = "unapproved"

        if row["status"] == "reject":
            row.update(dict.fromkeys(MATCH_COLUMNS, pd.NA))
        else:
            target = _master_row_for_id(row["master_taxon_id"], taxon_index)
            if target is None and row["status"] == "approved":
                raise ValueError(
                    f"Approved translation {row.get('source_name')!r} has an unknown master taxon ID"
                )
            row.update(_master_values(target, settings))
        rows.append(row)

    for _, old_row in rejects.iterrows():
        source_name = old_row.get("source_name", pd.NA)
        name_type = old_row.get("name_type", pd.NA)
        if not _present(source_name) or not _present(name_type):
            continue
        reject_status = "reject" if _is_approved(old_row.get("approved", False)) else "unapproved"
        rows.append(
            {
                **dict.fromkeys(TRANSLATION_COLUMNS, pd.NA),
                "source_name": source_name,
                "name_type": str(name_type).strip().casefold(),
                "status": reject_status,
                "notes": old_row.get("reason", pd.NA),
            }
        )

    upgraded = pd.DataFrame.from_records(rows, columns=TRANSLATION_COLUMNS)
    if upgraded.empty:
        return pd.DataFrame(columns=TRANSLATION_COLUMNS)
    return upgraded


def _append_note(existing: Any, note: str) -> Any:
    """Add a note once while preserving the dictionary's semicolon-separated format."""
    notes = _split_values(existing)
    if note not in notes:
        notes.append(note)
    return _join_values(notes)


def _seed_master_names(
    translations: pd.DataFrame,
    master: pd.DataFrame,
    settings: Any,
) -> pd.DataFrame:
    """Ensure current master names have dictionary rows and exact-match evidence."""
    master_name_fields = [
        (settings.master_sci_name, "scientific"),
        (settings.master_com_name, "common"),
    ]
    master_names: dict[tuple[str, str], list[tuple[str, pd.Series]]] = {}
    for master_column, name_type in master_name_fields:
        for _, master_row in master.iterrows():
            key = _key(master_row.get(master_column))
            if key is not None:
                master_names.setdefault((key, name_type), []).append((master_column, master_row))

    # Seed from the master even when a name is absent from this source run.
    rows = translations.to_dict("records")
    row_indices = _build_row_index(rows)

    for pair, entries in master_names.items():
        key, name_type = pair
        master_column = entries[0][0]
        source_name = entries[0][1].get(master_column)
        index = row_indices.get(pair)
        if index is None:
            row = dict.fromkeys(TRANSLATION_COLUMNS, pd.NA)
            row.update(
                {
                    "source_name": source_name,
                    "name_type": name_type,
                    "status": "unapproved" if len(entries) > 1 else "exact_match",
                    "occurrences_in_latest_source": 0,
                }
            )
            index = len(rows)
            rows.append(row)
            row_indices[pair] = index

        row = rows[index]
        row["source_fields"] = _join_values(
            _split_values(row.get("source_fields")) + [master_column]
        )
        row["source_files"] = _join_values(_split_values(row.get("source_files")) + ["master"])

        if len(entries) > 1:
            if row.get("status") not in {"approved", "reject"}:
                row["status"] = "unapproved"
                row.update(_master_values(None, settings))
            ids = ", ".join(str(entry.get(settings.master_taxon_id)) for _, entry in entries)
            row["notes"] = _append_note(
                row.get("notes"),
                f"Ambiguous master name; it occurs for taxon IDs {ids}.",
            )
            continue

        target = entries[0][1]
        target_id = target.get(settings.master_taxon_id)
        target_key = _identifier_key(target_id)
        if row.get("status") == "approved":
            approved_key = _identifier_key(row.get("master_taxon_id"))
            if approved_key != target_key:
                raise ValueError(
                    f"Approved translation {row.get('source_name')!r} ({name_type}) has "
                    f"approved taxon ID {row.get('master_taxon_id')}, but exact match evidence "
                    f"from source field(s) {master_column} identifies an exact match to taxon ID "
                    f"{target_id} ({target.get(settings.master_sci_name)!r}). Update the approved "
                    "dictionary mapping or correct the source/master data, then rerun."
                )
            row.update(_master_values(target, settings))
        elif row.get("status") == "reject":
            continue
        else:
            row["status"] = "exact_match"
            row.update(_master_values(target, settings))

    return pd.DataFrame.from_records(rows, columns=TRANSLATION_COLUMNS)


def _split_values(value: Any) -> list[str]:
    """Split a dictionary list cell into its nonblank semicolon-delimited values."""
    if not _present(value):
        return []
    return [part.strip() for part in str(value).split("; ") if part.strip()]


def _join_values(values: list[str]) -> str | Any:
    """Join distinct nonblank values in the dictionary's semicolon-delimited format."""
    return "; ".join(dict.fromkeys(value for value in values if _present(value))) or pd.NA


def _translation_key(row: pd.Series | dict[str, Any]) -> tuple[str | None, str]:
    """Return the normalized name/type identity shared by dictionary operations."""
    return (_key(row.get("source_name")), str(row.get("name_type", "")).strip().casefold())


def _accumulate_names(
    translations: pd.DataFrame,
    source: pd.DataFrame,
    settings: Any,
    master_indexes: dict[str, Any],
) -> pd.DataFrame:
    """Merge source encounters and matching evidence into the translation dictionary."""
    taxon_index = master_indexes["taxon"]
    exact_scientific_index = master_indexes["scientific"]
    exact_common_index = master_indexes["common"]
    source_columns = _optional_source_columns(settings, source)
    role_types = {
        "scientific": "scientific",
        "alt_scientific": "scientific",
        "common": "common",
        "alt_common": "common",
    }

    rows = translations.to_dict("records")
    row_indices = _build_row_index(rows)

    encounters: dict[tuple[str, str], dict[str, Any]] = {}
    example_columns = list(dict.fromkeys(source_columns.values()))
    # Count and collect contexts together so repeated names retain every distinct example.
    for role, name_type in role_types.items():
        column = source_columns.get(role)
        if column is None:
            continue
        for _, source_row in source.loc[source[column].notna(), example_columns].iterrows():
            cell_value = source_row.get(column)
            values = _source_name_values(cell_value, role)
            context = " | ".join(
                f"{context_column}={str(source_row.get(context_column)).strip()}"
                for context_column in example_columns
                if _present(source_row.get(context_column))
            )
            for value in values:
                key = _key(value)
                if key is None:
                    continue
                pair = (key, name_type)
                encounter = encounters.setdefault(
                    pair,
                    {
                        "source_name": value,
                        "name_type": name_type,
                        "source_fields": set(),
                        "source_files": set(),
                        "occurrences": 0,
                        "source_examples": [],
                    },
                )
                encounter["source_fields"].add(column)
                encounter["source_files"].add(str(getattr(settings, "source", "")))
                encounter["occurrences"] += 1
                if context and context not in encounter["source_examples"]:
                    encounter["source_examples"].append(context)

    exact_relationships: dict[tuple[str, str], dict[str, pd.Series]] = {}
    candidate_relationships: dict[tuple[str, str], dict[str, pd.Series]] = {}
    associated_fields: dict[tuple[str, str], set[str]] = {}
    scientific_column = source_columns["scientific"]
    scientific_roles = ("scientific", "alt_scientific")
    common_roles = ("common", "alt_common")
    name_columns = list(
        dict.fromkeys(column for role, column in source_columns.items() if role != "family")
    )
    # Candidate inference needs only unique name combinations; output later streams every observation.
    for _, source_row in source.drop_duplicates(subset=name_columns).iterrows():
        exact_scientific_targets: dict[str, pd.Series] = {}
        exact_scientific_evidence_fields: set[str] = set()
        nonmaster_scientific_names: list[tuple[tuple[str, str], str]] = []
        for role in scientific_roles:
            column = source_columns.get(role)
            if column is None:
                continue
            for value in _source_name_values(source_row.get(column), role):
                key = _key(value)
                if key is None:
                    continue
                pair = (key, "scientific")
                matches = exact_scientific_index.get(key, [])
                if len(matches) == 1:
                    target = matches[0]
                    target_key = _identifier_key(target.get(settings.master_taxon_id))
                    if target_key is None:
                        continue
                    exact_scientific_targets[target_key] = target
                    exact_scientific_evidence_fields.add(column)
                    exact_relationships.setdefault(pair, {})[target_key] = target
                    associated_fields.setdefault(pair, set()).update({scientific_column, column})
                elif not matches:
                    nonmaster_scientific_names.append((pair, column))

        if len(exact_scientific_targets) == 1:
            target_key, target = next(iter(exact_scientific_targets.items()))
            for pair, column in nonmaster_scientific_names:
                candidate_relationships.setdefault(pair, {})[target_key] = target
                associated_fields.setdefault(pair, set()).update(
                    {scientific_column, column} | exact_scientific_evidence_fields
                )

            for role in common_roles:
                column = source_columns.get(role)
                if column is None:
                    continue
                for value in _source_name_values(source_row.get(column), role):
                    key = _key(value)
                    if key is None or exact_common_index.get(key):
                        continue
                    pair = (key, "common")
                    candidate_relationships.setdefault(pair, {})[target_key] = target
                    associated_fields.setdefault(pair, set()).update(
                        {scientific_column, column} | exact_scientific_evidence_fields
                    )

        for role in common_roles:
            column = source_columns.get(role)
            if column is None:
                continue
            for value in _source_name_values(source_row.get(column), role):
                key = _key(value)
                matches = exact_common_index.get(key, []) if key is not None else []
                pair = (key, "common") if key is not None else None
                if pair in encounters:
                    encounters[pair]["source_fields"].add(scientific_column)
                if len(matches) != 1:
                    continue
                target = matches[0]
                target_key = _identifier_key(target.get(settings.master_taxon_id))
                if target_key is None:
                    continue
                exact_relationships.setdefault(pair, {})[target_key] = target
                associated_fields.setdefault(pair, set()).update({scientific_column, column})

    for pair, encounter in encounters.items():
        index = row_indices.get(pair)
        if index is None:
            row = dict.fromkeys(TRANSLATION_COLUMNS, pd.NA)
            row.update(
                {
                    "source_name": encounter["source_name"],
                    "name_type": encounter["name_type"],
                    "status": "unapproved",
                }
            )
            index = len(rows)
            rows.append(row)
            row_indices[pair] = index

        row = rows[index]
        related_targets = exact_relationships.get(pair, {})
        candidate_targets = candidate_relationships.get(pair, {})
        # Exact evidence can establish a match; candidate evidence remains review-only.
        if row.get("status") == "reject":
            row.update(_master_values(None, settings))
        elif row.get("status") == "approved" and related_targets:
            approved_taxon_key = _identifier_key(row.get("master_taxon_id"))
            if len(related_targets) != 1 or approved_taxon_key not in related_targets:
                exact_targets = "; ".join(
                    f"taxon ID {target.get(settings.master_taxon_id)} "
                    f"({target.get(settings.master_sci_name)!r})"
                    for target in related_targets.values()
                )
                source_fields = ", ".join(
                    sorted(encounter["source_fields"] | associated_fields.get(pair, set()))
                )
                raise ValueError(
                    f"Approved translation {row.get('source_name')!r} ({row.get('name_type')}) "
                    f"has approved taxon ID {row.get('master_taxon_id')}, but exact match "
                    f"evidence from source field(s) {source_fields} identifies an exact match "
                    f"to {exact_targets}. "
                    "Update the approved dictionary mapping or correct the source/master data, "
                    "then rerun."
                )
            row.update(_master_values(next(iter(related_targets.values())), settings))
        elif len(related_targets) == 1:
            row["status"] = "exact_match"
            row.update(_master_values(next(iter(related_targets.values())), settings))
        elif len(related_targets) > 1:
            row["status"] = "unapproved"
            row.update(_master_values(None, settings))
        elif row.get("status") == "exact_match" and len(candidate_targets) == 1:
            row["status"] = "unapproved"
            row.update(_master_values(next(iter(candidate_targets.values())), settings))
        elif row.get("status") == "exact_match" and len(candidate_targets) > 1:
            row["status"] = "unapproved"
            row.update(_master_values(None, settings))
        elif row.get("status") == "unapproved" and len(candidate_targets) == 1:
            candidate_values = _master_values(next(iter(candidate_targets.values())), settings)
            for column, value in candidate_values.items():
                if not _present(row.get(column)):
                    row[column] = value
        elif row.get("status") == "exact_match":
            target = _master_row_for_id(row.get("master_taxon_id"), taxon_index)
            if target is None:
                row["status"] = "unapproved"
                row.update(_master_values(None, settings))
            else:
                row["status"] = "approved"
                row.update(_master_values(target, settings))
        else:
            target = _master_row_for_id(row.get("master_taxon_id"), taxon_index)
            if target is None and row.get("status") == "approved":
                raise ValueError(
                    f"Approved translation {row.get('source_name')!r} has an unknown master taxon ID"
                )
            row.update(_master_values(target, settings))

        row["source_fields"] = _join_values(
            _split_values(row.get("source_fields"))
            + sorted(encounter["source_fields"] | associated_fields.get(pair, set()))
        )
        row["source_files"] = _join_values(
            _split_values(row.get("source_files")) + sorted(encounter["source_files"])
        )
        row["occurrences_in_latest_source"] = encounter["occurrences"]
        row["source_examples"] = _join_values(
            _split_values(row.get("source_examples")) + encounter["source_examples"]
        )

    alternate_columns = {
        column
        for role in ("alt_scientific", "alt_common")
        if (column := source_columns.get(role)) is not None
    }
    cleaned_rows = []
    for row in rows:
        source_fields = set(_split_values(row.get("source_fields")))
        is_old_list_entry = (
            row.get("status") == "unapproved"
            and bool(source_fields & alternate_columns)
            and len(_source_name_values(row.get("source_name"), "alt_scientific")) > 1
        )
        if not is_old_list_entry:
            cleaned_rows.append(row)
    return pd.DataFrame.from_records(cleaned_rows, columns=TRANSLATION_COLUMNS)


def _finalize_stale_exact_matches(
    translations: pd.DataFrame,
    settings: Any,
    current_master_names: dict[str, dict[str, list[pd.Series]]],
    taxon_index: dict[str, pd.Series],
) -> pd.DataFrame:
    """Convert stale exact rows to approved ID mappings or unresolved review rows."""
    rows = translations.to_dict("records")
    for row in rows:
        if row.get("status") != "exact_match":
            continue
        pair = _translation_key(row)
        if len(current_master_names.get(pair[1], {}).get(pair[0], [])) == 1:
            continue
        # A renamed master label no longer proves an exact name, but its stable ID may remain valid.
        target = _master_row_for_id(row.get("master_taxon_id"), taxon_index)
        if target is None:
            row["status"] = "unapproved"
            row.update(_master_values(None, settings))
            row["notes"] = _append_note(
                row.get("notes"),
                "Previous exact-match taxon ID is no longer in the master; review this name.",
            )
        else:
            row["status"] = "approved"
            row.update(_master_values(target, settings))
    return pd.DataFrame.from_records(rows, columns=TRANSLATION_COLUMNS)


def match_names(
    master: pd.DataFrame,
    source: pd.DataFrame,
    settings: Any,
    translations: pd.DataFrame | None = None,
) -> pd.DataFrame:
    """Return a source copy with master fields from approved, current dictionary mappings."""
    taxon_index = _taxon_index(master, settings)
    source_columns = _optional_source_columns(settings, source)
    if "scientific" not in source_columns:
        raise KeyError("A configured source scientific-name column is required")
    dictionary = (
        translations if translations is not None else pd.DataFrame(columns=TRANSLATION_COLUMNS)
    )

    rows = dictionary.to_dict("records")
    row_indices = _build_row_index(rows)
    index: dict[tuple[str | None, str], dict[str, Any]] = {}
    for pair, row_index in row_indices.items():
        translation = rows[row_index]
        translation["status"] = _normalise_status(translation.get("status"))
        index[pair] = translation

    result = source.copy().reset_index(drop=True)
    for column in MATCH_COLUMNS:
        result[column] = pd.NA

    name_roles = [
        ("scientific", "scientific"),
        ("alt_scientific", "scientific"),
        ("common", "common"),
        ("alt_common", "common"),
    ]
    for row_index, row in result.iterrows():
        names = [
            (name_type, value)
            for role, name_type in name_roles
            if role in source_columns
            for value in _source_name_values(row.get(source_columns[role]), role)
        ]
        if any(
            index.get((_key(value), name_type), {}).get("status") == "reject"
            for name_type, value in names
        ):
            continue

        for name_type, value in names:
            translation = index.get((_key(value), name_type))
            if translation is None or translation.get("status") not in {"approved", "exact_match"}:
                continue
            target = _master_row_for_id(translation.get("master_taxon_id"), taxon_index)
            if target is None:
                continue
            for column in MATCH_COLUMNS:
                result.loc[row_index, column] = translation.get(column, pd.NA)
            break
    return result


def _excel_value(value: Any) -> Any:
    """Convert pandas and NumPy scalars to values supported by CSV and Excel writers."""
    if not _present(value):
        return None
    if isinstance(value, float) and value.is_integer():
        return int(value)
    if hasattr(value, "item"):
        return value.item()
    return value


def _write_translated_source(
    source_path: Path,
    source_sheet: str | int,
    output_path: Path,
    translations: pd.DataFrame,
    settings: Any,
    taxon_index: dict[str, pd.Series],
) -> dict[str, int]:
    """Stream source rows to a translated CSV and return per-outcome counts."""
    if source_path.resolve() == output_path.resolve():
        raise ValueError("Translated output must not overwrite the source file")

    translation_rows = translations.to_dict("records")
    translation_row_indices = _build_row_index(translation_rows)
    translation_lookup: dict[tuple[str | None, str], dict[str, Any]] = {}
    for pair, row_index in translation_row_indices.items():
        translation = translation_rows[row_index]
        translation["status"] = _normalise_status(translation.get("status"))
        translation_lookup[pair] = translation

    source_sci_column = getattr(settings, "source_sci_name", "")
    source_com_column = getattr(settings, "source_com_name", "")
    if not source_sci_column:
        raise KeyError("A configured source scientific-name column is required")

    temp_root = Path(".tmp")
    temp_root.mkdir(exist_ok=True)
    with tempfile.NamedTemporaryFile(suffix=".csv", dir=temp_root, delete=False) as temp_file:
        temp_path = Path(temp_file.name)

    source_workbook = None
    source_file = None
    stats = {"scientific": 0, "common": 0, "untranslated": 0, "rejected": 0}
    try:
        # Keep the original observation stream intact instead of rebuilding it from name-only data.
        if source_path.suffix.casefold() == ".csv":
            source_file = source_path.open(encoding="utf-8-sig", newline="")
            source_rows = csv.reader(source_file)
            header = next(source_rows)
        else:
            source_workbook = load_workbook(source_path, read_only=True, data_only=True)
            source_worksheet = source_workbook[source_sheet]
            header = next(source_worksheet.iter_rows(min_row=1, max_row=1, values_only=True))
            source_rows = source_worksheet.iter_rows(min_row=2, values_only=True)

        column_indices = {
            name: header.index(name)
            for name in (source_sci_column, source_com_column)
            if name and name in header
        }
        output_header = [value for value in header if value not in MATCH_COLUMNS] + MATCH_COLUMNS
        # Replace the destination only after the full output has been written successfully.
        with temp_path.open("w", encoding="utf-8-sig", newline="") as output_file:
            output_writer = csv.writer(output_file)
            output_writer.writerow(output_header)
            for source_row in source_rows:
                values = list(source_row[: len(header)])
                values.extend([None] * (len(header) - len(values)))
                sci_name = values[column_indices[source_sci_column]]
                if _present(sci_name):
                    lookup_pair = (_key(sci_name), "scientific")
                    source_type = "scientific"
                elif source_com_column and source_com_column in column_indices:
                    lookup_pair = (_key(values[column_indices[source_com_column]]), "common")
                    source_type = "common"
                else:
                    lookup_pair = (None, "common")
                    source_type = "common"

                translation = translation_lookup.get(lookup_pair)
                if translation is not None and translation["status"] == "reject":
                    stats["rejected"] += 1
                    continue

                target = (
                    _master_row_for_id(translation.get("master_taxon_id"), taxon_index)
                    if translation is not None
                    and translation["status"] in {"approved", "exact_match"}
                    else None
                )
                if target is not None:
                    translated_values = [
                        _excel_value(translation.get(column)) for column in MATCH_COLUMNS
                    ]
                    stats[source_type] += 1
                else:
                    translated_values = [None] * len(MATCH_COLUMNS)
                    stats["untranslated"] += 1

                output_row = [
                    _excel_value(value)
                    for column, value in zip(header, values, strict=True)
                    if column not in MATCH_COLUMNS
                ]
                output_writer.writerow(output_row + translated_values)
        temp_path.replace(output_path)
    finally:
        if source_file is not None:
            source_file.close()
        if source_workbook is not None:
            source_workbook.close()
        if temp_path.exists():
            temp_path.unlink()
    return stats


def _add_translation_validations(
    dictionary_path: Path,
    master_reference: pd.DataFrame,
    settings: Any,
) -> None:
    """Add spreadsheet validation lists backed by the current master reference sheet."""
    workbook = load_workbook(dictionary_path)
    translations_sheet = workbook["translations"]
    master_sheet = workbook["master"]
    master_headers = next(master_sheet.iter_rows(min_row=1, max_row=1, values_only=True))

    status_column = get_column_letter(TRANSLATION_COLUMNS.index("status") + 1)
    status_values = ",".join(sorted(STATUS_VALUES))
    status_validation = DataValidation(type="list", formula1=f'"{status_values}"', allow_blank=True)
    status_validation.errorTitle = "Invalid status"
    status_validation.error = f"Choose one of: {status_values}"
    status_validation.showErrorMessage = True
    status_validation.errorStyle = "stop"
    translations_sheet.add_data_validation(status_validation)
    status_validation.add(f"{status_column}2:{status_column}1048576")

    master_fields = [
        ("master_taxon_id", settings.master_taxon_id, "MasterTaxonIDValues"),
        ("master_sci_name", settings.master_sci_name, "MasterScientificNameValues"),
        ("master_com_name", settings.master_com_name, "MasterCommonNameValues"),
        (
            "master_family_name",
            getattr(settings, "master_family_name", ""),
            "MasterFamilyNameValues",
        ),
    ]
    for translation_column, master_column, defined_name in master_fields:
        if not master_column or master_column not in master_reference.columns:
            continue
        master_column_index = master_headers.index(master_column) + 1
        master_column_letter = get_column_letter(master_column_index)
        last_master_row = max(2, len(master_reference) + 1)
        reference = f"'master'!${master_column_letter}$2:${master_column_letter}${last_master_row}"
        workbook.defined_names.add(DefinedName(defined_name, attr_text=reference))

        translation_column_letter = get_column_letter(
            TRANSLATION_COLUMNS.index(translation_column) + 1
        )
        validation = DataValidation(type="list", formula1=f"={defined_name}", allow_blank=True)
        validation.errorTitle = "Value not in master list"
        validation.error = "Choose a value from the current master sheet."
        validation.showErrorMessage = True
        validation.errorStyle = "stop"
        translations_sheet.add_data_validation(validation)
        validation.add(f"{translation_column_letter}2:{translation_column_letter}1048576")

    workbook.save(dictionary_path)


def _master_reference_frame(master: pd.DataFrame, settings: Any) -> pd.DataFrame:
    """Return the master table with configured lookup columns first for dictionary review."""
    configured_columns = [
        settings.master_taxon_id,
        settings.master_sci_name,
        settings.master_com_name,
        getattr(settings, "master_family_name", ""),
    ]
    leading_columns = list(
        dict.fromkeys(column for column in configured_columns if column in master.columns)
    )
    remaining_columns = [column for column in master.columns if column not in leading_columns]
    return master[leading_columns + remaining_columns]


def translate(settings: Any) -> tuple[Path, Path]:
    """Update the translation workbook and write the source's translated CSV; return both paths."""
    master = pd.read_excel(settings.master, sheet_name=settings.master_sheet)
    # Share validated indexes across migration, accumulation, and finalization to avoid rescanning.
    master_indexes = _master_indexes(master, settings)
    source_path = Path(settings.source)
    source_is_csv = source_path.suffix.casefold() == ".csv"
    source_sheet = getattr(settings, "source_sheet", 0)
    if source_is_csv:
        source_headers = pd.read_csv(source_path, encoding="utf-8-sig", nrows=0).columns
    else:
        source_headers = pd.read_excel(source_path, sheet_name=source_sheet, nrows=0).columns
    source_columns = _optional_source_columns(settings, pd.DataFrame(columns=source_headers))
    if "scientific" not in source_columns:
        raise KeyError("A configured source scientific-name column is required")
    # Read configured name and context fields here; the writer streams all original columns later.
    source_read_columns = list(dict.fromkeys(source_columns.values()))
    if source_is_csv:
        source = pd.read_csv(
            source_path,
            usecols=source_read_columns,
            dtype=str,
            encoding="utf-8-sig",
            keep_default_na=False,
        )
    else:
        source = pd.read_excel(
            source_path,
            sheet_name=source_sheet,
            usecols=source_read_columns,
        )
    dictionary_path = Path(
        getattr(settings, "translation_dictionary", "species_translation_dictionary.xlsx")
    )
    output_path = source_path.with_name(f"{source_path.stem}_translated.csv")
    translations, rejects = _read_dictionary(dictionary_path)
    translations = _upgrade_translations(translations, rejects, settings, master_indexes)
    translations["occurrences_in_latest_source"] = 0
    translations = _seed_master_names(translations, master, settings)
    translations = _accumulate_names(translations, source, settings, master_indexes)
    current_master_names = {
        name_type: master_indexes[name_type] for name_type in ("scientific", "common")
    }
    translations = _finalize_stale_exact_matches(
        translations, settings, current_master_names, master_indexes["taxon"]
    )
    master_reference = _master_reference_frame(master, settings)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    dictionary_path.parent.mkdir(parents=True, exist_ok=True)
    stats = _write_translated_source(
        source_path,
        source_sheet,
        output_path,
        translations,
        settings,
        master_indexes["taxon"],
    )
    with pd.ExcelWriter(dictionary_path, engine="openpyxl") as writer:
        translations.to_excel(writer, sheet_name="translations", index=False)
        master_reference.to_excel(writer, sheet_name="master", index=False)
    _add_translation_validations(dictionary_path, master_reference, settings)
    print(f"Translated rows by scientific name: {stats['scientific']}")
    print(f"Translated rows by common-name fallback: {stats['common']}")
    print(f"Rows that could not be translated: {stats['untranslated']}")
    print(f"Rows excluded as rejected: {stats['rejected']}")
    return output_path, dictionary_path


if __name__ == "__main__":
    matched_path, dictionary_path = translate(config)
    print(f"Translated source written to {matched_path}")
    print(f"Translation dictionary: {dictionary_path}")
