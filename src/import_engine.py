from __future__ import annotations

import csv
import io
from dataclasses import dataclass
from typing import Dict, Optional

import pandas as pd


@dataclass
class ImportedDataset:
    source_type: str
    groups: Dict[str, pd.DataFrame]
    ags_text: str = ""
    summary: dict | None = None
    issues: list | None = None
    skipped_files: list | None = None


def ags_group_to_dataframe(group_text: str) -> pd.DataFrame:
    if not group_text.strip():
        return pd.DataFrame()

    rows = list(csv.reader(io.StringIO(group_text)))
    headings = []
    data_rows = []

    for row in rows:
        if not row:
            continue

        if row[0] == "HEADING":
            headings = row[1:]
        elif row[0] == "DATA":
            data_rows.append(row[1:])

    if not headings:
        return pd.DataFrame()

    normalised = []

    for row in data_rows:
        if len(row) < len(headings):
            row = row + [""] * (len(headings) - len(row))
        elif len(row) > len(headings):
            row = row[:len(headings)]

        normalised.append(row)

    return pd.DataFrame(normalised, columns=headings)


def parse_ags_text(ags_text: str) -> Dict[str, pd.DataFrame]:
    groups: Dict[str, list[str]] = {}
    current_group: Optional[str] = None
    current_lines: list[str] = []

    for line in ags_text.splitlines():
        if line.startswith('"GROUP",') or line.startswith("GROUP,"):
            if current_group and current_lines:
                groups[current_group] = current_lines

            parsed = next(csv.reader([line]))
            current_group = parsed[1] if len(parsed) > 1 else "UNKNOWN"
            current_lines = [line]
        else:
            if current_group:
                current_lines.append(line)

    if current_group and current_lines:
        groups[current_group] = current_lines

    return {
        group: ags_group_to_dataframe("\n".join(lines))
        for group, lines in groups.items()
    }


def import_ags_bytes(file_bytes: bytes) -> ImportedDataset:
    text = file_bytes.decode("utf-8", errors="ignore")
    groups = parse_ags_text(text)

    summary = {
        "source": "AGS file",
        "groups": len(groups),
        "samp_rows": len(groups.get("SAMP", pd.DataFrame())),
        "loca_rows": len(groups.get("LOCA", pd.DataFrame())),
    }

    return ImportedDataset(
        source_type="AGS",
        groups=groups,
        ags_text=text,
        summary=summary,
        issues=[],
        skipped_files=[],
    )


def import_samp_dataframe(df: pd.DataFrame) -> ImportedDataset:
    groups = {"SAMP": df.copy()}

    summary = {
        "source": "SAMP table",
        "groups": 1,
        "samp_rows": len(df),
        "loca_rows": 0,
    }

    return ImportedDataset(
        source_type="SAMP",
        groups=groups,
        ags_text="",
        summary=summary,
        issues=[],
        skipped_files=[],
    )


def import_flowfinity_zip_bytes(
    file_bytes: bytes,
    settings: dict | None = None,
    profile_name: str = "AGS 4.0 compact",
) -> ImportedDataset:
    try:
        from flowfinity_ags.engine import run_from_zip_bytes
    except Exception as exc:
        raise RuntimeError(
            "Flowfinity engine is not available. Copy the old flowfinity_ags folder into this project."
        ) from exc

    result = run_from_zip_bytes(
        file_bytes,
        settings=settings or {},
        profile_name=profile_name,
    )

    groups = parse_ags_text(result.ags_text)

    return ImportedDataset(
        source_type="Flowfinity ZIP",
        groups=groups,
        ags_text=result.ags_text,
        summary=result.summary,
        issues=result.issues,
        skipped_files=result.skipped_files,
    )


def get_samp_for_schedules(dataset: ImportedDataset) -> pd.DataFrame:
    samp = dataset.groups.get("SAMP", pd.DataFrame()).copy()

    if samp.empty:
        return pd.DataFrame()

    return samp
