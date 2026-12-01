"""Workbook layouts and sidecars for a single already-computed evaluation."""

import json
from collections.abc import Mapping
from pathlib import Path

import pandas as pd

from ._outputs import staged_outputs
from .counts import PopulationEvidence, _write_populations


def _write_table(writer: pd.ExcelWriter, name: str, frame: pd.DataFrame, *, index: bool) -> None:
    frame.to_excel(writer, sheet_name=name, index=index)
    sheet = writer.sheets[name]
    for row in sheet:
        for cell in row:
            if isinstance(cell.value, str):
                cell.data_type = 's'


def write_candidate_workbook(
    path: Path, per_class: pd.DataFrame, summary: Mapping[str, object] | pd.DataFrame
) -> None:
    """Write the indexed Classes and flat Summary sheets for a candidate-only run."""
    summary_frame = summary if isinstance(summary, pd.DataFrame) else pd.DataFrame([summary])
    with staged_outputs([path]) as (output,):
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            _write_table(writer, 'Classes', per_class, index=True)
            _write_table(writer, 'Summary', summary_frame, index=False)


def write_evaluation_workbook(
    path: Path,
    summary: pd.DataFrame,
    per_class: pd.DataFrame,
    confusion: pd.DataFrame,
    *,
    sidecars: Mapping[Path, pd.DataFrame],
    methodology: Mapping[str, object],
    methodology_path: Path,
    populations: Mapping[str, PopulationEvidence] | None = None,
) -> dict[str, Path]:
    """Write computed sheets and explicit ordered CSVs; return the sidecars keyed by stem."""
    paths = [*sidecars, methodology_path]
    with staged_outputs([path, *paths]) as (output, *csvs):
        if len({p.stem for p in paths}) != len(paths):
            raise ValueError('Sidecar filenames must have distinct stems for artifact lookup')
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            _write_table(writer, 'summary', summary, index=False)
            _write_table(writer, 'per_class', per_class, index=False)
            _write_table(writer, 'confusion_matrix', confusion, index=True)
            if populations is not None:
                _write_populations(writer.book, populations)
        for frame, csv in zip(sidecars.values(), csvs[:-1], strict=True):
            frame.to_csv(csv, index=False, float_format='%.17g')
        pd.DataFrame(
            {
                'parameter': list(methodology),
                'value': [
                    json.dumps(v, ensure_ascii=False, sort_keys=True) for v in methodology.values()
                ],
            }
        ).to_csv(csvs[-1], index=False)
    return {p.stem: p for p in paths}
