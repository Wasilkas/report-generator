"""Checkpoint-owned training evidence and visible population diagnostics."""

from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.comments import Comment
from openpyxl.worksheet.worksheet import Worksheet

from report_generator.app_config import CLASS_COL
from report_generator.core.calculator import _find_train_col
from report_generator.core.counts import excel_scalar, training_count
from report_generator.v2._outputs import staged_outputs
from report_generator.v2.metrics import MetricsTable
from report_generator.v2.workbook import MetadataLayer, original_workbook_layers

TRAIN_COLUMN = 'Количество примеров train'
UNKNOWN_SHEET = 'Unknown training count'
ISSUES_SHEET = 'Report issues'
DATASET_COUNTS_SHEET = 'Dataset counts'
_IMPACT = 'Excluded from training-count-filtered aggregates and comparison deltas.'
# The comment author is part of the historical count diagnostic record.
_COUNT_COMMENT_AUTHOR = 'clearml-yolo'
_ISSUE_HEADER = ['Model', 'Class', 'Field', 'Reason', 'Aggregate impact']
_POPULATION_HEADER = [
    'Role',
    'Model',
    'Training task ID',
    'Original split',
    'Class',
    'Annotation count',
]


@dataclass(frozen=True)
class PopulationEvidence:
    """Identity text and original annotation counts. An absent split is unavailable."""

    model_name: str | None = None
    training_task_id: str | None = None
    counts: Mapping[str, Mapping[str, object]] | None = None


@dataclass(frozen=True)
class TrainingCountIssue:
    model: str
    class_name: str
    field: str
    reason: str


@dataclass(frozen=True)
class CountPartition:
    table: MetricsTable
    unknown: pd.DataFrame
    issues: tuple[TrainingCountIssue, ...]


def _training_values(labels: pd.Series, counts: Mapping[str, object] | None) -> pd.Series:
    return pd.Series(
        [None if counts is None else training_count(counts.get(label, 0)) for label in labels],
        index=labels.index,
        dtype=object,
    )


def partition_counts(
    table: MetricsTable, model: str, population: PopulationEvidence | None = None
) -> CountPartition:
    """Partition unavailable counts before the builders apply their configured training minimum."""
    frame = table.frame.copy()
    original_column = _find_train_col(frame)
    column = original_column or TRAIN_COLUMN
    if population is not None:
        train = None if population.counts is None else population.counts.get('train')
        frame[column] = _training_values(frame[CLASS_COL], train)
    elif original_column is None:
        frame[column] = None
    counts = [training_count(value) for value in frame[column]]
    valid = pd.Series([value is not None for value in counts], index=frame.index, dtype=bool)
    unknown = frame.loc[~valid].copy()
    unknown[column] = 'NA'
    unknown.insert(0, 'Model', model)
    reason = (
        'Missing training count'
        if original_column is None and population is None
        else 'Unavailable or invalid training count'
    )
    issues = tuple(TrainingCountIssue(model, label, column, reason) for label in unknown[CLASS_COL])
    eligible = frame.loc[valid].copy()
    exact = [value for value in counts if value is not None]
    eligible[column] = exact
    # Alignment with a model-only class can otherwise coerce an integer column to float.
    if any(value >= 10**15 for value in exact):
        eligible[column] = pd.Series(exact, index=eligible.index, dtype=object)
    return CountPartition(
        MetricsTable(eligible, table.source_name, table.source_path), unknown, issues
    )


def _append(sheet: Worksheet, values: Sequence[Any]) -> None:
    cells = []
    for value in values:
        # append() assigns the row and column of a cell it is given.
        cell = WriteOnlyCell(sheet, value='NA' if pd.isna(value) else excel_scalar(value))
        if isinstance(cell.value, str):
            cell.data_type = 's'
        cells.append(cell)
    sheet.append(cells)


def _clear_dashboard_diagnostics(workbook: Workbook) -> None:
    if ISSUES_SHEET not in workbook and UNKNOWN_SHEET not in workbook:
        return
    dashboard = workbook.worksheets[0]
    marker = workbook[ISSUES_SHEET]['A1'].comment if ISSUES_SHEET in workbook else None
    comment = marker or dashboard.cell(1, 1).comment
    if (
        comment is None
        or comment.author != _COUNT_COMMENT_AUTHOR
        or not comment.text.startswith('WARNING: ')
        or _IMPACT not in comment.text
        or ISSUES_SHEET not in workbook
        or UNKNOWN_SHEET not in workbook
        or [cell.value for cell in workbook[ISSUES_SHEET][1]] != _ISSUE_HEADER
        or workbook[UNKNOWN_SHEET]['A1'].value != 'Model'
    ):
        raise ValueError('Reserved count diagnostics worksheet already exists')
    del workbook[ISSUES_SHEET]
    del workbook[UNKNOWN_SHEET]
    workbook.active = dashboard
    for sheet in workbook:
        prior = sheet.cell(1, 1).comment
        if (
            prior is not None
            and prior.author == _COUNT_COMMENT_AUTHOR
            and prior.text == comment.text
        ):
            sheet.cell(1, 1).comment = None
            color = sheet.sheet_properties.tabColor
            if color is not None and color.rgb == '00FFEB9C':
                sheet.sheet_properties.tabColor = None


def _write_count_issues(
    workbook: Workbook, partitions: Sequence[CountPartition], *, preserve_annotations: bool = False
) -> None:
    issues = [issue for partition in partitions for issue in partition.issues]
    if not issues:
        return
    existing_titles = {name.lower() for name in workbook.sheetnames}
    for title in (UNKNOWN_SHEET, ISSUES_SHEET):
        if title.lower() in existing_titles:
            raise ValueError(f'Reserved count diagnostics worksheet already exists: {title}')
    unknown_sheet = workbook.create_sheet(UNKNOWN_SHEET)
    unknown = pd.concat([p.unknown for p in partitions if p.issues], ignore_index=True, sort=False)
    _append(unknown_sheet, list(unknown.columns))
    for row in unknown.itertuples(index=False, name=None):
        _append(unknown_sheet, row)
    issue_sheet = workbook.create_sheet(ISSUES_SHEET)
    _append(issue_sheet, _ISSUE_HEADER)
    for issue in issues:
        _append(issue_sheet, [issue.model, issue.class_name, issue.field, issue.reason, _IMPACT])
    workbook.active = workbook.index(issue_sheet)
    warning = (
        f'WARNING: {len(issues)} unavailable training counts. '
        f"See '{ISSUES_SHEET}' and '{UNKNOWN_SHEET}'. {_IMPACT}"
    )
    if all(partition.table.frame.empty for partition in partitions):
        warning += ' No eligible classes; aggregate metrics are unavailable.'
    for sheet in workbook:
        if sheet in (unknown_sheet, issue_sheet):
            sheet.freeze_panes = 'A2'
            sheet.auto_filter.ref = sheet.dimensions
            sheet.column_dimensions['A'].width = 28
            sheet.column_dimensions['B'].width = 30
        elif preserve_annotations and (
            sheet.cell(1, 1).comment is not None or sheet.sheet_properties.tabColor is not None
        ):
            # A user annotation takes precedence; the active issue sheet carries the warning.
            if sheet is workbook.worksheets[0]:
                issue_sheet['A1'].comment = Comment(warning, _COUNT_COMMENT_AUTHOR)
        else:
            sheet.cell(1, 1).comment = Comment(warning, _COUNT_COMMENT_AUTHOR)
            sheet.sheet_properties.tabColor = 'FFEB9C'


def annotate_count_issues(
    path: str | Path, partitions: Sequence[CountPartition], *, layers: Sequence[MetadataLayer] = ()
) -> None:
    """Append training-count diagnostics to a recovered workbook when issues exist."""
    if not any(partition.issues for partition in partitions):
        return
    destination = Path(path)
    workbook = load_workbook(BytesIO(original_workbook_layers(destination.read_bytes(), layers)))
    try:
        _write_count_issues(workbook, partitions, preserve_annotations=True)
        with staged_outputs([destination], overwrite=True) as (output,):
            workbook.save(output)
    finally:
        workbook.close()


def _write_populations(workbook: Workbook, populations: Mapping[str, PopulationEvidence]) -> None:
    if DATASET_COUNTS_SHEET in workbook:
        old = workbook[DATASET_COUNTS_SHEET]
        if [cell.value for cell in old[1]] != _POPULATION_HEADER:
            raise ValueError(
                f'Reserved population worksheet already exists: {DATASET_COUNTS_SHEET}'
            )
        del workbook[DATASET_COUNTS_SHEET]
    sheet = workbook.create_sheet(DATASET_COUNTS_SHEET)
    _append(sheet, _POPULATION_HEADER)
    for role, population in populations.items():
        counts = population.counts or {}
        prefix = [role, population.model_name or 'NA', population.training_task_id or 'NA']
        classes = sorted({label for values in counts.values() for label in values})
        for split in dict.fromkeys(['train', 'val', 'test', *sorted(counts)]):
            values = counts.get(split)
            if values is None:
                _append(sheet, [*prefix, split, 'NA', 'NA'])
            elif classes:
                for label in classes:
                    _append(sheet, [*prefix, split, label, training_count(values.get(label, 0))])
            else:
                _append(sheet, [*prefix, split, 'NA', 0])
    sheet.freeze_panes = 'A2'
    sheet.auto_filter.ref = sheet.dimensions


def annotate_population_counts(
    path: Path,
    populations: Mapping[str, PopulationEvidence],
    *,
    layers: Sequence[MetadataLayer] = (),
) -> None:
    """Restore authenticated metric sheets and add or replace the original population sheet."""
    workbook = load_workbook(BytesIO(original_workbook_layers(path.read_bytes(), layers)))
    try:
        _write_populations(workbook, populations)
        with staged_outputs([path], overwrite=True) as (output,):
            workbook.save(output)
    finally:
        workbook.close()


def apply_training_counts(
    frame: pd.DataFrame,
    path: Path,
    counts: Mapping[str, object] | None,
    *,
    model: str = 'model',
    layers: Sequence[MetadataLayer] = (),
) -> tuple[TrainingCountIssue, ...]:
    """Update an indexed dashboard and its frame after a successful workbook write."""
    table = MetricsTable(frame.rename_axis(CLASS_COL).reset_index(), path.name, path)
    column = _find_train_col(frame) or TRAIN_COLUMN
    values = _training_values(table.frame[CLASS_COL], counts)
    updated = table.frame.copy()
    updated[column] = values
    partition = partition_counts(MetricsTable(updated, path.name, path), model)
    counts_by_class = dict(zip(updated[CLASS_COL], values, strict=True))
    workbook = load_workbook(BytesIO(original_workbook_layers(path.read_bytes(), layers)))
    try:
        _clear_dashboard_diagnostics(workbook)
        sheet = workbook.worksheets[0]
        headers = [cell.value for cell in sheet[1]]
        col = headers.index(column) + 1 if column in headers else len(headers) + 1
        sheet.cell(1, col, column)
        for row in range(2, sheet.max_row + 1):
            label = sheet.cell(row, 1).value
            if label in counts_by_class:
                value = counts_by_class[label]
                sheet.cell(row, col).value = 'NA' if value is None else excel_scalar(value)
        _write_count_issues(workbook, [partition], preserve_annotations=True)
        with staged_outputs([path], overwrite=True) as (output,):
            workbook.save(output)
    finally:
        workbook.close()
    frame[column] = values.to_numpy()
    return partition.issues
