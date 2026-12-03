"""Additive structured report entry points with explicit layout selection."""

import re
from collections.abc import Mapping, Sequence
from dataclasses import dataclass, field
from pathlib import Path
from typing import Literal, override

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font
from openpyxl.worksheet.worksheet import Worksheet
from pandas.api.types import is_integer_dtype

from report_generator.config import Config
from report_generator.core.reader import MetricsReader
from report_generator.core.writer import ExcelSheetWriter
from report_generator.reports.business.builder import (
    BusinessReportBuilder as LegacyBusinessReportBuilder,
)
from report_generator.reports.dev.builder import DevReportBuilder as LegacyDevReportBuilder
from report_generator.v2._outputs import staged_outputs
from report_generator.v2.counts import (
    PopulationEvidence,
    TrainingCountIssue,
    _write_count_issues,
    partition_counts,
)
from report_generator.v2.metrics import MetricsTable, read_metrics_table
from report_generator.v2.workbook import MetadataLayer


@dataclass(frozen=True)
class PresentationOptions:
    """Choose availability placement without changing aggregation populations."""

    counts: Literal['below_table', 'columns']
    count_title: str = 'Valid class counts (valid / eligible)'
    count_labels: Mapping[str, str] = field(
        default_factory=lambda: {
            'ap50': 'AP50',
            'ap75': 'AP75',
            'ap50_95': 'AP50-95',
        }
    )

    def __post_init__(self) -> None:
        if self.counts not in ('below_table', 'columns'):
            raise ValueError(f'Unknown count presentation: {self.counts!r}')
        if not isinstance(self.count_title, str) or not self.count_title:
            raise ValueError('Count title must be nonempty text')
        if any(
            not isinstance(key, str) or not isinstance(value, str)
            for key, value in self.count_labels.items()
        ):
            raise ValueError('Count labels must map text metrics to text labels')
        object.__setattr__(self, 'count_labels', dict(self.count_labels))


class _TableReader(MetricsReader):
    """Serve a supplied table where the legacy builders expect a workbook reader."""

    def __init__(self, table: MetricsTable) -> None:
        super().__init__(table.source_path or Path(table.source_name))
        self.table = table

    @override
    def read(self) -> pd.DataFrame:
        return self.table.frame.copy(deep=True)


class _TableInputs:
    """Guard supplied tables' source workbooks; tables carry no reader paths."""

    def _init_tables(self, model1: MetricsTable, model2: MetricsTable) -> None:
        self._tables = (model1, model2)

    def _check_output(self, output_path: Path, overwrite: bool) -> None:
        for table in self._tables:
            source = table.source_path
            if source is not None and (
                output_path.resolve() == source.resolve()
                or (output_path.exists() and source.exists() and output_path.samefile(source))
            ):
                raise ValueError(f'Output must not alias an input workbook: {output_path}')
        if output_path.exists() and not overwrite:
            raise FileExistsError(
                f'Output already exists: {output_path}; use --force to replace it'
            )


class _StructuredPresentation(_TableInputs):
    def _init_presentation(self, presentation: PresentationOptions) -> None:
        self._presentation = presentation
        self._pending_counts: dict[str, list[tuple[str, str]]] = {}

    def _write_metrics(
        self, writer: ExcelSheetWriter, sheet: Worksheet, frame: pd.DataFrame, *, sheet_title: str
    ) -> int:
        if self._presentation.counts == 'columns':
            return writer.write(sheet, frame, sheet_title=sheet_title)
        # The calculator appends generated coverage columns. Identify the
        # aggregate values directly, before rendering, so user metric headings
        # which happen to end in "coverage" remain ordinary metrics.
        class_col = writer._class_col
        mean = frame.loc[frame[class_col] == 'Среднее']
        if len(mean) != 1:
            raise ValueError(f'Report {sheet.title!r} must have exactly one mean row')
        columns = []
        counts = []
        for column in frame.columns:
            value = mean.iloc[0][column]
            if not isinstance(value, str) or re.fullmatch(r'\d+/\d+', value) is None:
                continue
            if not column.endswith(' coverage'):
                raise ValueError(
                    f'Report {sheet.title!r} has an unknown class-count header {column!r}'
                )
            metric = column.removesuffix(' coverage')
            label = self._presentation.count_labels.get(metric, metric)
            counts.append((f'{label}-valid-class-count', value))
            columns.append(column)
        if columns and list(frame.columns[-len(columns) :]) != columns:
            raise ValueError(f'Report {sheet.title!r} has non-trailing coverage columns')
        self._pending_counts[sheet.title] = counts
        return writer.write(sheet, frame.drop(columns=columns), sheet_title=sheet_title)

    def _finish_metrics_sheet(self, sheet: Worksheet) -> None:
        counts = self._pending_counts.pop(sheet.title, [])
        if not counts:
            return
        start = sheet.max_row + 2
        title = sheet.cell(start, 1, self._presentation.count_title)
        title.data_type = 's'
        title.font = Font(name='Calibri', bold=True)
        title.alignment = Alignment(wrap_text=True, vertical='center')
        sheet.row_dimensions[start].height = 32
        for row, (label, value) in enumerate(counts, start + 1):
            name = sheet.cell(row, 1, label)
            name.data_type = 's'
            name.alignment = Alignment(wrap_text=True, vertical='center')
            name.font = Font(name='Calibri', bold=True)
            count = sheet.cell(row, 2, value)
            count.data_type = 's'
            count.alignment = Alignment(horizontal='center', vertical='center')
            sheet.row_dimensions[row].height = 30
        sheet.column_dimensions['A'].width = max(sheet.column_dimensions['A'].width, 36)


class DevReportBuilder(_StructuredPresentation, LegacyDevReportBuilder):
    """Developer reporting over supplied exact-label tables; no file rereads."""

    def __init__(
        self,
        model1: MetricsTable,
        model2: MetricsTable,
        config: Config,
        *,
        presentation: PresentationOptions,
    ) -> None:
        self._init_tables(model1, model2)
        self._init_presentation(presentation)
        super().__init__(_TableReader(model1), _TableReader(model2), config)


class BusinessReportBuilder(_TableInputs, LegacyBusinessReportBuilder):
    """Business reporting over supplied exact-label tables; no file rereads.

    The business workbook has one fixed-column layout and shows no availability
    counts, so it takes no presentation options.
    """

    def __init__(self, model1: MetricsTable, model2: MetricsTable, config: Config) -> None:
        self._init_tables(model1, model2)
        super().__init__(_TableReader(model1), _TableReader(model2), config)


def _structured_detection_table(table: MetricsTable) -> MetricsTable:
    # Live detection records can carry these scientific values as integers.
    # Their serialized records use floats, which the developer writer displays
    # with explicit number formats. File replay retains the source cell inference.
    frame = table.frame
    numeric = [
        name
        for name in ('tp', 'fp', 'fn', 'cohen_kappa')
        if name in frame
        and is_integer_dtype(frame[name])
        and frame[name].between(-(2**53), 2**53).all()
    ]
    if not numeric:
        return table
    return MetricsTable(
        frame.astype(dict.fromkeys(numeric, float)), table.source_name, table.source_path
    )


def build_report_pair(
    candidate: MetricsTable | str | Path,
    baseline: MetricsTable | str | Path,
    dev_path: Path,
    business_path: Path,
    *,
    config: Config | str | Path | None = None,
    presentation: PresentationOptions | None = None,
    populations: Mapping[str, PopulationEvidence] | None = None,
    layers: Sequence[MetadataLayer] = (),
    overwrite: bool = False,
) -> tuple[TrainingCountIssue, ...]:
    """Build both reports with checkpoint training evidence and return their issues.

    Each supplied population overrides that role's dashboard training counts; a
    missing role uses the counts in its input table. Pass layers outermost first
    to authenticate file inputs. Structured tables retain their original source paths.
    """
    sources = []
    partitions = []
    populations = {} if populations is None else populations
    if set(populations) - {'candidate', 'baseline'}:
        raise ValueError('Report populations must use candidate and baseline roles')
    for role, value in (('candidate', candidate), ('baseline', baseline)):
        table = (
            _structured_detection_table(value)
            if isinstance(value, MetricsTable)
            else read_metrics_table(value, layers=layers)
        )
        if table.source_path is not None:
            sources.append(table.source_path)
        if not {'ap50', 'f1_score'}.intersection(table.frame):
            raise ValueError(
                f'The {role} input is not a per-model metrics dashboard: {table.source_name}'
            )
        partitions.append(partition_counts(table, role, populations.get(role)))
    settings = config if isinstance(config, Config) else Config.load(config)
    if isinstance(config, (Path, str)):
        sources.append(Path(config))
    supplied, reference = (p.table for p in partitions)
    with staged_outputs([dev_path, business_path], inputs=sources, overwrite=overwrite) as outputs:
        DevReportBuilder(
            supplied,
            reference,
            settings,
            presentation=presentation or PresentationOptions(counts='below_table'),
        ).build(outputs[0])
        BusinessReportBuilder(supplied, reference, settings).build(outputs[1])
        issues = tuple(issue for part in partitions for issue in part.issues)
        if issues:
            for path in outputs:
                workbook = load_workbook(path)
                try:
                    _write_count_issues(workbook, partitions)
                    workbook.save(path)
                finally:
                    workbook.close()
    return issues
