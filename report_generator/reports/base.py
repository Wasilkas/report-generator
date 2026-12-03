"""BaseReportBuilder: abstract base class for all report builders."""

from abc import ABC, abstractmethod
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from report_generator.app_config import CLASS_COL, REASON_COL, TRAIN_COUNT_DISPLAY_COL
from report_generator.config import Config
from report_generator.core.calculator import (
    ClassFilter,
    ComparisonCalculator,
    MeanRowCalculator,
    _find_train_col,
)
from report_generator.core.reader import MetricsReader
from report_generator.core.writer import ExcelSheetWriter


def _active_sheet(workbook: Workbook) -> Worksheet:
    """Return the worksheet a new workbook starts with."""
    sheet = workbook.active
    if not isinstance(sheet, Worksheet):
        raise TypeError('The workbook has no active worksheet')
    return sheet


class BaseReportBuilder(ABC):
    """Abstract base for Excel report builders.

    Subclasses must implement :meth:`build`.
    """

    def __init__(
        self,
        model1_reader: MetricsReader,
        model2_reader: MetricsReader,
        config: Config,
    ) -> None:
        self.model1_reader = model1_reader
        self.model2_reader = model2_reader
        self._config = config
        self._filter = ClassFilter(config)
        self._mean_calc = MeanRowCalculator(config)
        self._cmp_calc = ComparisonCalculator(config)

    def _check_output(self, output_path: Path, overwrite: bool) -> None:
        for reader in (self.model1_reader, self.model2_reader):
            source = reader.file_path
            if output_path.resolve() == source.resolve() or (
                output_path.exists() and source.exists() and output_path.samefile(source)
            ):
                raise ValueError(f'Output must not alias an input workbook: {output_path}')
        if output_path.exists() and not overwrite:
            raise FileExistsError(
                f'Output already exists: {output_path}; use --force to replace it'
            )

    def _prepare(
        self, raw1: pd.DataFrame, raw2: pd.DataFrame
    ) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
        df1, train1 = self._filter.split(raw1)
        df2, train2 = self._filter.split(raw2)
        common = set(df1[CLASS_COL]) & set(df2[CLASS_COL])
        rows = []
        for raw, peer, train, model, unmatched_reason in [
            (raw1, raw2, train1, 'Новая модель', 'Только в новой модели'),
            (raw2, raw1, train2, 'Прод модель', 'Только в прод модели'),
        ]:
            train_col = _find_train_col(raw)
            train_reasons = dict(zip(train[CLASS_COL], train[REASON_COL], strict=True))
            peer_classes = set(peer[CLASS_COL])
            for _, row in raw.iterrows():
                cls = row[CLASS_COL]
                if cls in common:
                    continue
                reasons = []
                if cls in train_reasons:
                    reasons.append(train_reasons[cls])
                if cls not in peer_classes:
                    reasons.append(unmatched_reason)
                if not reasons:
                    reasons.append('Исключен из сравнения: мало примеров train в другой модели')
                rows.append(
                    {
                        CLASS_COL: cls,
                        TRAIN_COUNT_DISPLAY_COL: row[train_col] if train_col else None,
                        REASON_COL: '; '.join(reasons),
                        'Модель': model,
                    }
                )
        excluded = pd.DataFrame(
            rows, columns=[CLASS_COL, TRAIN_COUNT_DISPLAY_COL, REASON_COL, 'Модель']
        )
        columns = df1.columns.union(df2.columns, sort=False)
        return df1.reindex(columns=columns), df2.reindex(columns=columns), excluded

    def _display_with_mean(self, df: pd.DataFrame, classes: list[str]) -> pd.DataFrame:
        """Compute aggregates before adding missing display rows."""
        own = self._mean_calc.append_mean_row(df)
        display = df.set_index(CLASS_COL).reindex(classes).reset_index()
        return pd.concat([display, own.iloc[[-1]]], ignore_index=True)

    def _comparison_with_mean(
        self, df1: pd.DataFrame, df2: pd.DataFrame, classes: list[str]
    ) -> pd.DataFrame:
        differences = self._cmp_calc.compute(df1, df2)
        shared = set(df1[CLASS_COL]) & set(df2[CLASS_COL])
        return self._display_with_mean(differences[differences[CLASS_COL].isin(shared)], classes)

    @staticmethod
    def _population_note_lines(df1: pd.DataFrame, df2: pd.DataFrame) -> list[str]:
        shared = set(df1[CLASS_COL]) & set(df2[CLASS_COL])
        return [
            (
                f'Средние и вердикт: собственный набор допустимых классов каждой модели '
                f'(новая: {len(df1)}, прод: {len(df2)});'
            ),
            f'среднее разниц: общих классов {len(shared)}.',
            'Наборы могут различаться;',
            'NA — отсутствующие или отфильтрованные данные.',
            'Причины отсутствия сравнения приведены на листе исключений.',
        ]

    @classmethod
    def _population_note(cls, df1: pd.DataFrame, df2: pd.DataFrame) -> str:
        return ' '.join(cls._population_note_lines(df1, df2))

    def _write_metrics(
        self, writer: ExcelSheetWriter, sheet: Worksheet, frame: pd.DataFrame, *, sheet_title: str
    ) -> int:
        """Render metrics through the shared writer; legacy layout stays unchanged."""
        return writer.write(sheet, frame, sheet_title=sheet_title)

    def _finish_metrics_sheet(self, sheet: Worksheet) -> None:
        """Compatibility hook for explicitly requested structured presentation."""

    @abstractmethod
    def build(self, output_path: str | Path, *, overwrite: bool = False) -> None: ...
