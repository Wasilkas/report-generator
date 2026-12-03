"""ExcelSheetWriter: renders a DataFrame onto an openpyxl worksheet."""

import math
from collections.abc import Set
from typing import Any, Callable

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from report_generator.app_config import CLASS_COL
from report_generator.config import ColorsConfig, Config
from report_generator.core.counts import excel_scalar

# ── Static style constants (not configurable) ──────────────────────────────────

_HEADER_FONT = Font(bold=True, name='Calibri')
_MEAN_FONT = Font(bold=True, italic=True, name='Calibri')
_DEFAULT_FONT = Font(name='Calibri')

_CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
_LEFT = Alignment(horizontal='left', vertical='center')

# ColorFn signature: (column_name, numeric_value) -> PatternFill | None
ColorFn = Callable[[str, float], 'PatternFill | None']


def _fill(hex_color: str) -> PatternFill:
    return PatternFill('solid', fgColor=hex_color)


def _comparison_colors(
    colors: ColorsConfig,
    *,
    higher_is_better: Set[str],
    lower_is_better: Set[str],
    higher_threshold: float,
    lower_threshold: float,
) -> ColorFn:
    positive = _fill(colors.positive)
    negative = _fill(colors.negative)

    def color(col: str, delta: float) -> PatternFill | None:
        if col in higher_is_better:
            improvement, threshold = delta, higher_threshold
        elif col in lower_is_better:
            improvement, threshold = -delta, lower_threshold
        else:
            return None
        if improvement > 0:
            return positive
        if improvement < -threshold:
            return negative
        return None

    return color


# ── Writer ─────────────────────────────────────────────────────────────────────


class ExcelSheetWriter:
    """Writes a DataFrame (with optional 'Среднее' row) to a worksheet.

    Parameters
    ----------
    config:
        Report configuration (colors, column format sets, …).
    color_fn:
        Optional callable ``(col_name, value) -> PatternFill | None`` applied
        to every numeric data cell.
    format_map:
        Optional ``{column_name: excel_format_string}`` mapping.  When provided,
        it takes full priority over the config-based ratio_cols / int_cols logic
        and is applied to both int and float numeric values.  Columns absent from
        the map fall back to ``"0.0000"``.  When *not* provided, the existing
        config-based logic is used (floats only).
    """

    def __init__(
        self,
        config: Config,
        color_fn: ColorFn | None = None,
        format_map: dict[str, str] | None = None,
        class_col: str = CLASS_COL,
    ) -> None:
        self._config = config
        self._color_fn = color_fn
        self._format_map = format_map
        self._class_col = class_col

        self._header_fill = _fill(config.colors.header)
        self._mean_fill = _fill(config.colors.mean)
        self._pos_fill = _fill(config.colors.positive)
        self._neg_fill = _fill(config.colors.negative)

    @classmethod
    def with_comparison_colors(cls, config: Config) -> 'ExcelSheetWriter':
        """Create a writer with per-column comparison-sheet coloring."""
        color_fn = _comparison_colors(
            config.colors,
            higher_is_better=config.better_higher_cols,
            lower_is_better=config.better_lower_cols,
            higher_threshold=config.degradation_threshold,
            lower_threshold=config.degradation_threshold,
        )
        return cls(config, color_fn=color_fn)

    # ── Public API ─────────────────────────────────────────────────────────────

    def write(self, ws: Worksheet, df: pd.DataFrame, sheet_title: str = '') -> int:
        """Write *df* to *ws* and return the last data row index (1-based)."""
        row_offset = 0

        if sheet_title:
            title_cell = ws.cell(1, 1, sheet_title)
            title_cell.font = Font(bold=True, size=13, name='Calibri')
            row_offset = 1

        self._write_header(ws, df, row_offset)
        self._write_rows(ws, df, row_offset)
        self._autofit_columns(ws)
        self._freeze_header(ws, row_offset)

        return row_offset + len(df) + 1  # header row + data rows

    # ── Private helpers ────────────────────────────────────────────────────────

    def _write_header(self, ws: Worksheet, df: pd.DataFrame, row_offset: int) -> None:
        for c_idx, col in enumerate(df.columns, 1):
            cell = ws.cell(row_offset + 1, c_idx)
            cell.value = col
            cell.data_type = 's'
            cell.font = _HEADER_FONT
            cell.fill = self._header_fill
            cell.alignment = _CENTER

    def _write_rows(self, ws: Worksheet, df: pd.DataFrame, row_offset: int) -> None:
        col_names = list(df.columns)
        for r_idx, (_, row) in enumerate(df.iterrows(), row_offset + 2):
            is_mean = str(row.get(self._class_col, '')) == 'Среднее'

            for c_idx, col in enumerate(col_names, 1):
                raw = row[col]
                val = _clean(raw)
                if val is None:
                    val = 'NA'
                cell = ws.cell(r_idx, c_idx)
                cell.value = excel_scalar(val)
                if isinstance(val, str):
                    cell.data_type = 's'
                cell.font = _MEAN_FONT if is_mean else _DEFAULT_FONT
                cell.alignment = _LEFT if col == self._class_col else _CENTER

                # Fill
                if is_mean and val != 'NA':
                    cell.fill = self._mean_fill
                elif self._color_fn is not None and isinstance(val, (int, float)):
                    fill = self._color_fn(col, val)
                    if fill is not None:
                        cell.fill = fill

                # Number format
                if isinstance(val, (int, float)) and not (
                    isinstance(val, float) and math.isnan(val)
                ):
                    if self._format_map is not None:
                        cell.number_format = self._format_map.get(col, '0.0000')
                    elif isinstance(val, float):
                        if col in self._config.ratio_cols:
                            cell.number_format = '0.0000'
                        elif col in self._config.int_cols:
                            cell.number_format = '0'
                        else:
                            cell.number_format = '0.0000'

    def _autofit_columns(self, ws: Worksheet) -> None:
        for col_cells in ws.columns:
            max_len = 0
            # Every cell a worksheet yields has a column; the stubs allow None for MergedCell.
            col_letter = get_column_letter(col_cells[0].column)  # type: ignore[arg-type]
            for cell in col_cells:
                if cell.value:
                    max_len = max(max_len, len(str(cell.value)))
            ws.column_dimensions[col_letter].width = min(max(max_len + 2, 12), 40)

    def _freeze_header(self, ws: Worksheet, row_offset: int) -> None:
        ws.freeze_panes = ws.cell(row_offset + 2, 2).coordinate


# ── Legend writers ─────────────────────────────────────────────────────────────


def write_comparison_legend(
    ws: Worksheet, start_row: int, config: Config, *, business: bool = False
) -> None:
    """Write a colour legend for the comparison sheet starting at *start_row*."""
    pos_fill = _fill(config.colors.positive)
    neg_fill = _fill(config.colors.negative)

    label = ws.cell(start_row, 1, 'Легенда:')
    label.font = Font(bold=True, name='Calibri')

    entries = [
        (pos_fill, 'Улучшение'),
        (neg_fill, f'Значительное ухудшение (абс. разница > {config.degradation_threshold})'),
        (None, 'Незначительное изменение'),
        (None, 'NA — разница недоступна; цветовая оценка не применяется'),
    ]
    if business:
        entries[1] = (
            neg_fill,
            (
                f'Ухудшение: доли > {config.degradation_threshold}; '
                f'перебраковка/недобраковка > {config.business.comparison_pct_threshold} п.п.'
            ),
        )
    for i, (fill, text) in enumerate(entries, start_row + 1):
        color_cell = ws.cell(i, 1)
        if fill is not None:
            color_cell.fill = fill
        # The business legend puts the text on the coloured cell itself.
        text_cell = color_cell if business else ws.cell(i, 2)
        text_cell.value = text
        text_cell.font = Font(name='Calibri')


# ── Helpers ────────────────────────────────────────────────────────────────────


def _clean(val: Any) -> Any:
    """Normalize unavailable values to None; the sheet writer renders them as NA."""
    if val is None:
        return None
    try:
        if pd.isna(val):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(val, float) and not math.isfinite(val):
        return None
    return val
