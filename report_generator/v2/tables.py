"""Write evaluation tables whose string values are literal data."""

import pandas as pd


def write_literal_table(
    writer: pd.ExcelWriter,
    name: str,
    frame: pd.DataFrame,
    *,
    index: bool,
    na_rep: str = '',
) -> None:
    """Write a new openpyxl worksheet, preserving text in data, headers and index."""
    if writer.engine != 'openpyxl':
        raise ValueError('Literal table writing requires an openpyxl ExcelWriter')
    if name.casefold() in {title.casefold() for title in writer.sheets}:
        raise ValueError(f'Worksheet already exists: {name}')
    frame.to_excel(writer, sheet_name=name, index=index, na_rep=na_rep)
    for row in writer.sheets[name]:
        for cell in row:
            # openpyxl infers formulas and Excel error types from literal strings.
            if cell.data_type in ('f', 'e') and isinstance(cell.value, str):
                cell.data_type = 's'
