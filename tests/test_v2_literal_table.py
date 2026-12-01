"""Class names must survive both ordinary and data-only XLSX reads."""

import pandas as pd
import pytest
from openpyxl import load_workbook

from report_generator import v2


@pytest.mark.parametrize('data_only', [False, True])
def test_literal_class_labels_in_data_index_and_headers(tmp_path, data_only):
    path = tmp_path / 'evaluation.xlsx'
    with pd.ExcelWriter(path, engine='openpyxl') as writer:
        frame = pd.DataFrame({'=part': [3], 'class_name': ['#N/A']}, index=['001'])
        v2.write_literal_table(writer, 'metrics', frame, index=True)
        v2.write_literal_table(writer, 'classes', pd.DataFrame({'name': ['=part']}), index=False)
    workbook = load_workbook(path, data_only=data_only)
    try:
        for address, expected in [('A2', '001'), ('B1', '=part'), ('C2', '#N/A')]:
            cell = workbook['metrics'][address]
            assert (cell.value, cell.data_type) == (expected, 's')
        assert workbook['metrics']['B2'].value == 3
        assert workbook['classes']['A2'].value == '=part'
    finally:
        workbook.close()
