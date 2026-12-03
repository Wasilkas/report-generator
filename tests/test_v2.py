"""Structured presentation preserves exact labels and legacy populations."""

import json
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment

from report_generator.config import Config
from report_generator.core.reader import MetricsReader
from report_generator.reports.dev.builder import DevReportBuilder as LegacyDev
from report_generator.v2 import (
    BusinessReportBuilder,
    DevReportBuilder,
    MetadataFormat,
    MetricsTable,
    PresentationOptions,
    annotate_count_issues,
    annotate_workbook,
    compact_report_counts,
    partition_counts,
    read_metrics_table,
)


def frame(labels, values, counts=None):
    return pd.DataFrame(
        {
            'Класс': labels,
            'Количество примеров train': counts or [30] * len(labels),
            'f1_score': values,
            'ap50': values,
            'perebrak': [0.1] * len(labels),
            'nedobrak': [0.2] * len(labels),
            'confidence': [0.5] * len(labels),
        }
    )


def sheet_snapshot(sheet):
    return {
        'cells': [
            (c.coordinate, c.value, c.data_type, c.number_format, str(c._style))
            for row in sheet
            for c in row
            if c.value is not None
        ],
        'freeze': sheet.freeze_panes,
        'widths': {key: value.width for key, value in sheet.column_dimensions.items()},
        'heights': {key: value.height for key, value in sheet.row_dimensions.items()},
        'merges': str(sheet.merged_cells),
    }


def test_annotate_count_issues_without_issues_leaves_missing_workbook_untouched(tmp_path):
    eligible = partition_counts(MetricsTable(frame(['001'], [0.8]), 'source'), 'candidate')
    missing = tmp_path / 'unused' / 'dashboard.xlsx'
    for partitions in [(), (eligible,)]:
        assert annotate_count_issues(missing, partitions) is None
    assert not missing.parent.exists()


def test_annotate_count_issues_recovers_layers_and_preserves_worksheet_annotations(tmp_path):
    path = tmp_path / 'report.xlsx'
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'Metrics'
    sheet['A1'] = 'Class'
    sheet['A1'].comment = Comment('Keep this comment', 'Reviewer')
    sheet.sheet_properties.tabColor = 'FF0000'
    sheet['B2'] = '=1+2'
    sheet['B2'].number_format = '0.00%'
    workbook.save(path)
    workbook.close()
    layer = MetadataFormat('customXml/notes.xml', 'urn:notes', 'notes', '1', 'notes')
    annotate_workbook(path, banner_lines=['Banner'], metadata_texts={}, format=layer)
    partitions = [
        partition_counts(MetricsTable(frame([label], [0.8], [None]), role), role)
        for label, role in [('=part', 'candidate'), ('002', 'baseline')]
    ]
    annotate_count_issues(str(path), partitions, layers=[(layer, None)])

    book = load_workbook(path)
    try:
        metric = book['Metrics']
        assert metric['A1'].value == 'Class'
        assert metric['A1'].comment.text == 'Keep this comment'
        assert metric.sheet_properties.tabColor.rgb == '00FF0000'
        assert metric['B2'].value == '=1+2'
        assert metric['B2'].number_format == '0.00%'
        assert book.active.title == 'Report issues'
        assert '2 unavailable training counts' in book.active['A1'].comment.text
        assert list(book.active.values)[1][0:2] == ('candidate', '=part')
        unknown = book['Unknown training count']
        assert [cell.value for cell in unknown['B']][1:] == ['=part', '002']
        assert unknown['B2'].data_type == 's'
    finally:
        book.close()


@pytest.mark.parametrize(
    'title', ['Report issues', 'Unknown training count', 'report issues', 'UNKNOWN TRAINING COUNT']
)
def test_annotate_count_issues_rejects_reserved_worksheets_before_publication(tmp_path, title):
    path = tmp_path / 'report.xlsx'
    workbook = Workbook()
    workbook.create_sheet(title)['A1'] = 'User data'
    workbook.save(path)
    workbook.close()
    original = path.read_bytes()
    partition = partition_counts(MetricsTable(frame(['001'], [0.8], [None]), 'source'), 'model')
    with pytest.raises(ValueError, match='Reserved count diagnostics worksheet'):
        annotate_count_issues(path, [partition])
    assert path.read_bytes() == original


SCENARIOS = ['shared', 'disjoint', 'asymmetric', 'empty']
BELOW_TABLE_FIXTURE = Path(__file__).parent / 'fixtures/dev-below-table-layout.json'


def scenario_tables(tmp_path, scenario):
    """Write the new and prod inputs of one layout scenario and return their paths."""
    if scenario == 'disjoint':
        one, two = frame(['new'], [0.0]), frame(['deleted'], [0.8])
    else:
        one = frame(
            ['shared', 'new', 'filtered'],
            [0.8, 0.0, None],
            [0, 0, 0]
            if scenario == 'empty'
            else ([30, 30, 0] if scenario == 'asymmetric' else [30, 30, 30]),
        )
        two = frame(
            ['shared', 'deleted', 'filtered'],
            [0.6, 0.4, 0.7],
            [0, 0, 0] if scenario == 'empty' else [30, 30, 30],
        )
    paths = [tmp_path / 'new.xlsx', tmp_path / 'prod.xlsx']
    for table, path in zip([one, two], paths, strict=True):
        table.to_excel(path, index=False)
    return paths


def plain(value):
    """An openpyxl colour is an RGB string, a theme index or a palette index."""
    return [value.type, value.value] if hasattr(value, 'rgb') else value


def cell_record(cell):
    """Describe one cell by what a reader sees; style identifiers are package-local."""
    font, fill, alignment, border = cell.font, cell.fill, cell.alignment, cell.border
    return [
        cell.coordinate,
        cell.value,
        cell.data_type,
        cell.number_format,
        [
            plain(getattr(font, name))
            for name in ('name', 'sz', 'b', 'i', 'u', 'strike', 'vertAlign', 'color')
        ],
        [plain(getattr(fill, name)) for name in ('patternType', 'fgColor', 'bgColor')],
        [
            getattr(alignment, name)
            for name in (
                'horizontal',
                'vertical',
                'wrap_text',
                'text_rotation',
                'indent',
                'shrink_to_fit',
            )
        ],
        [getattr(border, side).style for side in ('left', 'right', 'top', 'bottom')],
    ]


def layout_record(path):
    workbook = load_workbook(path)
    record = {
        'order': workbook.sheetnames,
        'sheets': {
            sheet.title: {
                'cells': [cell_record(cell) for row in sheet for cell in row],
                'freeze': sheet.freeze_panes,
                'widths': {key: value.width for key, value in sheet.column_dimensions.items()},
                'heights': {str(key): value.height for key, value in sheet.row_dimensions.items()},
                'merges': str(sheet.merged_cells),
            }
            for sheet in workbook
        },
    }
    workbook.close()
    return json.loads(json.dumps(record, ensure_ascii=False))


@pytest.mark.parametrize('scenario', SCENARIOS)
def test_structured_and_legacy_equivalent_calculations_and_layout(tmp_path, scenario):
    # The business builder has one layout and its own tests; see test_business_layout.py.
    paths = scenario_tables(tmp_path, scenario)
    config = Config.load()
    old_path, new_path = tmp_path / 'old.xlsx', tmp_path / 'new-report.xlsx'
    LegacyDev(*(MetricsReader(path) for path in paths), config).build(old_path)
    tables = [read_metrics_table(path) for path in paths]
    before = [table.frame.copy(deep=True) for table in tables]
    DevReportBuilder(*tables, config, presentation=PresentationOptions(counts='columns')).build(
        new_path
    )
    assert layout_record(new_path) == layout_record(old_path)
    for table, snapshot in zip(tables, before, strict=True):
        pd.testing.assert_frame_equal(table.frame, snapshot)


@pytest.mark.parametrize('scenario', SCENARIOS)
def test_below_table_counts_layout_matches_the_recorded_workbook(tmp_path, scenario):
    paths = scenario_tables(tmp_path, scenario)
    tables = [read_metrics_table(path) for path in paths]
    before = [table.frame.copy(deep=True) for table in tables]
    report = tmp_path / 'report.xlsx'
    DevReportBuilder(
        *tables, Config.load(), presentation=PresentationOptions(counts='below_table')
    ).build(report)
    expected = json.loads(BELOW_TABLE_FIXTURE.read_text(encoding='utf-8'))[scenario]
    assert layout_record(report) == expected
    for table, snapshot in zip(tables, before, strict=True):
        pd.testing.assert_frame_equal(table.frame, snapshot)


@pytest.mark.parametrize('scenario', SCENARIOS)
def test_deprecated_count_compaction_still_produces_the_recorded_layout(tmp_path, scenario):
    paths = scenario_tables(tmp_path, scenario)
    config = Config.load()
    report = tmp_path / 'report.xlsx'
    LegacyDev(*(MetricsReader(path) for path in paths), config).build(report)
    names = (config.sheet_names.model1, config.sheet_names.model2, config.sheet_names.comparison)
    with pytest.warns(DeprecationWarning, match='compact_report_counts is deprecated'):
        compact_report_counts(report, names)
    expected = json.loads(BELOW_TABLE_FIXTURE.read_text(encoding='utf-8'))[scenario]
    assert layout_record(report) == expected


@pytest.mark.parametrize('builder', [DevReportBuilder, BusinessReportBuilder])
def test_lexical_classes_numeric_footers_and_direct_availability(tmp_path, builder):
    labels = ['0001', '1', 'NA', ' 1 ', '0002', 0.5, 'Среднее', '=safe']
    source = tmp_path / 'source.xlsx'
    data = frame(
        labels, [0.1, 0.2, 0.3, None, 0.5, 0.99, 0.99, 0.2], [30, 30, 30, 30, 0, 30, 30, 30]
    )
    # The XLSX input needs literal string typing for formula-like class names.
    data.to_excel(source, index=False)
    workbook = load_workbook(source)
    workbook.active.cell(9, 1).data_type = 's'
    workbook.save(source)
    workbook.close()
    table = read_metrics_table(source)
    assert table.frame['Класс'].tolist() == ['0001', '1', 'NA', ' 1 ', '0002', '=safe']
    assert MetricsReader(source).read()['Класс'].tolist() == ['=safe']
    config = Config.load()
    output = tmp_path / 'output.xlsx'
    if builder is BusinessReportBuilder:
        with pytest.warns(UserWarning, match='Unavailable business values') as caught:
            builder(table, table, config).build(output)
        # The class with no F1 value is reported once for each model.
        reported = [str(w.message) for w in caught if w.category is UserWarning]
        expected = "Unavailable business values in 'f1_score': 1/5 classes"
        assert len(reported) == 2
        assert all(message.startswith(expected) for message in reported)
    else:
        options = PresentationOptions(counts='below_table')
        builder(table, table, config, presentation=options).build(output)
    workbook = load_workbook(output)
    for title in [
        config.sheet_names.model1,
        config.sheet_names.model2,
        config.sheet_names.comparison,
    ]:
        sheet = workbook[title]
        rows = {sheet.cell(r, 1).value: r for r in range(3, sheet.max_row + 1)}
        assert {'0001', '1', 'NA', ' 1 ', '=safe'} <= rows.keys()
        assert '0002' not in rows
        assert sheet.cell(rows['=safe'], 1).data_type == 's'
        if builder is BusinessReportBuilder:
            # The business layout shows no availability counts.
            assert not any(str(name).endswith('-valid-class-count') for name in rows)
        else:
            assert sheet.cell(rows['AP50-valid-class-count'], 2).value == '4/5'
        assert not any(str(c.value).endswith(' coverage') for c in sheet[2])
    workbook.close()


def test_custom_translations_keep_metric_and_count_source_names(tmp_path):
    # Business translations never rename developer headers or their count labels.
    builder = DevReportBuilder
    settings = tmp_path / 'config.yaml'
    settings.write_text(
        'business:\n  column_translations:\n    ap50: AP custom\n'
        '    ap50 coverage: AP availability\n'
        '    absent coverage: Availability custom\n'
        '    unused: f1_score coverage\n'
    )
    data = frame(['A', 'B'], [0, None])
    data['Availability custom'] = [0.4, 0.6]
    table = MetricsTable(data, 'source.xlsx')
    config = Config.load(settings)
    output = tmp_path / 'result.xlsx'
    builder(table, table, config, presentation=PresentationOptions(counts='below_table')).build(
        output
    )
    workbook = load_workbook(output)
    for title in (
        config.sheet_names.model1,
        config.sheet_names.model2,
        config.sheet_names.comparison,
    ):
        sheet = workbook[title]
        headers = [c.value for c in sheet[2]]
        assert 'AP availability' not in headers
        assert 'Availability custom' in headers
        rows = {sheet.cell(r, 1).value: r for r in range(3, sheet.max_row + 1)}
        assert sheet.cell(rows['AP50-valid-class-count'], 2).value == '1/2'
        assert sheet.cell(rows['Availability custom-valid-class-count'], 2).value == '2/2'
    workbook.close()


@pytest.mark.parametrize(
    ('labels', 'ids', 'error'),
    [
        (['0001', '0001'], [1, 2], 'Duplicate classes'),
        (['0001', '1'], [1, 1], 'ID values'),
        (['0001', '1'], [1, None], 'ID values'),
        (['0001', '1'], [1, float('inf')], 'ID values'),
        (['0001', 0.5], [1, 2], 'lexical classes'),
    ],
)
def test_structured_validation(labels, ids, error):
    with pytest.raises(ValueError, match=error):
        MetricsTable(pd.DataFrame({'Класс': labels, 'ID': ids}), 'invalid.xlsx')


def test_structured_snapshot_and_output_overwrite_aliases(tmp_path):
    data = frame(['cat'], [0.8])
    table = MetricsTable(data, 'source.xlsx')
    data.loc[0, 'Класс'] = 'changed'
    assert table.frame.loc[0, 'Класс'] == 'cat'
    source = tmp_path / 'source.xlsx'
    data.to_excel(source, index=False)
    table = read_metrics_table(source)
    builder = DevReportBuilder(
        table, table, Config.load(), presentation=PresentationOptions(counts='below_table')
    )
    with pytest.raises(ValueError, match='alias'):
        builder.build(source, overwrite=True)
    for link in [tmp_path / 'symlink.xlsx', tmp_path / 'hardlink.xlsx']:
        if link.name.startswith('symlink'):
            link.symlink_to(source)
        else:
            link.hardlink_to(source)
        with pytest.raises(ValueError, match='alias'):
            builder.build(link, overwrite=True)
    output = tmp_path / 'output.xlsx'
    builder.build(output)
    with pytest.raises(FileExistsError):
        builder.build(output)
    builder.build(output, overwrite=True)


def test_explicit_count_title_and_labels_are_literal(tmp_path):
    table = MetricsTable(frame(['cat'], [0.8]), 'source.xlsx')
    options = PresentationOptions(
        counts='below_table', count_title='=literal', count_labels={'ap50': '=custom'}
    )
    output = tmp_path / 'output.xlsx'
    DevReportBuilder(table, table, Config.load(), presentation=options).build(output)
    workbook = load_workbook(output)
    for title in (
        Config.load().sheet_names.model1,
        Config.load().sheet_names.model2,
        Config.load().sheet_names.comparison,
    ):
        sheet = workbook[title]
        cells = {cell.value: cell for row in sheet for cell in row if isinstance(cell.value, str)}
        assert cells['=literal'].data_type == 's'
        assert cells['=custom-valid-class-count'].data_type == 's'
    workbook.close()
