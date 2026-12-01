"""Standalone rendering across the lexical, population, and package boundaries."""

import csv

import pandas as pd
import pytest
from openpyxl import load_workbook

from report_generator import v2

TRAIN = 'Количество примеров train'
DISPLAY = v2.MetadataFormat('customXml/alias.xml', 'urn:labels', 'display', '1', 'alias')
IDENTITY = v2.MetadataFormat('customXml/model.xml', 'urn:model', 'model', '1', 'id')


def dashboard():
    return pd.DataFrame(
        {
            'Класс': ['001', '=rare', '#N/A', 'peer'],
            TRAIN: ['40', None, '2.5', 0],
            'ap50': [0.8, 0.1, 0.2, 0.4],
            'f1_score': [0.6, 0.2, 0.3, 0.4],
            'perebrak': [0.1] * 4,
            'nedobrak': [0.1] * 4,
        }
    )


def annotation(path, fmt, **kwargs):
    v2.annotate_workbook(
        path,
        banner_lines=['Footer'],
        metadata_texts={'owner': 'test'},
        format=fmt,
        placement='bottom',
        **kwargs,
    )


def checked_owner(root):
    assert [child.text for child in root if child.tag.endswith('}owner')] == ['test']


def test_recover_layers_and_reject_edits_and_collisions(tmp_path):
    source = tmp_path / 'source.xlsx'
    pd.DataFrame({'Класс': ['001', 'cat'], 'ap50': [0.3, 0.8]}).to_excel(source, index=False)
    original = source.read_bytes()
    with pytest.raises(ValueError, match='collision'):
        annotation(source, DISPLAY, display_labels={'001': 'cat'})
    assert source.read_bytes() == original
    with pytest.raises(ValueError, match='schema'):

        def reject(root):
            raise ValueError('schema')

        annotation(source, DISPLAY, validate=reject)
    assert source.read_bytes() == original
    annotation(source, DISPLAY, display_labels={'001': '=cat'}, validate=checked_owner)
    annotation(source, IDENTITY, validate=checked_owner, banner_links=['https://example.org/1'])
    book = load_workbook(source)
    assert book.active['A2'].value == '=cat' and book.active['A2'].data_type == 's'
    assert any(c.hyperlink for c in book.active['A'])
    book.close()
    layers = [(IDENTITY, checked_owner), (DISPLAY, checked_owner)]
    assert v2.original_workbook_layers(source.read_bytes(), layers) == original
    table = v2.read_metrics_table(source, layers=layers)
    assert table.frame['Класс'].tolist() == ['001', 'cat']
    assert table.source_path == source
    from io import BytesIO
    from zipfile import ZipFile

    edited = BytesIO()
    with ZipFile(source) as src, ZipFile(edited, 'w') as dst:
        for name in src.namelist():
            dst.writestr(name, src.read(name) + (b' ' if name == 'xl/styles.xml' else b''))
    with pytest.raises(ValueError, match='changed'):
        v2.original_workbook_layers(edited.getvalue(), layers)


def test_paired_tables_checkpoint_counts_and_retry(tmp_path):
    frame = dashboard()
    source = tmp_path / 'source.xlsx'
    frame.to_excel(source, index=False)
    candidate = v2.MetricsTable(frame, 'candidate.xlsx', source)
    baseline = v2.MetricsTable(frame.iloc[[0, 3]], 'baseline.xlsx')
    populations = {
        'candidate': v2.PopulationEvidence(
            '=candidate',
            '001',
            {
                'train': {'001': '35', '=rare': None, '#N/A': 1.5},
                'test': {'001': 6},
            },
        )
    }
    cfg = tmp_path / 'config.yaml'
    cfg.write_text('min_train_count: 35\n')
    dev = tmp_path / 'dev.xlsx'
    biz = tmp_path / 'biz.xlsx'
    issues = v2.build_report_pair(
        candidate, baseline, dev, biz, config=cfg, populations=populations
    )
    assert [(i.model, i.class_name) for i in issues] == [
        ('candidate', '=rare'),
        ('candidate', '#N/A'),
    ]
    for path in (dev, biz):
        book = load_workbook(path)
        assert book.active.title == 'Report issues'
        assert book.worksheets[0]['A1'].comment.author == 'clearml-yolo'
        assert [c.value for c in book['Unknown training count']['B']][1:] == ['=rare', '#N/A']
        assert all(c.data_type == 's' for c in book['Unknown training count']['B'])
        assert 'Dataset counts' not in book.sheetnames
        book.close()
    annotated = tmp_path / 'population.xlsx'
    annotated.write_bytes(source.read_bytes())
    v2.annotate_population_counts(annotated, populations)
    book = load_workbook(annotated)
    assert ('candidate', '=candidate', '001', 'train', '001', 35) in list(
        book['Dataset counts'].values
    )
    assert ('candidate', '=candidate', '001', 'train', '=rare', 'NA') in list(
        book['Dataset counts'].values
    )
    assert ('candidate', '=candidate', '001', 'test', '=rare', 0) in list(
        book['Dataset counts'].values
    )
    assert ('candidate', '=candidate', '001', 'val', 'NA', 'NA') in list(
        book['Dataset counts'].values
    )
    book.close()
    snapshot = dev.read_bytes()
    with pytest.raises(FileExistsError):
        v2.build_report_pair(candidate, baseline, dev, biz)
    assert dev.read_bytes() == snapshot
    for target in [source, tmp_path / 'hardlink.xlsx']:
        if target != source:
            target.hardlink_to(source)
        with pytest.raises(ValueError, match='alias'):
            v2.build_report_pair(candidate, baseline, dev, target, overwrite=True)
        assert dev.read_bytes() == snapshot
    with pytest.raises(ValueError, match='alias'):
        v2.build_report_pair(candidate, baseline, dev, dev, overwrite=True)
    pd.testing.assert_frame_equal(candidate.frame, frame)


def test_dashboard_and_evaluation_sidecar_layouts(tmp_path):
    frame = dashboard().set_index('Класс').iloc[:2]
    single = tmp_path / 'single.xlsx'
    frame.to_excel(single)
    workbook = load_workbook(single)
    workbook.active['A3'].data_type = 's'
    workbook.save(single)
    workbook.close()
    v2.apply_training_counts(frame, single, {'001': 0, '=rare': None})
    assert frame[TRAIN].iloc[0] == 0 and pd.isna(frame[TRAIN].iloc[1])
    checked = load_workbook(single)
    assert checked.active.title == 'Report issues'
    checked.close()
    summary = {'precision': 1 / 3}
    candidate = tmp_path / 'candidate.xlsx'
    v2.write_candidate_workbook(candidate, frame, summary)
    book = load_workbook(candidate)
    assert book.sheetnames == ['Classes', 'Summary']
    assert book.active['A3'].data_type == 's' and book.active['A3'].value == '=rare'
    book.close()
    evidence = pd.DataFrame({'p': [1 / 3], 'class_name': ['001']})
    path = tmp_path / 'evaluation.xlsx'
    side = tmp_path / 'custom.csv'
    meta = tmp_path / 'methodology.csv'
    tables = v2.write_evaluation_workbook(
        path,
        pd.DataFrame([summary]),
        frame.reset_index(),
        frame,
        sidecars={side: evidence},
        methodology={'raw': ['001', 'Класс']},
        methodology_path=meta,
        populations={'model': v2.PopulationEvidence()},
    )
    assert list(tables.items()) == [('custom', side), ('methodology', meta)]
    assert side.read_text().splitlines() == ['p,class_name', '0.33333333333333331,001']
    with meta.open() as stream:
        assert list(csv.reader(stream)) == [['parameter', 'value'], ['raw', '["001", "Класс"]']]
    book = load_workbook(path)
    assert book.sheetnames == ['summary', 'per_class', 'confusion_matrix', 'Dataset counts']
    assert book['confusion_matrix']['A3'].value == '=rare'
    assert book['per_class']['A3'].data_type == 's'
    book.close()
    before = path.read_bytes()
    with pytest.raises(ValueError, match='alias'):
        v2.write_evaluation_workbook(
            path,
            pd.DataFrame(),
            frame,
            frame,
            sidecars={path: evidence},
            methodology={},
            methodology_path=meta,
        )
    assert path.read_bytes() == before


def test_file_replay_preserves_count_evidence_even_when_pandas_would_round_it(tmp_path):
    source = tmp_path / 'lexical.xlsx'
    raw = dashboard()
    raw['Класс'] = ['=part', '001', 'NA', 'huge']
    raw[TRAIN] = [True, '30.000000000000000000001', 30, '9007199254740993']
    raw.to_excel(source, index=False)
    book = load_workbook(source)
    book.active['A2'].data_type = 's'
    book.save(source)
    book.close()
    annotation(source, DISPLAY, display_labels={'=part': 'shown'})
    layers = [(DISPLAY, checked_owner)]
    table = v2.read_metrics_table(source, layers=layers)
    assert table.frame['Класс'].tolist() == ['=part', '001', 'NA', 'huge']
    part = v2.partition_counts(table, 'candidate')
    assert [issue.class_name for issue in part.issues] == ['=part', '001']
    assert part.table.frame[TRAIN].tolist() == [30, 9007199254740993]
    dev, biz = tmp_path / 'dev.xlsx', tmp_path / 'biz.xlsx'
    original = source.read_bytes()
    with pytest.raises(ValueError, match='alias'):
        v2.build_report_pair(source, source, dev, source, layers=layers, overwrite=True)
    assert source.read_bytes() == original and not dev.exists()
    issues = v2.build_report_pair(source, table, dev, biz, layers=layers)
    assert [(i.model, i.class_name) for i in issues] == [
        ('candidate', '=part'),
        ('candidate', '001'),
        ('baseline', '=part'),
        ('baseline', '001'),
    ]
    assert source.read_bytes() == original


def test_structured_scientific_fields_and_file_replay_keep_their_developer_formats(tmp_path):
    raw = dashboard().iloc[[0]].copy()
    raw['tp'] = 1
    raw['fp'] = 0
    raw['fn'] = 2
    raw['cohen_kappa'] = 0
    source = tmp_path / 'dashboard.xlsx'
    raw.to_excel(source, index=False)
    table = v2.MetricsTable(raw, source.name, source)
    for route, value, formats in [
        ('in_memory', table, ['0', '0', '0', '0.0000']),
        ('replay', source, ['General'] * 4),
    ]:
        dev = tmp_path / f'{route}.xlsx'
        v2.build_report_pair(value, value, dev, tmp_path / f'{route}_business.xlsx')
        book = load_workbook(dev)
        sheet = book['Прод модель']
        headers = [c.value for c in sheet[2]]
        numbers = [
            sheet.cell(3, headers.index(key) + 1) for key in ('tp', 'fp', 'fn', 'cohen_kappa')
        ]
        assert [c.value for c in numbers] == [1, 0, 2, 0]
        assert [c.number_format for c in numbers] == formats
        book.close()


def test_dashboard_can_replace_its_own_count_diagnostics(tmp_path):
    path = tmp_path / 'dashboard.xlsx'
    raw = dashboard().iloc[[0]].set_index('Класс')
    raw.to_excel(path)
    assert len(v2.apply_training_counts(raw, path, None)) == 1
    assert len(v2.apply_training_counts(raw, path, None)) == 1
    v2.apply_training_counts(raw, path, {'001': 30})
    book = load_workbook(path)
    assert book.sheetnames == ['Sheet1']
    assert book.active['A1'].comment is None
    assert book.active['B2'].value == 30
    book.close()


def test_sidecar_render_failure_preserves_existing_outputs(tmp_path):
    path = tmp_path / 'evaluation.xlsx'
    table = tmp_path / 'matches.csv'
    metadata = tmp_path / 'protocol.csv'
    for dest in [path, table, metadata]:
        dest.write_bytes(b'last complete run')
    frame = pd.DataFrame({'class_name': ['=part']})
    with pytest.raises(TypeError, match='JSON serializable'):
        v2.write_evaluation_workbook(
            path,
            frame,
            frame,
            frame,
            sidecars={table: frame},
            methodology={'invalid': object()},
            methodology_path=metadata,
        )
    assert all(f.read_bytes() == b'last complete run' for f in (path, table, metadata))
    v2.write_evaluation_workbook(
        path,
        frame,
        frame,
        frame,
        sidecars={table: frame},
        methodology={'valid': True},
        methodology_path=metadata,
    )
    assert table.read_text().splitlines() == ['class_name', '=part']
