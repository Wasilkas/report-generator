"""Standalone rendering across the lexical, population, and package boundaries."""

import csv
import os
import stat
from pathlib import Path
from shutil import copy2, copyfile
from tempfile import TemporaryDirectory

import pandas as pd
import pytest
from openpyxl import load_workbook
from openpyxl.comments import Comment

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

    def reject(root):
        raise ValueError('schema')

    with pytest.raises(ValueError, match='schema'):
        annotation(source, DISPLAY, validate=reject)
    assert source.read_bytes() == original
    annotation(source, DISPLAY, display_labels={'001': '=cat'}, validate=checked_owner)
    annotation(source, IDENTITY, validate=checked_owner, banner_links=['https://example.org/1'])
    book = load_workbook(source)
    assert book.active['A2'].value == '=cat'
    assert book.active['A2'].data_type == 's'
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


def test_staged_pair_publishes_only_after_both_annotations_and_retries(tmp_path):
    source = tmp_path / 'dashboard.xlsx'
    dashboard().iloc[:1].to_excel(source, index=False)
    dev, biz = tmp_path / 'dev.xlsx', tmp_path / 'business.xlsx'
    previous = b'previous business report'
    biz.write_bytes(previous)
    with pytest.raises(FileExistsError), v2.staged_outputs([dev, biz], inputs=[source]):
        pytest.fail('A pre-existing destination must be detected before rendering')

    def reject(root):
        raise ValueError('rejected business annotation')

    def render(validator):
        with TemporaryDirectory(dir=tmp_path) as directory:
            scratch = [Path(directory) / path.name for path in (dev, biz)]
            v2.build_report_pair(source, source, *scratch)
            originals = tuple(path.read_bytes() for path in scratch)
            annotation(scratch[0], IDENTITY, validate=checked_owner)
            annotation(scratch[1], IDENTITY, validate=validator)
            with v2.staged_outputs([dev, biz], inputs=[source], overwrite=True) as staged:
                for finished, destination in zip(scratch, staged, strict=True):
                    copyfile(finished, destination)
                assert not dev.exists()
                assert biz.read_bytes() == previous
        return originals

    with pytest.raises(ValueError, match='rejected business annotation'):
        render(reject)
    assert not dev.exists()
    assert biz.read_bytes() == previous
    expected = render(checked_owner)
    for path, original in zip((dev, biz), expected, strict=True):
        assert v2.original_workbook(path.read_bytes(), IDENTITY, checked_owner) == original


def test_staged_outputs_no_clobber_and_alias_protection(tmp_path):
    source = tmp_path / 'source.xlsx'
    source.write_bytes(b'input')
    output = tmp_path / 'result.xlsx'
    link = tmp_path / 'link.xlsx'
    link.hardlink_to(source)
    for paths, inputs in [([source, link], []), ([output, link], [str(source)])]:
        with (
            pytest.raises(ValueError, match='alias'),
            v2.staged_outputs(paths, inputs=inputs, overwrite=True),
        ):
            pytest.fail('Aliasing must be rejected before rendering')
    assert source.read_bytes() == link.read_bytes() == b'input'
    with v2.staged_outputs([output], inputs=[source]) as (staged,):
        staged.write_bytes(b'finished')
    with pytest.raises(FileExistsError), v2.staged_outputs([output]):
        pytest.fail('An existing result must be preserved')
    assert output.read_bytes() == b'finished'


@pytest.mark.parametrize('alias', ['input', 'target', 'sibling'])
def test_completed_stages_must_be_independent(tmp_path, alias):
    source, first, second = [tmp_path / name for name in ('input', 'first', 'second')]
    source.write_bytes(b'input')
    second.write_bytes(b'old')
    with (  # noqa: PT012 - the error is raised when the staged context exits
        pytest.raises(ValueError, match='alias'),
        v2.staged_outputs([first, second], inputs=[source], overwrite=True) as (one, two),
    ):
        one.write_bytes(b'new')
        two.hardlink_to({'input': source, 'target': second, 'sibling': one}[alias])
    assert not first.exists()
    assert source.read_bytes() == b'input'
    assert second.read_bytes() == b'old'


def test_undeclared_sidecar_and_nested_writer_are_rejected_before_publication(tmp_path):
    destination = tmp_path / 'final.xlsx'
    with (  # noqa: PT012 - the error is raised when the staged context exits
        pytest.raises(ValueError, match='additional outputs'),
        v2.staged_outputs([destination]) as (stage,),
    ):
        stage.write_bytes(b'workbook')
        stage.with_suffix('.csv').write_bytes(b'sidecar')
    assert not destination.exists()
    with (
        pytest.raises(ValueError, match='scratch space'),
        v2.staged_outputs([destination]) as (stage,),
        v2.staged_outputs([stage]),
    ):
        pytest.fail('A nested journal must not be created')
    with v2.staged_outputs([destination]) as (stage,):
        stage.write_bytes(b'complete')
    assert destination.read_bytes() == b'complete'


def test_staged_outputs_requires_each_requested_file(tmp_path):
    first, second = tmp_path / 'first.csv', tmp_path / 'second.csv'
    with (
        pytest.raises(ValueError, match='regular file'),
        v2.staged_outputs([first, second]) as (
            staged_first,
            _,
        ),
    ):
        staged_first.write_text('first')
    assert not first.exists()
    assert not second.exists()


@pytest.mark.skipif(os.name != 'nt', reason='Windows read-only file attribute')
@pytest.mark.parametrize('overwrite', [False, True])
def test_readonly_staged_copy_is_rejected_before_publication_and_retry(tmp_path, overwrite):
    source, first, second = [tmp_path / name for name in ('input', 'one', 'two')]
    source.write_bytes(b'input')
    source.chmod(stat.S_IREAD)
    try:
        if overwrite:
            first.write_bytes(b'old')
        with (  # noqa: PT012 - the error is raised when the staged context exits
            pytest.raises(PermissionError, match='writable'),
            v2.staged_outputs([first, second], inputs=[source], overwrite=overwrite) as staged,
        ):
            staged[0].write_bytes(b'new')
            copy2(source, staged[1])
        assert (first.read_bytes() if first.exists() else None) == (b'old' if overwrite else None)
        assert not second.exists()
        assert not list(tmp_path.glob('.report-generator-*'))
        assert source.stat().st_file_attributes & stat.FILE_ATTRIBUTE_READONLY
        with v2.staged_outputs([first, second], inputs=[source], overwrite=overwrite) as staged:
            for stage in staged:
                copyfile(source, stage)
        assert first.read_bytes() == second.read_bytes() == b'input'
    finally:
        source.chmod(stat.S_IWRITE)


def test_staged_outputs_preserves_a_dangling_destination(tmp_path):
    target = tmp_path / 'missing.csv'
    link = tmp_path / 'output.csv'
    link.symlink_to(target)
    with pytest.raises(FileExistsError), v2.staged_outputs([link]):
        pytest.fail('A dangling output symlink must be preserved')
    assert link.is_symlink()
    assert not target.exists()


def test_dashboard_and_evaluation_sidecar_layouts(tmp_path):
    frame = dashboard().set_index('Класс').iloc[:2]
    single = tmp_path / 'single.xlsx'
    frame.to_excel(single)
    workbook = load_workbook(single)
    workbook.active['A3'].data_type = 's'
    workbook.save(single)
    workbook.close()
    v2.apply_training_counts(frame, single, {'001': 0, '=rare': None})
    assert frame[TRAIN].iloc[0] == 0
    assert pd.isna(frame[TRAIN].iloc[1])
    checked = load_workbook(single)
    assert checked.active.title == 'Report issues'
    checked.close()
    summary = {'precision': 1 / 3}
    candidate = tmp_path / 'candidate.xlsx'
    v2.write_candidate_workbook(candidate, frame, summary)
    book = load_workbook(candidate)
    assert book.sheetnames == ['Classes', 'Summary']
    assert book.active['A3'].data_type == 's'
    assert book.active['A3'].value == '=rare'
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
    assert source.read_bytes() == original
    assert not dev.exists()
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


def test_exact_large_training_counts_survive_filter_and_workbook_replay(tmp_path):
    threshold = 9007199254740993
    frame = dashboard().iloc[:2].set_index('Класс')
    source = tmp_path / 'dashboard.xlsx'
    counts = {'001': threshold, '=rare': threshold - 1}
    frame[TRAIN] = list(counts.values())
    v2.write_candidate_workbook(source, frame, {})
    direct = v2.read_metrics_table(source)
    assert [v2.training_count(x) for x in direct.frame[TRAIN]] == list(counts.values())
    v2.apply_training_counts(frame, source, counts)
    v2.annotate_population_counts(
        source, {'candidate': v2.PopulationEvidence(counts={'train': counts})}
    )
    table = v2.read_metrics_table(source)
    assert [v2.training_count(x) for x in table.frame[TRAIN]] == list(counts.values())
    book = load_workbook(source)
    rows = book['Dataset counts'].iter_rows(values_only=True)
    observed = {row[4]: row[5] for row in rows if row[3] == 'train'}
    assert {label: int(value) for label, value in observed.items()} == counts
    book.close()
    cfg = tmp_path / 'minimum.yaml'
    cfg.write_text(f'min_train_count: {threshold}\n')
    dev, biz = tmp_path / 'dev.xlsx', tmp_path / 'biz.xlsx'
    v2.build_report_pair(source, source, dev, biz, config=cfg)
    for path in (dev, biz):
        book = load_workbook(path)
        sheet = book.worksheets[0]
        rows = list(sheet.values)
        assert [row[0] for row in rows if row[0] in counts] == ['001']
        column = next(i for i, v in enumerate(rows[1]) if v and 'train' in str(v).lower())
        assert int(next(row for row in rows if row[0] == '001')[column]) == threshold
        if path == biz:
            assert int(next(row for row in rows if row[0] == 'Среднее')[column]) == threshold
        book.close()


def test_count_retry_clears_diagnostics_from_all_annotated_worksheets(tmp_path):
    frame = dashboard().iloc[:1].set_index('Класс')
    source = tmp_path / 'candidate.xlsx'
    v2.write_candidate_workbook(source, frame, {})
    v2.apply_training_counts(frame, source, None)
    v2.apply_training_counts(frame, source, {'001': 30})
    book = load_workbook(source)
    assert book.sheetnames == ['Classes', 'Summary']
    for sheet in book:
        assert sheet['A1'].comment is None
        assert sheet.sheet_properties.tabColor is None
    book.close()


@pytest.mark.parametrize('overwrite', [True, False])
def test_interrupted_pair_publication_can_be_retried_in_a_fresh_process(tmp_path, overwrite):
    import subprocess
    import sys
    from textwrap import dedent

    raw = dashboard().iloc[:1]
    source = tmp_path / 'source.xlsx'
    raw.to_excel(source, index=False)
    crash = dedent("""
        import os, sys
        from pathlib import Path
        from report_generator.v2 import build_report_pair
        d = Path(sys.argv[1])
        overwrite = sys.argv[2] == 'True'
        destination = d/'dev.xlsx'
        replace, link = Path.replace, os.link
        def stop_after_replace(self, target):
            result = replace(self, target)
            if target == destination:
                os._exit(37)
            return result
        def stop_after_link(source, target, **kw):
            result = link(source, target, **kw)
            if target == destination:
                os._exit(37)
            return result
        if overwrite:
            Path.replace = stop_after_replace
        else:
            os.link = stop_after_link
        build_report_pair(d/'source.xlsx',d/'source.xlsx',destination,d/'biz.xlsx',overwrite=overwrite)
    """)
    result = subprocess.run(
        [sys.executable, '-c', crash, str(tmp_path), str(overwrite)], check=False
    )
    assert result.returncode == 37
    dev, biz = tmp_path / 'dev.xlsx', tmp_path / 'biz.xlsx'
    assert dev.is_file()
    if not overwrite:
        prior = dev.read_bytes()
        dev.write_bytes(prior + b'external edit')
        with pytest.raises(FileExistsError):
            v2.build_report_pair(source, source, dev, biz)
        assert dev.read_bytes() == prior + b'external edit'
        dev.write_bytes(prior)
    v2.build_report_pair(source, source, dev, biz, overwrite=overwrite)
    assert load_workbook(dev).worksheets[0]['A3'].value == '001'
    assert load_workbook(biz).worksheets[0]['A3'].value == '001'


def test_business_count_differences_and_sums_do_not_round_neighboring_counts(tmp_path):
    large = 9007199254740993
    frame = dashboard().iloc[:2].copy()
    frame[TRAIN] = [large, 100]
    peer = frame.copy()
    peer[TRAIN] = [large - 1, 200]
    biz = tmp_path / 'business.xlsx'
    v2.build_report_pair(
        v2.MetricsTable(frame, 'new'), v2.MetricsTable(peer, 'prod'), tmp_path / 'dev.xlsx', biz
    )
    book = load_workbook(biz)
    for sheet, observed, total in [
        (book.worksheets[0], large, large + 100),
        (book.worksheets[1], large - 1, large - 1 + 200),
        (book.worksheets[2], 1, -99),
    ]:
        rows = list(sheet.values)
        column = rows[1].index('Число примеров train')
        assert int(next(row for row in rows if row[0] == '001')[column]) == observed
        assert int(next(row for row in rows if row[0] == 'Среднее')[column]) == total
    book.close()


def test_count_retry_preserves_existing_worksheet_annotations(tmp_path):
    frame = dashboard().iloc[:1].set_index('Класс')
    source = tmp_path / 'candidate.xlsx'
    v2.write_candidate_workbook(source, frame, {})
    book = load_workbook(source)
    for sheet in book:
        sheet['A1'].comment = Comment(sheet.title, 'Reviewer')
        sheet.sheet_properties.tabColor = 'FF0000'
    book.save(source)
    book.close()
    v2.apply_training_counts(frame, source, None)
    v2.apply_training_counts(frame, source, {'001': 30})
    book = load_workbook(source)
    try:
        assert book.sheetnames == ['Classes', 'Summary']
        for sheet in book:
            assert sheet['A1'].comment.text == sheet.title
            assert sheet['A1'].comment.author == 'Reviewer'
            assert sheet.sheet_properties.tabColor.rgb == '00FF0000'
    finally:
        book.close()
