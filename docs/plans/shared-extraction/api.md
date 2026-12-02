# Structured spreadsheet interfaces

`report_generator.v2` is additive. Legacy imports, signatures, constructor defaults,
configuration fields, YAML loading and CLI entry points retain their existing behavior.
From 0.3.0 the business report is the exception in its output only: every business entry
point writes the fixed-column layout described in the README, and the earlier business
layout is no longer produced.
The legacy reader still trims labels and excludes numeric-looking strings; structured
input retains exact lexical labels and rejects duplicates without trimming.

`MetricsTable(frame, source_name, source_path=None)` takes a defensive copy of a pandas
DataFrame containing `Класс`. Labels must be nonempty strings distinct by exact value;
`Среднее` is reserved for aggregate rows. Optional IDs must be nonempty unique strings
or finite numbers. The stored frame remains a pandas DataFrame; callers should treat it
as a snapshot. Builders copy it before calculations and do not mutate it. A supplied
source path enforces workbook alias protection; table-only callers need only a display
source name. `read_metrics_table(file_path, sheet_name=0)` obtains text labels from
original Excel cells, retains their lexical spelling, and filters numeric footer cells.
Missing metric handling remains pandas' normal handling.

`DevReportBuilder(table1, table2, config, *, presentation=...)` accepts explicit
`PresentationOptions(counts=...)`. `counts` is `columns` or `below_table`; the latter
separates computed coverage summaries before rendering and writes valid/eligible counts
directly below tables. Counts preserve original aggregate populations, including zero and
missing values. `count_title` and `count_labels` allow explicit display wording; default
AP labels are AP50, AP75 and AP50-95.

`BusinessReportBuilder(table1, table2, config)` takes no presentation options: the
business report has one fixed-column layout and shows no availability counts. Titles,
class sorting, filtering, missing placeholders, means, business goals, verdicts, color
and number-format calculations remain shared with the legacy builders, and the legacy
business builder writes the same layout.

`build(path, overwrite=False)` preserves alias and replacement protection for both
builders. `compact_report_counts(path, sheet_names)` is deprecated and emits a
`DeprecationWarning`; it will be removed in the next breaking release. Build developer
reports with `PresentationOptions(counts='below_table')`, which writes the same layout
directly. The legacy helper `core.calculator.exclude_unmatched` is deprecated the same way:
the builders keep unmatched classes as placeholder rows and do not call it.

`write_comparison_workbook(rows, excluded, methodology, path)` is independent from
those report builders. It consumes all canonical columns in
`report_generator.v2.comparison.COMPARISON_COLUMNS` plus `is_pooled`, places pooled
results last, applies the existing Russian labels/colors, preserves tiny p-values,
and writes exclusions and methodology CSVs. It calculates no evaluation statistics.
It returns the CSV path mapping and does not mutate input tables.

`MetadataFormat(path, namespace, root_name, version, relationship_id)` describes an
existing custom XML envelope. `annotate_workbook(path, *, banner_lines, metadata_texts,
format, validate=None)` adds literal text banners, adapts worksheet coordinates and
associated OOXML references, and embeds the original ZIP bytes. `metadata_texts` maps
XML local names to caller-serialized text; the package owns `original` and the
`package_sha256` attribute. `read_metadata(content, format, validate=None)` returns
`None` if the optional part, its content type override and its root relationship are
all absent. If any is present, all three must agree. Each must occur once, the override
must declare `application/xml`, and the internal custom XML relationship must use the
format's ID (with underscores appended to avoid occupied IDs). The reader then checks
the envelope, fingerprint presence, optional caller schema and complete package
fingerprint in that order. `original_workbook(content, format, validate=None)` recovers
the exact original bytes. `package_fingerprint(parts, format)` retains the existing
algorithm over sorted part names and SHA-256 digests, excluding only its own attribute.
These utilities do not import, define or validate application identity models.

An existing version-1 application envelope is exercised by a characterized artifact;
the shared utilities introduce no replacement storage format. Generic nonapplication
metadata is tested separately. Characterized payloads cover cached original bytes,
formulas, merged cells, tables, validation, charts, filters, frozen panes, styles,
page breaks and repeated print headings. The original package must remain authenticated
before schema recovery or reannotation can use its embedded historical metric cells.

See [the architecture record](architecture.json), [the ordered plan](plan.md), and
[dated verification evidence](evidence-20261012.md).

### Literal evaluation tables

`report_generator.v2.write_literal_table(writer, name, frame, *, index, na_rep='')`
creates a new worksheet in a pandas openpyxl writer. It preserves strings such as
`=part`, `#N/A` and `001` in data, row labels and headers. Numeric cells retain their numeric type up to Excel’s precision limit.
Integers longer than 15 decimal digits are stored as decimal text. The
statistical comparison writer uses the same label handling. Ordinary and data-only XLSX readers see the same class name.

## Paired reports and training populations

`build_report_pair(candidate, baseline, dev_path, business_path, *, config=None,
presentation=None, populations=None, layers=(), overwrite=False)` accepts a
`MetricsTable` or a dashboard path for either role. `config` accepts a Config
instance or a YAML override path. The default developer presentation places
coverage counts below the table. Business uses the configured fixed-column layout.
For structured inputs, exactly representable integer detection counts (`tp`,
`fp`, `fn`) and `cohen_kappa` use the live-record number formats. File replay
keeps the original Excel reader's numeric inference for these cells.
The function writes both paths and returns a tuple of `TrainingCountIssue`
records with `model`, `class_name`, `field` and `reason`.

Each optional entry of `populations` maps `candidate` or `baseline` to
`PopulationEvidence(model_name=None, training_task_id=None, counts=None)`.
The counts map original split names to per-class annotation counts. When a role
is omitted, its dashboard supplies the training column. When a role is present,
its `train` split replaces that column. An absent split makes the population
unknown. An observed split gives zero to a class absent from its count mapping.

`training_count(value)` accepts exact nonnegative integers and decimal spellings
of integers. Booleans, fractions, negatives, nonfinite and missing values yield
`None`. File input retains the Excel training cell when pandas inference changes
its meaning. The configured minimum applies only after unknowns have been
separated. `partition_counts(table, model, population=None)` returns a snapshot
of the count-valid rows, the original unknown metrics and their issue records.
For counts with more than 15 decimal digits, workbook output uses
literal decimal text to preserve Excel replay precision. Training minima,
business count sums and differences use exact integers for these counts.
For each affected workbook, `Unknown training count` preserves the excluded
metrics, and `Report issues` describes their effect on the aggregates. Observed
zeros remain available to the configured training minimum.

`annotate_count_issues(path, partitions, *, layers=())` appends both diagnostic
worksheets to an existing report using the supplied count partitions in order.
It returns before opening the path if there are no issues. Otherwise it restores
the supplied metadata layers, preserves existing cell values, styles, comments
and tab colors, and activates `Report issues`. A collision with either diagnostic
worksheet name, regardless of case, raises `ValueError` and leaves the file intact.

`apply_training_counts(frame, path, counts, *, model='model', layers=())`
applies the same rules to an indexed dashboard and its first worksheet. It
updates the frame after saving the workbook and returns the issues.
`annotate_population_counts(path, populations, *, layers=())` writes a
`Dataset counts` sheet for the supplied roles with original split, class and
count. Missing populations use `NA`. Each accepts outer-first metadata layers
when the input has been annotated. The caller adds its final identity envelope
after all worksheet edits.

## Evaluation workbooks and CSVs

`write_candidate_workbook(path, per_class, summary)` writes indexed `Classes`
and flat `Summary` sheets. The summary can be a mapping or a DataFrame.
`write_evaluation_workbook(path, summary, per_class, confusion, *, sidecars,
methodology, methodology_path, populations=None)` takes flat summary and
per-class frames plus an indexed confusion matrix. Sheets are named `summary`,
`per_class` and `confusion_matrix` in that order. Supplied populations add a
`Dataset counts` sheet. The ordered `sidecars` mapping specifies an explicit
Path for each DataFrame. CSVs omit the index and use 17 significant digits.
The final methodology CSV contains `parameter` and a JSON-encoded `value`
with Unicode preserved and object keys sorted. The return value maps sidecar
filename stems to their paths. Stems must be distinct.

All class labels, including `001`, `#N/A` and `=part`, are written as literal
strings. All three layouts use the literal table writer introduced in the separate
worksheet-label correction.
This changes a reader-visible cell type on historical evaluations with a
formula-like class. The pinned CY fixture with class `=part` records a formula
without a cached value in the following cells. The structured writers store
the actual class as text in every one of them.

| Historical output | Affected cells |
| --- | --- |
| Statistical comparison | `Сравнение!A3` |
| Candidate-only evaluation | `Classes!A3` |
| Single-model evaluation | `per_class!A3`, `confusion_matrix!C1`, `confusion_matrix!A3` |

The historical alias, population and identity edits preserve the statistical
cell's formula type. Its stored value in data-only mode is missing. The new
cell reads as `=part` in both modes. Keep the existing consumer fixture and
dependency pin until the literal-label correction is reviewed explicitly.
The consumer can then update the five affected type expectations and check
the remaining cells and layout against their original observations. Recovery
of an existing annotated workbook continues to return its original bytes.

`staged_outputs(paths, *, inputs=(), overwrite=False)` yields a tuple of temporary
`Path` objects in destination order. Each path is inside a private staging directory
beside its destination and retains the destination suffix. Write and close every file
before leaving the context. Each yielded path must hold an independent regular file.
Use separate scratch space for writers that create sidecars, temporary files or their
own publication journals. Include each intended sidecar in the destination list.
To publish annotated reports, build the pair in private
scratch space, annotate and validate both books there, and copy each finished file
to its corresponding staged path. An exception in the context discards the staged
work. Successful exit publishes the completed files. Each destination must be
distinct from every other destination and every supplied input, including hard links
and symlinks. Pass the original dashboard and configuration paths in `inputs` when
a caller performs additional processing around `build_report_pair`.

On Windows, staged files must be writable. Use `shutil.copyfile` when copying a
read-only scratch workbook; it copies the contents and leaves the staged file writable.
An existing read-only destination is protected even with overwrite enabled.

The default protects existing destinations. Pass `overwrite=True` to replace them.
If publication raises an exception, the writer attempts to roll back the files it
already published. Concurrent readers can see a partially published set even when
all files eventually succeed.

A process-lifetime OS lock coordinates writers sharing a destination directory.
On Windows the lock uses a reserved empty file named `.report-generator.lock`.
A terminated process can leave a partially visible set because each filesystem
replacement is atomic individually. Repeat the write with the original paths,
in their original order, and the same overwrite setting. For a partially created
no-overwrite set, a retry checks the staging hard link and SHA-256 of every
existing artifact before removing it and rebuilding the set. An unrelated or
edited output still raises `FileExistsError`. A completely published no-overwrite
set also raises `FileExistsError` on retry. For overwrite, the retry renders
and replaces the whole set. Temporary staging directories have the reserved
prefix `.report-generator-` and reside beside their destinations.

## Scientific comparison codes

Pass the fields of the scientific comparison result directly to
`write_comparison_workbook(result.rows, result.excluded, result.methodology, path)`.
The writer maps the following `excluded.reason` values into its Russian CSV.
Existing caller-supplied wording remains accepted.

| Code | Display text |
| --- | --- |
| `no_ground_truth` | Нет разметки в сплите |
| `no_predictions` | Ни одна модель не предсказала класс |
| `unknown_to_baseline` | Только в новой модели |
| `unknown_to_candidate` | Только в прод модели |
| `unknown_to_both` | Нет ни в одной модели |

The methodology keys `precision_test`, `recall_test` and `multiple_testing`
translate the codes `image_bootstrap`, `exact_mcnemar_image_bootstrap_interval`
and `benjamini_hochberg`, respectively. Other entries retain their original
order and existing display convention. Per-class and pooled verdicts use the
same `improved`, `degraded`, `not_significant` and `unavailable` vocabulary.

## Presentation metadata and recovery

`workbook_display_labels(content)` lists distinct visible literals in document
order. Supply a caller-owned mapping as `display_labels` to `annotate_workbook`.
Replacements apply to exact literals across worksheets, shared strings, drawings
and chart caches before banners and fingerprinting. An alias that merges distinct
visible literals raises ValueError. Cell coordinates, formulas and link targets
retain their original meanings. The caller's validator checks newly written
metadata before publication as well as existing metadata during recovery.

`original_workbook_layers(content, layers)` authenticates and unwraps each
declared optional envelope in outermost-to-innermost order. Each layer is a
`(MetadataFormat, validator_or_None)` pair. `read_metrics_table(path, sheet_name,
layers=...)` reads the recovered layout while retaining the original source path
for output alias checks. Historical dashboards without an envelope use the same
entry point.
