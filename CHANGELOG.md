# Changelog

<!-- version list -->

## v0.7.2 (2026-12-05)

### Bug Fixes

- Correct a docstring typo ([#55](https://github.com/sv-vibe/report-generator/pull/55),
  [`e3f9724`](https://github.com/sv-vibe/report-generator/commit/e3f9724dc3d178d66b1213b92e8c51143b2c7455))

### Continuous Integration

- Keep only release and publish workflows
  ([#52](https://github.com/sv-vibe/report-generator/pull/52),
  [`135c182`](https://github.com/sv-vibe/report-generator/commit/135c182d475efde41a13b0bec5de649bef4924d4))


## v0.7.1 (2026-12-05)

### Bug Fixes

- **build**: Publish to PyPI as digital-report-generator
  ([#51](https://github.com/sv-vibe/report-generator/pull/51),
  [`67a223f`](https://github.com/sv-vibe/report-generator/commit/67a223f76444010a18e2e1460255956f507f6334))


## v0.7.0 (2026-12-04)

### Documentation

- Point README install URL at sv-vibe/report-generator
  ([#48](https://github.com/sv-vibe/report-generator/pull/48),
  [`a455c3c`](https://github.com/sv-vibe/report-generator/commit/a455c3cb9e55a0e410e3fbab4d22b36801d6204a))

### Features

- Make digital-metrics-generator installable from PyPI (#49)
  ([#50](https://github.com/sv-vibe/report-generator/pull/50),
  [`27ff574`](https://github.com/sv-vibe/report-generator/commit/27ff5742af186b5f0487fdd3f8a3166bdbe91149))


## v0.6.0 (2026-12-03)

### Bug Fixes

- Replace deprecated pandas Excel parsing and assert expected warnings
  ([#22](https://github.com/Wasilkas/report-generator/pull/22),
  [`3151227`](https://github.com/Wasilkas/report-generator/commit/3151227fe1615d40e4e664b11ea96dff0fbd72b8))

### Build System

- Add local pytest and coverage configuration
  ([`328c7df`](https://github.com/Wasilkas/report-generator/commit/328c7df6f2b12b3e9b06395f83b28e8bced98a1c))

- Raise the openpyxl floor to 3.1.3
  ([`6f59ba2`](https://github.com/Wasilkas/report-generator/commit/6f59ba21031d0285f54e6e56345d4c216eb591e4))

- Raise the openpyxl floor to 3.1.5
  ([`a3c67e8`](https://github.com/Wasilkas/report-generator/commit/a3c67e8b054f235d4eec1e9598dab21493c48682))

- Require Python 3.12 and verified dependency floors
  ([`3cdc8f7`](https://github.com/Wasilkas/report-generator/commit/3cdc8f74dd8c4ca4309d60c45f392e6925a730da))

### Chores

- **lint**: Enable ruff ALL with documented ignores and a temporary baseline
  ([#24](https://github.com/Wasilkas/report-generator/pull/24),
  [`195147e`](https://github.com/Wasilkas/report-generator/commit/195147ee35db1a31c1905845827fd966bdd23beb))

- **types**: Add strict mypy with a shrinking legacy override
  ([#34](https://github.com/Wasilkas/report-generator/pull/34),
  [`2ae4d9d`](https://github.com/Wasilkas/report-generator/commit/2ae4d9d2fc265e21ec98700d8f643543b73e7380))

### Continuous Integration

- Run lint, format and tests on pull requests
  ([#20](https://github.com/Wasilkas/report-generator/pull/20),
  [`04c5a92`](https://github.com/Wasilkas/report-generator/commit/04c5a92540f343a5b3c0cc94612e6b3a94846c10))

- Trigger releases on push to main ([#46](https://github.com/Wasilkas/report-generator/pull/46),
  [`5070f0b`](https://github.com/Wasilkas/report-generator/commit/5070f0b02e018a13ac6ed981711d62b32c63858e))

### Features

- Deprecate exclude_unmatched and compact_report_counts
  ([#32](https://github.com/Wasilkas/report-generator/pull/32),
  [`e1f1af0`](https://github.com/Wasilkas/report-generator/commit/e1f1af0a169609675292195f718733d7015c2612))

- Ship type information for the public API
  ([#42](https://github.com/Wasilkas/report-generator/pull/42),
  [`f1cece1`](https://github.com/Wasilkas/report-generator/commit/f1cece1e3cded4b6500e517b114536e830642488))

### Refactoring

- Remove unsupported Windows code paths
  ([#36](https://github.com/Wasilkas/report-generator/pull/36),
  [`304a971`](https://github.com/Wasilkas/report-generator/commit/304a971c4d65d02230f0fb7dc602593699655446))

- State zip length invariants and drop the blind except
  ([#30](https://github.com/Wasilkas/report-generator/pull/30),
  [`66f4b3e`](https://github.com/Wasilkas/report-generator/commit/66f4b3ed7344868996dd277f1a7c731cb9aeeef5))

- Use absolute imports ([#26](https://github.com/Wasilkas/report-generator/pull/26),
  [`a9b07a7`](https://github.com/Wasilkas/report-generator/commit/a9b07a7e853670d80ea0b8ecb98094bbd7c73e4d))

- **types**: Make table readers satisfy the metrics reader contract
  ([#40](https://github.com/Wasilkas/report-generator/pull/40),
  [`c3bdf2f`](https://github.com/Wasilkas/report-generator/commit/c3bdf2fcd11caa291f868fcf7abaf9f27c176cbe))

- **types**: Narrow openpyxl sheets and cells in legacy builders
  ([#38](https://github.com/Wasilkas/report-generator/pull/38),
  [`6280c25`](https://github.com/Wasilkas/report-generator/commit/6280c25b00444bb788e2093ee92af76a9c7a7a1a))

### Testing

- Keep quoted text out of the Optional rewrite
  ([`8828ac1`](https://github.com/Wasilkas/report-generator/commit/8828ac1cb439a83e8ec377b6b229779f4acb4493))

- Normalise legacy signature spelling across Python versions
  ([`fc6e56c`](https://github.com/Wasilkas/report-generator/commit/fc6e56cef7e59081fe03fe998f3131b7a78140d8))

- Tighten pytest assertions ([#28](https://github.com/Wasilkas/report-generator/pull/28),
  [`c1814bb`](https://github.com/Wasilkas/report-generator/commit/c1814bbb595ccf8694f443221c68f88d2852b7ca))


## v0.5.0 (2026-12-02)

### Bug Fixes

- Guard read-only publication and expose count issue annotation
  ([#12](https://github.com/Wasilkas/report-generator/pull/12),
  [`788d4e2`](https://github.com/Wasilkas/report-generator/commit/788d4e22bebc3934a65d155e66b13eb9289fec68))

- Reject case-insensitive diagnostic sheet collisions
  ([#12](https://github.com/Wasilkas/report-generator/pull/12),
  [`788d4e2`](https://github.com/Wasilkas/report-generator/commit/788d4e22bebc3934a65d155e66b13eb9289fec68))

- Validate completed staging files and preserve historical manifest encodings
  ([#12](https://github.com/Wasilkas/report-generator/pull/12),
  [`788d4e2`](https://github.com/Wasilkas/report-generator/commit/788d4e22bebc3934a65d155e66b13eb9289fec68))

### Continuous Integration

- Align automatic changelog and releases with clearml-yolo
  ([#10](https://github.com/Wasilkas/report-generator/pull/10),
  [`edce6c5`](https://github.com/Wasilkas/report-generator/commit/edce6c5c343be30aae9667e7c9a5d8a0cd43bf79))

- Guard semantic releases after pull request merges
  ([#10](https://github.com/Wasilkas/report-generator/pull/10),
  [`edce6c5`](https://github.com/Wasilkas/report-generator/commit/edce6c5c343be30aae9667e7c9a5d8a0cd43bf79))

- Keep unmerged pull requests out of the release queue
  ([#10](https://github.com/Wasilkas/report-generator/pull/10),
  [`edce6c5`](https://github.com/Wasilkas/report-generator/commit/edce6c5c343be30aae9667e7c9a5d8a0cd43bf79))

- Match the full release ref when confirming publication
  ([#10](https://github.com/Wasilkas/report-generator/pull/10),
  [`edce6c5`](https://github.com/Wasilkas/report-generator/commit/edce6c5c343be30aae9667e7c9a5d8a0cd43bf79))

### Features

- Expose staged outputs and validate workbook metadata declarations
  ([#12](https://github.com/Wasilkas/report-generator/pull/12),
  [`788d4e2`](https://github.com/Wasilkas/report-generator/commit/788d4e22bebc3934a65d155e66b13eb9289fec68))


## v0.4.0 (2026-12-01)

### Bug Fixes

- Preserve exact counts and existing worksheet annotations on replay
  ([#8](https://github.com/Wasilkas/report-generator/pull/8),
  [`b62e248`](https://github.com/Wasilkas/report-generator/commit/b62e248bdb1f933816f37ef561e1e32f905d08d8))

- Preserve literal class labels in evaluation worksheets
  ([#8](https://github.com/Wasilkas/report-generator/pull/8),
  [`b62e248`](https://github.com/Wasilkas/report-generator/commit/b62e248bdb1f933816f37ef561e1e32f905d08d8))

- **reporting**: Retain exact populations and recover interrupted writes
  ([#8](https://github.com/Wasilkas/report-generator/pull/8),
  [`b62e248`](https://github.com/Wasilkas/report-generator/commit/b62e248bdb1f933816f37ef561e1e32f905d08d8))

### Documentation

- Clarify integer storage for exact workbook replay
  ([#8](https://github.com/Wasilkas/report-generator/pull/8),
  [`b62e248`](https://github.com/Wasilkas/report-generator/commit/b62e248bdb1f933816f37ef561e1e32f905d08d8))

- Record formula-like label compatibility for report migration
  ([#8](https://github.com/Wasilkas/report-generator/pull/8),
  [`b62e248`](https://github.com/Wasilkas/report-generator/commit/b62e248bdb1f933816f37ef561e1e32f905d08d8))

### Features

- Render evaluation and paired reports from scientific tables
  ([#8](https://github.com/Wasilkas/report-generator/pull/8),
  [`b62e248`](https://github.com/Wasilkas/report-generator/commit/b62e248bdb1f933816f37ef561e1e32f905d08d8))

- **reporting**: Render evaluation and paired reports from scientific tables
  ([#8](https://github.com/Wasilkas/report-generator/pull/8),
  [`b62e248`](https://github.com/Wasilkas/report-generator/commit/b62e248bdb1f933816f37ef561e1e32f905d08d8))


## v0.3.2 (2026-12-01)

### Bug Fixes

- Preserve literal class labels in evaluation worksheets
  ([#7](https://github.com/Wasilkas/report-generator/pull/7),
  [`12b36e5`](https://github.com/Wasilkas/report-generator/commit/12b36e5d66f7977ca19f56effc131e7f3bf72437))

### Continuous Integration

- Automate report-generator semantic releases
  ([#4](https://github.com/Wasilkas/report-generator/pull/4),
  [`8f50ef9`](https://github.com/Wasilkas/report-generator/commit/8f50ef99dc6f9e8f2165fd1a57d7004165c7b64d))


## [0.3.1] - 2026-11-29

### Changed

- The developer and business reports share the rules for coloring comparison cells.

## [0.3.0] - 2026-11-21

### Changed

- The business report has one fixed-column layout, written by `generate-report business`,
  the legacy `BusinessReportBuilder` and `v2.BusinessReportBuilder`. The metric sheets show
  only `Класс`, `tp`, `fp`, `fn`, `Порог`, `precision`, `recall`, `f1_score`,
  `Перебраковка, %`, `Недобраковка, %`, the four goal columns and the example counts by
  split, in that order. A listed column that neither input supplies is omitted, and the
  unsplit `Количество примеров` column stands in when no input has a split count.
  `business.column_translations` still renames the headers that remain.
- In the business `Среднее` row, columns in `excluded_from_mean` are `NA`, example-count
  columns show the sum over the model's own eligible classes, and the other columns keep
  their mean.
- The business `Сравнение` sheet shows new − prod for every column, including `tp`, `fp`,
  `fn`, `Порог`, the goal columns and the example counts. Its `Среднее` row aggregates the
  differences over shared classes. Only the quality and percentage columns are coloured.
  The legend is four text lines in column A.
- The business population note is five rows in column A on the model, comparison and
  verdict sheets.
- `v2.BusinessReportBuilder(model1, model2, config)` no longer takes `presentation`.

### Removed

- The previous business layout: every input column, the `<metric> coverage` columns and
  the `Valid class counts` block are gone from the business report. The developer report
  is unchanged.
- The `translations` argument of `compact_report_counts`, which only business reports used.

### Fixed

- `annotate_workbook` keeps workbooks saved by Excel openable: a rewritten part keeps the
  declaration of every namespace prefix that its markup-compatibility attributes name
  (`mc:Ignorable`, `mc:ProcessContent`, `mc:MustUnderstand`, `mc:PreserveElements`,
  `mc:PreserveAttributes` and `Requires` on `mc:Choice`). Workbooks written by openpyxl are
  annotated byte for byte as before.

## [0.2.0] - 2026-11-09

### Added

- `report_generator.v2`: structured `DevReportBuilder`/`BusinessReportBuilder` with
  `PresentationOptions`, `MetricsTable` input, `write_comparison_workbook`,
  `compact_report_counts` and reversible workbook annotation (`annotate_workbook`,
  `original_workbook`, `read_metadata`, `package_fingerprint`). Legacy module interfaces
  are unchanged.
- `annotate_workbook(placement="bottom")` appends caller banners one empty row after each
  worksheet's last cell, merged range or drawing without moving original coordinates, with
  optional per-line http(s) `banner_links` and a printed `page_footer`. The default
  prepend placement is unchanged.

## [0.1.2] - 2026-10-05

### Fixed

- Retain new and deleted classes in developer and business metric sheets, preserving
  the available model's measurements and rendering unavailable model values and deltas as `NA`.
- Apply training eligibility per model and calculate model means and business verdict
  inputs before aligning display rows; disclose the model and comparison populations.
- Preserve missing-value semantics, real zeros, class identities and neutral styling
  for unavailable comparisons, including disjoint model vocabularies.

## [0.1.1] - 2026-10-05

### Added
- **Class name matching** — only classes present in both models are compared. Classes absent from either model are routed to the *Удаленные классы* sheet with a reason (`Только в новой модели` / `Только в прод модели`).
- **Reason column** (`Причина`) on the excluded-classes sheet — distinguishes low-training-count exclusions from unmatched-class exclusions.
- **Comparison sheet legend** — explanation of green/red colouring (improvement vs. significant degradation) written below the data on the *Сравнение* sheet (both report types).
- **Verdict sheet legend** — explanation of 0/1/2 scores (`Хуже` / `Без изменений или незначительно лучше` / `Лучше`) written below the verdict table on the business report.
- **Excluded-classes sheet title** describes mixed reasons and source models.
- **`app_config.py`** — centralised string constants (`CLASS_COL`, `TRAIN_COUNT_DISPLAY_COL`, `REASON_COL`) shared across all modules.
- `ExcelSheetWriter.write()` now returns the last written row index so callers can position content (e.g. legends) below the data.
- `write_comparison_legend()` helper in `core/writer.py`.
- `exclude_unmatched()` function in `core/calculator.py`.

### Changed
- Excluded-classes sheet columns standardised to `[Класс, Число примеров, Причина, Модель]` across both report types (ID column removed).
- Dev report: supplied valid IDs are preserved; IDs are generated only when absent, before filtering.

### Fixed

- Normalize class identity and reject duplicates; filter numeric-looking threshold labels.
- Validate configuration shapes, domains, sheet names, identity collisions and directions.
- Retain the minimum training count; reject malformed counts and preserve both models’ exclusion provenance.
- Compute finite arithmetic macro means with availability coverage; leave unavailable metric differences blank.
- Keep count/ID/confidence metadata out of comparisons independently of mean exclusions.
- Preserve unavailable business values, inclusive targets, strict OR gross violations, and mandatory rollout criteria.
- Handle equality/zero baselines correctly and preserve styling under translations.
- Support explicit sheet selectors and configurable verdict names; correct legends and exclusion headings.
- Reject input/output aliases and require explicit permission to replace existing reports or samples.
- Make sample generation import-safe, deterministic and destination-aware; report expected CLI errors actionably.

See [the dated remediation ledger](docs/remediation-20261004.md) for focused verification and limits.
