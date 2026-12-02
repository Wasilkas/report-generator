"""Additive structured reporting API; legacy modules remain supported unchanged."""

from report_generator.core.counts import training_count
from report_generator.v2._outputs import staged_outputs
from report_generator.v2.comparison import write_comparison_workbook
from report_generator.v2.counts import (
    CountPartition,
    PopulationEvidence,
    TrainingCountIssue,
    annotate_count_issues,
    annotate_population_counts,
    apply_training_counts,
    partition_counts,
)
from report_generator.v2.evaluation import write_candidate_workbook, write_evaluation_workbook
from report_generator.v2.layout import compact_report_counts
from report_generator.v2.metrics import MetricsTable, read_metrics_table
from report_generator.v2.reports import (
    BusinessReportBuilder,
    DevReportBuilder,
    PresentationOptions,
    build_report_pair,
)
from report_generator.v2.tables import write_literal_table
from report_generator.v2.workbook import (
    MetadataFormat,
    MetadataLayer,
    annotate_workbook,
    original_workbook,
    original_workbook_layers,
    package_fingerprint,
    read_metadata,
    workbook_display_labels,
)

__all__ = [
    'BusinessReportBuilder',
    'CountPartition',
    'DevReportBuilder',
    'MetadataFormat',
    'MetadataLayer',
    'MetricsTable',
    'PopulationEvidence',
    'PresentationOptions',
    'TrainingCountIssue',
    'annotate_count_issues',
    'annotate_population_counts',
    'annotate_workbook',
    'apply_training_counts',
    'build_report_pair',
    'compact_report_counts',
    'original_workbook',
    'original_workbook_layers',
    'package_fingerprint',
    'partition_counts',
    'read_metadata',
    'read_metrics_table',
    'staged_outputs',
    'training_count',
    'workbook_display_labels',
    'write_candidate_workbook',
    'write_comparison_workbook',
    'write_evaluation_workbook',
    'write_literal_table',
]
