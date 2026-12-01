"""Additive structured reporting API; legacy modules remain supported unchanged."""

from ._outputs import staged_outputs
from .comparison import write_comparison_workbook
from .counts import (
    CountPartition,
    PopulationEvidence,
    TrainingCountIssue,
    annotate_count_issues,
    annotate_population_counts,
    apply_training_counts,
    partition_counts,
    training_count,
)
from .evaluation import write_candidate_workbook, write_evaluation_workbook
from .layout import compact_report_counts
from .metrics import MetricsTable, read_metrics_table
from .reports import BusinessReportBuilder, DevReportBuilder, PresentationOptions, build_report_pair
from .tables import write_literal_table
from .workbook import (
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
    'PopulationEvidence',
    'TrainingCountIssue',
    'CountPartition',
    'partition_counts',
    'training_count',
    'annotate_count_issues',
    'annotate_population_counts',
    'apply_training_counts',
    'write_candidate_workbook',
    'write_evaluation_workbook',
    'build_report_pair',
    'staged_outputs',
    'original_workbook_layers',
    'workbook_display_labels',
    'MetadataLayer',
    'MetricsTable',
    'read_metrics_table',
    'PresentationOptions',
    'DevReportBuilder',
    'BusinessReportBuilder',
    'write_comparison_workbook',
    'write_literal_table',
    'compact_report_counts',
    'MetadataFormat',
    'annotate_workbook',
    'original_workbook',
    'read_metadata',
    'package_fingerprint',
]
