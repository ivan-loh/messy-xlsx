"""Data normalization pipeline."""

# ============================================================================
# Imports
# ============================================================================

import numpy as np
import pandas as pd

from messy_xlsx.normalization.dates import DateNormalizer
from messy_xlsx.normalization.missing_values import MissingValueHandler
from messy_xlsx.normalization.numbers import NumberNormalizer
from messy_xlsx.normalization.type_coercion import TypeCoercionNormalizer
from messy_xlsx.normalization.type_inference import SemanticTypeInference
from messy_xlsx.normalization.whitespace import WhitespaceNormalizer

# ============================================================================
# Core
# ============================================================================


class NormalizationPipeline:
    """Orchestrate data normalization steps."""

    def __init__(
        self,
        decimal_separator: str | None = None,
        thousands_separator: str | None = None,
        extra_missing_values: list[str] | None = None,
        preserve_linebreaks: bool = False,
        use_extended_missing_list: bool = False,
        preserve_types: bool = True,
    ):
        """Initialize pipeline."""
        self.whitespace = WhitespaceNormalizer()
        self.numbers = NumberNormalizer(decimal_separator, thousands_separator)
        self.missing = MissingValueHandler(
            extra_missing_values,
            use_extended_list=use_extended_missing_list,
            preserve_types=preserve_types,
        )
        self.dates = DateNormalizer(self.missing.missing_values)
        self.type_coercion = TypeCoercionNormalizer()
        self.type_inference = SemanticTypeInference()
        self.preserve_linebreaks = preserve_linebreaks

    def normalize(
        self,
        df: pd.DataFrame,
        semantic_hints: dict[str, str] | None = None,
        skip_steps: list[str] | None = None,
    ) -> pd.DataFrame:
        """Apply full normalization pipeline."""
        skip_steps = skip_steps or []

        if semantic_hints is None:
            semantic_hints = self.type_inference.infer_types(df)

        df, labels, weights = self._prepare(df, semantic_hints, skip_steps)
        if "numbers" not in skip_steps:
            if weights is None:
                df = self.numbers.normalize(df, semantic_hints)
            else:
                df = self.numbers._normalize_frame(df, semantic_hints, weights)

        if "dates" not in skip_steps:
            df = self.dates.normalize(df, semantic_hints)

        # Type coercion should be last - ensures BQ/Arrow compatibility
        if "type_coercion" not in skip_steps:
            df = self.type_coercion.normalize(df)

        if weights is not None:
            df = df.iloc[:, np.repeat(np.arange(len(weights)), weights)]
            df.columns = labels
        return df

    def _prepare(
        self, df: pd.DataFrame, semantic_hints: dict[str, str], skip_steps: list[str]
    ) -> tuple[pd.DataFrame, pd.Index, np.ndarray | None]:
        """Clean the input and retain positions for expanding identical columns."""
        # Filled horizontal merges often produce long runs of identical
        # columns. Track them positionally because labels may be duplicated
        # and the missing-value step can remove entire runs.
        labels = df.columns
        runs = self._column_runs(df, semantic_hints)
        if runs is not None:
            starts, lengths = runs
            df = df.iloc[:, starts]
            df.columns = pd.RangeIndex(len(starts))

        if "whitespace" not in skip_steps:
            df = self.whitespace.normalize(df, self.preserve_linebreaks)

        # Missing markers must not veto an otherwise valid numeric or date column.
        if "missing" not in skip_steps:
            df = self.missing.normalize(df)

        weights = None
        if runs is not None:
            retained = df.columns.to_numpy(dtype=np.intp)
            df.columns = labels.take(starts[retained])
            weights = lengths[retained]
            if len(retained) != len(starts):
                keep = np.zeros(len(starts), dtype=bool)
                keep[retained] = True
                labels = labels[np.repeat(keep, lengths)]

        return df, labels, weights

    def _column_runs(
        self, df: pd.DataFrame, hints: dict[str, str]
    ) -> tuple[np.ndarray, np.ndarray] | None:
        """Find adjacent columns with identical values and normalization rules."""
        if len(df.columns) < 64 or df.empty:
            return None

        starts: list[int] = []
        previous = None
        previous_rule = None
        for position, dtype in enumerate(df.dtypes):
            if not (pd.api.types.is_object_dtype(dtype) or isinstance(dtype, pd.StringDtype)):
                previous = None
                starts.append(position)
                continue

            label = df.columns[position]
            rule = hints.get(label), self.dates._column_name_suggests_date(str(label))
            series = df.iloc[:, position]
            if previous is not None and rule == previous_rule and dtype == previous.dtype:
                if pd.api.types.is_object_dtype(dtype):
                    # Equality alone cannot distinguish True, 1 and 1.0.
                    same = all(
                        a is b
                        for a, b in zip(
                            series.to_numpy(copy=False), previous.to_numpy(copy=False), strict=True
                        )
                    )
                else:
                    same = series.equals(previous)
                if same:
                    continue
            starts.append(position)
            previous, previous_rule = series, rule

        if len(starts) == len(df.columns):
            return None
        positions = np.asarray(starts, dtype=np.intp)
        return positions, np.diff(positions, append=len(df.columns))

    def analyze(self, df: pd.DataFrame) -> dict:
        """Analyze DataFrame without modifying it."""
        type_hints = self.type_inference.infer_types(df)

        warnings = self.type_inference.detect_type_contamination(df, type_hints)

        decimal_sep, thousands_sep = self.numbers._detect_locale(df)

        return {
            "type_hints": type_hints,
            "warnings": warnings,
            "detected_locale": {
                "decimal_separator": decimal_sep,
                "thousands_separator": thousands_sep,
            },
            "columns": len(df.columns),
            "rows": len(df),
        }
