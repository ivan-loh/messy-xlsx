"""Data normalization pipeline."""

# ============================================================================
# Imports
# ============================================================================

from dataclasses import dataclass

import numpy as np
import pandas as pd

from messy_xlsx.normalization._columns import identifier_column, resolve_hints
from messy_xlsx.normalization._sample import safe_is_object_dtype
from messy_xlsx.normalization.dates import DateNormalizer
from messy_xlsx.normalization.missing_values import MissingValueHandler
from messy_xlsx.normalization.numbers import NumberNormalizer
from messy_xlsx.normalization.type_coercion import TypeCoercionNormalizer
from messy_xlsx.normalization.type_inference import SemanticTypeInference
from messy_xlsx.normalization.whitespace import WhitespaceNormalizer

# ============================================================================
# Core
# ============================================================================


@dataclass(frozen=True, slots=True)
class _ColumnKey:
    """Disambiguate duplicate fields without changing name-based inference."""

    position: int
    name: str

    def __str__(self) -> str:
        return self.name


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
        *,
        infer_column_locale: bool = False,
    ):
        """Initialize pipeline."""
        self.whitespace = WhitespaceNormalizer()
        self.numbers = NumberNormalizer(
            decimal_separator, thousands_separator, infer_column_locale=infer_column_locale
        )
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

        explicit = bool(semantic_hints)
        if semantic_hints is None:
            semantic_hints = self.type_inference.infer_types(df)

        df, labels, weights = self._prepare(df, semantic_hints, skip_steps)
        if explicit and not semantic_hints.keys() <= set(labels):
            df, weights, semantic_hints = self._bind_aliases(df, labels, weights, semantic_hints)

        if "numbers" not in skip_steps:
            if weights is None:
                df = self.numbers.normalize(df, semantic_hints)
            else:
                df = self.numbers._normalize_frame(df, semantic_hints, weights)

        if "dates" not in skip_steps:
            df = self.dates.normalize(df, semantic_hints, _explicit_hints=explicit)

        # Type coercion should be last - ensures BQ/Arrow compatibility
        if "type_coercion" not in skip_steps:
            df = self.type_coercion.normalize(df)

        if weights is not None:
            df = df.iloc[:, np.repeat(np.arange(len(weights)), weights)]
        if df.columns is not labels:
            df.columns = labels
        return df

    @staticmethod
    def _bind_aliases(
        df: pd.DataFrame,
        labels: pd.Index,
        weights: np.ndarray | None,
        hints: dict[str, str],
    ) -> tuple[pd.DataFrame, np.ndarray | None, dict[str, str]]:
        """Resolve aliases on surviving labels, after missing columns have dropped."""
        by_position = resolve_hints(labels.tolist(), hints)
        if weights is not None:
            # Each run needed cleanup only once. Split it where hints differ
            # so identical values can still produce different output types.
            values = np.asarray(by_position, dtype=object)
            ends = weights.cumsum()
            changes = np.flatnonzero(values[1:] != values[:-1]) + 1
            boundaries = np.union1d(ends, changes)
            if len(boundaries) != len(ends):
                df = df.iloc[:, np.searchsorted(ends, boundaries)]
                weights = np.diff(boundaries, prepend=0)
            by_position = values[boundaries - 1].tolist()

        if df.columns.has_duplicates:
            # Temporary keys distinguish repeated labels during conversion.
            df = df.copy(deep=False)
            df.columns = [_ColumnKey(i, str(label)) for i, label in enumerate(df.columns)]
        resolved = {
            col: hint for col, hint in zip(df.columns, by_position, strict=True) if hint is not None
        }
        return df, weights, resolved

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
        else:
            labels = df.columns

        return df, labels, weights

    def _column_runs(
        self, df: pd.DataFrame, hints: dict[str, str]
    ) -> tuple[np.ndarray, np.ndarray] | None:
        """Find adjacent columns with identical values and normalization rules."""
        if len(df.columns) < 64 or df.empty:
            return None

        candidates = self.numbers._string_positions(df)
        if len(candidates) < 2:
            return None
        # Iterate the candidate columns directly. Positional indexing inside
        # the loop is expensive, and iterating a numeric column is unnecessary.
        text = df if len(candidates) == len(df.columns) else df.iloc[:, candidates]
        repeated = np.zeros(len(df.columns), dtype=bool)
        previous = None
        previous_rule = None
        last = -1
        for position, (label, series) in zip(candidates, text.items(), strict=True):
            rule = (
                hints.get(label),
                identifier_column(str(label)),
                self.dates._column_name_suggests_date(str(label)),
            )
            if (
                previous is not None
                and position == last + 1
                and rule == previous_rule
                and series.dtype == previous.dtype
            ):
                if safe_is_object_dtype(series.dtype):
                    # Equality alone cannot distinguish True, 1 and 1.0.
                    repeated[position] = all(
                        a is b
                        for a, b in zip(
                            series.to_numpy(copy=False), previous.to_numpy(copy=False), strict=True
                        )
                    )
                else:
                    repeated[position] = series.equals(previous)
            last, previous, previous_rule = position, series, rule

        if not repeated.any():
            return None
        positions = np.flatnonzero(~repeated)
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
