"""Column decisions shared by text ingestion and workbook normalization."""

from __future__ import annotations

import re
from collections.abc import Sequence

from messy_xlsx.utils import unique_column_names

# A complete final token avoids treating "Paid", "Tracking Cost" or "Batch
# Size" as identifiers. Allow camel case, punctuation and duplicate suffixes.
_IDENTIFIER = re.compile(
    r"(?:^|[\W_]|(?<=[a-z0-9])(?=[A-Z]))"
    r"(?i:id|identifier|sku|code|barcode|zip|zipcode|postcode|postal|postalcode|number|no|ref|reference|key)"
    r"\.?(?:[._]\d+)?\s*$"
)


def identifier_column(name: str) -> bool:
    return _IDENTIFIER.search(name) is not None


def resolve_hints(columns: Sequence[str], hints: dict[str, str]) -> list[str | None]:
    """Resolve by position so duplicate labels can have separate output hints."""
    # A literal header owns its hint, even if another column sanitizes to it.
    aliases = hints.keys() - set(columns)
    if not aliases:
        return [hints.get(name) for name in columns]
    return [
        hints.get(name, hints[alias] if alias in aliases else None)
        for name, alias in zip(columns, unique_column_names(columns), strict=True)
    ]
