"""XLS file handler for legacy Excel formats."""

# ============================================================================
# Imports
# ============================================================================

from collections.abc import Iterator
from contextlib import ExitStack, closing, contextmanager

import pandas as pd
from python_calamine import CalamineError

from messy_xlsx._source import SourceHandle
from messy_xlsx.exceptions import FileError, FormatError
from messy_xlsx.parsing.base_handler import (
    FileSource,
    FormatHandler,
    ParseOptions,
)

# ============================================================================
# Core
# ============================================================================


class XLSHandler(FormatHandler):
    """Handler for legacy XLS files (Excel 97-2003)."""

    _accepts_source_handle = True

    def can_handle(self, format_type: str) -> bool:
        """Check if this handler can process the format."""
        return format_type == "xls"

    def parse(
        self,
        file_source: FileSource | SourceHandle,
        sheet: str | None,
        options: ParseOptions,
    ) -> pd.DataFrame:
        """Parse XLS file to DataFrame."""
        source = SourceHandle.coerce(file_source)
        try:
            return self._parse_source(source, sheet, options)
        finally:
            if source is not file_source:
                source.close()

    @contextmanager
    def _open_book(self, source: SourceHandle) -> Iterator[pd.ExcelFile]:
        """Try Calamine first, then borrow the source afresh for optional xlrd."""
        with ExitStack() as stack:
            backend = stack.enter_context(source.open_backend())
            try:
                book = pd.ExcelFile(backend, engine="calamine")
            except (CalamineError, ValueError) as exc:
                stack.close()
                backend = stack.enter_context(source.open_backend())
                try:
                    book = pd.ExcelFile(backend, engine="xlrd")
                except ImportError:
                    raise exc from None
            with closing(book):
                yield book

    def _parse_source(
        self,
        source: SourceHandle,
        sheet: str | None,
        options: ParseOptions,
    ) -> pd.DataFrame:
        """Keep text IDs and missing tokens available until normalization."""
        try:
            with self._open_book(source) as book:
                df = pd.read_excel(
                    book,
                    sheet_name=sheet or 0,
                    skiprows=options.skip_rows,
                    skipfooter=options.skip_footer,
                    na_values=["", *options.na_values],
                    keep_default_na=False,
                    dtype=object,
                    header=0 if options.header_rows == 1 else None,
                )
        except PermissionError as e:
            raise FileError(
                f"Permission denied: {source.description}",
                file_path=source.description,
                operation="open",
            ) from e
        except Exception as e:
            raise FormatError(
                f"Cannot parse XLS file: {e}",
                file_path=source.description,
                detected_format="xls",
            ) from e

        if options.header_rows > 1:
            if len(df) < options.header_rows:
                raise FormatError(
                    "XLS has fewer rows than requested headers",
                    file_path=source.description,
                    detected_format="xls",
                )
            df, columns = self._generate_column_names(df, options.header_rows)
            df.columns = columns
            df = df.reset_index(drop=True)
        elif options.header_rows == 0:
            df.columns = [f"col_{i}" for i in range(len(df.columns))]

        if options.max_rows is not None:
            df = df.iloc[: options.max_rows]

        return df.infer_objects()

    def get_sheet_names(self, file_source: FileSource | SourceHandle) -> list[str]:
        """Get list of sheet names."""
        source = SourceHandle.coerce(file_source)
        try:
            with self._open_book(source) as book:
                return list(book.sheet_names)
        except PermissionError as e:
            raise FileError(
                f"Permission denied: {source.description}",
                file_path=source.description,
                operation="get_sheets",
            ) from e
        except Exception:
            return ["Sheet1"]
        finally:
            if source is not file_source:
                source.close()

    def validate(self, file_source: FileSource | SourceHandle) -> tuple[bool, str | None]:
        """Validate that file can be parsed."""
        source = SourceHandle.coerce(file_source)
        try:
            with self._open_book(source):
                return True, None
        except Exception as e:
            return False, str(e)
        finally:
            if source is not file_source:
                source.close()
