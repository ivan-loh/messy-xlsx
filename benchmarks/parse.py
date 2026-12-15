"""Compare cold parser time and process peak RSS using fresh Python processes.

Example (Linux or macOS):
    PYTHONPATH=src python benchmarks/parse.py tests/samples/sales_transactions.xlsx
"""

import argparse
import hashlib
import json
import math
import statistics
import subprocess
import sys
from pathlib import Path
from time import perf_counter


def measure(path: Path, mode: str) -> dict:
    import resource

    import pandas as pd

    import messy_xlsx
    from messy_xlsx.parsing import ParseOptions, XLSXHandler

    start = perf_counter()
    if mode == "single":
        frames = {"first": messy_xlsx.read_excel(str(path))}
    elif mode == "upload":
        # A preview first analyzes all sheets, then reads each selected sheet again
        # with number parsing off and with all normalization off for its preview.
        infos = messy_xlsx.analyze_excel(path)
        frames = messy_xlsx.read_all_sheets(path)
        for info in infos:
            if info.name in frames:
                numbers_off = messy_xlsx.read_all_sheets(
                    path, sheets=[info.name], normalize_numbers=False
                )
                # Older releases only expose the offset and always use one label row.
                options = ParseOptions(
                    skip_rows=info.header_row, header_rows=getattr(info, "header_rows", 1)
                )
                raw = XLSXHandler().parse(path, info.name, options)
                if info.name not in numbers_off or raw.empty:
                    raise ValueError(f"Missing preview data for {info.name}")
                del numbers_off, raw
    else:
        frames = messy_xlsx.read_all_sheets(path)
    elapsed = perf_counter() - start
    rss = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
    if not frames or any(df.empty for df in frames.values()):
        raise ValueError(f"No data returned for {path}")
    digest = hashlib.sha256()
    for name, df in frames.items():
        digest.update(repr((name, list(df.columns), list(map(str, df.dtypes)))).encode())
        digest.update(pd.util.hash_pandas_object(df, index=False).values.tobytes())
    return {
        "version": messy_xlsx.__version__,
        "shapes": {name: df.shape for name, df in frames.items()},
        "digest": digest.hexdigest(),
        "seconds": elapsed,
        "peak_mib": rss / (1024**2 if sys.platform == "darwin" else 1024),
    }


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("file", type=Path)
    parser.add_argument("--mode", choices=("all", "single", "upload"), default="all")
    parser.add_argument("--runs", type=int, default=3)
    parser.add_argument(
        "--max-peak-mib",
        type=float,
        help="Fail if any worker's peak RSS exceeds this many MiB",
    )
    parser.add_argument("--worker", action="store_true", help=argparse.SUPPRESS)
    args = parser.parse_args()
    if args.worker:
        print(json.dumps(measure(args.file, args.mode)))
        return
    if args.runs < 1:
        parser.error("--runs must be positive")
    limit = args.max_peak_mib
    if limit is not None and (not math.isfinite(limit) or limit <= 0):
        parser.error("--max-peak-mib must be a positive finite number")
    cmd = [sys.executable, __file__, str(args.file), "--mode", args.mode, "--worker"]
    samples = [json.loads(subprocess.check_output(cmd)) for _ in range(args.runs)]
    if len({s["digest"] for s in samples}) != 1:
        raise ValueError("Parsed values changed between runs")
    peaks = [s["peak_mib"] for s in samples]
    print(
        json.dumps(
            {
                **samples[0],
                "mode": args.mode,
                "file": str(args.file),
                "runs": args.runs,
                "seconds": round(statistics.median(s["seconds"] for s in samples), 4),
                "peak_mib": round(statistics.median(peaks), 1),
            }
        )
    )
    if limit is not None and (peak := max(peaks)) > limit:
        print(f"Worker peak RSS {peak} MiB exceeds --max-peak-mib {limit} MiB", file=sys.stderr)
        raise SystemExit(1)


if __name__ == "__main__":
    main()
