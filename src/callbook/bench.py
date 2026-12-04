"""Time each stage of the build: load CSV, clean, cadence, write .xlsx, and
(optionally) the LibreOffice recalculation. Reports the median of N runs."""

from __future__ import annotations

import statistics
import tempfile
import time
from pathlib import Path

from .cadence import score
from .clean import clean
from .pipeline import gather_inputs
from .sqlrun import connect, load_raw_csv
from .workbook import write_book

STAGES = ["load_csv", "clean_sql", "cadence_sql", "write_xlsx"]


def run_once(source: Path, out: Path) -> tuple[dict[str, float], int]:
    times: dict[str, float] = {}
    t = time.perf_counter()
    con = connect()
    load_raw_csv(con, source)
    times["load_csv"] = time.perf_counter() - t

    t = time.perf_counter()
    report = clean(con)
    times["clean_sql"] = time.perf_counter() - t

    t = time.perf_counter()
    as_of = score(con)
    inputs = gather_inputs(con, as_of, report)
    times["cadence_sql"] = time.perf_counter() - t

    t = time.perf_counter()
    write_book(inputs, out)
    times["write_xlsx"] = time.perf_counter() - t
    con.close()
    return times, report.raw_rows


def bench(source: Path, runs: int = 3, recalc: bool = False) -> dict:
    samples: dict[str, list[float]] = {s: [] for s in STAGES}
    raw_rows = 0
    with tempfile.TemporaryDirectory() as tmp:
        out = Path(tmp) / "bench.xlsx"
        for _ in range(runs):
            times, raw_rows = run_once(source, out)
            for k, v in times.items():
                samples[k].append(v)
        if recalc:
            from .recalc import recalculate

            samples["libreoffice_recalc"] = []
            for i in range(runs):
                t = time.perf_counter()
                recalculate(out, Path(tmp) / f"recalc{i}")
                samples["libreoffice_recalc"].append(time.perf_counter() - t)
    medians = {k: statistics.median(v) for k, v in samples.items()}
    build_total = sum(medians[s] for s in STAGES)
    return {
        "source": source.name,
        "raw_lines": raw_rows,
        "runs": runs,
        "median_seconds": medians,
        "build_seconds": build_total,
        "lines_per_second": raw_rows / build_total if build_total else 0.0,
    }


def format_result(r: dict) -> str:
    lines = [f"{r['source']}: {r['raw_lines']:,} raw lines, median of {r['runs']} runs"]
    for stage, sec in r["median_seconds"].items():
        lines.append(f"  {stage:<20} {sec:8.3f} s")
    lines.append(f"  {'build total':<20} {r['build_seconds']:8.3f} s"
                 f"  ({r['lines_per_second']:,.0f} raw lines/s)")
    return "\n".join(lines)
