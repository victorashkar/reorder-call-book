"""Time each stage of `callbook build`: load CSV, clean, cadence, backtest,
sensitivity grid, pivot table, the rest of the .xlsx and (optionally) the
LibreOffice recalculation. Reports the median of N runs, and can write the
result to JSON and render the README's benchmark table from that JSON.

The stages are the steps `pipeline.build` runs, in the same order, with the
same functions. The pivot and the rest of the workbook are one call to
`write_book`; it reports how much of that call went to the pivot (building its
sheet, cache and records, then writing those parts into the zip), so the two
stages add up to the whole write.
"""

from __future__ import annotations

import datetime as dt
import json
import platform
import statistics
import subprocess
import tempfile
import time
from pathlib import Path

from .cadence import score
from .clean import clean
from .pipeline import add_backtest, add_sensitivity, gather_inputs
from .sqlrun import connect, load_raw_csv
from .workbook import write_book

STAGES = ["load_csv", "clean_sql", "cadence_sql", "backtest", "sensitivity",
          "write_pivot", "write_other"]
RECALC_STAGE = "libreoffice_recalc"
STAGE_LABELS = {
    "load_csv": "load CSV",
    "clean_sql": "clean (SQL)",
    "cadence_sql": "cadence (SQL)",
    "backtest": "backtest and rule comparison",
    "sensitivity": "sensitivity grid",
    "write_pivot": "write pivot table (cache, records, table)",
    "write_other": "write the other sheets and save .xlsx",
    RECALC_STAGE: "LibreOffice recalculation",
}
README_START = "<!-- bench.json table: start (callbook bench --readme README.md) -->"
README_END = "<!-- bench.json table: end -->"


def run_once(source: Path, out: Path) -> tuple[dict[str, float], int, dict]:
    """One full build of `source` into `out`, timed stage by stage. Also returns
    the raw line count and the backtest's pooled counts, so the record shows what
    was computed, not only how long it took."""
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
    add_backtest(con, inputs)
    times["backtest"] = time.perf_counter() - t

    t = time.perf_counter()
    add_sensitivity(con, inputs)
    times["sensitivity"] = time.perf_counter() - t

    write: dict[str, float] = {}
    write_book(inputs, out, timings=write)
    times["write_pivot"] = write["pivot"]
    times["write_other"] = write["total"] - write["pivot"]
    con.close()
    return times, report.raw_rows, _outputs(inputs, out)


def _outputs(inputs, out: Path) -> dict:
    """What the timed build produced: sizes, and the backtest pooled over the
    cutoffs with a full window (the same sums the Backtest sheet's pooled row makes)."""
    rows = inputs.backtest or []
    full = [r for r in rows if r.window_complete]
    sens = inputs.sensitivity
    return {
        "as_of": inputs.as_of.isoformat(),
        "account_months": len(inputs.months),
        "scorable_accounts": len(inputs.accounts),
        "pivot_records": len(inputs.months),
        "xlsx_bytes": out.stat().st_size,
        "backtest_cutoffs": len(rows),
        "backtest_full_windows": len(full),
        "backtest_pooled": {
            "listed": sum(r.listed for r in full),
            "shared": sum(r.shared for r in full),
            "no_order": sum(r.non_returning for r in full),
            "scorable": sum(r.scorable for r in full),
            "cadence_hits": sum(r.cadence_hits for r in full),
            "flat_hits": sum(r.flat_hits for r in full),
            "revenue_no_order": round(sum(r.revenue_non_returning for r in full), 2),
            "cadence_revenue": round(sum(r.cadence_revenue for r in full), 2),
            "flat_revenue": round(sum(r.flat_revenue for r in full), 2),
        } if full else None,
        "sensitivity_cells": len(sens.cells) if sens is not None else 0,
        "sensitivity_cutoffs": len(sens.cutoffs) if sens is not None else 0,
    }


def bench(source: Path, runs: int = 3, recalc: bool = False) -> dict:
    if runs < 1:
        raise ValueError("runs must be 1 or more")
    samples: dict[str, list[float]] = {s: [] for s in STAGES}
    raw_rows = 0
    outputs: dict = {}
    with tempfile.TemporaryDirectory() as tmp:
        out = Path(tmp) / "bench.xlsx"
        for _ in range(runs):
            times, raw_rows, outputs = run_once(source, out)
            for k, v in times.items():
                samples[k].append(v)
        if recalc:
            from .recalc import recalculate

            samples[RECALC_STAGE] = []
            for i in range(runs):
                t = time.perf_counter()
                recalculate(out, Path(tmp) / f"recalc{i}")
                samples[RECALC_STAGE].append(time.perf_counter() - t)
    # Seconds are kept to 0.1 ms; the build total is the sum of the rounded medians.
    medians = {k: round(statistics.median(v), 4) for k, v in samples.items()}
    build_total = round(sum(medians[s] for s in STAGES), 4)
    return {
        "source": source.name,
        "raw_lines": raw_rows,
        "runs": runs,
        "median_seconds": medians,
        "min_seconds": {k: round(min(v), 4) for k, v in samples.items()},
        "max_seconds": {k: round(max(v), 4) for k, v in samples.items()},
        "build_seconds": build_total,
        "lines_per_second": round(raw_rows / build_total) if build_total else 0,
        "outputs": outputs,
    }


def _version(module: str) -> str | None:
    try:
        return __import__(module).__version__
    except (ImportError, AttributeError):
        return None


def _cpu() -> str:
    """CPU name where the OS will say it (macOS sysctl, Linux /proc/cpuinfo)."""
    try:
        out = subprocess.run(["/usr/sbin/sysctl", "-n", "machdep.cpu.brand_string"],
                             capture_output=True, text=True, timeout=5)
        if out.returncode == 0 and out.stdout.strip():
            return out.stdout.strip()
    except (OSError, subprocess.SubprocessError):
        pass
    try:
        for line in Path("/proc/cpuinfo").read_text().splitlines():
            if line.startswith("model name"):
                return line.split(":", 1)[1].strip()
    except OSError:
        pass
    return platform.processor() or platform.machine()


def environment() -> dict:
    from . import __version__

    env = {
        "callbook": __version__,
        "python": platform.python_version(),
        "duckdb": _version("duckdb"),
        "openpyxl": _version("openpyxl"),
        "os": f"{platform.system()} {platform.release()} {platform.machine()}",
        "cpu": _cpu(),
    }
    return env


def record(results: list[dict], recalc: bool, soffice_version: str | None = None) -> dict:
    """The JSON written to artifacts/bench.json."""
    stages = STAGES + ([RECALC_STAGE] if recalc else [])
    env = environment()
    if recalc:
        env["libreoffice"] = soffice_version
    return {
        "date": dt.date.today().isoformat(),
        "command": "callbook bench" + (f" --runs {results[0]['runs']}" if results else "")
                   + (" --recalc" if recalc else ""),
        "stages": stages,
        "build_stages": list(STAGES),
        "environment": env,
        "results": results,
    }


def soffice_version() -> str | None:
    from .recalc import find_soffice

    soffice = find_soffice()
    if not soffice:
        return None
    try:
        out = subprocess.run([soffice, "--version"], capture_output=True, text=True, timeout=60)
    except (OSError, subprocess.SubprocessError):
        return None
    words = out.stdout.split()
    return words[1] if len(words) > 1 else None


def write_json(rec: dict, path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(rec, indent=2) + "\n")
    return path


def format_result(r: dict) -> str:
    lines = [f"{r['source']}: {r['raw_lines']:,} raw lines, median of {r['runs']} runs"]
    for stage, sec in r["median_seconds"].items():
        lines.append(f"  {stage:<20} {sec:8.3f} s")
    lines.append(f"  {'build total':<20} {r['build_seconds']:8.3f} s"
                 f"  ({r['lines_per_second']:,.0f} raw lines/s)")
    return "\n".join(lines)


def _column_name(r: dict) -> str:
    kind = "Extract" if "extract" in r["source"] else "Full data"
    return f"{kind} ({r['raw_lines']:,} lines)"


def readme_table(rec: dict) -> str:
    """The README's benchmark block, made only from the JSON record."""
    results = rec["results"]
    env = rec["environment"]
    head = (f"`{rec['command']}` on {rec['date']} ({env['cpu']}, Python {env['python']}, "
            f"DuckDB {env['duckdb']}, openpyxl {env['openpyxl']}"
            + (f", LibreOffice {env['libreoffice']}" if env.get("libreoffice") else "")
            + f"; median of {results[0]['runs']} runs; from `artifacts/bench.json`):")
    lines = [head, "",
             "| Stage | " + " | ".join(_column_name(r) for r in results) + " |",
             "|---|" + "---:|" * len(results)]
    for stage in rec["build_stages"]:
        cells = [f"{r['median_seconds'][stage]:.3f} s" for r in results]
        lines.append(f"| {STAGE_LABELS[stage]} | " + " | ".join(cells) + " |")
    cells = [f"**{r['build_seconds']:.3f} s** ({r['lines_per_second']:,.0f} raw lines/s)"
             for r in results]
    lines.append("| **build total** | " + " | ".join(cells) + " |")
    if RECALC_STAGE in rec["stages"]:
        cells = [f"{r['median_seconds'][RECALC_STAGE]:.3f} s" for r in results]
        lines.append(f"| {STAGE_LABELS[RECALC_STAGE]} | " + " | ".join(cells) + " |")
    for r in results:
        lines += ["", readme_summary(r)]
    return "\n".join(lines)


def readme_summary(r: dict) -> str:
    """One paragraph per source: where the time goes and what the timed build produced."""
    m, o = r["median_seconds"], r["outputs"]
    total = r["build_seconds"]
    tested = m["backtest"] + m["sensitivity"]
    write = m["write_pivot"] + m["write_other"]
    text = (f"{_column_name(r)}: the backtest ({o['backtest_cutoffs']} cutoffs) and the "
            f"sensitivity grid ({o['sensitivity_cells']} settings over "
            f"{o['sensitivity_cutoffs']} cutoffs) take {tested:.3f} s of the {total:.3f} s "
            f"({tested / total:.1%}). Writing the pivot table, whose cache records repeat all "
            f"{o['pivot_records']:,} Data rows, takes {m['write_pivot']:.3f} s of the "
            f"{write:.3f} s spent writing the workbook ({m['write_pivot'] / write:.1%}); the "
            f"file is {o['xlsx_bytes'] / 1e6:.2f} MB.")
    p = o.get("backtest_pooled")
    if p:
        text += (f" Pooled over the {o['backtest_full_windows']} full windows, the timed "
                 f"backtest listed {p['listed']:,} account-cutoffs per rule; "
                 f"{p['cadence_hits']:,} on the cadence list and {p['flat_hits']:,} on the flat "
                 f"list placed no order in the window "
                 f"({p['cadence_hits'] / p['listed']:.1%} against {p['flat_hits'] / p['listed']:.1%}).")
    return text


def update_readme(rec: dict, readme: Path) -> Path:
    """Replace the block between README_START and README_END with readme_table(rec)."""
    text = readme.read_text()
    start, end = text.find(README_START), text.find(README_END)
    if start < 0 or end < start:
        raise ValueError(f"{readme} has no benchmark block ({README_START} ... {README_END})")
    new = text[:start] + README_START + "\n" + readme_table(rec) + "\n" + text[end:]
    readme.write_text(new)
    return readme
