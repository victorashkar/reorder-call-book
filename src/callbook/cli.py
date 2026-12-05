"""Command line: callbook fetch | extract | build | check | excel-check | chart-png | preview | backtest | bench."""

from __future__ import annotations

import argparse
import datetime as dt
import json
import sys
import tempfile
import time
from pathlib import Path

from . import __version__
from .backtest import DEFAULT_WINDOW_DAYS, FIRST_CUTOFF, FLAT_RULE_DAYS, LAST_CUTOFF
from .cadence import DEFAULT_MIN_GAP, DEFAULT_MIN_ORDERS
from .gapfloor import FLOORS
from .sensitivity import THRESHOLDS, WINDOWS
from .workbook import DEFAULT_THRESHOLD

RAW_DIR = Path("data/raw")
RAW_CSV = RAW_DIR / "online_retail_ii.csv"
EXTRACT_CSV = Path("data/extract/online_retail_ii_extract.csv")
ARTIFACT = Path("artifacts/reorder-call-book.xlsx")
SENSITIVITY_CSV = Path("artifacts/backtest-sensitivity.csv")
GAP_FLOOR_CSV = Path("artifacts/backtest-gap-floor.csv")
SITE_DIR = Path("site")
BENCH_JSON = Path("artifacts/bench.json")


def cmd_fetch(args) -> int:
    from .fetch import fetch

    manifest = fetch(Path(args.raw_dir))
    print(json.dumps(manifest, indent=2))
    return 0


def cmd_extract(args) -> int:
    from .extract import make_extract

    print(json.dumps(make_extract(Path(args.source), Path(args.out))))
    return 0


def cmd_build(args) -> int:
    from .pipeline import build

    source = Path(args.source) if args.source else (RAW_CSV if RAW_CSV.exists() else EXTRACT_CSV)
    as_of = dt.date.fromisoformat(args.as_of) if args.as_of else None
    started = time.perf_counter()
    try:
        result = build(source, Path(args.out), as_of=as_of, threshold=args.threshold,
                       min_orders=args.min_orders, min_gap=args.min_gap,
                       backtest=not args.no_backtest, sensitivity=not args.no_sensitivity,
                       window_days=args.window, flat_days=args.flat_days)
    except ValueError as exc:
        print(str(exc), file=sys.stderr)
        return 2
    seconds = time.perf_counter() - started
    rep = result.clean_report
    print(f"source        {source}")
    print(f"as of         {result.as_of}")
    print(f"raw lines     {rep.raw_rows:,}")
    for reason, n in rep.excluded.items():
        print(f"  excluded    {reason:<22} {n:>9,}")
    print(f"kept lines    {rep.kept_rows:,}  (reconciles: {rep.reconciles})")
    print(f"data rows     {len(result.inputs.months):,} account-months")
    print(f"call list     {len(result.inputs.accounts):,} scorable accounts")
    if result.inputs.backtest is not None:
        print(f"backtest      {len(result.inputs.backtest)} month-end cutoffs on the Backtest sheet")
    if result.inputs.sensitivity is not None:
        sens = result.inputs.sensitivity
        print(f"sensitivity   {len(sens.cells)} threshold x window rows over {len(sens.cutoffs)} "
              "cutoffs on the Sensitivity sheet")
    print(f"wrote         {result.path}  in {seconds:.2f} s")
    _write_build_record(result, source)
    return 0


def _write_build_record(result, source: Path) -> None:
    """Record what the workbook was built from, next to it, so the artifact can be traced."""
    from .fetch import sha256_of

    rep = result.clean_report
    record = {
        "workbook": result.path.name,
        "callbook_version": __version__,
        "source_csv": source.name,
        "source_csv_sha256": sha256_of(source),
        "as_of": result.as_of.isoformat(),
        "threshold": result.inputs.threshold,
        "min_orders": result.inputs.min_orders,
        "min_gap_days": result.inputs.min_gap,
        "raw_lines": rep.raw_rows,
        "kept_lines": rep.kept_rows,
        "excluded": rep.excluded,
        "account_months": len(result.inputs.months),
        "call_list_accounts": len(result.inputs.accounts),
        "expected_totals": result.inputs.expected,
    }
    out = result.path.with_name(result.path.stem + ".build.json")
    out.write_text(json.dumps(record, indent=2) + "\n")


def cmd_check(args) -> int:
    from openpyxl import load_workbook

    from .recalc import recalculate

    path = Path(args.workbook)
    with tempfile.TemporaryDirectory() as tmp:
        values = load_workbook(recalculate(path, Path(tmp)), data_only=True)
    ws = values["Checks"]
    failed = 0
    for row in ws.iter_rows(min_row=4, values_only=True):
        label, book, expected, _, result = (list(row) + [None] * 5)[:5]
        if label is None:
            continue
        shown = "" if book is None else book
        print(f"{result or '':<5} {label:<42} {shown!s:>14} {'' if expected is None else expected!s:>14}")
        if label != "All checks" and result != "PASS":
            failed += 1
    return 1 if failed else 0


def cmd_excel_check(args) -> int:
    from .xlsxcheck import package_report, package_summary

    path = Path(args.workbook)
    report = package_report(path)
    failed = 0
    for group, problems in report.items():
        print(f"{'PASS' if not problems else 'FAIL':<5} {group}")
        for p in problems:
            print(f"      {p}")
        failed += len(problems)
    counts = ", ".join(f"{v} {k}" for k, v in package_summary(path).items())
    print(f"checked {counts}")
    return 1 if failed else 0


def cmd_chart_png(args) -> int:
    from .recalc import export_sheet_png

    out = export_sheet_png(Path(args.workbook), args.sheet, Path(args.out))
    print(f"wrote {out}")
    return 0


def cmd_preview(args) -> int:
    from .preview import build_preview

    site = Path(args.site)
    data = build_preview(Path(args.workbook), site,
                         recalculated=Path(args.recalculated) if args.recalculated else None)
    call = data["call_list"]
    print(f"call list     {len(call['rows']):,} rows, {call['overdue']:,} overdue, "
          f"revenue at risk {call['revenue_at_risk']:,.2f}")
    print(f"checks        {data['checks']['all']}")
    print(f"wrote         {site / 'data.json'}")
    print(f"wrote         {site / 'index.html'}")
    return 0


def cmd_backtest(args) -> int:
    from .backtest import compare_rules, format_comparison, format_result, month_ends, run_backtest
    from .sqlrun import connect, load_raw_csv

    source = Path(args.source) if args.source else (RAW_CSV if RAW_CSV.exists() else EXTRACT_CSV)
    cutoffs = month_ends(dt.date.fromisoformat(args.first), dt.date.fromisoformat(args.last))
    if not cutoffs:
        print("no month-end between --first and --last", file=sys.stderr)
        return 2
    con = connect()
    load_raw_csv(con, source)
    if args.sensitivity:
        return _sensitivity(con, source, cutoffs, args)
    if args.floors:
        return _floor_sweep(con, source, cutoffs, args)
    result = run_backtest(con, cutoffs, window_days=args.window, threshold=args.threshold,
                          min_orders=args.min_orders, min_gap=args.min_gap)
    print(f"source {source}")
    print(format_result(result))
    print()
    print(format_comparison(compare_rules(con, result, args.flat_days), args.flat_days))
    if args.accounts_out:
        out = Path(args.accounts_out)
        out.parent.mkdir(parents=True, exist_ok=True)
        con.execute(f"COPY (SELECT * FROM backtest_accounts ORDER BY cutoff, "
                    f"CAST(customer_id AS BIGINT)) TO '{str(out).replace(chr(39), chr(39) * 2)}' "
                    "(HEADER, DELIMITER ',')")
        print(f"wrote {out}")
    con.close()
    return 0


def _number_list(text: str, kind):
    try:
        values = [kind(v) for v in text.split(",") if v.strip()]
    except ValueError:
        raise argparse.ArgumentTypeError(f"not a comma-separated list of numbers: {text!r}")
    if not values:
        raise argparse.ArgumentTypeError("empty list")
    return values


def _sensitivity(con, source: Path, cutoffs, args) -> int:
    from .sensitivity import format_sensitivity, run_sensitivity, write_csv

    try:
        result = run_sensitivity(con, cutoffs, thresholds=tuple(args.thresholds),
                                 windows=tuple(args.windows), min_orders=args.min_orders,
                                 min_gap=args.min_gap)
    except ValueError as exc:
        print(str(exc), file=sys.stderr)
        return 2
    print(f"source {source}")
    print(format_sensitivity(result))
    print(f"wrote {write_csv(result, Path(args.sensitivity_out))}")
    con.close()
    return 0


def _floor_sweep(con, source: Path, cutoffs, args) -> int:
    from .gapfloor import format_sweep, run_floor_sweep, write_csv

    try:
        sweep = run_floor_sweep(con, cutoffs, floors=tuple(args.floors), window_days=args.window,
                                threshold=args.threshold, flat_days=args.flat_days,
                                min_orders=args.min_orders)
    except ValueError as exc:
        print(str(exc), file=sys.stderr)
        return 2
    print(f"source {source}")
    print(format_sweep(sweep))
    print(f"wrote {write_csv(sweep, Path(args.floor_out))}")
    con.close()
    return 0


def _non_negative(text: str) -> float:
    value = float(text)
    if value < 0:
        raise argparse.ArgumentTypeError("must be 0 or more days")
    return value


def cmd_bench(args) -> int:
    from .bench import bench, format_result, record, soffice_version, update_readme, write_json

    if args.from_json:
        rec = json.loads(Path(args.from_json).read_text())
    else:
        sources = [Path(s) for s in args.source] or [EXTRACT_CSV] + ([RAW_CSV] if RAW_CSV.exists() else [])
        results = []
        for source in sources:
            results.append(bench(source, runs=args.runs, recalc=args.recalc))
            print(format_result(results[-1]))
        rec = record(results, args.recalc, soffice_version() if args.recalc else None)
        if args.json:
            print(f"wrote {write_json(rec, Path(args.json))}")
    if args.readme:
        print(f"updated the benchmark table in {update_readme(rec, Path(args.readme))}")
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="callbook", description=__doc__)
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    sub = parser.add_subparsers(dest="command", required=True)

    p = sub.add_parser("fetch", help="download Online Retail II and flatten it to CSV")
    p.add_argument("--raw-dir", default=str(RAW_DIR))
    p.set_defaults(func=cmd_fetch)

    p = sub.add_parser("extract", help="cut the small committed extract from the full CSV")
    p.add_argument("--source", default=str(RAW_CSV))
    p.add_argument("--out", default=str(EXTRACT_CSV))
    p.set_defaults(func=cmd_extract)

    p = sub.add_parser("build", help="clean, score and write the call book .xlsx")
    p.add_argument("--source", help="raw CSV (default: full data if fetched, else the extract)")
    p.add_argument("--out", default=str(ARTIFACT))
    p.add_argument("--as-of", help="cutoff date YYYY-MM-DD (default: latest order date)")
    p.add_argument("--threshold", type=float, default=DEFAULT_THRESHOLD)
    p.add_argument("--min-orders", type=int, default=DEFAULT_MIN_ORDERS)
    p.add_argument("--min-gap", type=_non_negative, default=DEFAULT_MIN_GAP,
                   help=f"floor on the usual gap in days (default {DEFAULT_MIN_GAP}; 0 = no floor)")
    p.add_argument("--window", type=int, default=DEFAULT_WINDOW_DAYS,
                   help="backtest window: days after each cutoff in which an order counts as a return")
    p.add_argument("--flat-days", type=int, default=FLAT_RULE_DAYS,
                   help="days since last order for the flat rule on the Backtest sheet")
    p.add_argument("--no-backtest", action="store_true",
                   help="leave out the Backtest and Sensitivity sheets")
    p.add_argument("--no-sensitivity", action="store_true", help="leave out the Sensitivity sheet")
    p.set_defaults(func=cmd_build)

    p = sub.add_parser("check", help="recalculate a workbook in LibreOffice and print its Checks sheet")
    p.add_argument("workbook", nargs="?", default=str(ARTIFACT))
    p.set_defaults(func=cmd_check)

    p = sub.add_parser("excel-check",
                       help="check the .xlsx package XML against rules desktop Excel enforces")
    p.add_argument("workbook", nargs="?", default=str(ARTIFACT))
    p.set_defaults(func=cmd_excel_check)

    p = sub.add_parser("chart-png", help="render the Charts sheet to PNG with LibreOffice")
    p.add_argument("workbook", nargs="?", default=str(ARTIFACT))
    p.add_argument("--sheet", default="Charts")
    p.add_argument("--out", default="charts.png")
    p.set_defaults(func=cmd_chart_png)

    p = sub.add_parser("preview", help="write a static HTML preview of the recalculated workbook")
    p.add_argument("workbook", nargs="?", default=str(ARTIFACT))
    p.add_argument("--site", default=str(SITE_DIR), help="folder for index.html and data.json")
    p.add_argument("--recalculated",
                   help="a copy of the workbook LibreOffice has already recalculated (skips recalculation)")
    p.set_defaults(func=cmd_preview)

    p = sub.add_parser("backtest", help="score accounts at past month-ends with no future data")
    p.add_argument("--source", help="raw CSV (default: full data if fetched, else the extract)")
    p.add_argument("--first", default=FIRST_CUTOFF.isoformat(), help="first cutoff month (YYYY-MM-DD)")
    p.add_argument("--last", default=LAST_CUTOFF.isoformat(), help="last cutoff month (YYYY-MM-DD)")
    p.add_argument("--window", type=int, default=DEFAULT_WINDOW_DAYS,
                   help="days after the cutoff in which an order counts as a return")
    p.add_argument("--threshold", type=float, default=DEFAULT_THRESHOLD)
    p.add_argument("--min-orders", type=int, default=DEFAULT_MIN_ORDERS)
    p.add_argument("--min-gap", type=_non_negative, default=DEFAULT_MIN_GAP,
                   help=f"floor on the usual gap in days (default {DEFAULT_MIN_GAP}; 0 = no floor)")
    p.add_argument("--flat-days", type=int, default=FLAT_RULE_DAYS,
                   help="days since last order for the flat rule the cadence rule is compared with")
    p.add_argument("--accounts-out", help="also write one CSV row per account per cutoff")
    p.add_argument("--sensitivity", action="store_true",
                   help="run the grid of thresholds and windows instead and write it to CSV")
    p.add_argument("--thresholds", type=lambda t: _number_list(t, float), default=list(THRESHOLDS),
                   help="overdue thresholds for --sensitivity (default 1.5,2,2.5,3)")
    p.add_argument("--windows", type=lambda t: _number_list(t, int), default=list(WINDOWS),
                   help="window lengths in days for --sensitivity (default 60,90,120)")
    p.add_argument("--sensitivity-out", default=str(SENSITIVITY_CSV),
                   help="CSV for --sensitivity (one row per threshold and window)")
    p.add_argument("--floors", type=lambda t: _number_list(t, float), nargs="?",
                   const=list(FLOORS), default=None,
                   help="score the backtest at each usual gap floor instead and write it to CSV "
                        "(default list 0,3,7,10,14,21,28); --min-gap is ignored")
    p.add_argument("--floor-out", default=str(GAP_FLOOR_CSV),
                   help="CSV for --floors (one row per floor)")
    p.set_defaults(func=cmd_backtest)

    p = sub.add_parser(
        "bench", help="time each build stage, backtest and pivot included (median of several runs)")
    p.add_argument("--source", action="append", default=[],
                   help="raw CSV to time (repeatable; default: extract, plus full data if fetched)")
    p.add_argument("--runs", type=int, default=3)
    p.add_argument("--recalc", action="store_true", help="also time the LibreOffice recalculation")
    p.add_argument("--json", help=f"write the timings to this JSON file (the committed one is {BENCH_JSON})")
    p.add_argument("--readme", help="rewrite the benchmark table in this README from the JSON record")
    p.add_argument("--from-json", help="read an earlier JSON record instead of timing (use with --readme)")
    p.set_defaults(func=cmd_bench)

    args = parser.parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
