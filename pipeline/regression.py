#!/usr/bin/env python3
"""Regression test: converted VB.NET models against the Excel/VBA results.

The extracted workbooks (data/workbooks/<slug>) still hold the values written
by the last run of the macro in Excel. For each workbook this script runs the
CLI on the extracted inputs and compares every cell written by the converted
macro (listed in run.json) with the value cached in the workbook.

A mismatch means either a conversion defect, or inputs edited in Excel after
the last macro run (the cached outputs are then stale): inspect the first
differing cells before concluding.
"""
from __future__ import annotations

import argparse
import csv
import json
import math
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
PROJECT = ROOT / "SsmCli" / "SsmCli.vbproj"


def read_grid(path: Path) -> list[list[str]]:
    with open(path, newline="", encoding="utf-8") as fh:
        return list(csv.reader(fh))


def cell(grid: list[list[str]], address: str) -> str:
    letters = "".join(ch for ch in address if ch.isalpha()).upper()
    row = int("".join(ch for ch in address if ch.isdigit()))
    col = 0
    for ch in letters:
        col = col * 26 + ord(ch) - 64
    if row - 1 < len(grid) and col - 1 < len(grid[row - 1]):
        return grid[row - 1][col - 1]
    return ""


def as_number(text: str) -> float | None:
    if text in ("", "TRUE", "FALSE") or text.startswith("'"):
        return 0.0 if text == "" else None
    try:
        return float(text)
    except ValueError:
        return None


def same(expected: str, actual: str, rtol: float, atol: float) -> bool:
    if expected == actual:
        return True
    a, b = as_number(expected), as_number(actual)
    if a is None or b is None:
        return False
    return math.isclose(a, b, rel_tol=rtol, abs_tol=atol)


def build(configuration: str) -> Path:
    subprocess.run(["dotnet", "build", str(PROJECT), "-c", configuration, "--nologo", "-v", "q"],
                   check=True, stdout=subprocess.DEVNULL)
    return ROOT / "SsmCli" / "bin" / configuration / "net9.0" / "ssm"


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("slugs", nargs="*", help="workbooks to test (default: all)")
    ap.add_argument("--data", type=Path, default=ROOT / "data" / "workbooks")
    ap.add_argument("--rtol", type=float, default=1e-9)
    ap.add_argument("--atol", type=float, default=1e-9)
    ap.add_argument("--show", type=int, default=8, help="differences shown per sheet")
    ap.add_argument("--no-build", action="store_true")
    ap.add_argument("--out", type=Path, default=ROOT / "runs" / "regression",
                    help="directory receiving the run outputs (default: runs/regression)")
    ap.add_argument("--known", type=Path, default=Path(__file__).with_name("regression_known.json"),
                    help="workbooks whose Excel results are known to be stale")
    args = ap.parse_args(argv)
    known = {k: v for k, v in json.loads(args.known.read_text(encoding="utf-8")).items()
             if not k.startswith("_")} if args.known.exists() else {}

    exe = ROOT / "SsmCli" / "bin" / "Release" / "net9.0" / "ssm" if args.no_build else build("Release")
    slugs = args.slugs or sorted(p.name for p in args.data.iterdir() if (p / "manifest.json").exists())

    out_root = args.out
    failed = 0
    for slug in slugs:
        wb = args.data / slug
        out = out_root / slug
        proc = subprocess.run([str(exe), "run", str(wb), "--out", str(out), "--quiet"],
                              capture_output=True, text=True)
        log_path = out / "run.json"
        if not log_path.exists():
            print(f"FAIL  {slug}: no run.json (exit {proc.returncode})\n{proc.stderr}")
            failed += 1
            continue
        log = json.loads(log_path.read_text(encoding="utf-8"))
        if log["status"] != "ok":
            if slug in known:
                print(f"KNOWN {slug}: {log['error']['message']}")
                print(f"      known issue: {known[slug]}")
                continue
            print(f"FAIL  {slug}: {log['error']['message']}")
            failed += 1
            continue
        manifest = json.loads((wb / "manifest.json").read_text(encoding="utf-8"))
        files = {s["codeName"] or s["name"]: s["file"] for s in manifest["sheets"]}
        total = bad = 0
        report = []
        for code, info in log["written"].items():
            expected = read_grid(wb / files[code])
            actual = read_grid(out / files[code])
            diffs = [(a, cell(expected, a), cell(actual, a)) for a in info["cells"]
                     if not same(cell(expected, a), cell(actual, a), args.rtol, args.atol)]
            total += len(info["cells"])
            bad += len(diffs)
            if diffs:
                report.append(f"      {code} '{info['name']}': {len(diffs)}/{len(info['cells'])} cells differ")
                for a, e, v in diffs[: args.show]:
                    report.append(f"        {a:<6} excel={e!r:<24} cli={v!r}")
        status = "ok  " if bad == 0 else ("KNOWN" if slug in known else "DIFF")
        print(f"{status:<5} {slug:<20} {total - bad}/{total} written cells match the Excel results")
        if bad and slug in known:
            print(f"      known stale Excel results: {known[slug]}")
        if report:
            print("\n".join(report))
        failed += bad > 0 and slug not in known
    print(f"(outputs in {out_root})")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
