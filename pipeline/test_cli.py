#!/usr/bin/env python3
"""Tests of the command-line features (run, batch, params, --vars, --table).

The model itself is checked against Excel by pipeline/regression.py; these
tests check the CLI around it. They need a Release build of SsmCli.

    python3 pipeline/test_cli.py            # build, then test
    python3 pipeline/test_cli.py --no-build
"""
from __future__ import annotations

import csv
import io
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
EXE = ROOT / "SsmCli" / "bin" / "Release" / "net9.0" / "ssm"
DATA = ROOT / "data" / "workbooks"
EXAMPLE_PLAN = ROOT / "examples" / "plan_nlm_layer.csv"


def ssm(*args: str, stdin: str | None = None) -> subprocess.CompletedProcess:
    return subprocess.run([str(EXE), *args, "--data", str(DATA)], input=stdin,
                          capture_output=True, text=True, cwd=ROOT)


def read_csv(path: Path) -> list[dict[str, str]]:
    with open(path, newline="", encoding="utf-8") as fh:
        return list(csv.DictReader(fh))


def header(path: Path) -> list[str]:
    with open(path, newline="", encoding="utf-8") as fh:
        return next(csv.reader(fh))


class CliTest(unittest.TestCase):

    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory(prefix="ssm-test-")
        self.tmp = Path(self._tmp.name)

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def out(self, name: str) -> Path:
        return self.tmp / name

    def assertOk(self, proc: subprocess.CompletedProcess) -> None:
        self.assertEqual(proc.returncode, 0, proc.stderr)

    def write_plan(self, text: str) -> Path:
        path = self.tmp / "plan.csv"
        path.write_text(text, encoding="utf-8")
        return path

    # ------------------------------------------------------------------ batch

    def test_example_plan_runs(self):
        proc = ssm("batch", str(EXAMPLE_PLAN), "--vars", "LAI,WTOP,WGRN", "--out", str(self.out("b")), "--quiet")
        self.assertOk(proc)
        status = read_csv(self.out("b") / "status.csv")
        plan_ids = [r["id"] for r in read_csv(EXAMPLE_PLAN)]
        self.assertEqual([r["id"] for r in status], plan_ids)
        self.assertTrue(all(r["status"] == "ok" for r in status), status)
        daily = read_csv(self.out("b") / "daily.csv")
        days = {i: sum(1 for r in daily if r["id"] == i) for i in plan_ids}
        self.assertTrue(all(n > 100 for n in days.values()), days)
        # the parameters change the results
        final = {r["id"]: r["WGRN"] for r in daily}
        self.assertNotEqual(final["base"], final["plapow_2.0"])
        self.assertNotEqual(final["base"], final["sowing_360"])

    def test_batch_line_equals_run(self):
        self.assertOk(ssm("run", "SSM_nlm_layer", "--set", "Crops:PLAPOW=2.3", "--vars", "LAI,WTOP",
                          "--out", str(self.out("r")), "--no-workbook", "--quiet"))
        plan = self.write_plan("id,workbook,Crops:PLAPOW\nother,SSM_nlm_layer,2.1\np23,SSM_nlm_layer,2.3\n")
        self.assertOk(ssm("batch", str(plan), "--vars", "LAI,WTOP", "--out", str(self.out("b")), "--quiet"))
        run_rows = (self.out("r") / "daily.csv").read_text().splitlines()
        batch_rows = (self.out("b") / "daily.csv").read_text().splitlines()
        self.assertEqual(batch_rows[0], "id," + run_rows[0])
        self.assertEqual([l.split(",", 1)[1] for l in batch_rows[1:] if l.startswith("p23,")], run_rows[1:])

    def test_parallelism_does_not_change_results(self):
        for p in ("1", "8"):
            self.assertOk(ssm("batch", str(EXAMPLE_PLAN), "--vars", "LAI,WGRN,NUP", "--parallel", p,
                              "--out", str(self.out(p)), "--quiet"))
        for name in ("daily.csv", "summary.csv"):
            self.assertEqual((self.out("1") / name).read_bytes(), (self.out("8") / name).read_bytes(), name)

    def test_errors_are_isolated_per_line(self):
        plan = self.write_plan("id,workbook,Run:Sowing DOY,Crops:PLAPOW\n"
                               "ok,SSM_nlm_layer,,\n"
                               "no_weather,SSM_nlm_layer,400,\n"
                               "bad_value,SSM_nlm_layer,,abc\n")
        proc = ssm("batch", str(plan), "--vars", "LAI", "--out", str(self.out("b")), "--quiet")
        self.assertEqual(proc.returncode, 2, proc.stderr)
        status = {r["id"]: r for r in read_csv(self.out("b") / "status.csv")}
        self.assertEqual(status["ok"]["status"], "ok")
        self.assertEqual(status["no_weather"]["status"], "vba_error")
        self.assertEqual(status["no_weather"]["error_number"], "1004")
        # a text value where a number is expected: VBA type mismatch (13)
        self.assertEqual(status["bad_value"]["status"], "vba_error")
        self.assertEqual(status["bad_value"]["error_number"], "13")
        ids = {r["id"] for r in read_csv(self.out("b") / "daily.csv")}
        self.assertIn("ok", ids)

    def test_unknown_parameter_is_an_input_error(self):
        plan = self.write_plan("id,workbook,Crops:NOPE\nx,SSM_nlm_layer,1\n")
        proc = ssm("batch", str(plan), "--out", str(self.out("b")), "--quiet")
        self.assertEqual(proc.returncode, 2)
        status = read_csv(self.out("b") / "status.csv")[0]
        self.assertEqual(status["status"], "input_error")
        self.assertIn("NOPE", status["message"])

    def test_invalid_plans_are_rejected(self):
        cases = {
            "missing workbook column": "id,Crops:PLAPOW\nx,2\n",
            "duplicate id": "id,workbook\nx,SSM_nlm_layer\nx,SSM_nlm_layer\n",
            "column is not a reference": "id,workbook,PLAPOW\nx,SSM_nlm_layer,2\n",
        }
        for label, text in cases.items():
            with self.subTest(label):
                proc = ssm("batch", str(self.write_plan(text)), "--out", str(self.out("b")))
                self.assertEqual(proc.returncode, 1, proc.stdout)

    def test_plan_from_standard_input(self):
        proc = ssm("batch", "-", "--vars", "WGRN", "--out", str(self.out("b")), "--quiet",
                   stdin="id,workbook\nbase,SSM_nlm_layer\n")
        self.assertOk(proc)
        self.assertEqual(header(self.out("b") / "daily.csv"), ["id", "Yr", "DOY", "DAP", "WGRN"])

    # ------------------------------------------------------------------ run options

    def test_vars_and_keys(self):
        self.assertOk(ssm("run", "SSM_nlm_layer", "--vars", "wgrn,LAI", "--out", str(self.out("a")),
                          "--no-workbook", "--quiet"))
        self.assertEqual(header(self.out("a") / "daily.csv"), ["Yr", "DOY", "DAP", "WGRN", "LAI"])
        self.assertOk(ssm("run", "SSM_nlm_layer", "--vars", "LAI", "--no-keys", "--out", str(self.out("b")),
                          "--no-workbook", "--quiet"))
        self.assertEqual(header(self.out("b") / "daily.csv"), ["LAI"])
        self.assertFalse((self.out("b") / "manifest.json").exists())

    def test_unknown_variable_is_rejected(self):
        proc = ssm("run", "SSM_nlm_layer", "--vars", "NOPE", "--out", str(self.out("a")))
        self.assertEqual(proc.returncode, 1)
        self.assertIn("available:", proc.stderr)

    def test_stale_columns_are_empty(self):
        # my_nlm_L_wht_009 runs without water: its Outputs sheet still holds
        # DEPORT values of an older run, which must not appear in daily.csv.
        stale = [r["DEPORT"] for r in read_csv_from_row(DATA / "my_nlm_L_wht_009" / "sheets" / "Outputs.csv", 2)]
        self.assertTrue(any(v for v in stale), "fixture no longer has stale DEPORT values")
        self.assertOk(ssm("run", "my_nlm_L_wht_009", "--vars", "LAI,DEPORT", "--out", str(self.out("a")),
                          "--no-workbook", "--quiet"))
        rows = read_csv(self.out("a") / "daily.csv")
        self.assertTrue(all(r["DEPORT"] == "" for r in rows))
        self.assertTrue(any(r["LAI"] not in ("", "0") for r in rows))

    def test_named_parameter_equals_cell(self):
        for name, ref in (("named", "Crops:PLAPOW=2.3"), ("cell", "Crops!B20=2.3"), ("code", "Sheet5!B20=2.3")):
            self.assertOk(ssm("run", "SSM_nlm_layer", "--set", ref, "--vars", "LAI", "--out", str(self.out(name)),
                              "--no-workbook", "--quiet"))
        named = (self.out("named") / "daily.csv").read_bytes()
        self.assertEqual(named, (self.out("cell") / "daily.csv").read_bytes())
        self.assertEqual(named, (self.out("code") / "daily.csv").read_bytes())

    def test_params_lists_named_parameters(self):
        proc = ssm("params", "SSM_nlm_layer", "--sheet", "Crops")
        self.assertOk(proc)
        rows = {r["name"]: r for r in csv.DictReader(io.StringIO(proc.stdout))}
        self.assertEqual(rows["PLAPOW"]["cell"], "Crops!B20")
        self.assertEqual(rows["PLAPOW"]["reference"], "Crops:PLAPOW")
        self.assertEqual(rows["PLAPOW"]["value"], "2.24")

    def test_summary_has_labels(self):
        self.assertOk(ssm("run", "SSM_nlm_layer", "--out", str(self.out("a")), "--no-workbook", "--quiet"))
        summary = {r["cell"]: r for r in read_csv(self.out("a") / "summary.csv")}
        self.assertEqual(summary["G12"]["label"], "Days to maturity:")
        self.assertEqual(summary["G12"]["value"], "166")

    def test_table_option_for_utility_workbooks(self):
        self.assertOk(ssm("run", "SSM_srad_from_temp", "--table", "Srad", "--vars", "SRAD1",
                          "--out", str(self.out("srad")), "--no-workbook", "--quiet"))
        rows = read_csv(self.out("srad") / "daily.csv")
        self.assertEqual(list(rows[0]), ["Year", "DOY", "SRAD1"])
        self.assertEqual((rows[0]["Year"], rows[0]["DOY"]), ("2006", "1"))
        self.assertOk(ssm("run", "SSM_tu_calc", "--table", "Sheet2", "--vars", "CTT24",
                          "--out", str(self.out("tu")), "--no-workbook", "--quiet"))
        summary = read_csv(self.out("tu") / "summary.csv")
        self.assertEqual(summary[0]["label"], "CTT, time-step = 24 h")

    def test_xlsm_uses_existing_converted_model(self):
        source = ROOT / "excel" / "SSM-iCrop3" / "SSM_allcrop_fababean_may2020.xlsm"
        proc = ssm("run", str(source), "--model", "SSM_allcrop_fababean_may2020",
                   "--table", "DailyO", "--vars", "WGRN", "--out", str(self.out("xlsm")),
                   "--no-workbook", "--quiet")
        self.assertOk(proc)
        self.assertGreater(len(read_csv(self.out("xlsm") / "daily.csv")), 100)
        log = (self.out("xlsm") / "run.json").read_text(encoding="utf-8")
        self.assertIn("SSM_allcrop_fababean_may2020", log)
        self.assertIn(str(source), log)
        self.assertIn("ssm-openxml-v1", log)

    def test_xlsm_requires_model(self):
        source = ROOT / "excel" / "SSM-iCrop3" / "SSM_allcrop_fababean_may2020.xlsm"
        proc = ssm("run", str(source), "--out", str(self.out("missing-model")))
        self.assertEqual(proc.returncode, 1)
        self.assertIn("--model", proc.stderr)

    def test_parallel_batch_imports_the_same_xlsm_once(self):
        """Several rows of a plan importing the same .xlsm run at once with a
        cold cache: each thread needs its own staging directory, and the first
        published import must not be deleted under the others."""
        import shutil
        # Copied out of the repository so the cache is cold (the key is built
        # from size, mtime and model), with the Climate folder the active
        # scenario needs.
        src = ROOT / "excel" / "SSM-iCrop3"
        source = self.tmp / "concurrent.xlsm"
        shutil.copy(src / "SSM_allcrop_fababean_may2020.xlsm", source)
        (self.tmp / "Climate").mkdir(exist_ok=True)
        shutil.copy(src / "Climate" / "Rabat2014-2015.xlsx", self.tmp / "Climate")
        rows = "\n".join(f"r{i},{source},1" for i in range(8))
        plan = self.write_plan(f"id,workbook,Run!B6\n{rows}\n")
        proc = ssm("batch", str(plan), "--model", "SSM_allcrop_fababean_may2020",
                   "--table", "DailyO", "--parallel", "8", "--out", str(self.out("concurrent")))
        self.assertOk(proc)
        status = read_csv(self.out("concurrent") / "status.csv")
        self.assertEqual([r["status"] for r in status], ["ok"] * 8, proc.stderr)

    def test_missing_xlsm_reports_the_path(self):
        """A workbook path that does not exist is reported as a missing file,
        not as an unknown slug: the slug wording sent users looking at --model."""
        proc = ssm("run", "no_such_book.xlsm", "--model", "SSM_allcrop_fababean_may2020",
                   "--out", str(self.out("no-file")))
        self.assertEqual(proc.returncode, 1)
        self.assertIn("no such file", proc.stderr)
        self.assertNotIn("known slug", proc.stderr)

    def test_legacy_xls_is_refused_explicitly(self):
        source = ROOT / "excel" / "9 SSM_nlm_layer.xls"
        proc = ssm("run", str(source), "--model", "SSM_nlm_layer",
                   "--out", str(self.out("legacy-xls")))
        self.assertEqual(proc.returncode, 1)
        self.assertIn(".xls", proc.stderr)
        self.assertIn(".xlsm", proc.stderr)
        self.assertNotIn("known slug", proc.stderr)

    def test_unknown_model_is_named(self):
        source = ROOT / "excel" / "SSM-iCrop3" / "SSM_allcrop_fababean_may2020.xlsm"
        proc = ssm("run", str(source), "--model", "pas_un_modele",
                   "--out", str(self.out("bad-model")))
        self.assertEqual(proc.returncode, 1)
        self.assertIn("pas_un_modele", proc.stderr)

    # ------------------------------------------------------------------ SSM-iCrop2 (external weather workbooks)

    def test_icrop2_scenarios_and_weather_files(self):
        self.assertOk(ssm("run", "SSM-iCrop2_2023_2_20", "--vars", "WGRN", "--out", str(self.out("a")),
                          "--no-workbook", "--quiet"))
        rows = read_csv(self.out("a") / "daily.csv")   # default table: YearlyO
        self.assertEqual(list(rows[0]), ["sName", "Pyear", "Pdoy", "WGRN"])
        self.assertEqual(len(rows), 50)                 # 10 scenarios x 5 years
        self.assertEqual(len({r["sName"] for r in rows}), 10)

    def test_icrop2_weather_file_looked_up_by_name(self):
        # Any folder works, the file is found by name (case-insensitive) among the extracted ones.
        ok = ssm("run", "SSM-iCrop2_2023_2_20", "--set", r"Location!E5=C:\elsewhere\gol_hashemabad_99241.XLSX",
                 "--set", "Run!B6=1", "--out", str(self.out("a")), "--no-workbook", "--quiet")
        self.assertOk(ok)
        missing = ssm("run", "SSM-iCrop2_2023_2_20", "--set", r"Location!E5=D:\Weather\nope.xlsx",
                      "--set", "Run!B6=1", "--out", str(self.out("b")), "--no-workbook", "--quiet")
        self.assertEqual(missing.returncode, 2)
        self.assertIn("1004", missing.stderr)
        self.assertIn("nope.xlsx", missing.stderr)

    def test_vba_error_is_not_hidden_by_empty_requested_table(self):
        proc = ssm("run", "SSM-iCrop2_2023_2_20", "--set", r"Location!E5=D:\Weather\nope.xlsx",
                   "--set", "Run!B6=1", "--table", "DailyO", "--out", str(self.out("missing")),
                   "--no-workbook", "--quiet")
        self.assertEqual(proc.returncode, 2)
        self.assertIn("nope.xlsx", proc.stderr)
        self.assertNotIn("wrote nothing", proc.stderr)


def read_csv_from_row(path: Path, header_row: int) -> list[dict[str, str]]:
    with open(path, newline="", encoding="utf-8") as fh:
        lines = list(csv.reader(fh))[header_row - 1:]
    names = lines[0]
    return [dict(zip(names, row + [""] * (len(names) - len(row)))) for row in lines[1:]]


def main() -> int:
    if "--no-build" in sys.argv:
        sys.argv.remove("--no-build")
    else:
        subprocess.run(["dotnet", "build", str(ROOT / "SsmCli" / "SsmCli.vbproj"), "-c", "Release",
                        "--nologo", "-v", "q"], check=True, stdout=subprocess.DEVNULL)
    if not EXE.exists():
        print(f"missing {EXE}: build SsmCli first", file=sys.stderr)
        return 1
    result = unittest.main(exit=False, verbosity=2).result
    return 0 if result.wasSuccessful() else 1


if __name__ == "__main__":
    sys.exit(main())
