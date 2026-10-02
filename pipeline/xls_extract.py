#!/usr/bin/env python3
"""Extract the VBA modules and the worksheet cells of the SSM Excel workbooks.

For every ``excel/*.xls`` workbook that contains VBA code, this script writes:

* ``vba/<slug>/*.bas|*.cls``: the VBA modules, as stored in the workbook;
* ``data/workbooks/<slug>/sheets/<Tab>.csv``: one grid per worksheet, named
  after the Excel tab (``Run.csv``, ``Weather.csv``...);
* ``data/workbooks/<slug>/manifest.json``: sheet names, code names and the
  macro metadata used by the command-line runner;
* ``data/external/<folder>/<subfolder>/<name>/``: the workbooks a macro opens
  with ``Workbooks.Open`` (weather files of SSM-iCrop2), extracted the same
  way and listed in the manifest under ``externalWorkbooks``.

Workbooks (``.xls`` and ``.xlsm``) are looked up in ``excel/`` and one level
below (``excel/SSM-iCrop2/``). For a workbook in such a folder, the workbooks
of its ``Weather`` and ``Climate`` subfolders, and the workbooks without VBA
of the folder itself (``--external-dirs``), are extracted as external
workbooks; ``.xls``, ``.xlsx`` and ``.xlsm`` are supported. They are
re-extracted only when the source changed.

Cell encoding in the CSV grids (lossless for what the models use):

* empty field      -> Empty cell
* number           -> Double (repr, round-trips exactly)
* TRUE / FALSE     -> Boolean
* ``'text``        -> text that would otherwise be read as a number/boolean
* anything else    -> text

Cell values are the values cached by Excel (formula results included). The
output sheets therefore hold the results of the last Excel run, which the
regression test uses as its reference.
"""
from __future__ import annotations

import argparse
import csv
import json
import os
import re
import struct
import sys
from pathlib import Path

import olefile
import openpyxl
import xlrd
from oletools.olevba import VBA_Parser

ROOT = Path(__file__).resolve().parents[1]

XLS_MAX_ROWS = 65536
XLS_MAX_COLS = 256
XLSX_MAX_ROWS = 1048576
XLSX_MAX_COLS = 16384


def slug_of(path: Path) -> str:
    """'9 SSM_nlm_layer.xls' -> 'SSM_nlm_layer'."""
    return re.sub(r"^\d+\s+", "", path.stem).replace(" ", "_")


def _read_biff_string(body: bytes, count_size: int) -> str:
    n = int.from_bytes(body[:count_size], "little")
    flag = body[count_size]
    raw = body[count_size + 1:]
    if flag & 1:
        return raw[: 2 * n].decode("utf-16le")
    return raw[:n].decode("latin1")


def sheet_code_names(path: Path) -> list[tuple[str, str | None]]:
    """Return [(tab name, VBA code name or None)] in workbook order.

    The code name lives in the CODENAME record (0x01BA) of each sheet
    substream; BOUNDSHEET records (0x85) give the substream offsets.
    """
    ole = olefile.OleFileIO(str(path))
    data = ole.openstream("Workbook").read()
    ole.close()

    def records(pos: int):
        while pos + 4 <= len(data):
            rid, length = struct.unpack("<HH", data[pos:pos + 4])
            yield rid, data[pos + 4:pos + 4 + length]
            if rid == 0x0A:  # EOF of the substream
                return
            pos += 4 + length

    sheets = []
    for rid, body in records(0):
        if rid == 0x85:
            offset = struct.unpack("<I", body[:4])[0]
            name = _read_biff_string(body[6:], 1)
            sheets.append((offset, name))
    result = []
    for offset, name in sheets:
        code = None
        for rid, body in records(offset):
            if rid == 0x01BA:
                code = _read_biff_string(body, 2)
        result.append((name, code))
    return result


def encode_cell(cell: xlrd.sheet.Cell, datemode: int) -> str:
    t = cell.ctype
    if t in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
        return ""
    if t in (xlrd.XL_CELL_NUMBER, xlrd.XL_CELL_DATE):
        v = float(cell.value)
        return str(int(v)) if v.is_integer() and abs(v) < 1e15 else repr(v)
    if t == xlrd.XL_CELL_BOOLEAN:
        return "TRUE" if cell.value else "FALSE"
    if t == xlrd.XL_CELL_ERROR:
        return xlrd.error_text_from_code.get(cell.value, "#ERR")
    text = str(cell.value)
    if text.startswith("'") or text.upper() in ("TRUE", "FALSE") or _looks_numeric(text):
        return "'" + text
    return text


def encode_value(value) -> str:
    """Encodes a Python value read from an .xlsx cell (openpyxl, cached values)."""
    import datetime as _dt
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (_dt.datetime, _dt.date, _dt.time)):
        from openpyxl.utils.datetime import to_excel
        value = to_excel(value)
    if isinstance(value, (int, float)):
        v = float(value)
        return str(int(v)) if v.is_integer() and abs(v) < 1e15 else repr(v)
    text = str(value)
    if text.startswith("#") and text in xlrd.error_text_from_code.values():
        return text
    if text.startswith("'") or text.upper() in ("TRUE", "FALSE") or _looks_numeric(text):
        return "'" + text
    return text


def _looks_numeric(text: str) -> bool:
    try:
        float(text)
        return text.strip() != ""
    except ValueError:
        return False


CODENAMES = {k: v for k, v in json.loads((Path(__file__).with_name("codenames.json")).read_text(encoding="utf-8")).items()
             if not k.startswith("_")} if Path(__file__).with_name("codenames.json").exists() else {}


def _rel(path: Path) -> str:
    try:
        return path.resolve().relative_to(ROOT).as_posix()
    except ValueError:
        return path.resolve().as_posix()


def write_grid(rows, file: Path) -> None:
    with open(file, "w", newline="", encoding="utf-8") as fh:
        writer = csv.writer(fh, lineterminator="\n")
        for row in rows:
            row = list(row)
            while row and row[-1] == "":
                row.pop()
            writer.writerow(row)


class Book:
    """Sheets of a workbook: .xls (xlrd) or .xlsx/.xlsm (openpyxl, cached values)."""

    def __init__(self, path: Path):
        self.xls = path.suffix.lower() == ".xls"
        if self.xls:
            self._book = xlrd.open_workbook(str(path), formatting_info=False)
            self.pairs = sheet_code_names(path)
            self.limits = {"maxRows": XLS_MAX_ROWS, "maxCols": XLS_MAX_COLS}
        else:
            self._book = openpyxl.load_workbook(str(path), data_only=True)
            self.pairs = [(ws.title, ws.sheet_properties.codeName or None) for ws in self._book.worksheets]
            self.limits = {"maxRows": XLSX_MAX_ROWS, "maxCols": XLSX_MAX_COLS}
        self._rows: dict[str, list[list[str]]] = {}

    def sheet_names(self) -> list[str]:
        if self.xls:
            return self._book.sheet_names()
        return [ws.title for ws in self._book.worksheets]

    def rows(self, name: str) -> list[list[str]]:
        if name not in self._rows:
            if self.xls:
                sh = self._book.sheet_by_name(name)
                self._rows[name] = [[encode_cell(sh.cell(r, c), self._book.datemode) for c in range(sh.ncols)]
                                    for r in range(sh.nrows)]
            else:
                ws = self._book[name]
                rows = [[encode_value(v) for v in row] for row in ws.iter_rows(values_only=True)]
                while rows and not any(rows[-1]):
                    rows.pop()
                self._rows[name] = rows
        return self._rows[name]

    def dims(self, name: str) -> tuple[int, int]:
        rows = self.rows(name)
        return len(rows), max((len(r) for r in rows), default=0)


def extract_external(path: Path, out_dir: Path) -> dict:
    """Extracts a workbook opened by a macro (no VBA needed): one CSV per sheet."""
    stat = path.stat()
    manifest_path = out_dir / "manifest.json"
    if manifest_path.exists():
        old = json.loads(manifest_path.read_text(encoding="utf-8"))
        if old.get("sourceSize") == stat.st_size and old.get("sourceMtime") == int(stat.st_mtime):
            return old
    sheets_dir = out_dir / "sheets"
    sheets_dir.mkdir(parents=True, exist_ok=True)
    for old in sheets_dir.glob("*.csv"):
        old.unlink()
    sheets = []
    used: set[str] = set()

    def add(name, rows_iter, nrows, ncols):
        file_id = re.sub(r"[^\w.-]+", "_", name).strip("_") or "sheet"
        if file_id.lower() in used:
            file_id = f"{file_id}_{len(used)}"
        used.add(file_id.lower())
        write_grid(rows_iter, sheets_dir / f"{file_id}.csv")
        sheets.append({"name": name, "codeName": None, "codeNameInferred": False,
                       "file": f"sheets/{file_id}.csv", "rows": nrows, "cols": ncols})

    if path.suffix.lower() == ".xls":
        book = xlrd.open_workbook(str(path))
        for sh in book.sheets():
            add(sh.name, ([encode_cell(sh.cell(r, c), book.datemode) for c in range(sh.ncols)]
                          for r in range(sh.nrows)), sh.nrows, sh.ncols)
        limits = {"maxRows": XLS_MAX_ROWS, "maxCols": XLS_MAX_COLS}
    else:
        book = openpyxl.load_workbook(str(path), read_only=True, data_only=True)
        for ws in book.worksheets:
            rows = [[encode_value(v) for v in row] for row in ws.iter_rows(values_only=True)]
            add(ws.title, rows, len(rows), max((len(r) for r in rows), default=0))
        book.close()
        limits = {"maxRows": XLSX_MAX_ROWS, "maxCols": XLSX_MAX_COLS}
    manifest = {
        "source": _rel(path), "slug": path.stem, "external": True,
        "sourceSize": stat.st_size, "sourceMtime": int(stat.st_mtime),
        "macros": [], "activeSheet": sheets[0]["name"] if sheets else None,
        "limits": limits, "sheets": sheets,
    }
    manifest_path.write_text(json.dumps(manifest, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    return manifest


# Subfolders holding the workbooks opened by the macros; "." is the folder of
# the model workbook itself (its other workbooks without VBA).
DEFAULT_EXTERNAL_DIRS = ["Weather", "Climate", "."]

_VBA_CACHE: dict[Path, bool] = {}


def has_vba(path: Path) -> bool:
    if path not in _VBA_CACHE:
        if path.suffix.lower() == ".xlsx":
            _VBA_CACHE[path] = False
        else:
            parser = VBA_Parser(str(path))
            _VBA_CACHE[path] = parser.detect_vba_macros()
            parser.close()
    return _VBA_CACHE[path]


def externals_of(path: Path, wb_dir: Path, external_root: Path, external_dirs: list[str]) -> list[dict]:
    """External workbooks of a workbook stored in a subfolder of excel/."""
    folder = path.parent
    if folder.resolve() == (ROOT / "excel").resolve():
        return []
    result = []
    for sub in external_dirs:
        for f in sorted((folder / sub).glob("*")):
            if f.suffix.lower() not in (".xls", ".xlsx", ".xlsm") or f.name.startswith("~$"):
                continue
            if sub == "." and has_vba(f):
                continue  # a model workbook, not a data workbook
            out_dir = external_root / folder.name / f.stem if sub == "." else external_root / folder.name / sub / f.stem
            extract_external(f, out_dir)
            result.append({"file": f.name if sub == "." else f"{sub}/{f.name}",
                           "dir": os.path.relpath(out_dir, wb_dir).replace(os.sep, "/")})
    return result


def extract(path: Path, out_root: Path, vba_root: Path,
            external_root: Path | None = None, external_dirs: list[str] | None = None) -> dict | None:
    external_root = external_root or out_root.parent / "external"
    external_dirs = external_dirs if external_dirs is not None else DEFAULT_EXTERNAL_DIRS
    slug = slug_of(path)
    parser = VBA_Parser(str(path))
    if not parser.detect_vba_macros():
        parser.close()
        return None

    vba_dir = vba_root / slug
    vba_dir.mkdir(parents=True, exist_ok=True)
    modules = []
    for _, _, name, code in parser.extract_macros():
        if not name.endswith((".bas", ".cls")):
            continue  # p-code disassembly etc.
        code = code.replace("\r\n", "\n")
        (vba_dir / name).write_text(code, encoding="utf-8")
        modules.append(name)
    parser.close()

    # Sub procedures declared in standard modules = runnable macros.
    macros = []
    for name in modules:
        if name.endswith(".bas"):
            text = (vba_dir / name).read_text(encoding="utf-8")
            for m in re.finditer(r"^(?:Public\s+)?Sub\s+(\w+)\s*\(\s*\)", text, re.M | re.I):
                macros.append({"module": name[:-4], "name": m.group(1)})

    # Sheet tab <-> code name. Missing CODENAME records are resolved with the
    # document modules that are not attached to any other sheet.
    book = Book(path)
    pairs = book.pairs
    doc_modules = sorted(
        (m[:-4] for m in modules if m.endswith(".cls") and m != "ThisWorkbook.cls"),
        key=lambda s: int(re.sub(r"\D", "", s) or 0),
    )
    used = {c for _, c in pairs if c}
    free = [m for m in doc_modules if m not in used]
    warnings = []
    unresolved = [n for n, c in pairs if not c and n in book.sheet_names()
                  and book.dims(n)[0] > 0]
    # Code names read in Excel (pipeline/codenames.json) take precedence.
    known = CODENAMES.get(slug, {})
    pairs = [(n, c or known.get(n)) for n, c in pairs]
    used = {c for _, c in pairs if c}
    free = [m for m in doc_modules if m not in used]
    unresolved = [n for n, c in pairs if not c and n in book.sheet_names() and book.dims(n)[0] > 0]
    resolved = []
    for name, code in pairs:
        inferred = False
        if not code and name in unresolved and free:
            code = free.pop(0)
            inferred = True
            if len(unresolved) > 1:
                warnings.append(f"code name of sheet '{name}' inferred as {code} (ambiguous: "
                                f"check it in Excel and add it to pipeline/codenames.json)")
        resolved.append((name, code, inferred))

    wb_dir = out_root / slug
    sheets_dir = wb_dir / "sheets"
    sheets_dir.mkdir(parents=True, exist_ok=True)
    for old in sheets_dir.glob("*.csv"):
        old.unlink()

    sheets = []
    used_files: set[str] = set()
    for name, code, inferred in resolved:
        if name not in book.sheet_names():
            continue  # chart sheet
        nrows, ncols = book.dims(name)
        # Files are named after the Excel tab; the VBA code name is kept in the manifest.
        file_id = re.sub(r"[^\w.-]+", "_", name).strip("_") or (code or "sheet")
        if file_id.lower() in used_files:
            file_id = f"{file_id}_{code or len(used_files)}"
        used_files.add(file_id.lower())
        file_name = f"{file_id}.csv"
        write_grid(book.rows(name), sheets_dir / file_name)
        sheets.append({
            "name": name,
            "codeName": code,
            "codeNameInferred": inferred,
            "file": f"sheets/{file_name}",
            "rows": nrows,
            "cols": ncols,
        })

    first_ws = next((s["codeName"] for s in sheets if s["codeName"]), None)
    manifest = {
        "source": _rel(path),
        "sourceDir": _rel(path.parent),
        "slug": slug,
        "macros": macros,
        # Unqualified Range(...)/[A1] refer to the active sheet. The macros are
        # launched from a button on the first worksheet.
        "activeSheet": first_ws,
        "limits": book.limits,
        "sheets": sheets,
        "externalWorkbooks": externals_of(path, wb_dir, external_root, external_dirs),
        "warnings": warnings,
    }
    (wb_dir / "manifest.json").write_text(json.dumps(manifest, indent=2, ensure_ascii=False) + "\n",
                                          encoding="utf-8")
    return manifest


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("workbooks", nargs="*", type=Path, help="default: excel/*.xls and excel/*/*.xls")
    ap.add_argument("--out", type=Path, default=ROOT / "data" / "workbooks")
    ap.add_argument("--vba", type=Path, default=ROOT / "vba")
    ap.add_argument("--external", type=Path, default=None, help="default: <out>/../external")
    ap.add_argument("--external-dirs", default=",".join(DEFAULT_EXTERNAL_DIRS),
                    help="comma-separated subfolders holding the workbooks opened by the macros")
    args = ap.parse_args(argv)
    excel = ROOT / "excel"
    files = args.workbooks or sorted(f for pattern in ("*.xls", "*.xlsm", "*/*.xls", "*/*.xlsm")
                                     for f in excel.glob(pattern) if not f.name.startswith("~$"))
    external_dirs = [d for d in args.external_dirs.split(",") if d]
    for f in files:
        m = extract(f, args.out, args.vba, args.external, external_dirs)
        if m is None:
            print(f"skip  {f.name}: no VBA project")
            continue
        macros = ", ".join(f"{x['module']}.{x['name']}" for x in m["macros"])
        ext = f" external={len(m['externalWorkbooks'])}" if m["externalWorkbooks"] else ""
        print(f"ok    {f.name} -> {m['slug']} [{macros}] sheets={len(m['sheets'])}{ext}")
        for w in m["warnings"]:
            print(f"      warning: {w}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
