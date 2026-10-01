#!/usr/bin/env python3
"""Extract the VBA modules and the worksheet cells of the SSM Excel workbooks.

For every ``excel/*.xls`` workbook that contains VBA code, this script writes:

* ``vba/<slug>/*.bas|*.cls``: the VBA modules, as stored in the workbook;
* ``data/workbooks/<slug>/sheets/<Tab>.csv``: one grid per worksheet, named
  after the Excel tab (``Run.csv``, ``Weather.csv``...);
* ``data/workbooks/<slug>/manifest.json``: sheet names, code names and the
  macro metadata used by the command-line runner.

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
import re
import struct
import sys
from pathlib import Path

import olefile
import xlrd
from oletools.olevba import VBA_Parser

ROOT = Path(__file__).resolve().parents[1]

XLS_MAX_ROWS = 65536
XLS_MAX_COLS = 256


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


def _looks_numeric(text: str) -> bool:
    try:
        float(text)
        return text.strip() != ""
    except ValueError:
        return False


def extract(path: Path, out_root: Path, vba_root: Path) -> dict | None:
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
    book = xlrd.open_workbook(str(path), formatting_info=False)
    pairs = sheet_code_names(path)
    doc_modules = sorted(
        (m[:-4] for m in modules if m.endswith(".cls") and m != "ThisWorkbook.cls"),
        key=lambda s: int(re.sub(r"\D", "", s) or 0),
    )
    used = {c for _, c in pairs if c}
    free = [m for m in doc_modules if m not in used]
    warnings = []
    unresolved = [n for n, c in pairs if not c and n in book.sheet_names()
                  and book.sheet_by_name(n).nrows > 0]
    resolved = []
    for name, code in pairs:
        inferred = False
        if not code and name in unresolved and free:
            code = free.pop(0)
            inferred = True
            if len(unresolved) > 1:
                warnings.append(f"code name of sheet '{name}' inferred as {code} (ambiguous)")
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
        sh = book.sheet_by_name(name)
        # Files are named after the Excel tab; the VBA code name is kept in the manifest.
        file_id = re.sub(r"[^\w.-]+", "_", name).strip("_") or (code or "sheet")
        if file_id.lower() in used_files:
            file_id = f"{file_id}_{code or len(used_files)}"
        used_files.add(file_id.lower())
        file_name = f"{file_id}.csv"
        with open(sheets_dir / file_name, "w", newline="", encoding="utf-8") as fh:
            writer = csv.writer(fh, lineterminator="\n")
            for r in range(sh.nrows):
                row = [encode_cell(sh.cell(r, c), book.datemode) for c in range(sh.ncols)]
                while row and row[-1] == "":
                    row.pop()
                writer.writerow(row)
        sheets.append({
            "name": name,
            "codeName": code,
            "codeNameInferred": inferred,
            "file": f"sheets/{file_name}",
            "rows": sh.nrows,
            "cols": sh.ncols,
        })

    first_ws = next((s["codeName"] for s in sheets if s["codeName"]), None)
    manifest = {
        "source": f"excel/{path.name}",
        "slug": slug,
        "macros": macros,
        # Unqualified Range(...)/[A1] refer to the active sheet. The macros are
        # launched from a button on the first worksheet.
        "activeSheet": first_ws,
        "limits": {"maxRows": XLS_MAX_ROWS, "maxCols": XLS_MAX_COLS},
        "sheets": sheets,
        "warnings": warnings,
    }
    (wb_dir / "manifest.json").write_text(json.dumps(manifest, indent=2, ensure_ascii=False) + "\n",
                                          encoding="utf-8")
    return manifest


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("workbooks", nargs="*", type=Path, help="default: excel/*.xls")
    ap.add_argument("--out", type=Path, default=ROOT / "data" / "workbooks")
    ap.add_argument("--vba", type=Path, default=ROOT / "vba")
    args = ap.parse_args(argv)
    files = args.workbooks or sorted((ROOT / "excel").glob("*.xls"))
    for f in files:
        m = extract(f, args.out, args.vba)
        if m is None:
            print(f"skip  {f.name}: no VBA project")
            continue
        macros = ", ".join(f"{x['module']}.{x['name']}" for x in m["macros"])
        print(f"ok    {f.name} -> {m['slug']} [{macros}] sheets={len(m['sheets'])}")
        for w in m["warnings"]:
            print(f"      warning: {w}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
