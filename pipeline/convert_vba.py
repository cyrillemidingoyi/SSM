#!/usr/bin/env python3
"""Convert the SSM VBA modules (vba/<slug>/*.bas) to VB.NET (SsmCli/Converted).

Conversion scheme
-----------------
* A standard module becomes a class ``Converted.<slug>.<Module>`` deriving
  from ``VbaModule``; each ``Sub``/``Function`` becomes a public method.
* Each procedure call runs in a new *frame* object (nested class deriving from
  ``VbaProcedure``). The procedure's local variables become fields of the frame,
  so that ``GoSub`` blocks can be turned into methods sharing them, while VBA
  local-variable lifetime (fresh on each call) is preserved.
* ``GoSub Label`` becomes ``Label()``, the block starting at ``Label:`` becomes
  a private method, and its ``Return`` returns from that method. A block that
  does not end with ``Return`` falls through into the next block, like in VBA.
  ``Exit Sub`` inside a block leaves the whole procedure.
* Every variable is a ``VbaValue`` (Variant emulation); arrays declared with
  ``ReDim`` are ``VbaValue()``.
* ``SheetN.[A1]`` / ``SheetN.Range(...)`` / ``SheetN.Cells(r, c)`` keep their
  syntax; ``SheetN`` resolves to the worksheet with that VBA code name, and
  unqualified ``[A1]``/``Range``/``Cells`` resolve to the active sheet.
* ``ThisWorkbook``, ``ActiveWorkbook``, ``Worksheets("Name")``/``Worksheets(1)``,
  ``Workbooks.Open`` and ``Application`` map to the runtime session objects;
  ``Set x = ...`` assigns an object variable (declared ``As Object``), and
  ``.Cells(r, c).Formula`` becomes ``.CellsFormula(r, c)``.

Only the VBA subset used by the SSM workbooks is supported; anything else stops
the conversion with an explicit message rather than producing wrong code.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]

TOKEN_RE = re.compile(r"""
    (?P<ws>[ \t]+)
  | (?P<comment>'.*)
  | (?P<str>"(?:[^"]|"")*")
  | (?P<bracket>\[[^\]]*\])
  | (?P<num>&[hH][0-9A-Fa-f]+&?|&[oO][0-7]+&?|(?:\d+\.?\d*|\.\d+)(?:[eEdD][+-]?\d+)?[#!@%&]?)
  | (?P<id>[A-Za-z][A-Za-z0-9_]*\$?)
  | (?P<op><>|<=|>=|[-+*/\\^&=<>(),.:;_])
  | (?P<other>\S)
""", re.X)

VBA_KEYWORDS = {k.lower() for k in """
    If Then Else ElseIf End For To Step Next Do Loop Until While Wend Exit Sub Function
    GoSub Return ReDim Preserve Dim And Or Not Xor Mod Is Call True False Each In Select
    Case As Integer Long Double String Variant Boolean Single Byte Currency Date Object
    Public Private Static Const Option Explicit Base Compare Binary Let Set New Nothing
    Empty Null Me With GoTo On Error Resume Like Eqv Imp Rem ByVal ByRef Optional ParamArray
""".split()}

VBA_BUILTINS = {k.lower() for k in """Sin Cos Tan Atn Sqr Exp Log Abs Sgn Int Fix
    UCase LCase Trim LTrim RTrim Len Left Right Mid InStr CStr CDbl CLng CInt Val IsEmpty IsNumeric""".split()}

# Excel/VBA objects the runtime does not emulate.
UNSUPPORTED_OBJECTS = {k.lower() for k in """
    ActiveCell Sheets Selection MsgBox InputBox Debug
""".split()}

# Excel objects provided by the runtime (VbaProcedure members).
OBJECT_MAP = {
    "application": "VbaApplication",
    "thisworkbook": "VbaThisWorkbook",
    "activeworkbook": "VbaActiveWorkbook",
    "activesheet": "VbaActiveSheet",
    "workbooks": "VbaWorkbooks",
    "worksheets": "VbaActiveWorkbook.Worksheets",
    "worksheetfunction": "VbaWorksheetFunction",
}

UNSUPPORTED_STATEMENTS = {"goto", "on", "with", "const", "static", "resume", "null"}

VBNET_KEYWORDS = {k.lower() for k in """
    AddHandler AddressOf Alias And AndAlso As Boolean ByRef Byte ByVal Call Case Catch CBool
    CByte CChar CDate CDbl CDec Char CInt Class CLng CObj Const Continue CSByte CShort CSng
    CStr CType CUInt CULng CUShort Date Decimal Declare Default Delegate Dim DirectCast Do
    Double Each Else ElseIf End EndIf Enum Erase Error Event Exit False Finally For Friend
    Function Get GetType GetXMLNamespace Global GoSub GoTo Handles If Implements Imports In
    Inherits Integer Interface Is IsNot Let Lib Like Long Loop Me Mod Module MustInherit
    MustOverride MyBase MyClass NameOf Namespace Narrowing New Next Not Nothing NotInheritable
    NotOverridable Object Of On Operator Option Optional Or OrElse Out Overloads Overridable
    Overrides ParamArray Partial Private Property Protected Public RaiseEvent ReadOnly ReDim
    REM RemoveHandler Resume Return SByte Select Set Shadows Shared Short Single Static Step
    Stop String Structure Sub SyncLock Then Throw To True Try TryCast TypeOf UInteger ULong
    UShort Using Variant Wend When While Widening With WithEvents WriteOnly Xor
""".split()}

# Members of the runtime base classes that converted names must not hide.
RESERVED_MEMBERS = {k.lower() for k in """VbaBook VbaActiveSheet VbaSheet VbaOwner VbaExecute Book
    VbaThisWorkbook VbaActiveWorkbook VbaApplication VbaWorkbooks""".split()}

PROC_RE = re.compile(r"^\s*(?:(Public|Private|Friend)\s+)?(?:(Static)\s+)?(Sub|Function)\s+(\w+)\s*\((.*)\)\s*(?:As\s+\w+)?\s*(?:'.*)?$", re.I)
END_PROC_RE = re.compile(r"^\s*End\s+(Sub|Function)\b", re.I)
LABEL_RE = re.compile(r"^\s*([A-Za-z]\w*):\s*(?:'.*)?$")
ATTRIBUTE_RE = re.compile(r"^\s*Attribute\s+VB_", re.I)
OPTION_RE = re.compile(r"^\s*Option\s+(\w+)(.*)$", re.I)


class ConversionError(Exception):
    pass


@dataclass
class Token:
    kind: str
    text: str


def tokenize(line: str) -> list[Token]:
    tokens = []
    pos = 0
    while pos < len(line):
        m = TOKEN_RE.match(line, pos)
        if not m:
            raise ConversionError(f"cannot tokenize: {line!r}")
        tokens.append(Token(m.lastgroup, m.group()))
        pos = m.end()
    # 'Rem' comments
    sig = [i for i, t in enumerate(tokens) if t.kind != "ws"]
    if sig and tokens[sig[0]].kind == "id" and tokens[sig[0]].text.lower() == "rem":
        i = sig[0]
        tokens = tokens[:i] + [Token("comment", "'" + "".join(t.text for t in tokens[i:])[3:])]
    return tokens


def code_part(tokens: list[Token]) -> list[Token]:
    return [t for t in tokens if t.kind not in ("ws", "comment")]


def code_text(line: str) -> str:
    return "".join(t.text for t in tokenize(line) if t.kind != "comment").strip()


@dataclass
class Block:
    label: str | None           # None = procedure body before the first label
    lines: list[tuple[int, str]] = field(default_factory=list)   # (source line no, text)


@dataclass
class Procedure:
    kind: str                   # Sub | Function
    name: str
    params: list[str]
    public: bool
    header_line: int
    blocks: list[Block] = field(default_factory=list)


def vb_ident(name: str) -> str:
    return f"[{name}]" if name.lower() in VBNET_KEYWORDS else name


def parse_params(text: str, where: str) -> list[str]:
    params = []
    for raw in filter(None, (p.strip() for p in text.split(","))):
        words = raw.split()
        if words[0].lower() == "paramarray" or "=" in raw:
            raise ConversionError(f"{where}: ParamArray/default parameter values are not supported")
        words = [w for w in words if w.lower() not in ("byval", "byref", "optional")]
        name = re.sub(r"\(\s*\)$", "", words[0])
        params.append(name)
    return params


def parse_module(text: str, where: str) -> list[Procedure]:
    lines = text.replace("\r\n", "\n").split("\n")
    procs: list[Procedure] = []
    current: Procedure | None = None
    for no, line in enumerate(lines, 1):
        if ATTRIBUTE_RE.match(line):
            continue
        if current is None:
            m = PROC_RE.match(line)
            if m:
                scope, static, kind, name, params = m.group(1, 2, 3, 4, 5)
                if static:
                    raise ConversionError(f"{where}:{no}: Static procedures are not supported")
                current = Procedure(kind.capitalize(), name, parse_params(params, f"{where}:{no}"),
                                    (scope or "public").lower() != "private", no)
                current.blocks.append(Block(None))
                continue
            code = code_text(line)
            if not code:
                continue
            om = OPTION_RE.match(code)
            if om and om.group(1).lower() in ("explicit", "compare"):
                if om.group(1).lower() == "compare" and "binary" not in om.group(2).lower():
                    raise ConversionError(f"{where}:{no}: Option Compare Text is not supported")
                continue
            raise ConversionError(f"{where}:{no}: module-level statement not supported: {code}")
        else:
            if END_PROC_RE.match(line):
                procs.append(current)
                current = None
                continue
            lm = LABEL_RE.match(line)
            if lm and lm.group(1).lower() not in VBA_KEYWORDS:
                current.blocks.append(Block(lm.group(1)))
                continue
            current.blocks[-1].lines.append((no, line))
    if current is not None:
        raise ConversionError(f"{where}: procedure {current.name} has no End {current.kind}")
    return procs


class ProcedureConverter:
    def __init__(self, proc: Procedure, module_procs: set[str], sheet_names: set[str], where: str):
        self.proc = proc
        self.module_procs = {p.lower() for p in module_procs}
        self.sheet_names = {s.lower(): s for s in sheet_names}
        self.where = where
        self.labels = {b.label.lower(): b.label for b in proc.blocks if b.label}
        self.variables: dict[str, str] = {}   # lower -> first spelling
        self.arrays: set[str] = set()
        self.objects: set[str] = set()   # variables assigned with Set
        self.object_types: dict[str, set[str]] = {}   # inferred runtime type of each Set
        self.sheets_used: dict[str, str] = {}
        self.warnings: list[str] = []
        self.needs_exit = False
        self.label_methods: dict[str, str] = {}

    # ------------------------------------------------------------------ analysis

    def analyse(self) -> None:
        for p in self.proc.params:
            self.variables.setdefault(p.lower(), p)
        if self.proc.kind == "Function":
            self.variables.setdefault(self.proc.name.lower(), self.proc.name)
        for block in self.proc.blocks:
            for no, line in block.lines:
                toks = code_part(tokenize(line))
                self._check_statement(toks, no)
                self._collect(toks, no)
        for block in self.proc.blocks:
            for no, line in block.lines:
                toks = code_part(tokenize(line))
                self._check_member_access(toks, no)
                self._check_calls(toks, no)
        for low, label in self.labels.items():
            name = label
            if low in self.variables or low in VBNET_KEYWORDS or low in RESERVED_MEMBERS or low in VBA_BUILTINS:
                name = label + "_GoSub"
            self.label_methods[low] = name

    def _check_statement(self, toks: list[Token], no: int) -> None:
        for i, t in enumerate(toks):
            if t.kind != "id":
                continue
            low = t.text.lower()
            prev = toks[i - 1].text if i else ""
            if prev == ".":
                continue
            if low in UNSUPPORTED_STATEMENTS:
                if low == "on" and i + 1 < len(toks) and toks[i + 1].text.lower() != "error":
                    continue
                if low == "select" and i + 1 < len(toks) and toks[i + 1].text.lower() != "case":
                    continue
                raise ConversionError(f"{self.where}:{no}: '{t.text}' is not supported by the converter")
            if low in UNSUPPORTED_OBJECTS:
                raise ConversionError(f"{self.where}:{no}: object '{t.text}' is not emulated by the runtime")

    def _check_calls(self, toks: list[Token], no: int) -> None:
        """`name(...)` must be an array, a VBA function of the runtime or a procedure."""
        for i, t in enumerate(toks[:-1]):
            if t.kind != "id" or toks[i + 1].text != "(" or (i and toks[i - 1].text in (".", "gosub")):
                continue
            low = t.text.lower()
            if (low in self.arrays or low in VBA_BUILTINS or low in self.module_procs or low in VBA_KEYWORDS
                    or low in ("range", "cells") or low in OBJECT_MAP or low in self.objects):
                continue
            if i and toks[i - 1].text.lower() in ("redim", "dim", ","):
                continue
            raise ConversionError(f"{self.where}:{no}: '{t.text}(...)' is neither an array declared with ReDim/Dim, "
                                  f"nor a VBA function known to the runtime, nor a procedure of the module")

    def _check_member_access(self, toks: list[Token], no: int) -> None:
        """`name.Member` is only valid on a worksheet, a runtime object or a Set variable."""
        for i, t in enumerate(toks[:-1]):
            if t.kind != "id" or toks[i + 1].text != "." or (i and toks[i - 1].text == "."):
                continue
            low = t.text.lower()
            if low in self.sheet_names or re.fullmatch(r"sheet\d+", low) or low in OBJECT_MAP or low in self.objects:
                continue
            raise ConversionError(f"{self.where}:{no}: '{t.text}.{toks[i + 2].text if i + 2 < len(toks) else ''}': "
                                  f"'{t.text}' is not an object known to the runtime")

    def _collect(self, toks: list[Token], no: int) -> None:
        first = toks[0].text.lower() if toks else ""
        for i, t in enumerate(toks[:-2]):
            if t.text.lower() == "set" and toks[i + 1].kind == "id" and toks[i + 2].text == "=" \
                    and (i == 0 or toks[i - 1].text in (":", "Then", "Else")):
                name = toks[i + 1].text.lower()
                self.objects.add(name)
                self.object_types.setdefault(name, set()).add(self._object_type(toks[i + 3:]))
        for i, t in enumerate(toks):
            if t.kind != "id":
                continue
            low = t.text.lower()
            prev = toks[i - 1].text if i else ""
            if prev == ".":
                continue
            if i and toks[i - 1].text.lower() == "gosub":
                if low not in self.labels:
                    raise ConversionError(f"{self.where}:{no}: GoSub to unknown label {t.text}")
                continue
            if low in VBA_KEYWORDS or low in VBA_BUILTINS or low in ("range", "cells") or low in OBJECT_MAP:
                continue
            if low in self.sheet_names or re.fullmatch(r"sheet\d+", low):
                self.sheets_used.setdefault(low, self.sheet_names.get(low, t.text))
                continue
            if low in self.module_procs and low != self.proc.name.lower():
                continue
            if low in RESERVED_MEMBERS:
                raise ConversionError(f"{self.where}:{no}: identifier {t.text} clashes with a runtime member")
            self.variables.setdefault(low, t.text)
            if first in ("redim", "dim") and i + 1 < len(toks) and toks[i + 1].text == "(":
                if self._at_declaration_level(toks, i):
                    self.arrays.add(low)

    def _object_type(self, rhs: list[Token]) -> str:
        """Runtime type of the object assigned by `Set x = <rhs>` (Object when unknown).

        Typing the variable lets VB.NET bind its members at compile time, which
        is much faster than late binding (weather reads of SSM-iCrop2).
        """
        words = [t.text.lower() for t in rhs if t.kind in ("id", "op")]
        if not words:
            return "Object"
        if words == ["nothing"]:
            return "Nothing"
        members = words.count(".")
        if words[:3] == ["workbooks", ".", "open"] and members == 1:
            return "Workbook"
        if words in (["thisworkbook"], ["activeworkbook"]):
            return "Workbook"
        if members == 0 and (words[0] in ("worksheets", "activesheet") or words[0] in self.sheet_names):
            return "Worksheet"
        return "Object"

    def _declared_type(self, low: str) -> str:
        if low not in self.objects:
            return "VbaValue"
        types = self.object_types.get(low, {"Object"}) - {"Nothing"}
        return types.pop() if len(types) == 1 else "Object"

    @staticmethod
    def _at_declaration_level(toks: list[Token], i: int) -> bool:
        depth = 0
        for t in toks[:i]:
            if t.text == "(":
                depth += 1
            elif t.text == ")":
                depth -= 1
        return depth == 0

    # ------------------------------------------------------------------ emission

    def emit_line(self, line: str, in_label_block: bool) -> str:
        tokens = tokenize(line)
        sig = [t for t in tokens if t.kind not in ("ws", "comment")]
        if sig and sig[0].text.lower() == "dim":
            return self._emit_dim(tokens)
        tokens = self._rewrite_range_block(tokens)
        tokens = self._rewrite_formula(tokens)
        tokens = self._add_call_parentheses(tokens)
        out: list[str] = []
        prev_sig: Token | None = None
        skip_ws_after_gosub = False
        i = 0
        while i < len(tokens):
            t = tokens[i]
            text = t.text
            if t.kind == "ws":
                if skip_ws_after_gosub:
                    i += 1
                    continue
                out.append(text)
                i += 1
                continue
            skip_ws_after_gosub = False
            if t.kind == "comment":
                out.append(text)
            elif t.kind == "bracket":
                address = text[1:-1].strip()
                if prev_sig is not None and prev_sig.text == ".":
                    out.append(f'Range("{address}")')
                else:
                    out.append(f'VbaActiveSheet.Range("{address}")')
            elif t.kind == "op" and text == ":" and self._only_ws_or_comment_after(tokens, i):
                pass  # trailing statement separator
            elif t.kind == "id":
                out.append(self._emit_identifier(tokens, i, prev_sig, in_label_block))
                if text.lower() == "gosub":
                    skip_ws_after_gosub = True
            else:
                out.append(text)
            if t.kind not in ("ws", "comment"):
                prev_sig = t
            i += 1
        return "".join(out).rstrip()

    @staticmethod
    def _rewrite_range_block(tokens: list[Token]) -> list[Token]:
        """Range(A.Cells(r1, c1), A.Cells(r2, c2)) -> A.CellsBlock(r1, c1, r2, c2).

        A qualified X.Range(...) becomes X.CellsBlock(...). An unqualified Range
        takes the sheet of its Cells arguments, as in a standard VBA module.
        """
        def split_args(toks):
            args, depth, cur = [], 0, []
            for t in toks:
                if t.text == "(":
                    depth += 1
                elif t.text == ")":
                    depth -= 1
                if t.text == "," and depth == 0:
                    args.append(cur)
                    cur = []
                else:
                    cur.append(t)
            args.append(cur)
            return args

        def as_cells(arg):
            sig = [t for t in arg if t.kind not in ("ws", "comment")]
            if len(sig) < 5 or sig[-1].text != ")":
                return None
            for k in range(len(sig) - 3, 0, -1):
                if sig[k].kind == "id" and sig[k].text.lower() == "cells" and sig[k - 1].text == "." and sig[k + 1].text == "(":
                    inner = sig[k + 2:-1]
                    depth = 0
                    for t in inner:
                        depth += t.text == "("
                        depth -= t.text == ")"
                        if depth < 0:
                            return None
                    return "".join(t.text for t in sig[:k - 1]), "".join(t.text for t in inner)
            return None

        i = 0
        while i < len(tokens):
            t = tokens[i]
            if t.kind == "id" and t.text.lower() == "range":
                j = i + 1
                while j < len(tokens) and tokens[j].kind == "ws":
                    j += 1
                if j < len(tokens) and tokens[j].text == "(":
                    depth, k = 0, j
                    while k < len(tokens):
                        depth += tokens[k].text == "("
                        depth -= tokens[k].text == ")"
                        if depth == 0:
                            break
                        k += 1
                    args = split_args(tokens[j + 1:k])
                    cells = [as_cells(a) for a in args] if len(args) == 2 else []
                    if len(cells) == 2 and all(cells) and cells[0][0].lower() == cells[1][0].lower():
                        prev = next((x for x in reversed(tokens[:i]) if x.kind not in ("ws", "comment")), None)
                        call = f"CellsBlock({cells[0][1]}, {cells[1][1]})"
                        text = call if prev is not None and prev.text == "." else f"{cells[0][0]}.{call}"
                        tokens = tokens[:i] + tokenize(text) + tokens[k + 1:]
                        continue
            i += 1
        return tokens

    @staticmethod
    def _rewrite_formula(tokens: list[Token]) -> list[Token]:
        """X.Cells(r, c).Formula -> X.CellsFormula(r, c) (same for Range)."""
        out = list(tokens)
        i = 0
        while i < len(out):
            t = out[i]
            if t.kind == "id" and t.text.lower() == "formula" and i >= 2 and out[i - 1].text == "." \
                    and out[i - 2].text == ")":
                depth, j = 0, i - 2
                while j >= 0:
                    if out[j].text == ")":
                        depth += 1
                    elif out[j].text == "(":
                        depth -= 1
                        if depth == 0:
                            break
                    j -= 1
                if j > 0 and out[j - 1].kind == "id" and out[j - 1].text.lower() in ("cells", "range"):
                    out[j - 1] = Token("id", out[j - 1].text + "Formula")
                    del out[i - 1:i + 1]
                    i -= 1
                    continue
            i += 1
        return out

    def _add_call_parentheses(self, tokens: list[Token]) -> list[Token]:
        """`obj.Method arg` (VBA call without parentheses) -> `obj.Method(arg)`."""
        sig = [k for k, t in enumerate(tokens) if t.kind not in ("ws", "comment")]
        if len(sig) < 4:
            return tokens
        a, b, c, d = (tokens[k] for k in sig[:4])
        if not (a.kind == "id" and a.text.lower() in self.objects and b.text == "." and c.kind == "id"
                and d.text not in ("(", "=", ".", ":")):
            return tokens
        end = next((k for k, t in enumerate(tokens) if t.kind == "comment"), len(tokens))
        while end > 0 and tokens[end - 1].kind == "ws":
            end -= 1
        return tokens[:sig[2] + 1] + [Token("op", "(")] + tokens[sig[3]:end] + [Token("op", ")")] + tokens[end:]

    @staticmethod
    def _only_ws_or_comment_after(tokens: list[Token], i: int) -> bool:
        return all(t.kind in ("ws", "comment") or t.text == ":" for t in tokens[i + 1:])

    def _next_sig(self, tokens: list[Token], i: int) -> Token | None:
        for t in tokens[i + 1:]:
            if t.kind not in ("ws", "comment"):
                return t
        return None

    def _emit_identifier(self, tokens, i, prev_sig, in_label_block) -> str:
        t = tokens[i]
        low = t.text.lower()
        if prev_sig is not None and prev_sig.text == ".":
            return t.text
        if low == "gosub":
            return ""
        if low == "set":
            nxt = self._next_sig(tokens, i)
            if nxt is not None and nxt.kind == "id":
                j = tokens.index(nxt, i + 1)
                for k in range(i + 1, j):
                    tokens[k] = Token("ws", "")
                return ""
        if low in OBJECT_MAP and low not in self.variables:
            return OBJECT_MAP[low]
        if prev_sig is not None and prev_sig.text.lower() == "gosub":
            return self.label_methods[low] + "()"
        if low == "exit":
            nxt = self._next_sig(tokens, i)
            if nxt is not None and nxt.text.lower() in ("sub", "function"):
                # consume the following 'Sub'/'Function' token
                j = tokens.index(nxt, i + 1)
                tokens[j] = Token("ws", "")
                if in_label_block:
                    self.needs_exit = True
                    return "Throw New VbaExitProcedure()"
                return "Exit Sub"
        if low == "wend":
            return "End While"
        if low == "empty":
            return "VbaValue.Empty"
        if low in VBA_BUILTINS:
            return vb_ident(t.text)   # CStr, CDbl... are VB.NET keywords: [CStr]
        if low in VBA_KEYWORDS:
            return t.text
        if low in ("range", "cells"):
            return f"VbaActiveSheet.{t.text}"
        if low in self.sheets_used and low not in self.variables:
            return t.text
        if low in self.module_procs and low != self.proc.name.lower():
            return f"VbaOwner.{t.text}"
        return vb_ident(t.text)

    def _emit_dim(self, tokens: list[Token]) -> str:
        """Dim statements: scalars are frame fields already; arrays are allocated."""
        comment = next((t.text for t in tokens if t.kind == "comment"), "")
        indent = tokens[0].text if tokens and tokens[0].kind == "ws" else ""
        code = "".join(t.text for t in tokens if t.kind != "comment").strip()
        body = code[3:].strip()
        allocations = []
        for decl in self._split_top_level(body):
            m = re.match(r"(\w+)\s*(\((.*)\))?\s*(?:As\s+(?:New\s+)?(\w+))?\s*$", decl.strip(), re.I)
            if not m:
                raise ConversionError(f"{self.where}: cannot parse declaration '{decl}'")
            name, has_bounds, bounds, typ = m.group(1, 2, 3, 4)
            # Typed declarations become Variants. Harmless for String variables
            # that only receive text (names read with .Formula); the regression
            # against Excel checks it. Other types are reported.
            if typ and typ.lower() not in ("variant", "string"):
                self.warnings.append(f"'{name} As {typ}' is converted to a Variant")
            if has_bounds and bounds.strip():
                allocations.append(f"{vb_ident(name)}({bounds.strip()})")
        stmt = f"ReDim {', '.join(allocations)}" if allocations else ""
        tail = f"' {code}" + (f" {comment}" if comment else "")
        return f"{indent}{stmt}{'  ' if stmt else ''}{tail}".rstrip()

    @staticmethod
    def _split_top_level(text: str) -> list[str]:
        parts, depth, cur = [], 0, ""
        for ch in text:
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
            if ch == "," and depth == 0:
                parts.append(cur)
                cur = ""
            else:
                cur += ch
        if cur.strip():
            parts.append(cur)
        return parts

    @staticmethod
    def _last_statement(block: Block) -> str:
        for _, line in reversed(block.lines):
            code = code_text(line).rstrip(":").strip()
            if code:
                return code.split(":")[-1].strip().lower()
        return ""

    def emit_frame(self, module_class: str, ind: str) -> list[str]:
        p = self.proc
        frame = f"{p.name}_Frame"
        out = [f"{ind}''' <summary>Local variables and GoSub blocks of VBA {p.kind} {p.name}.</summary>",
               f"{ind}Private NotInheritable Class {frame}",
               f"{ind}    Inherits VbaProcedure", ""]
        out.append(f"{ind}    Private ReadOnly VbaOwner As {module_class}")
        for low in sorted(self.variables, key=lambda k: self.variables[k].lower()):
            name = self.variables[low]
            suffix = "()" if low in self.arrays else ""
            scope = "Public" if (low in {q.lower() for q in p.params} or
                                 (p.kind == "Function" and low == p.name.lower())) else "Private"
            vtype = self._declared_type(low)
            out.append(f"{ind}    {scope} {vb_ident(name)}{suffix} As {vtype}")
        out += ["", f"{ind}    Public Sub New(owner As {module_class})",
                f"{ind}        MyBase.New(owner.Book)",
                f"{ind}        VbaOwner = owner",
                f"{ind}    End Sub"]
        for low, name in sorted(self.sheets_used.items()):
            if low in self.variables:
                continue
            out += ["", f"{ind}    Private ReadOnly Property {name} As Worksheet",
                    f"{ind}        Get",
                    f'{ind}            Return VbaSheet("{name}")',
                    f"{ind}        End Get",
                    f"{ind}    End Property"]

        body_lines: list[str] = []
        blocks = p.blocks
        methods: list[list[str]] = []
        for bi, block in enumerate(blocks):
            in_label = block.label is not None
            lines = []
            for no, line in block.lines:
                lines.append(self.emit_line(line, in_label))
            last = self._last_statement(block)
            nxt = blocks[bi + 1] if bi + 1 < len(blocks) else None
            ends = last in ("return", "exit sub", "exit function")
            if not in_label:
                if nxt is not None and not ends:
                    raise ConversionError(
                        f"{self.where}: {p.name}: the procedure body falls through into label "
                        f"{nxt.label} (missing Exit Sub)")
                body_lines = lines
            else:
                if not ends:
                    if nxt is not None:
                        lines.append(f"    {self.label_methods[nxt.label.lower()]}()  ' VBA falls through into the next label")
                    else:
                        self.needs_exit = True
                        lines.append("    Throw New VbaExitProcedure()  ' reaching End Sub inside a GoSub block ends the procedure")
                methods.append([f"{ind}    ' ---- GoSub block '{block.label}:' (VBA line {block.lines[0][0] - 1 if block.lines else '?'})",
                                f"{ind}    Private Sub {self.label_methods[block.label.lower()]}()"] +
                               [f"{ind}    {l}" if l.strip() else "" for l in lines] +
                               [f"{ind}    End Sub"])

        out += ["", f"{ind}    ' ---- procedure body (VBA line {p.header_line})",
                f"{ind}    Public Sub VbaExecute()"]
        if self.needs_exit:
            out.append(f"{ind}        Try")
            out += [f"{ind}        {l}" if l.strip() else "" for l in body_lines]
            out += [f"{ind}        Catch VbaExitProcedure As VbaExitProcedure",
                    f"{ind}            ' Exit Sub executed inside a GoSub block",
                    f"{ind}        End Try"]
        else:
            out += [f"{ind}    {l}" if l.strip() else "" for l in body_lines]
        out.append(f"{ind}    End Sub")
        for m in methods:
            out.append("")
            out += m
        out += ["", f"{ind}End Class"]
        return out


def safe_ident(text: str) -> str:
    s = re.sub(r"\W", "_", text)
    return s if re.match(r"[A-Za-z]", s) else "W" + s


def convert_module(slug: str, module_name: str, text: str, sheet_names: set[str], source: str):
    where = f"vba/{slug}/{module_name}.bas"
    procs = parse_module(text, where)
    names = {p.name for p in procs}
    ns = safe_ident(slug)
    cls = safe_ident(module_name)
    out = [
        "' <auto-generated>",
        f"'   Source    : {where} ({source})",
        "'   Generator : pipeline/convert_vba.py",
        "'   Do not edit: fix the VBA source or the converter, then regenerate.",
        "' </auto-generated>",
        "Option Strict Off",
        "Option Explicit On",
        "Option Infer Off",
        "",
        "Imports Ssm.Vba",
        "",
        f"Namespace Converted.{ns}",
        "",
        f"    ''' <summary>VBA module {module_name} of {source}.</summary>",
        f"    Public NotInheritable Class {cls}",
        "        Inherits VbaModule",
        "",
        "        Public Sub New(book As Workbook)",
        "            MyBase.New(book)",
        "        End Sub",
    ]
    macros, warnings = [], []
    frames = []
    # Procedures called by another procedure of the module are not entry points.
    called = set()
    for p in procs:
        for b in p.blocks:
            for _, line in b.lines:
                for t in code_part(tokenize(line)):
                    if t.kind == "id" and t.text.lower() in {q.name.lower() for q in procs} and t.text.lower() != p.name.lower():
                        called.add(t.text.lower())
    for p in procs:
        conv = ProcedureConverter(p, names, sheet_names, where)
        conv.analyse()
        frame = f"{p.name}_Frame"
        params = ", ".join(f"{vb_ident(x)} As VbaValue" for x in p.params)
        out.append("")
        out.append(f"        ''' <summary>VBA: {p.kind} {p.name}({', '.join(p.params)}) (line {p.header_line}).</summary>")
        scope = "Public" if p.public else "Friend"
        if p.kind == "Sub":
            out.append(f"        {scope} Sub {p.name}({params})")
        else:
            out.append(f"        {scope} Function {p.name}({params}) As VbaValue")
        out.append(f"            Dim frame As New {frame}(Me)")
        for x in p.params:
            out.append(f"            frame.{vb_ident(x)} = {vb_ident(x)}")
        out.append("            frame.VbaExecute()")
        if p.kind == "Function":
            out.append(f"            Return frame.{vb_ident(p.name)}")
            out.append("        End Function")
        else:
            out.append("        End Sub")
        frames.append(conv.emit_frame(cls, "        "))
        warnings += [f"{where}: {p.name}: {w}" for w in conv.warnings]
        if p.kind == "Sub" and p.public and not p.params:
            macros.append(p.name)
    entry = [m for m in macros if m.lower() not in called]
    if entry:
        macros = entry
    for f in frames:
        out.append("")
        out += f
    out += ["", "    End Class", "", "End Namespace", ""]
    return "\n".join(out), ns, cls, macros, warnings


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--vba", type=Path, default=ROOT / "vba")
    ap.add_argument("--workbooks", type=Path, default=ROOT / "data" / "workbooks")
    ap.add_argument("--out", type=Path, default=ROOT / "SsmCli" / "Converted")
    args = ap.parse_args(argv)

    args.out.mkdir(parents=True, exist_ok=True)
    for old in args.out.rglob("*.vb"):
        old.unlink()

    registry = []
    failures = 0
    for vba_dir in sorted(p for p in args.vba.iterdir() if p.is_dir()):
        slug = vba_dir.name
        manifest_path = args.workbooks / slug / "manifest.json"
        manifest = json.loads(manifest_path.read_text(encoding="utf-8")) if manifest_path.exists() else {}
        sheet_names = {s["codeName"] for s in manifest.get("sheets", []) if s.get("codeName")}
        source = manifest.get("source", slug)
        for bas in sorted(vba_dir.glob("*.bas")):
            text = bas.read_text(encoding="utf-8")
            if not code_text_any(text):
                continue
            try:
                code, ns, cls, macros, warnings = convert_module(slug, bas.stem, text, sheet_names, source)
            except ConversionError as exc:
                print(f"FAIL  {exc}")
                failures += 1
                continue
            target = args.out / slug / f"{bas.stem}.vb"
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_text(code, encoding="utf-8")
            for w in warnings:
                print(f"      warning: {w}")
            for m in macros:
                registry.append((slug, bas.stem, m, ns, cls))
            print(f"ok    {_rel(bas)} -> {_rel(target)} macros={macros}")

    lines = [
        "' <auto-generated> by pipeline/convert_vba.py -- do not edit.",
        "Option Strict On",
        "Option Explicit On",
        "",
        "Imports Ssm.Vba",
        "",
        "Namespace Converted",
        "",
        "    ''' <summary>Macros available to the command-line runner, per workbook slug.</summary>",
        "    Public Module MacroRegistry",
        "",
        "        Public ReadOnly Property Macros As IReadOnlyList(Of MacroInfo) = New MacroInfo() {",
    ]
    entries = [f'            New MacroInfo("{s}", "{mod}", "{m}", Sub(book) Call New {ns}.{cls}(book).{m}())'
               for s, mod, m, ns, cls in registry]
    lines.append(",\n".join(entries))
    lines += ["        }", "", "    End Module", "", "End Namespace", ""]
    (args.out / "MacroRegistry.vb").write_text("\n".join(lines), encoding="utf-8")
    print(f"registry: {len(registry)} macro(s) -> {_rel(args.out / 'MacroRegistry.vb')}")
    return 1 if failures else 0


def _rel(path: Path) -> str:
    try:
        return path.resolve().relative_to(ROOT).as_posix()
    except ValueError:
        return str(path)


def code_text_any(text: str) -> bool:
    for line in text.splitlines():
        if ATTRIBUTE_RE.match(line):
            continue
        if code_text(line):
            return True
    return False


if __name__ == "__main__":
    sys.exit(main())
