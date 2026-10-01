Option Strict On
Option Explicit On

Imports System.Diagnostics
Imports System.Globalization
Imports System.IO
Imports System.Text.Json
Imports System.Text.Json.Nodes
Imports Ssm.Vba

''' <summary>
''' Command-line runner for the SSM workbooks converted from Excel/VBA.
''' </summary>
Public Module Program

    Private Const ExitOk As Integer = 0
    Private Const ExitUsage As Integer = 1
    Private Const ExitVbaError As Integer = 2

    Private Const Usage As String =
"ssm - SSM crop models (Soltani & Sinclair) converted from Excel/VBA

Usage:
  ssm list [--data DIR]
  ssm run <workbook> [options]
  ssm --help | --version

<workbook> is a workbook directory produced by pipeline/xls_extract.py
(manifest.json + sheets/*.csv) or its slug, looked up in the data directory.

Options for run:
  --macro NAME          macro to run (default: the only macro of the workbook)
  --out DIR             output workbook directory (default: output/<slug>)
  --set SHEET!A1=VALUE  set an input cell before running (repeatable);
                        SHEET is a VBA code name (Sheet1) or a tab name (Run)
  --active-sheet NAME   sheet used by unqualified Range/[A1] references
  --data DIR            data directory (default: $SSM_DATA or data/workbooks)
  --quiet               do not print the summary cells

The output directory is a complete workbook (reusable as input) plus run.json,
which lists every cell written by the macro."

    Public Function Main(args As String()) As Integer
        CultureInfo.DefaultThreadCurrentCulture = CultureInfo.InvariantCulture
        CultureInfo.CurrentCulture = CultureInfo.InvariantCulture
        Try
            If args.Length = 0 OrElse args(0) = "--help" OrElse args(0) = "-h" OrElse args(0) = "help" Then
                Console.WriteLine(Usage)
                Return If(args.Length = 0, ExitUsage, ExitOk)
            End If
            If args(0) = "--version" Then
                Console.WriteLine(GetType(Program).Assembly.GetName().Version.ToString(3))
                Return ExitOk
            End If
            Dim options = ParseOptions(args.Skip(1).ToArray())
            Select Case args(0)
                Case "list"
                    Return List(options)
                Case "run"
                    Return Run(options)
                Case Else
                    Throw New UsageException($"unknown command '{args(0)}'")
            End Select
        Catch ex As UsageException
            Console.Error.WriteLine($"error: {ex.Message}")
            Console.Error.WriteLine("Run 'ssm --help' for usage.")
            Return ExitUsage
        Catch ex As Exception When TypeOf ex Is IOException OrElse TypeOf ex Is JsonException OrElse TypeOf ex Is UnauthorizedAccessException
            Console.Error.WriteLine($"error: {ex.Message}")
            Return ExitUsage
        End Try
    End Function

    Private NotInheritable Class UsageException
        Inherits Exception
        Public Sub New(message As String)
            MyBase.New(message)
        End Sub
    End Class

    Private NotInheritable Class Options
        Public ReadOnly Positional As New List(Of String)()
        Public ReadOnly Sets As New List(Of String)()
        Public Macro As String
        Public Out As String
        Public ActiveSheet As String
        Public Data As String
        Public Quiet As Boolean
    End Class

    Private Function ParseOptions(args As String()) As Options
        Dim o As New Options()
        Dim i = 0
        Dim value = Function(name As String) As String
                        If i + 1 >= args.Length Then Throw New UsageException($"{name} requires a value")
                        i += 1
                        Return args(i)
                    End Function
        While i < args.Length
            Select Case args(i)
                Case "--macro" : o.Macro = value("--macro")
                Case "--out" : o.Out = value("--out")
                Case "--set" : o.Sets.Add(value("--set"))
                Case "--active-sheet" : o.ActiveSheet = value("--active-sheet")
                Case "--data" : o.Data = value("--data")
                Case "--quiet", "-q" : o.Quiet = True
                Case Else
                    If args(i).StartsWith("--", StringComparison.Ordinal) Then Throw New UsageException($"unknown option '{args(i)}'")
                    o.Positional.Add(args(i))
            End Select
            i += 1
        End While
        Return o
    End Function

    ' ---------------------------------------------------------------------- data lookup

    Private Function DataDirectory(o As Options) As String
        If o.Data IsNot Nothing Then Return o.Data
        Dim env = Environment.GetEnvironmentVariable("SSM_DATA")
        If Not String.IsNullOrEmpty(env) Then Return env
        For Each start In {Directory.GetCurrentDirectory(), AppContext.BaseDirectory}
            Dim dir = New DirectoryInfo(start)
            While dir IsNot Nothing
                Dim candidate = Path.Combine(dir.FullName, "data", "workbooks")
                If Directory.Exists(candidate) Then Return candidate
                dir = dir.Parent
            End While
        Next
        Return Path.Combine("data", "workbooks")
    End Function

    Private Function ResolveWorkbook(spec As String, o As Options) As String
        If File.Exists(Path.Combine(spec, "manifest.json")) Then Return spec
        Dim candidate = Path.Combine(DataDirectory(o), spec)
        If File.Exists(Path.Combine(candidate, "manifest.json")) Then Return candidate
        Throw New UsageException($"'{spec}' is neither a workbook directory nor a known slug (data directory: {DataDirectory(o)})")
    End Function

    ' ---------------------------------------------------------------------- list

    Private Function List(o As Options) As Integer
        Dim data = DataDirectory(o)
        Console.WriteLine($"data directory: {Path.GetFullPath(data)}")
        Console.WriteLine()
        Console.WriteLine($"{"slug",-22} {"macro",-18} {"source"}")
        For Each m In Converted.MacroRegistry.Macros.OrderBy(Function(x) x.Slug, StringComparer.Ordinal)
            Dim manifestPath = Path.Combine(data, m.Slug, "manifest.json")
            Dim source = "(no extracted workbook)"
            If File.Exists(manifestPath) Then
                source = JsonNode.Parse(File.ReadAllText(manifestPath))("source")?.GetValue(Of String)()
            End If
            Console.WriteLine($"{m.Slug,-22} {m.ModuleName & "." & m.Name,-18} {source}")
        Next
        Return ExitOk
    End Function

    ' ---------------------------------------------------------------------- run

    Private Function Run(o As Options) As Integer
        If o.Positional.Count <> 1 Then Throw New UsageException("run expects exactly one workbook")
        Dim dir = ResolveWorkbook(o.Positional(0), o)
        Dim book = Workbook.Load(dir)

        Dim candidates = Converted.MacroRegistry.Macros.Where(Function(m) m.Slug = book.Slug).ToList()
        If candidates.Count = 0 Then Throw New UsageException($"no converted macro for workbook '{book.Slug}'")
        Dim macro As MacroInfo
        If o.Macro IsNot Nothing Then
            macro = candidates.FirstOrDefault(Function(m) String.Equals(m.Name, o.Macro, StringComparison.OrdinalIgnoreCase) OrElse
                                                          String.Equals(m.ModuleName & "." & m.Name, o.Macro, StringComparison.OrdinalIgnoreCase))
            If macro Is Nothing Then
                Throw New UsageException($"workbook '{book.Slug}' has no macro '{o.Macro}' (available: {String.Join(", ", candidates.Select(Function(m) m.Name))})")
            End If
        ElseIf candidates.Count = 1 Then
            macro = candidates(0)
        Else
            Throw New UsageException($"workbook '{book.Slug}' has several macros, choose one with --macro: {String.Join(", ", candidates.Select(Function(m) m.Name))}")
        End If

        If o.ActiveSheet IsNot Nothing Then book.ActiveSheet = SheetOrUsage(book, o.ActiveSheet)
        For Each assignment In o.Sets
            ApplySet(book, assignment)
        Next

        Dim outDir = If(o.Out, Path.Combine("output", book.Slug))
        Dim watch = Stopwatch.StartNew()
        Dim failure As VbaRuntimeError = Nothing
        Try
            macro.Invoke(book)
        Catch ex As VbaRuntimeError
            failure = ex
        End Try
        watch.Stop()

        book.Save(outDir)
        WriteRunLog(book, macro, dir, o, failure, watch.Elapsed, Path.Combine(outDir, "run.json"))

        If failure IsNot Nothing Then
            Console.Error.WriteLine($"{macro}: {failure.Message}")
            Console.Error.WriteLine($"partial results written to {Path.GetFullPath(outDir)}")
            Return ExitVbaError
        End If
        If Not o.Quiet Then PrintSummary(book)
        Console.WriteLine($"{macro}: ok in {watch.Elapsed.TotalMilliseconds:F0} ms -> {Path.GetFullPath(outDir)}")
        Return ExitOk
    End Function

    Private Function SheetOrUsage(book As Workbook, name As String) As Worksheet
        If Not book.HasSheet(name) Then
            Throw New UsageException($"unknown sheet '{name}' (sheets: {String.Join(", ", book.Sheets.Select(Function(s) $"{s.CodeName}/{s.Name}"))})")
        End If
        Return book.Sheet(name)
    End Function

    Private Sub ApplySet(book As Workbook, assignment As String)
        Dim bang = assignment.IndexOf("!"c)
        Dim eq = assignment.IndexOf("="c)
        If bang <= 0 OrElse eq < bang Then Throw New UsageException($"--set expects SHEET!A1=VALUE, got '{assignment}'")
        Dim ws = SheetOrUsage(book, assignment.Substring(0, bang))
        Dim address = assignment.Substring(bang + 1, eq - bang - 1)
        Dim rc As (Row As Integer, Column As Integer)
        Try
            rc = ws.ParseAddress(address)
        Catch ex As VbaRuntimeError
            Throw New UsageException($"--set: invalid cell address '{address}'")
        End Try
        ws.StoreCell(rc.Row, rc.Column, Workbook.DecodeCell(assignment.Substring(eq + 1)))
    End Sub

    Private Function A1(row As Integer, column As Integer) As String
        Return Worksheet.ColumnLetters(column) & row.ToString(CultureInfo.InvariantCulture)
    End Function

    ''' <summary>
    ''' Prints the cells written in the small result areas (typically the
    ''' summary block of the Run sheet), labelled with the text on their left.
    ''' </summary>
    Private Sub PrintSummary(book As Workbook)
        For Each ws In book.Sheets.Where(Function(s) s.IsModified)
            Dim cells = ws.WrittenCells().ToList()
            If cells.Count > 80 Then
                Dim extent = cells.Aggregate((0, 0), Function(acc, c) (Math.Max(acc.Item1, c.Row), Math.Max(acc.Item2, c.Column)))
                Console.WriteLine($"[{ws.CodeName} '{ws.Name}'] {cells.Count} cells written (up to {A1(extent.Item1, extent.Item2)})")
                Continue For
            End If
            Console.WriteLine($"[{ws.CodeName} '{ws.Name}']")
            For Each c In cells
                Dim label = ""
                For col = c.Column - 1 To 1 Step -1
                    Dim v = ws.GetCell(c.Row, col)
                    If v.Kind = VbaKind.Text Then
                        label = v.ToString().Trim()
                        Exit For
                    End If
                    If Not v.IsEmpty Then Exit For
                Next
                Dim value = ws.GetCell(c.Row, c.Column)
                Dim shown = If(value.Kind = VbaKind.Number, value.RawNumberText(), Workbook.EncodeCell(value))
                Console.WriteLine($"  {A1(c.Row, c.Column),-6} {shown,-22} {label}")
            Next
        Next
    End Sub

    <Runtime.CompilerServices.Extension>
    Private Function RawNumberText(value As VbaValue) As String
        Return value.ToDouble().ToString("G10", CultureInfo.InvariantCulture)
    End Function

    Private Sub WriteRunLog(book As Workbook, macro As MacroInfo, inputDir As String, o As Options,
                            failure As VbaRuntimeError, elapsed As TimeSpan, file As String)
        Dim sheets As New JsonObject()
        For Each ws In book.Sheets.Where(Function(s) s.IsModified)
            Dim cells As New JsonArray()
            For Each c In ws.WrittenCells()
                cells.Add(A1(c.Row, c.Column))
            Next
            sheets(ws.CodeName) = New JsonObject From {
                {"name", ws.Name},
                {"written", cells.Count},
                {"cells", cells}
            }
        Next
        Dim sets As New JsonArray()
        For Each s In o.Sets
            sets.Add(s)
        Next
        Dim log As New JsonObject From {
            {"slug", book.Slug},
            {"macro", macro.ModuleName & "." & macro.Name},
            {"input", Path.GetFullPath(inputDir)},
            {"set", sets},
            {"status", If(failure Is Nothing, "ok", "error")},
            {"error", If(failure Is Nothing, Nothing, New JsonObject From {{"number", failure.Number}, {"message", failure.Message}})},
            {"elapsedMs", Math.Round(elapsed.TotalMilliseconds, 1)},
            {"finishedAt", DateTimeOffset.Now.ToString("o", CultureInfo.InvariantCulture)},
            {"written", sheets}
        }
        System.IO.File.WriteAllText(file, log.ToJsonString(New JsonSerializerOptions With {.WriteIndented = True}) & vbLf)
    End Sub

End Module
