Option Strict On
Option Explicit On

Imports System.Diagnostics
Imports System.Globalization
Imports System.IO
Imports System.Text.Json
Imports System.Text.Json.Nodes
Imports Ssm.Cli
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
  ssm params <workbook> [--sheet NAME]
  ssm run <workbook> [options]
  ssm batch <plan.csv|-> [options]
  ssm --help | --version

<workbook> is an extracted workbook directory, a known slug, or an .xlsx/.xlsm
file. Direct Excel input requires --model and is cached; its VBA is never run.

Cell references (--set, plan columns):
  Sheet!A1     a cell; Sheet is a tab name (Crops) or a VBA code name (Sheet5)
  Sheet:NAME   the value next to the label 'NAME =' or 'NAME:' in column A
               (Run, Crops, Soils sheets); list them with 'ssm params'
  In Bash, quote references containing '!' or spaces: --set 'Run!B9=250'
  (unquoted, Bash answers 'event not found').

Options for run:
  --model SLUG          converted model used for an .xlsx/.xlsm input file
  --macro NAME          macro to run (default: the only macro of the workbook)
  --out DIR             output directory (default: output/<slug>)
  --set REF=VALUE       set an input cell before running (repeatable)
  --vars A,B,...        variables (columns of the daily table) kept in daily.csv
  --table SHEET[!ROW]   daily table (default: sheet Outputs, header row detected)
  --no-keys             do not add the Yr/Year/DOY/DAP key columns
  --no-workbook         do not write the complete workbook, only the tables
  --active-sheet NAME   sheet used by unqualified Range/[A1] references
  --data DIR            data directory (default: $SSM_DATA or data/workbooks)
  --quiet               do not print the summary cells

  The output directory holds daily.csv (cells written in the daily table),
  summary.csv (other written cells, with their label), run.json, and unless
  --no-workbook the complete workbook after the run (manifest.json + sheets/).

Options for batch:
  --out DIR             output directory (default: output/batch)
  --vars, --table, --no-keys, --data   as for run
  --parallel N          simultaneous simulations (default: number of CPUs)
  --save-workbooks      also write each complete workbook to DIR/workbooks/<id>

  The plan is a CSV file ('-' reads standard input) with the columns id and
  workbook, an optional column macro, and one column per cell reference;
  an empty value keeps the workbook value. Example:

    id,workbook,Crops:PLAPOW,Run:Sowing DOY
    base,SSM_nlm_layer,,
    p23,SSM_nlm_layer,2.3,
    late,SSM_nlm_layer,,360

  Outputs: daily.csv and summary.csv with an id column, and status.csv
  (id, status ok/vba_error/input_error, error_number, message, elapsed_ms).

Exit codes: 0 success, 1 usage or input error, 2 VBA run-time error."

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
                Case "params"
                    Return Params(options)
                Case "run"
                    Return Run(options)
                Case "batch"
                    Return Batch(options)
                Case Else
                    Throw New CliException($"unknown command '{args(0)}'")
            End Select
        Catch ex As CliException
            Console.Error.WriteLine($"error: {ex.Message}")
            Console.Error.WriteLine("Run 'ssm --help' for usage.")
            Return ExitUsage
        Catch ex As Exception When TypeOf ex Is IOException OrElse TypeOf ex Is InvalidDataException OrElse
                                   TypeOf ex Is JsonException OrElse TypeOf ex Is UnauthorizedAccessException
            Console.Error.WriteLine($"error: {ex.Message}")
            Return ExitUsage
        End Try
    End Function

    Private NotInheritable Class Options
        Public ReadOnly Positional As New List(Of String)()
        Public ReadOnly Sets As New List(Of String)()
        Public Macro As String
        Public Model As String
        Public Out As String
        Public ActiveSheet As String
        Public Data As String
        Public Sheet As String
        Public Table As String
        Public Vars As List(Of String)
        Public NoKeys As Boolean
        Public NoWorkbook As Boolean
        Public SaveWorkbooks As Boolean
        Public Parallel As Integer = Environment.ProcessorCount
        Public Quiet As Boolean
    End Class

    Private Function ParseOptions(args As String()) As Options
        Dim o As New Options()
        Dim i = 0
        Dim value = Function(name As String) As String
                        If i + 1 >= args.Length Then Throw New CliException($"{name} requires a value")
                        i += 1
                        Return args(i)
                    End Function
        While i < args.Length
            Select Case args(i)
                Case "--macro" : o.Macro = value("--macro")
                Case "--model" : o.Model = value("--model")
                Case "--out" : o.Out = value("--out")
                Case "--set" : o.Sets.Add(value("--set"))
                Case "--active-sheet" : o.ActiveSheet = value("--active-sheet")
                Case "--data" : o.Data = value("--data")
                Case "--sheet" : o.Sheet = value("--sheet")
                Case "--table" : o.Table = value("--table")
                Case "--vars"
                    o.Vars = value("--vars").Split(","c).Select(Function(v) v.Trim()).Where(Function(v) v.Length > 0).ToList()
                    If o.Vars.Count = 0 Then Throw New CliException("--vars requires at least one variable")
                Case "--no-keys" : o.NoKeys = True
                Case "--no-workbook" : o.NoWorkbook = True
                Case "--save-workbooks" : o.SaveWorkbooks = True
                Case "--parallel"
                    Dim text = value("--parallel")
                    If Not Integer.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, o.Parallel) OrElse o.Parallel < 1 Then
                        Throw New CliException($"--parallel expects a positive integer, got '{text}'")
                    End If
                Case "--quiet", "-q" : o.Quiet = True
                Case Else
                    If args(i).StartsWith("--", StringComparison.Ordinal) Then Throw New CliException($"unknown option '{args(i)}'")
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
        If String.IsNullOrWhiteSpace(spec) Then Throw New CliException("empty workbook")
        ' A spec that looks like a workbook file is answered as such: reporting
        ' a missing or legacy file as an unknown slug sends the user looking at
        ' --model instead of at the path.
        Dim ext = Path.GetExtension(spec).ToLowerInvariant()
        If Not Directory.Exists(spec) AndAlso {".xlsx", ".xlsm", ".xls"}.Contains(ext) Then
            If Not File.Exists(spec) Then
                Throw New CliException($"no such file: '{spec}' (looked in {Directory.GetCurrentDirectory()})")
            End If
            If ext = ".xls" Then
                Throw New CliException($"'{spec}': the legacy .xls format is not read directly, only .xlsx and .xlsm; re-save the workbook as .xlsm in Excel or LibreOffice")
            End If
            If String.IsNullOrWhiteSpace(o.Model) Then Throw New CliException("an .xlsx/.xlsm input requires --model SLUG")
            If Not Converted.MacroRegistry.Macros.Any(Function(m) m.Slug = o.Model) Then
                Throw New CliException($"unknown converted model '{o.Model}' (the converted models are listed by 'ssm list')")
            End If
            Return ExcelImporter.Import(spec, o.Model)
        End If
        If File.Exists(Path.Combine(spec, "manifest.json")) Then Return spec
        Dim candidate = Path.Combine(DataDirectory(o), spec)
        If File.Exists(Path.Combine(candidate, "manifest.json")) Then Return candidate
        Throw New CliException($"'{spec}' is neither a workbook directory nor a known slug (data directory: {DataDirectory(o)})")
    End Function

    Private Function FindMacro(book As Workbook, name As String) As MacroInfo
        Dim candidates = Converted.MacroRegistry.Macros.Where(Function(m) m.Slug = book.Slug).ToList()
        If candidates.Count = 0 Then Throw New CliException($"no converted macro for workbook '{book.Slug}'")
        If name IsNot Nothing Then
            Dim macro = candidates.FirstOrDefault(Function(m) String.Equals(m.Name, name, StringComparison.OrdinalIgnoreCase) OrElse
                                                              String.Equals(m.ModuleName & "." & m.Name, name, StringComparison.OrdinalIgnoreCase))
            If macro Is Nothing Then
                Throw New CliException($"workbook '{book.Slug}' has no macro '{name}' (available: {String.Join(", ", candidates.Select(Function(m) m.Name))})")
            End If
            Return macro
        End If
        If candidates.Count = 1 Then Return candidates(0)
        Throw New CliException($"workbook '{book.Slug}' has several macros, choose one with --macro: {String.Join(", ", candidates.Select(Function(m) m.Name))}")
    End Function

    Private Function FindMacroForRun(book As Workbook, name As String, model As String) As MacroInfo
        If String.IsNullOrWhiteSpace(model) Then Return FindMacro(book, name)
        Dim candidates = Converted.MacroRegistry.Macros.Where(Function(m) m.Slug = model).ToList()
        If candidates.Count = 0 Then Throw New CliException($"unknown converted model '{model}'")
        If name Is Nothing AndAlso candidates.Count = 1 Then Return candidates(0)
        Dim selected = candidates.FirstOrDefault(Function(m) name IsNot Nothing AndAlso
            (String.Equals(m.Name, name, StringComparison.OrdinalIgnoreCase) OrElse
             String.Equals(m.ModuleName & "." & m.Name, name, StringComparison.OrdinalIgnoreCase)))
        If selected IsNot Nothing Then Return selected
        If name Is Nothing Then Throw New CliException($"model '{model}' has several macros, choose one with --macro")
        Throw New CliException($"model '{model}' has no macro '{name}'")
    End Function

    ' ---------------------------------------------------------------------- list / params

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

    ''' <summary>Named parameters as CSV (sheet, name, reference, cell, value).</summary>
    Private Function Params(o As Options) As Integer
        If o.Positional.Count <> 1 Then Throw New CliException("params expects exactly one workbook")
        Dim book = Workbook.Load(ResolveWorkbook(o.Positional(0), o))
        Dim sheets = If(o.Sheet IsNot Nothing, {CellReferences.FindSheet(book, o.Sheet)}, book.Sheets.ToArray())
        Console.WriteLine("sheet,name,reference,cell,value")
        For Each ws In sheets
            For Each p In CellReferences.NamedParameters(ws)
                Dim cell = Worksheet.ColumnLetters(p.Column) & p.Row.ToString(CultureInfo.InvariantCulture)
                Console.WriteLine(Csv.FormatRecord({ws.Name, p.Name, $"{ws.Name}:{p.Name}", $"{ws.Name}!{cell}",
                                                    OutputFiles.Field(ws.GetCell(p.Row, p.Column))}))
            Next
        Next
        Return ExitOk
    End Function

    ' ---------------------------------------------------------------------- run

    Private Function Run(o As Options) As Integer
        If o.Positional.Count <> 1 Then Throw New CliException("run expects exactly one workbook")
        Dim dir = ResolveWorkbook(o.Positional(0), o)
        Dim book = Workbook.Load(dir)
        Dim macro = FindMacroForRun(book, o.Macro, o.Model)

        If o.ActiveSheet IsNot Nothing Then book.ActiveSheet = CellReferences.FindSheet(book, o.ActiveSheet)
        For Each assignment In o.Sets
            CellReferences.ApplyAssignment(book, assignment)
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

        Dim table As OutputTable = Nothing
        Try
            table = OutputTable.Find(book, o.Table)
        Catch ex As CliException When failure IsNot Nothing
            ' Preserve and report the original VBA error. A requested output
            ' table is commonly empty precisely because the simulation failed.
            table = Nothing
        Catch ex As CliException When o.Table IsNot Nothing AndAlso failure Is Nothing
            ' The simulation ran: keep its results and say why there is no daily.csv.
            Console.Error.WriteLine($"warning: {ex.Message}; daily.csv not written")
        End Try
        If table Is Nothing AndAlso o.Vars IsNot Nothing AndAlso o.Table Is Nothing Then
            Throw New CliException($"workbook '{book.Slug}' has no Outputs sheet; give the daily table with --table SHEET[!ROW]")
        End If
        Dim columns = If(table Is Nothing, Nothing, table.Pick(o.Vars, Not o.NoKeys))

        Directory.CreateDirectory(outDir)
        If Not o.NoWorkbook Then book.Save(outDir)
        OutputFiles.WriteRunTables(book, table, columns, outDir)
        WriteRunLog(book, macro, dir, o, failure, watch.Elapsed, Path.Combine(outDir, "run.json"))

        If failure IsNot Nothing Then
            Console.Error.WriteLine($"{macro}: {failure.Message}")
            ' SSM_DEBUG=1: where the error occurred, in the converted code (SsmCli/Converted/...)
            If Environment.GetEnvironmentVariable("SSM_DEBUG") = "1" Then Console.Error.WriteLine(failure.StackTrace)
            Console.Error.WriteLine($"partial results written to {Path.GetFullPath(outDir)}")
            Return ExitVbaError
        End If
        If Not o.Quiet Then PrintSummary(book, table)
        Console.WriteLine($"{macro}: ok in {watch.Elapsed.TotalMilliseconds:F0} ms -> {Path.GetFullPath(outDir)}")
        Return ExitOk
    End Function

    ' ---------------------------------------------------------------------- batch

    Private Function Batch(o As Options) As Integer
        If o.Positional.Count <> 1 Then Throw New CliException("batch expects exactly one plan file ('-' for standard input)")
        Dim plan = BatchRunner.ReadPlan(o.Positional(0))
        Dim outDir = If(o.Out, Path.Combine("output", "batch"))
        Dim runner As New BatchRunner With {
            .Variables = o.Vars,
            .TableSpec = o.Table,
            .IncludeKeys = Not o.NoKeys,
            .Parallelism = o.Parallel,
            .SaveWorkbooks = o.SaveWorkbooks,
            .ResolveWorkbook = Function(spec) ResolveWorkbook(spec, o),
            .FindMacro = AddressOf FindMacro
        }
        Dim watch = Stopwatch.StartNew()
        Dim failed = runner.Run(plan, outDir)
        watch.Stop()
        Dim message = $"batch: {plan.Count - failed}/{plan.Count} runs ok in {watch.Elapsed.TotalMilliseconds:F0} ms -> {Path.GetFullPath(outDir)}"
        If failed > 0 Then
            Console.Error.WriteLine(message)
            Console.Error.WriteLine($"{failed} run(s) failed, see status.csv")
            Return ExitVbaError
        End If
        If Not o.Quiet Then Console.WriteLine(message)
        Return ExitOk
    End Function

    ' ---------------------------------------------------------------------- reporting

    Private Function A1(row As Integer, column As Integer) As String
        Return Worksheet.ColumnLetters(column) & row.ToString(CultureInfo.InvariantCulture)
    End Function

    ''' <summary>
    ''' Prints the cells written outside the daily table (typically the summary
    ''' block of the Run sheet), labelled with the text on their left.
    ''' </summary>
    Private Sub PrintSummary(book As Workbook, table As OutputTable)
        For Each ws In book.Sheets.Where(Function(s) s.IsModified)
            Dim cells = ws.WrittenCells().ToList()
            If (table IsNot Nothing AndAlso ws Is table.Sheet) OrElse cells.Count > 80 Then
                Dim rows = If(table IsNot Nothing AndAlso ws Is table.Sheet, $", {table.DataRows.Count} daily rows", "")
                Console.WriteLine($"[{ws.CodeName} '{ws.Name}'] {cells.Count} cells written{rows}")
                Continue For
            End If
            Console.WriteLine($"[{ws.CodeName} '{ws.Name}']")
            For Each c In cells
                Dim value = ws.GetCell(c.Row, c.Column)
                Dim shown = If(value.Kind = VbaKind.Number, value.ToDouble().ToString("G10", CultureInfo.InvariantCulture), Workbook.EncodeCell(value))
                Console.WriteLine($"  {A1(c.Row, c.Column),-6} {shown,-22} {CellReferences.LabelOf(ws, c.Row, c.Column)}")
            Next
        Next
    End Sub

    Private Sub WriteRunLog(book As Workbook, macro As MacroInfo, inputDir As String, o As Options,
                            failure As VbaRuntimeError, elapsed As TimeSpan, file As String)
        Dim inputManifest = JsonNode.Parse(System.IO.File.ReadAllText(Path.Combine(inputDir, "manifest.json"))).AsObject()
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
            {"model", macro.Slug},
            {"macro", macro.ModuleName & "." & macro.Name},
            {"input", Path.GetFullPath(inputDir)},
            {"source", inputManifest("source")?.DeepClone()},
            {"importer", inputManifest("importer")?.DeepClone()},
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
