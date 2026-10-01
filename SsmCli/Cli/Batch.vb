Option Strict On
Option Explicit On

Imports System.Collections.Concurrent
Imports System.Diagnostics
Imports System.Globalization
Imports System.IO
Imports Ssm.Vba

Namespace Cli

    ''' <summary>
    ''' Batch mode: runs every line of a plan in one process, loading each
    ''' workbook once and running simulations in parallel.
    '''
    ''' Plan (CSV): columns <c>id</c> and <c>workbook</c> (slug or directory) are
    ''' required, <c>macro</c> is optional, every other column is a cell
    ''' reference (<c>Crops!B20</c> or <c>Crops:PLAPOW</c>) whose value is set
    ''' before the run; an empty value keeps the workbook value.
    ''' </summary>
    Public NotInheritable Class BatchRunner

        Public Structure PlanLine
            Public Id As String
            Public WorkbookSpec As String
            Public Macro As String
            Public Values As List(Of (Reference As String, Value As String))
        End Structure

        Private NotInheritable Class Result
            Public Id As String
            Public Status As String = "ok"
            Public ErrorNumber As Integer
            Public Message As String = ""
            Public ElapsedMs As Double
            Public Columns As List(Of String)
            Public Daily As New List(Of String())()
            Public Summary As New List(Of String())()
        End Class

        Public Property Variables As IReadOnlyList(Of String)
        Public Property TableSpec As String
        Public Property IncludeKeys As Boolean = True
        Public Property Parallelism As Integer = Environment.ProcessorCount
        Public Property SaveWorkbooks As Boolean
        Public Property ResolveWorkbook As Func(Of String, String)
        Public Property FindMacro As Func(Of Workbook, String, MacroInfo)

        Private ReadOnly _books As New ConcurrentDictionary(Of String, Lazy(Of Workbook))(StringComparer.Ordinal)

        Public Shared Function ReadPlan(file As String) As List(Of PlanLine)
            Dim records As List(Of List(Of String))
            If file = "-" Then
                Dim tmp = Path.GetTempFileName()
                Try
                    System.IO.File.WriteAllText(tmp, Console.In.ReadToEnd())
                    records = Csv.ReadRecords(tmp).ToList()
                Finally
                    System.IO.File.Delete(tmp)
                End Try
            Else
                If Not System.IO.File.Exists(file) Then Throw New CliException($"plan file not found: {file}")
                records = Csv.ReadRecords(file).ToList()
            End If
            records = records.Where(Function(r) r.Any(Function(f) f.Trim().Length > 0)).ToList()
            If records.Count = 0 Then Throw New CliException("the plan is empty")

            Dim header = records(0).Select(Function(h) h.Trim()).ToList()
            Dim idCol = header.FindIndex(Function(h) h.Equals("id", StringComparison.OrdinalIgnoreCase))
            Dim wbCol = header.FindIndex(Function(h) h.Equals("workbook", StringComparison.OrdinalIgnoreCase))
            Dim macroCol = header.FindIndex(Function(h) h.Equals("macro", StringComparison.OrdinalIgnoreCase))
            If idCol < 0 OrElse wbCol < 0 Then Throw New CliException("the plan needs the columns 'id' and 'workbook'")
            For c = 0 To header.Count - 1
                If c = idCol OrElse c = wbCol OrElse c = macroCol Then Continue For
                If Not (header(c).Contains("!"c) OrElse header(c).Contains(":"c)) Then
                    Throw New CliException($"plan column '{header(c)}' is not a cell reference (Sheet!A1 or Sheet:NAME)")
                End If
            Next

            Dim lines As New List(Of PlanLine)()
            Dim ids As New HashSet(Of String)(StringComparer.Ordinal)
            For i = 1 To records.Count - 1
                Dim rec = records(i)
                Dim at = Function(c As Integer) If(c >= 0 AndAlso c < rec.Count, rec(c).Trim(), "")
                Dim id = at(idCol)
                If id.Length = 0 Then Throw New CliException($"plan line {i + 1}: empty id")
                If Not ids.Add(id) Then Throw New CliException($"plan line {i + 1}: duplicate id '{id}'")
                Dim values As New List(Of (String, String))()
                For c = 0 To header.Count - 1
                    If c = idCol OrElse c = wbCol OrElse c = macroCol Then Continue For
                    Dim v = at(c)
                    If v.Length > 0 Then values.Add((header(c), v))
                Next
                lines.Add(New PlanLine With {.Id = id, .WorkbookSpec = at(wbCol),
                                             .Macro = If(macroCol >= 0 AndAlso at(macroCol).Length > 0, at(macroCol), Nothing),
                                             .Values = values})
            Next
            Return lines
        End Function

        ''' <summary>Runs the plan and writes daily.csv, summary.csv and status.csv. Returns the number of failed runs.</summary>
        Public Function Run(plan As List(Of PlanLine), outDir As String) As Integer
            Dim results(plan.Count - 1) As Result
            Dim options As New ParallelOptions With {.MaxDegreeOfParallelism = Math.Max(1, Parallelism)}
            Parallel.For(0, plan.Count, options,
                         Sub(i)
                             results(i) = RunOne(plan(i), outDir)
                         End Sub)

            ' daily.csv: union of the columns, in first-seen order
            Dim columns As New List(Of String)()
            For Each r In results
                If r.Columns Is Nothing Then Continue For
                For Each c In r.Columns
                    If Not columns.Contains(c) Then columns.Add(c)
                Next
            Next
            Using w = OutputFiles.OpenCsv(Path.Combine(outDir, "daily.csv"))
                w.WriteLine(Csv.FormatRecord({"id"}.Concat(columns)))
                For Each r In results
                    If r.Columns Is Nothing Then Continue For
                    Dim index = columns.Select(Function(c) r.Columns.IndexOf(c)).ToArray()
                    For Each row In r.Daily
                        w.WriteLine(Csv.FormatRecord({r.Id}.Concat(index.Select(Function(k) If(k >= 0, row(k), "")))))
                    Next
                Next
            End Using
            Using w = OutputFiles.OpenCsv(Path.Combine(outDir, "summary.csv"))
                w.WriteLine("id,sheet,cell,label,value")
                For Each r In results
                    For Each row In r.Summary
                        w.WriteLine(Csv.FormatRecord({r.Id}.Concat(row)))
                    Next
                Next
            End Using
            Using w = OutputFiles.OpenCsv(Path.Combine(outDir, "status.csv"))
                w.WriteLine("id,status,error_number,message,elapsed_ms")
                For Each r In results
                    w.WriteLine(Csv.FormatRecord({r.Id, r.Status, r.ErrorNumber.ToString(CultureInfo.InvariantCulture),
                                                  r.Message, r.ElapsedMs.ToString("F1", CultureInfo.InvariantCulture)}))
                Next
            End Using
            Return results.Count(Function(r) r.Status <> "ok")
        End Function

        Private Function LoadBase(spec As String) As Workbook
            Dim dir = Path.GetFullPath(ResolveWorkbook(spec))
            Return _books.GetOrAdd(dir, Function(d) New Lazy(Of Workbook)(Function() Workbook.Load(d))).Value
        End Function

        Private Function RunOne(line As PlanLine, outDir As String) As Result
            Dim result As New Result With {.Id = line.Id}
            Dim watch = Stopwatch.StartNew()
            Dim book As Workbook = Nothing
            Try
                book = LoadBase(line.WorkbookSpec).Clone()
                For Each v In line.Values
                    CellReferences.ApplyValue(book, v.Reference, v.Value)
                Next
                Dim macro = FindMacro(book, line.Macro)
                Try
                    macro.Invoke(book)
                Catch ex As VbaRuntimeError
                    result.Status = "vba_error"
                    result.ErrorNumber = ex.Number
                    result.Message = ex.Message
                End Try
                Dim table = OutputTable.Find(book, TableSpec)
                If table IsNot Nothing Then
                    Dim cols = table.Pick(Variables, IncludeKeys)
                    result.Columns = cols.Select(Function(c) c.Name).ToList()
                    For Each r In table.DataRows
                        result.Daily.Add(cols.Select(Function(c) OutputFiles.Field(table.ValueAt(r, c.Column))).ToArray())
                    Next
                End If
                result.Summary.AddRange(OutputFiles.SummaryRows(book, table))
                If SaveWorkbooks Then book.Save(Path.Combine(outDir, "workbooks", line.Id))
            Catch ex As CliException
                result.Status = "input_error"
                result.Message = ex.Message
            Catch ex As Exception When TypeOf ex Is IOException OrElse TypeOf ex Is Text.Json.JsonException
                result.Status = "input_error"
                result.Message = ex.Message
            End Try
            watch.Stop()
            result.ElapsedMs = watch.Elapsed.TotalMilliseconds
            Return result
        End Function

    End Class

End Namespace
