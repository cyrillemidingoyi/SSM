Option Strict On
Option Explicit On

Imports System.Globalization
Imports System.IO
Imports System.Text
Imports Ssm.Vba

Namespace Cli

    ''' <summary>
    ''' Tabular views of what a macro wrote: the daily output table (one row per
    ''' simulated day) and the summary cells. Only cells written by the run are
    ''' reported; cells left over from an earlier run are output as empty values.
    ''' </summary>
    Public NotInheritable Class OutputTable

        Public ReadOnly Property Sheet As Worksheet
        Public ReadOnly Property HeaderRow As Integer
        ''' <summary>Header name and sheet column of every column of the table.</summary>
        Public ReadOnly Property Columns As IReadOnlyList(Of (Name As String, Column As Integer))
        ''' <summary>Sheet rows below the header that the run wrote into.</summary>
        Public ReadOnly Property DataRows As IReadOnlyList(Of Integer)

        Private ReadOnly _headersWritten As Boolean

        Private Sub New(sheet As Worksheet, headerRow As Integer)
            Me.Sheet = sheet
            Me.HeaderRow = headerRow
            Dim cols As New List(Of (String, Integer))()
            Dim seen As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase)
            For c = 1 To sheet.UsedExtent().Columns
                Dim v = sheet.GetCell(headerRow, c)
                If v.Kind <> VbaKind.Text Then Continue For
                Dim name = v.ToString().Trim()
                If name.Length = 0 Then Continue For
                Dim n = 0
                If seen.TryGetValue(name, n) Then
                    seen(name) = n + 1
                    name = $"{name}_{n + 1}"
                Else
                    seen(name) = 1
                End If
                cols.Add((name, c))
            Next
            Columns = cols
            _headersWritten = cols.Any(Function(c) sheet.WasWritten(headerRow, c.Item2))
            DataRows = sheet.WrittenCells().Select(Function(x) x.Row).Where(Function(r) r > headerRow).Distinct().OrderBy(Function(r) r).ToList()
        End Sub

        ''' <summary>
        ''' <paramref name="spec"/>: Nothing (sheet named Outputs), "Sheet" or "Sheet!ROW".
        ''' Without a row, the header row is the first row where the run wrote text,
        ''' or else the row above the first row it wrote. Returns Nothing when no
        ''' table can be found and no spec was given.
        ''' </summary>
        Public Shared Function Find(book As Workbook, spec As String) As OutputTable
            Dim sheetName = spec
            Dim headerRow = 0
            If spec IsNot Nothing AndAlso spec.Contains("!"c) Then
                Dim bang = spec.IndexOf("!"c)
                sheetName = spec.Substring(0, bang)
                If Not Integer.TryParse(spec.Substring(bang + 1), NumberStyles.None, CultureInfo.InvariantCulture, headerRow) OrElse headerRow < 1 Then
                    Throw New CliException($"--table expects SHEET or SHEET!ROW, got '{spec}'")
                End If
            End If
            If sheetName Is Nothing Then
                ' First table of DefaultTables in which this run wrote data rows:
                ' Outputs (SSM), DailyO (daily journal of the iCrop workbooks, only
                ' written for some settings), YearlyO (one row per scenario and year).
                sheetName = DefaultTables.FirstOrDefault(
                    Function(name) book.HasSheet(name) AndAlso book.Sheet(name).WrittenCells().Any(Function(c) c.Row > 1))
                If sheetName Is Nothing Then Return Nothing
            End If
            Dim ws = CellReferences.FindSheet(book, sheetName)
            If headerRow = 0 Then
                Dim written = ws.WrittenCells().ToList()
                If written.Count = 0 Then
                    If spec Is Nothing Then Return Nothing
                    Throw New CliException($"the macro wrote nothing in sheet {ws.Name} during this run (check the inputs that enable this output, or give the header row with --table {ws.Name}!ROW)")
                End If
                Dim textRows = written.Where(Function(c) ws.GetCell(c.Row, c.Column).Kind = VbaKind.Text).Select(Function(c) c.Row).ToList()
                headerRow = If(textRows.Count > 0, textRows.Min(), Math.Max(1, written.Min(Function(c) c.Row) - 1))
            End If
            Return New OutputTable(ws, headerRow)
        End Function

        ''' <summary>Tables used when --table is not given: the first one the run wrote into.</summary>
        Public Shared ReadOnly DefaultTables As String() = {"Outputs", "DailyO", "YearlyO"}

        ''' <summary>Key columns added in front of the selected variables.</summary>
        Public Shared ReadOnly KeyNames As String() = {"sName", "Yr", "Year", "Pyear", "DOY", "Pdoy", "DAP"}

        ''' <summary>Columns for <paramref name="variables"/> (all when Nothing), keys first.</summary>
        Public Function Pick(variables As IReadOnlyList(Of String), includeKeys As Boolean) As List(Of (Name As String, Column As Integer))
            Dim chosen As New List(Of (Name As String, Column As Integer))()
            If includeKeys Then
                For Each key In KeyNames
                    Dim k = Columns.FirstOrDefault(Function(c) String.Equals(c.Name, key, StringComparison.OrdinalIgnoreCase))
                    If k.Name IsNot Nothing Then chosen.Add(k)
                Next
            End If
            If variables Is Nothing Then
                chosen.AddRange(Columns.Where(Function(c) Not chosen.Contains(c)))
                Return chosen
            End If
            For Each v In variables
                Dim match = Columns.FirstOrDefault(Function(c) String.Equals(c.Name, v, StringComparison.OrdinalIgnoreCase))
                If match.Name Is Nothing Then
                    Throw New CliException($"no variable '{v}' in {Sheet.Name} (available: {String.Join(", ", Columns.Select(Function(c) c.Name))})")
                End If
                If Not chosen.Contains(match) Then chosen.Add(match)
            Next
            Return chosen
        End Function

        ''' <summary>
        ''' Value of a table cell. When the run writes the table headers (the
        ''' Outputs sheets), only cells written by the run are returned: columns
        ''' it skipped hold values of an earlier run. When the headers are static
        ''' (radiation workbooks), unwritten columns are inputs and are returned.
        ''' </summary>
        Public Function ValueAt(row As Integer, column As Integer) As VbaValue
            If Sheet.WasWritten(row, column) OrElse Not _headersWritten Then Return Sheet.GetCell(row, column)
            Return VbaValue.Empty
        End Function

    End Class

    Public Module OutputFiles

        ''' <summary>Plain CSV encoding of a value (no apostrophe escaping).</summary>
        Public Function Field(value As VbaValue) As String
            Select Case value.Kind
                Case VbaKind.Empty
                    Return ""
                Case VbaKind.Number
                    Return Workbook.EncodeCell(value)
                Case VbaKind.Boolean
                    Return If(value.ToBoolean(), "TRUE", "FALSE")
                Case Else
                    Return value.RawTextOrCode()
            End Select
        End Function

        <Runtime.CompilerServices.Extension>
        Friend Function RawTextOrCode(value As VbaValue) As String
            Return If(value.Kind = VbaKind.Error, Workbook.EncodeCell(value), value.ToString())
        End Function

        ''' <summary>Summary rows: every written cell outside the daily table.</summary>
        Public Iterator Function SummaryRows(book As Workbook, table As OutputTable) As IEnumerable(Of String())
            For Each ws In book.Sheets.Where(Function(s) s.IsModified)
                If table IsNot Nothing AndAlso ws Is table.Sheet Then Continue For
                For Each c In ws.WrittenCells()
                    Dim value = ws.GetCell(c.Row, c.Column)
                    If value.Kind = VbaKind.Text Then Continue For   ' headers, labels
                    Yield {ws.Name,
                           Worksheet.ColumnLetters(c.Column) & c.Row.ToString(CultureInfo.InvariantCulture),
                           CellReferences.LabelOf(ws, c.Row, c.Column),
                           Field(value)}
                Next
            Next
        End Function

        Public Function OpenCsv(file As String) As StreamWriter
            Dim dir = Path.GetDirectoryName(Path.GetFullPath(file))
            Directory.CreateDirectory(dir)
            Dim w As New StreamWriter(file, False, New UTF8Encoding(False))
            w.NewLine = vbLf
            Return w
        End Function

        ''' <summary>Writes daily.csv and summary.csv of a single run.</summary>
        Public Sub WriteRunTables(book As Workbook, table As OutputTable, columns As List(Of (Name As String, Column As Integer)), outDir As String)
            If table IsNot Nothing Then
                Using w = OpenCsv(Path.Combine(outDir, "daily.csv"))
                    w.WriteLine(Csv.FormatRecord(columns.Select(Function(c) c.Name)))
                    For Each r In table.DataRows
                        w.WriteLine(Csv.FormatRecord(columns.Select(Function(c) Field(table.ValueAt(r, c.Column)))))
                    Next
                End Using
            End If
            Using w = OpenCsv(Path.Combine(outDir, "summary.csv"))
                w.WriteLine("sheet,cell,label,value")
                For Each row In SummaryRows(book, table)
                    w.WriteLine(Csv.FormatRecord(row))
                Next
            End Using
        End Sub

    End Module

End Namespace
