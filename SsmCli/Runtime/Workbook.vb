Option Strict On
Option Explicit On

Imports System.Globalization
Imports System.IO
Imports System.Text
Imports System.Text.Json
Imports System.Text.Json.Nodes

Namespace Vba

    ''' <summary>
    ''' A workbook extracted by <c>pipeline/xls_extract.py</c>: a directory with a
    ''' <c>manifest.json</c> and one CSV grid per worksheet.
    '''
    ''' CSV cell encoding: empty = Empty, number = Double, TRUE/FALSE = Boolean,
    ''' <c>'text</c> = text that would otherwise parse as a number, <c>#...</c> error
    ''' codes (#N/A, #DIV/0!...) = cell errors, anything else = text.
    ''' </summary>
    Public NotInheritable Class Workbook

        Private ReadOnly _byCodeName As New Dictionary(Of String, Worksheet)(StringComparer.OrdinalIgnoreCase)
        Private ReadOnly _byName As New Dictionary(Of String, Worksheet)(StringComparer.OrdinalIgnoreCase)
        Private ReadOnly _sheets As New List(Of Worksheet)()
        Private ReadOnly _files As New Dictionary(Of Worksheet, String)()
        Private ReadOnly _manifest As JsonObject
        Private _externals As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
        Private _session As VbaSession

        Public ReadOnly Property Directory As String
        Public ReadOnly Property Slug As String
        Public Property ActiveSheet As Worksheet

        Private Shared ReadOnly CellErrors As New HashSet(Of String)(StringComparer.Ordinal) From {
            "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#ERR"}

        Private Sub New(directory As String, manifest As JsonObject)
            Me.Directory = directory
            _manifest = manifest
            Slug = manifest("slug").GetValue(Of String)()
        End Sub

        Public ReadOnly Property Sheets As IReadOnlyList(Of Worksheet)
            Get
                Return _sheets
            End Get
        End Property

        ''' <summary>File name (as opened by Workbooks.Open) -> extracted workbook directory.</summary>
        Public ReadOnly Property ExternalWorkbooks As IReadOnlyDictionary(Of String, String)
            Get
                Return _externals
            End Get
        End Property

        ''' <summary>The Excel session of the macro running on this workbook.</summary>
        Public ReadOnly Property Session As VbaSession
            Get
                If _session Is Nothing Then _session = New VbaSession(Me)
                Return _session
            End Get
        End Property

        Friend Sub AttachSession(session As VbaSession)
            _session = session
        End Sub

        ' ------------------------------------------------------------------ Excel object model

        ''' <summary>Worksheets("Crop") or Worksheets(1): tab name (case-insensitive) or position.</summary>
        Public Function Worksheets(index As VbaValue) As Worksheet
            If index.Kind = VbaKind.Text Then Return Worksheets(index.ToString())
            Return Worksheets(index.ToInt32())
        End Function

        Public Function Worksheets(name As String) As Worksheet
            Dim ws As Worksheet = Nothing
            If _byName.TryGetValue(name, ws) Then Return ws
            Throw VbaRuntimeError.SubscriptOutOfRange()
        End Function

        Public Function Worksheets(index As Integer) As Worksheet
            If index < 1 OrElse index > _sheets.Count Then Throw VbaRuntimeError.SubscriptOutOfRange()
            Return _sheets(index - 1)
        End Function

        Public Sub Close(Optional saveChanges As Object = Nothing)
            Session.Closed(Me)
        End Sub

        Public ReadOnly Property Name As String
            Get
                Dim source = _manifest("source")?.GetValue(Of String)()
                Return If(source Is Nothing, Slug, System.IO.Path.GetFileName(source))
            End Get
        End Property

        Public ReadOnly Property Path As String
            Get
                Return Directory
            End Get
        End Property

        Public ReadOnly Property Manifest As JsonObject
            Get
                Return _manifest
            End Get
        End Property

        ''' <summary>Sheet by VBA code name (Sheet5) or by tab name (Crops).</summary>
        Public Function Sheet(nameOrCodeName As String) As Worksheet
            Dim ws As Worksheet = Nothing
            If _byCodeName.TryGetValue(nameOrCodeName, ws) Then Return ws
            If _byName.TryGetValue(nameOrCodeName, ws) Then Return ws
            Throw New VbaRuntimeError(424, $"Object required (no worksheet '{nameOrCodeName}' in workbook {Slug})")
        End Function

        Public Function HasSheet(nameOrCodeName As String) As Boolean
            Return _byCodeName.ContainsKey(nameOrCodeName) OrElse _byName.ContainsKey(nameOrCodeName)
        End Function

        ''' <summary>
        ''' Independent copy (cells only). Used to run many simulations from a
        ''' workbook loaded once.
        ''' </summary>
        Public Function Clone() As Workbook
            Dim copy As New Workbook(Directory, _manifest)
            copy._externals = _externals
            For Each ws In _sheets
                Dim c = ws.Clone()
                copy._sheets.Add(c)
                copy._files(c) = _files(ws)
                copy._byName(c.Name) = c
                Dim byCode As Worksheet = Nothing
                If _byCodeName.TryGetValue(ws.CodeName, byCode) AndAlso byCode Is ws Then copy._byCodeName(c.CodeName) = c
                If ws Is ActiveSheet Then copy.ActiveSheet = c
            Next
            Return copy
        End Function

        ' ------------------------------------------------------------------ load

        Public Shared Function Load(directory As String) As Workbook
            Dim manifestPath = System.IO.Path.Combine(directory, "manifest.json")
            If Not File.Exists(manifestPath) Then
                Throw New FileNotFoundException($"No manifest.json in {directory}", manifestPath)
            End If
            Dim manifest = JsonNode.Parse(File.ReadAllText(manifestPath)).AsObject()
            Dim book As New Workbook(directory, manifest)

            Dim limits = manifest("limits")
            Dim maxRows = If(limits?("maxRows")?.GetValue(Of Integer)(), 65536)
            Dim maxCols = If(limits?("maxCols")?.GetValue(Of Integer)(), 256)

            For Each node In manifest("sheets").AsArray()
                Dim name = node("name").GetValue(Of String)()
                Dim codeName = node("codeName")?.GetValue(Of String)()
                Dim file = node("file").GetValue(Of String)()
                Dim ws As New Worksheet(name, If(codeName, name), maxRows, maxCols)
                ReadGrid(ws, System.IO.Path.Combine(directory, file))
                book._sheets.Add(ws)
                book._files(ws) = file
                If codeName IsNot Nothing Then book._byCodeName(codeName) = ws
                book._byName(name) = ws
            Next

            Dim externals = manifest("externalWorkbooks")
            If externals IsNot Nothing Then
                For Each node In externals.AsArray()
                    Dim file = node("file").GetValue(Of String)().Replace("\"c, "/"c)
                    Dim target = System.IO.Path.GetFullPath(System.IO.Path.Combine(directory, node("dir").GetValue(Of String)()))
                    book._externals(System.IO.Path.GetFileName(file)) = target
                Next
            End If

            Dim active = manifest("activeSheet")?.GetValue(Of String)()
            book.ActiveSheet = If(active IsNot Nothing AndAlso book.HasSheet(active), book.Sheet(active), book._sheets.FirstOrDefault())
            Return book
        End Function

        Private Shared Sub ReadGrid(ws As Worksheet, file As String)
            Dim row = 0
            For Each fields In Csv.ReadRecords(file)
                row += 1
                For c = 0 To fields.Count - 1
                    Dim v = DecodeCell(fields(c))
                    If Not v.IsEmpty Then ws.StoreCell(row, c + 1, v)
                Next
            Next
        End Sub

        Public Shared Function DecodeCell(field As String) As VbaValue
            If field.Length = 0 Then Return VbaValue.Empty
            If field(0) = "'"c Then Return VbaValue.FromText(field.Substring(1))
            If field = "TRUE" Then Return VbaValue.FromBoolean(True)
            If field = "FALSE" Then Return VbaValue.FromBoolean(False)
            If CellErrors.Contains(field) Then Return VbaValue.FromError(field)
            Dim d As Double
            If Double.TryParse(field, NumberStyles.Float, CultureInfo.InvariantCulture, d) Then Return VbaValue.FromNumber(d)
            Return VbaValue.FromText(field)
        End Function

        Public Shared Function EncodeCell(value As VbaValue) As String
            Select Case value.Kind
                Case VbaKind.Empty
                    Return ""
                Case VbaKind.Number
                    Dim d = value.RawNumber
                    If d = Math.Truncate(d) AndAlso Math.Abs(d) < 1.0E+15 Then Return CLng(d).ToString(CultureInfo.InvariantCulture)
                    Return d.ToString("R", CultureInfo.InvariantCulture)
                Case VbaKind.Boolean
                    Return If(value.ToBoolean(), "TRUE", "FALSE")
                Case VbaKind.Error
                    Return value.RawText
                Case Else
                    Dim t = value.RawText
                    Dim d As Double
                    If t.StartsWith("'"c) OrElse t = "TRUE" OrElse t = "FALSE" OrElse CellErrors.Contains(t) OrElse
                       Double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, d) Then
                        Return "'" & t
                    End If
                    Return t
            End Select
        End Function

        ' ------------------------------------------------------------------ save

        ''' <summary>
        ''' Writes the whole workbook (manifest + every sheet) to
        ''' <paramref name="outputDirectory"/>, so that the output can be used as the
        ''' input of another run.
        ''' </summary>
        Public Sub Save(outputDirectory As String)
            System.IO.Directory.CreateDirectory(outputDirectory)
            For Each ws In _sheets
                Dim target = System.IO.Path.Combine(outputDirectory, _files(ws))
                System.IO.Directory.CreateDirectory(System.IO.Path.GetDirectoryName(target))
                WriteGrid(ws, target)
            Next
            Dim manifest = _manifest.DeepClone().AsObject()
            If ActiveSheet IsNot Nothing Then manifest("activeSheet") = ActiveSheet.CodeName
            If _externals.Count > 0 Then
                ' absolute paths, so that the saved workbook still finds its external workbooks
                Dim list As New JsonArray()
                For Each kv In _externals
                    list.Add(New JsonObject From {{"file", kv.Key}, {"dir", kv.Value}})
                Next
                manifest("externalWorkbooks") = list
            End If
            File.WriteAllText(System.IO.Path.Combine(outputDirectory, "manifest.json"),
                              manifest.ToJsonString(New JsonSerializerOptions With {.WriteIndented = True}) & vbLf)
        End Sub

        Private Shared Sub WriteGrid(ws As Worksheet, file As String)
            Dim extent = ws.UsedExtent()
            Using writer As New StreamWriter(file, False, New UTF8Encoding(False))
                writer.NewLine = vbLf
                Dim fields As New List(Of String)()
                For r = 1 To extent.Rows
                    fields.Clear()
                    For c = 1 To extent.Columns
                        fields.Add(EncodeCell(ws.GetCell(r, c)))
                    Next
                    While fields.Count > 0 AndAlso fields(fields.Count - 1).Length = 0
                        fields.RemoveAt(fields.Count - 1)
                    End While
                    writer.WriteLine(Csv.FormatRecord(fields))
                Next
            End Using
        End Sub

    End Class

    ''' <summary>Minimal RFC 4180 CSV reader/writer.</summary>
    Public Module Csv

        Public Iterator Function ReadRecords(file As String) As IEnumerable(Of List(Of String))
            Dim text = System.IO.File.ReadAllText(file, Encoding.UTF8)
            Dim fields As New List(Of String)()
            Dim field As New StringBuilder()
            Dim inQuotes = False
            Dim i = 0
            Dim atRecordStart = True
            While i < text.Length
                Dim ch = text(i)
                If inQuotes Then
                    If ch = """"c Then
                        If i + 1 < text.Length AndAlso text(i + 1) = """"c Then
                            field.Append(""""c)
                            i += 1
                        Else
                            inQuotes = False
                        End If
                    Else
                        field.Append(ch)
                    End If
                Else
                    Select Case ch
                        Case """"c
                            inQuotes = True
                            atRecordStart = False
                        Case ","c
                            fields.Add(field.ToString())
                            field.Clear()
                            atRecordStart = False
                        Case ControlChars.Cr
                            ' ignored (CRLF)
                        Case ControlChars.Lf
                            fields.Add(field.ToString())
                            field.Clear()
                            If fields.Count = 1 AndAlso fields(0).Length = 0 AndAlso atRecordStart Then fields.Clear()
                            Yield fields
                            fields = New List(Of String)()
                            atRecordStart = True
                        Case Else
                            field.Append(ch)
                            atRecordStart = False
                    End Select
                End If
                i += 1
            End While
            If field.Length > 0 OrElse fields.Count > 0 Then
                fields.Add(field.ToString())
                Yield fields
            End If
        End Function

        Public Function FormatRecord(fields As IEnumerable(Of String)) As String
            Return String.Join(",", fields.Select(AddressOf Quote))
        End Function

        Private Function Quote(field As String) As String
            If field.IndexOfAny({","c, """"c, ControlChars.Cr, ControlChars.Lf}) >= 0 OrElse
               (field.Length > 0 AndAlso (Char.IsWhiteSpace(field(0)) OrElse Char.IsWhiteSpace(field(field.Length - 1)))) Then
                Return """" & field.Replace("""", """""") & """"
            End If
            Return field
        End Function

    End Module

End Namespace
