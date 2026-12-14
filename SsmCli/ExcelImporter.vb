Option Strict On
Option Explicit On

Imports System.Globalization
Imports System.IO
Imports System.IO.Compression
Imports System.Security.Cryptography
Imports System.Text
Imports System.Text.Json
Imports System.Text.Json.Nodes
Imports System.Xml.Linq
Imports Ssm.Cli
Imports Ssm.Vba

''' <summary>Read-only import of Open XML workbooks. Embedded VBA is ignored.</summary>
Public Module ExcelImporter
    Private ReadOnly Ns As XNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    Private ReadOnly RelNs As XNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    Private ReadOnly PkgRelNs As XNamespace = "http://schemas.openxmlformats.org/package/2006/relationships"

    Public Function Import(inputFile As String, model As String) As String
        Dim source = Path.GetFullPath(inputFile)
        Dim parent = Path.GetDirectoryName(source)
        Dim climate = Directory.EnumerateDirectories(parent).
            FirstOrDefault(Function(d) String.Equals(Path.GetFileName(d), "Climate", StringComparison.OrdinalIgnoreCase))
        If climate Is Nothing Then climate = Path.Combine(parent, "Climate")
        Dim inputs = New List(Of String) From {source}
        If Directory.Exists(climate) Then inputs.AddRange(Directory.EnumerateFiles(climate).Where(AddressOf IsOpenXml).OrderBy(Function(p) p))
        Dim fingerprint = String.Join(vbLf, inputs.Select(Function(p)
            Dim i = New FileInfo(p)
            Return $"{p}|{i.Length}|{i.LastWriteTimeUtc.Ticks}"
        End Function)) & vbLf & model
        Dim key = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(fingerprint))).Substring(0, 20).ToLowerInvariant()
        Dim root = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData)
        If String.IsNullOrEmpty(root) Then root = Path.GetTempPath()
        Dim target = Path.Combine(root, "ssm", "imports", Path.GetFileNameWithoutExtension(source) & "-" & key)
        If File.Exists(Path.Combine(target, "manifest.json")) Then Return target

        ' One staging directory per caller, not per process: a batch imports the
        ' same workbook from several threads at once, and a name shared by all of
        ' them had every thread extracting into the directory the winner was
        ' moving away (input_error "Could not find a part of the path ...").
        Dim staging = target & ".tmp-" & Guid.NewGuid().ToString("n").Substring(0, 12)
        Directory.CreateDirectory(staging)
        Dim externals As New JsonArray()
        Try
            ExtractBook(source, staging, model, False, externals)
            If Directory.Exists(climate) Then
                For Each weather In inputs.Skip(1)
                    Dim externalDir = Path.Combine(staging, "external", Path.GetFileNameWithoutExtension(weather))
                    Directory.CreateDirectory(externalDir)
                    ExtractBook(weather, externalDir, Path.GetFileNameWithoutExtension(weather), True, New JsonArray())
                    externals.Add(New JsonObject From {
                        {"file", Path.Combine("Climate", Path.GetFileName(weather)).Replace("\"c, "/"c)},
                        {"dir", Path.GetRelativePath(staging, externalDir).Replace("\"c, "/"c)}
                    })
                Next
            End If
            Dim manifestPath = Path.Combine(staging, "manifest.json")
            Dim manifest = JsonNode.Parse(File.ReadAllText(manifestPath)).AsObject()
            manifest("externalWorkbooks") = externals.DeepClone()
            File.WriteAllText(manifestPath, manifest.ToJsonString(New JsonSerializerOptions With {.WriteIndented = True}) & vbLf)
            Directory.CreateDirectory(Path.GetDirectoryName(target))
            ' A leftover without a manifest is an interrupted import: replace it.
            ' A complete one was published by another thread or process while we
            ' were extracting the same inputs, so keep theirs and drop ours --
            ' deleting it would pull the directory from under its readers.
            If Directory.Exists(target) AndAlso Not File.Exists(Path.Combine(target, "manifest.json")) Then
                Directory.Delete(target, True)
            End If
            Try
                Directory.Move(staging, target)
            Catch ex As IOException When File.Exists(Path.Combine(target, "manifest.json"))
                Directory.Delete(staging, True)
                Return target
            End Try
        Catch
            If Directory.Exists(staging) Then Directory.Delete(staging, True)
            Throw
        End Try
        Console.Error.WriteLine($"imported {source} -> {target} (model {model}; VBA ignored)")
        Return target
    End Function

    Private Function IsOpenXml(candidate As String) As Boolean
        Dim ext = Path.GetExtension(candidate).ToLowerInvariant()
        Return Not Path.GetFileName(candidate).StartsWith("~$", StringComparison.Ordinal) AndAlso
               (ext = ".xlsx" OrElse ext = ".xlsm")
    End Function

    Private Sub ExtractBook(source As String, target As String, slug As String, external As Boolean, externals As JsonArray)
        Using archive = ZipFile.OpenRead(source)
            Dim workbook = LoadXml(archive, "xl/workbook.xml")
            Dim rels = LoadXml(archive, "xl/_rels/workbook.xml.rels").Root.Elements(PkgRelNs + "Relationship").ToDictionary(
                Function(e) CStr(e.Attribute("Id")), Function(e) CStr(e.Attribute("Target")))
            Dim sharedStrings = ReadSharedStrings(archive)
            Dim sheetsDir = Path.Combine(target, "sheets")
            Directory.CreateDirectory(sheetsDir)
            Dim sheets As New JsonArray()
            Dim used As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
            For Each element In workbook.Root.Element(Ns + "sheets").Elements(Ns + "sheet")
                Dim name = CStr(element.Attribute("name"))
                Dim entryName = NormalizePart("xl", rels(CStr(element.Attribute(RelNs + "id"))))
                Dim sheet = LoadXml(archive, entryName)
                Dim codeName = CStr(sheet.Root.Element(Ns + "sheetPr")?.Attribute("codeName"))
                If String.IsNullOrEmpty(codeName) Then codeName = name
                Dim id = SafeName(name)
                While Not used.Add(id) : id &= "_" : End While
                Dim dimensions = WriteSheet(sheet, sharedStrings, Path.Combine(sheetsDir, id & ".csv"))
                sheets.Add(New JsonObject From {{"name", name}, {"codeName", codeName}, {"codeNameInferred", codeName = name},
                    {"file", $"sheets/{id}.csv"}, {"rows", dimensions.Item1}, {"cols", dimensions.Item2}})
            Next
            Dim active = workbook.Descendants(Ns + "workbookView").FirstOrDefault()?.Attribute("activeTab")?.Value
            Dim activeIndex As Integer = 0
            If active IsNot Nothing Then Integer.TryParse(active, activeIndex)
            Dim activeName = If(sheets.Count > activeIndex, sheets(activeIndex)("codeName").GetValue(Of String)(), Nothing)
            Dim info = New FileInfo(source)
            Dim manifest As New JsonObject From {
                {"source", source}, {"sourceSize", info.Length}, {"sourceMtimeUtc", info.LastWriteTimeUtc.ToString("o")},
                {"slug", slug}, {"model", slug}, {"external", external}, {"importer", "ssm-openxml-v1"},
                {"activeSheet", activeName}, {"limits", New JsonObject From {{"maxRows", 1048576}, {"maxCols", 16384}}},
                {"sheets", sheets}, {"externalWorkbooks", externals}, {"warnings", New JsonArray()}
            }
            File.WriteAllText(Path.Combine(target, "manifest.json"), manifest.ToJsonString(New JsonSerializerOptions With {.WriteIndented = True}) & vbLf)
        End Using
    End Sub

    Private Function LoadXml(archive As ZipArchive, name As String) As XDocument
        Dim entry = archive.GetEntry(name)
        If entry Is Nothing Then Throw New CliException($"invalid Excel file: missing {name}")
        Using stream = entry.Open() : Return XDocument.Load(stream) : End Using
    End Function

    Private Function NormalizePart(baseDir As String, target As String) As String
        target = target.Replace("\"c, "/"c)
        If target.StartsWith("/"c) Then Return target.TrimStart("/"c)
        Dim parts As New List(Of String)(baseDir.Split("/"c))
        For Each part In target.Split("/"c)
            If part = ".." Then
                parts.RemoveAt(parts.Count - 1)
            ElseIf part <> "." Then
                parts.Add(part)
            End If
        Next
        Return String.Join("/", parts)
    End Function

    Private Function ReadSharedStrings(archive As ZipArchive) As List(Of String)
        Dim entry = archive.GetEntry("xl/sharedStrings.xml")
        If entry Is Nothing Then Return New List(Of String)()
        Using stream = entry.Open()
            Return XDocument.Load(stream).Root.Elements(Ns + "si").Select(Function(si) String.Concat(si.Descendants(Ns + "t").Select(Function(t) t.Value))).ToList()
        End Using
    End Function

    Private Function WriteSheet(doc As XDocument, sharedStrings As List(Of String), outputFile As String) As (Integer, Integer)
        Dim rows As New SortedDictionary(Of Integer, SortedDictionary(Of Integer, String))()
        Dim maxCol = 0
        For Each cell In doc.Descendants(Ns + "c")
            Dim address = CStr(cell.Attribute("r"))
            Dim row As Integer, col As Integer
            ParseAddress(address, row, col)
            Dim kind = CStr(cell.Attribute("t"))
            Dim raw = cell.Element(Ns + "v")?.Value
            Dim value = ""
            If kind = "inlineStr" Then
                value = String.Concat(cell.Descendants(Ns + "t").Select(Function(t) t.Value))
            ElseIf raw IsNot Nothing Then
                Select Case kind
                    Case "s" : value = sharedStrings(Integer.Parse(raw, CultureInfo.InvariantCulture))
                    Case "b" : value = If(raw = "1", "TRUE", "FALSE")
                    Case "e" : value = raw
                    Case Else : value = raw
                End Select
            End If
            If value.Length > 0 Then
                If Not rows.ContainsKey(row) Then rows(row) = New SortedDictionary(Of Integer, String)()
                rows(row)(col) = EncodeText(value, kind)
                maxCol = Math.Max(maxCol, col)
            End If
        Next
        Dim maxRow = If(rows.Count = 0, 0, rows.Keys.Max())
        Using writer As New StreamWriter(outputFile, False, New UTF8Encoding(False))
            writer.NewLine = vbLf
            For r = 1 To maxRow
                Dim fields As New List(Of String)()
                For c = 1 To maxCol
                    Dim value = ""
                    If rows.ContainsKey(r) AndAlso rows(r).ContainsKey(c) Then value = rows(r)(c)
                    fields.Add(value)
                Next
                While fields.Count > 0 AndAlso fields.Last().Length = 0 : fields.RemoveAt(fields.Count - 1) : End While
                writer.WriteLine(Csv.FormatRecord(fields))
            Next
        End Using
        Return (maxRow, maxCol)
    End Function

    Private Function EncodeText(value As String, kind As String) As String
        If kind Is Nothing OrElse kind = "n" OrElse kind = "b" OrElse kind = "e" Then Return value
        Dim number As Double
        If value.StartsWith("'") OrElse value = "TRUE" OrElse value = "FALSE" OrElse Double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, number) Then Return "'" & value
        Return value
    End Function

    Private Sub ParseAddress(address As String, ByRef row As Integer, ByRef col As Integer)
        col = 0 : Dim i = 0
        While i < address.Length AndAlso Char.IsLetter(address(i))
            col = col * 26 + Asc(Char.ToUpperInvariant(address(i))) - Asc("A"c) + 1 : i += 1
        End While
        row = Integer.Parse(address.Substring(i), CultureInfo.InvariantCulture)
    End Sub

    Private Function SafeName(name As String) As String
        Dim chars = name.Select(Function(c) If(Char.IsLetterOrDigit(c) OrElse c = "_"c OrElse c = "-"c, c, "_"c)).ToArray()
        Return New String(chars).Trim("_"c)
    End Function
End Module
