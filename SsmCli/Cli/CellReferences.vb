Option Strict On
Option Explicit On

Imports System.Globalization
Imports Ssm.Vba

Namespace Cli

    ''' <summary>
    ''' Resolves the cell references accepted on the command line and in batch plans:
    ''' <list type="bullet">
    ''' <item><c>Sheet!A1</c>: a cell of the sheet with that tab name or VBA code name;</item>
    ''' <item><c>Sheet:NAME</c>: a named parameter, i.e. the cell in column B next to
    ''' the label <c>NAME =</c> or <c>NAME:</c> in column A (layout of the Run, Crops
    ''' and Soils sheets). Names are matched case-insensitively.</item>
    ''' </list>
    ''' </summary>
    Public Module CellReferences

        Public Structure CellRef
            Public Sheet As Worksheet
            Public Row As Integer
            Public Column As Integer

            Public ReadOnly Property Address As String
                Get
                    Return Worksheet.ColumnLetters(Column) & Row.ToString(CultureInfo.InvariantCulture)
                End Get
            End Property
        End Structure

        Public Structure NamedParameter
            Public Name As String
            Public Row As Integer
            Public Column As Integer
        End Structure

        Public Function FindSheet(book As Workbook, name As String) As Worksheet
            If Not book.HasSheet(name) Then
                Throw New CliException($"unknown sheet '{name}' in {book.Slug} (sheets: " &
                                       String.Join(", ", book.Sheets.Select(Function(s) If(s.CodeName = s.Name, s.Name, $"{s.Name}/{s.CodeName}"))) & ")")
            End If
            Return book.Sheet(name)
        End Function

        Public Function Resolve(book As Workbook, reference As String) As CellRef
            Dim bang = reference.IndexOf("!"c)
            Dim colon = reference.IndexOf(":"c)
            If bang > 0 Then
                Dim ws = FindSheet(book, reference.Substring(0, bang).Trim())
                Dim address = reference.Substring(bang + 1).Trim()
                Try
                    Dim rc = ws.ParseAddress(address)
                    Return New CellRef With {.Sheet = ws, .Row = rc.Row, .Column = rc.Column}
                Catch ex As VbaRuntimeError
                    Throw New CliException($"invalid cell address '{address}' in '{reference}'")
                End Try
            End If
            If colon > 0 Then
                Dim ws = FindSheet(book, reference.Substring(0, colon).Trim())
                Dim name = reference.Substring(colon + 1).Trim()
                Dim matches = NamedParameters(ws).Where(Function(p) String.Equals(p.Name, name, StringComparison.OrdinalIgnoreCase)).ToList()
                If matches.Count = 0 Then
                    Throw New CliException($"no parameter '{name}' in sheet {ws.Name} of {book.Slug} (see 'ssm params {book.Slug} --sheet {ws.Name}')")
                End If
                If matches.Count > 1 Then
                    Throw New CliException($"parameter '{name}' is ambiguous in sheet {ws.Name} (rows {String.Join(", ", matches.Select(Function(m) m.Row))}); use a cell address")
                End If
                Return New CellRef With {.Sheet = ws, .Row = matches(0).Row, .Column = matches(0).Column}
            End If
            Throw New CliException($"'{reference}' is not a cell reference (expected Sheet!A1 or Sheet:NAME)")
        End Function

        ''' <summary>Labels in column A ending with '=' or ':' with a value in column B.</summary>
        Public Function NamedParameters(ws As Worksheet) As List(Of NamedParameter)
            Dim result As New List(Of NamedParameter)()
            Dim rows = ws.UsedExtent().Rows
            For r = 1 To rows
                Dim label = ws.GetCell(r, 1)
                If label.Kind <> VbaKind.Text Then Continue For
                Dim text = label.ToString().Trim()
                If Not (text.EndsWith("="c) OrElse text.EndsWith(":"c)) Then Continue For
                Dim name = text.TrimEnd("="c, ":"c, " "c)
                If name.Length = 0 OrElse ws.GetCell(r, 2).IsEmpty Then Continue For
                result.Add(New NamedParameter With {.Name = name, .Row = r, .Column = 2})
            Next
            Return result
        End Function

        ''' <summary>Applies <c>REFERENCE=VALUE</c> (value encoded like in the sheet CSV files).</summary>
        Public Sub ApplyAssignment(book As Workbook, assignment As String)
            Dim eq = assignment.IndexOf("="c)
            If eq <= 0 Then Throw New CliException($"expected REFERENCE=VALUE, got '{assignment}'")
            ApplyValue(book, assignment.Substring(0, eq), assignment.Substring(eq + 1))
        End Sub

        Public Sub ApplyValue(book As Workbook, reference As String, value As String)
            Dim cell = Resolve(book, reference)
            cell.Sheet.StoreCell(cell.Row, cell.Column, Workbook.DecodeCell(value.Trim()))
        End Sub

        ''' <summary>
        ''' Label of a cell: the nearest text on its left, or else the text just
        ''' on its right (layout '937.45 | &lt; CTT, time-step = 24 h').
        ''' </summary>
        Public Function LabelOf(ws As Worksheet, row As Integer, column As Integer) As String
            For col = column - 1 To 1 Step -1
                Dim v = ws.GetCell(row, col)
                If v.Kind = VbaKind.Text Then Return v.ToString().Trim()
                If Not v.IsEmpty Then Exit For
            Next
            Dim right = ws.GetCell(row, column + 1)
            If right.Kind = VbaKind.Text Then Return right.ToString().Trim().TrimStart("<"c).Trim()
            Return ""
        End Function

    End Module

End Namespace
