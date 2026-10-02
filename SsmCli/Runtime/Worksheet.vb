Option Strict On
Option Explicit On

Imports System.Text.RegularExpressions

Namespace Vba

    ''' <summary>
    ''' In-memory worksheet exposing the Excel object-model members used by the
    ''' macros: <c>Range("A1")</c> (also written <c>[A1]</c>) and <c>Cells(row, col)</c>.
    ''' Only single-cell ranges are supported.
    ''' </summary>
    Public NotInheritable Class Worksheet

        Private Shared ReadOnly AddressPattern As New Regex("^\$?([A-Za-z]{1,3})\$?([0-9]{1,7})$", RegexOptions.Compiled)

        Private ReadOnly _cells As New Dictionary(Of Long, VbaValue)()
        Private ReadOnly _written As New List(Of Long)()
        Private ReadOnly _writtenSet As New HashSet(Of Long)()

        Public ReadOnly Property Name As String
        Public ReadOnly Property CodeName As String
        Public ReadOnly Property MaxRows As Integer
        Public ReadOnly Property MaxColumns As Integer

        Public Sub New(name As String, codeName As String, maxRows As Integer, maxColumns As Integer)
            Me.Name = name
            Me.CodeName = codeName
            Me.MaxRows = maxRows
            Me.MaxColumns = maxColumns
        End Sub

        Private Shared Function Key(row As Integer, column As Integer) As Long
            Return (CLng(row) << 20) Or column
        End Function

        Private Sub CheckBounds(row As Integer, column As Integer, what As String)
            If row < 1 OrElse row > MaxRows OrElse column < 1 OrElse column > MaxColumns Then
                Throw VbaRuntimeError.ApplicationDefined($"{CodeName}.{what}: cell R{row}C{column} is outside the sheet")
            End If
        End Sub

        ' ------------------------------------------------------------------ object model

        Public Property Cells(row As VbaValue, column As VbaValue) As VbaValue
            Get
                Dim r = row.ToInt32()
                Dim c = column.ToInt32()
                CheckBounds(r, c, "Cells")
                Return GetCell(r, c)
            End Get
            Set(value As VbaValue)
                Dim r = row.ToInt32()
                Dim c = column.ToInt32()
                CheckBounds(r, c, "Cells")
                SetCell(r, c, value)
            End Set
        End Property

        Public Property Range(address As VbaValue) As VbaValue
            Get
                Dim rc = ParseAddress(address.ToString())
                Return GetCell(rc.Row, rc.Column)
            End Get
            Set(value As VbaValue)
                Dim rc = ParseAddress(address.ToString())
                SetCell(rc.Row, rc.Column, value)
            End Set
        End Property

        ''' <summary>
        ''' Cells(r, c).Formula. The extracted cells hold values only: the formula
        ''' of a constant is its text, as in Excel.
        ''' </summary>
        Public Property CellsFormula(row As VbaValue, column As VbaValue) As VbaValue
            Get
                Return AsFormula(Cells(row, column))
            End Get
            Set(value As VbaValue)
                Cells(row, column) = value
            End Set
        End Property

        Public Property RangeFormula(address As VbaValue) As VbaValue
            Get
                Return AsFormula(Range(address))
            End Get
            Set(value As VbaValue)
                Range(address) = value
            End Set
        End Property

        Private Shared Function AsFormula(value As VbaValue) As VbaValue
            Select Case value.Kind
                Case VbaKind.Empty
                    Return VbaValue.FromText("")
                Case VbaKind.Boolean
                    Return VbaValue.FromText(If(value.ToBoolean(), "TRUE", "FALSE"))
                Case VbaKind.Error
                    Return VbaValue.FromText(value.RawText)
                Case Else
                    Return VbaValue.FromText(value.ToString())
            End Select
        End Function

        ''' <summary>
        ''' Range(Cells(r1, c1), Cells(r2, c2)): writing a value fills the whole
        ''' block, as Excel does; reading is only supported for a single cell.
        ''' </summary>
        Public Property CellsBlock(row1 As VbaValue, column1 As VbaValue, row2 As VbaValue, column2 As VbaValue) As VbaValue
            Get
                Dim r1 = row1.ToInt32(), c1 = column1.ToInt32(), r2 = row2.ToInt32(), c2 = column2.ToInt32()
                If r1 <> r2 OrElse c1 <> c2 Then
                    Throw VbaRuntimeError.ApplicationDefined($"{CodeName}.Range: reading a block of several cells is not supported")
                End If
                Return Cells(row1, column1)
            End Get
            Set(value As VbaValue)
                Dim r1 = row1.ToInt32(), c1 = column1.ToInt32(), r2 = row2.ToInt32(), c2 = column2.ToInt32()
                For r = Math.Min(r1, r2) To Math.Max(r1, r2)
                    For c = Math.Min(c1, c2) To Math.Max(c1, c2)
                        CheckBounds(r, c, "Range")
                        SetCell(r, c, value)
                    Next
                Next
            End Set
        End Property

        Public Function ParseAddress(address As String) As (Row As Integer, Column As Integer)
            Dim m = AddressPattern.Match(address.Trim())
            If Not m.Success Then
                Throw VbaRuntimeError.ApplicationDefined($"{CodeName}.Range(""{address}""): unsupported address (single cells only)")
            End If
            Dim column = 0
            For Each ch In m.Groups(1).Value.ToUpperInvariant()
                column = column * 26 + (AscW(ch) - AscW("A"c) + 1)
            Next
            Dim row = Integer.Parse(m.Groups(2).Value, Globalization.CultureInfo.InvariantCulture)
            CheckBounds(row, column, $"Range(""{address}"")")
            Return (row, column)
        End Function

        Public Shared Function ColumnLetters(column As Integer) As String
            Dim s = ""
            Dim c = column
            While c > 0
                Dim r = (c - 1) Mod 26
                s = ChrW(AscW("A"c) + r) & s
                c = (c - 1) \ 26
            End While
            Return s
        End Function

        ' ------------------------------------------------------------------ storage

        Public Function GetCell(row As Integer, column As Integer) As VbaValue
            Dim v As VbaValue = VbaValue.Empty
            If _cells.TryGetValue(Key(row, column), v) Then Return v
            Return VbaValue.Empty
        End Function

        ''' <summary>Value assignment as performed by Excel's Range.Value.</summary>
        Public Sub SetCell(row As Integer, column As Integer, value As VbaValue)
            Dim k = Key(row, column)
            If _writtenSet.Add(k) Then _written.Add(k)
            StoreCell(row, column, NormalizeForCell(value))
        End Sub

        ''' <summary>Stores a value without recording a macro write (used when loading).</summary>
        Public Sub StoreCell(row As Integer, column As Integer, value As VbaValue)
            Dim k = Key(row, column)
            If value.IsEmpty Then
                _cells.Remove(k)
            Else
                _cells(k) = value
            End If
        End Sub

        ''' <summary>
        ''' Excel converts strings that look like numbers to numbers, and an
        ''' empty string clears the cell. A leading apostrophe forces text.
        ''' </summary>
        Private Shared Function NormalizeForCell(value As VbaValue) As VbaValue
            If value.Kind <> VbaKind.Text Then Return value
            Dim text = value.RawText
            If text.Length = 0 Then Return VbaValue.Empty
            If text.StartsWith("'"c) Then Return VbaValue.FromText(text.Substring(1))
            Dim d As Double
            If Double.TryParse(text.Trim(), Globalization.NumberStyles.Float,
                               Globalization.CultureInfo.InvariantCulture, d) Then
                Return VbaValue.FromNumber(d)
            End If
            Return value
        End Function

        Public Function WasWritten(row As Integer, column As Integer) As Boolean
            Return _writtenSet.Contains(Key(row, column))
        End Function

        ''' <summary>Copy of the cells, without the record of macro writes.</summary>
        Public Function Clone() As Worksheet
            Dim copy As New Worksheet(Name, CodeName, MaxRows, MaxColumns)
            For Each kv In _cells
                copy._cells(kv.Key) = kv.Value
            Next
            Return copy
        End Function

        Public ReadOnly Property IsModified As Boolean
            Get
                Return _written.Count > 0
            End Get
        End Property

        ''' <summary>Cells written by the macro, in first-write order.</summary>
        Public Iterator Function WrittenCells() As IEnumerable(Of (Row As Integer, Column As Integer))
            For Each k In _written
                Yield (CInt(k >> 20), CInt(k And &HFFFFFL))
            Next
        End Function

        Public Function UsedExtent() As (Rows As Integer, Columns As Integer)
            Dim rows = 0
            Dim cols = 0
            For Each k In _cells.Keys
                rows = Math.Max(rows, CInt(k >> 20))
                cols = Math.Max(cols, CInt(k And &HFFFFFL))
            Next
            Return (rows, cols)
        End Function

    End Class

End Namespace
