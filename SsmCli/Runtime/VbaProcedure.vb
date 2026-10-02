Option Strict On
Option Explicit On

Namespace Vba

    ''' <summary>
    ''' Base class of a converted VBA module: holds the workbook the macros
    ''' operate on.
    ''' </summary>
    Public MustInherit Class VbaModule

        Public ReadOnly Property Book As Workbook

        Protected Sub New(book As Workbook)
            Me.Book = book
        End Sub

    End Class

    ''' <summary>
    ''' Base class of a converted VBA procedure. Each call of a procedure runs in
    ''' a new frame, whose fields are the procedure's local variables; this
    ''' reproduces VBA local-variable lifetime while allowing GoSub blocks to be
    ''' converted to methods sharing those variables.
    '''
    ''' Also provides the VBA built-in functions used by the macros, with VBA
    ''' error semantics.
    ''' </summary>
    Public MustInherit Class VbaProcedure

        Protected ReadOnly VbaBook As Workbook

        Protected Sub New(book As Workbook)
            VbaBook = book
        End Sub

        ''' <summary>ActiveSheet: active sheet of the active workbook.</summary>
        Protected ReadOnly Property VbaActiveSheet As Worksheet
            Get
                Dim book = VbaActiveWorkbook
                If book.ActiveSheet Is Nothing Then Throw New VbaRuntimeError(91, "Object variable not set (no active sheet)")
                Return book.ActiveSheet
            End Get
        End Property

        Protected ReadOnly Property VbaThisWorkbook As Workbook
            Get
                Return VbaBook
            End Get
        End Property

        ''' <summary>ActiveWorkbook: changes when the macro opens another workbook.</summary>
        Protected ReadOnly Property VbaActiveWorkbook As Workbook
            Get
                Return VbaBook.Session.ActiveWorkbook
            End Get
        End Property

        Protected ReadOnly Property VbaApplication As VbaApplication
            Get
                Return VbaBook.Session.Application
            End Get
        End Property

        Protected ReadOnly Property VbaWorksheetFunction As VbaWorksheetFunction
            Get
                Return VbaBook.Session.Application.WorksheetFunction
            End Get
        End Property

        Protected ReadOnly Property VbaWorkbooks As VbaWorkbooks
            Get
                Return VbaBook.Session.Workbooks
            End Get
        End Property

        Protected Function VbaSheet(codeName As String) As Worksheet
            Return VbaBook.Sheet(codeName)
        End Function

        ' ------------------------------------------------------------------ VBA math

        Protected Shared Function Sin(x As VbaValue) As VbaValue
            Return VbaValue.FromNumber(Math.Sin(x.ToDouble()))
        End Function

        Protected Shared Function Cos(x As VbaValue) As VbaValue
            Return VbaValue.FromNumber(Math.Cos(x.ToDouble()))
        End Function

        Protected Shared Function Tan(x As VbaValue) As VbaValue
            Return VbaValue.FromNumber(Math.Tan(x.ToDouble()))
        End Function

        Protected Shared Function Atn(x As VbaValue) As VbaValue
            Return VbaValue.FromNumber(Math.Atan(x.ToDouble()))
        End Function

        Protected Shared Function Sqr(x As VbaValue) As VbaValue
            Dim d = x.ToDouble()
            If d < 0 Then Throw VbaRuntimeError.InvalidProcedureCall()
            Return VbaValue.FromNumber(Math.Sqrt(d))
        End Function

        Protected Shared Function Exp(x As VbaValue) As VbaValue
            Return VbaValue.FromNumber(Math.Exp(x.ToDouble()))
        End Function

        Protected Shared Function Log(x As VbaValue) As VbaValue
            Dim d = x.ToDouble()
            If d <= 0 Then Throw VbaRuntimeError.InvalidProcedureCall()
            Return VbaValue.FromNumber(Math.Log(d))
        End Function

        Protected Shared Function Abs(x As VbaValue) As VbaValue
            If x.IsEmpty Then Return 0
            Return VbaValue.FromNumber(Math.Abs(x.ToDouble()))
        End Function

        Protected Shared Function Sgn(x As VbaValue) As VbaValue
            Return Math.Sign(x.ToDouble())
        End Function

        Protected Shared Function Int(x As VbaValue) As VbaValue
            Return VbaValue.FromNumber(Math.Floor(x.ToDouble()))
        End Function

        ' ------------------------------------------------------------------ VBA text and conversion

        Protected Shared Function UCase(x As VbaValue) As VbaValue
            Return x.ToString().ToUpperInvariant()
        End Function

        Protected Shared Function LCase(x As VbaValue) As VbaValue
            Return x.ToString().ToLowerInvariant()
        End Function

        Protected Shared Function Trim(x As VbaValue) As VbaValue
            Return x.ToString().Trim(" "c)
        End Function

        Protected Shared Function LTrim(x As VbaValue) As VbaValue
            Return x.ToString().TrimStart(" "c)
        End Function

        Protected Shared Function RTrim(x As VbaValue) As VbaValue
            Return x.ToString().TrimEnd(" "c)
        End Function

        Protected Shared Function Len(x As VbaValue) As VbaValue
            Return x.ToString().Length
        End Function

        Protected Shared Function Left(x As VbaValue, length As VbaValue) As VbaValue
            Dim s = x.ToString()
            Dim n = length.ToInt32()
            If n < 0 Then Throw VbaRuntimeError.InvalidProcedureCall()
            Return s.Substring(0, Math.Min(n, s.Length))
        End Function

        Protected Shared Function Right(x As VbaValue, length As VbaValue) As VbaValue
            Dim s = x.ToString()
            Dim n = length.ToInt32()
            If n < 0 Then Throw VbaRuntimeError.InvalidProcedureCall()
            Return s.Substring(s.Length - Math.Min(n, s.Length))
        End Function

        Protected Shared Function Mid(x As VbaValue, start As VbaValue, Optional length As Object = Nothing) As VbaValue
            Dim s = x.ToString()
            Dim i = start.ToInt32()
            If i < 1 Then Throw VbaRuntimeError.InvalidProcedureCall()
            If i > s.Length Then Return ""
            Dim n = If(length Is Nothing, s.Length, CType(length, VbaValue).ToInt32())
            If n < 0 Then Throw VbaRuntimeError.InvalidProcedureCall()
            Return s.Substring(i - 1, Math.Min(n, s.Length - i + 1))
        End Function

        ''' <summary>InStr(string, search) (binary comparison): 1-based position, 0 if absent.</summary>
        Protected Shared Function InStr(x As VbaValue, search As VbaValue) As VbaValue
            Return x.ToString().IndexOf(search.ToString(), StringComparison.Ordinal) + 1
        End Function

        Protected Shared Function [CStr](x As VbaValue) As VbaValue
            Return x.ToString()
        End Function

        Protected Shared Function [CDbl](x As VbaValue) As VbaValue
            Return x.ToDouble()
        End Function

        Protected Shared Function [CLng](x As VbaValue) As VbaValue
            Return x.ToLong()
        End Function

        Protected Shared Function [CInt](x As VbaValue) As VbaValue
            Dim n = x.ToLong()
            If n < Short.MinValue OrElse n > Short.MaxValue Then Throw VbaRuntimeError.Overflow()
            Return n
        End Function

        ''' <summary>Val: leading number of a string, 0 when there is none.</summary>
        Protected Shared Function Val(x As VbaValue) As VbaValue
            Dim m = Text.RegularExpressions.Regex.Match(x.ToString().TrimStart(), "^[+-]?(\d+\.?\d*|\.\d+)([eEdD][+-]?\d+)?")
            If Not m.Success Then Return 0
            Return Double.Parse(m.Value.Replace("d"c, "e"c).Replace("D"c, "E"c), Globalization.CultureInfo.InvariantCulture)
        End Function

        Protected Shared Function IsEmpty(x As VbaValue) As VbaValue
            Return x.IsEmpty
        End Function

        Protected Shared Function IsNumeric(x As VbaValue) As VbaValue
            If x.Kind = VbaKind.Number OrElse x.Kind = VbaKind.Empty OrElse x.Kind = VbaKind.Boolean Then Return True
            If x.Kind <> VbaKind.Text Then Return False
            Dim d As Double
            Return Double.TryParse(x.ToString().Trim(), Globalization.NumberStyles.Float, Globalization.CultureInfo.InvariantCulture, d)
        End Function

        ' ------------------------------------------------------------------

        Protected Shared Function Fix(x As VbaValue) As VbaValue
            Return VbaValue.FromNumber(Math.Truncate(x.ToDouble()))
        End Function


    End Class

End Namespace
