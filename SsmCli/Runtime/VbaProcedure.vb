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

        Protected ReadOnly Property VbaActiveSheet As Worksheet
            Get
                If VbaBook.ActiveSheet Is Nothing Then Throw New VbaRuntimeError(91, "Object variable not set (no active sheet)")
                Return VbaBook.ActiveSheet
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

        Protected Shared Function Fix(x As VbaValue) As VbaValue
            Return VbaValue.FromNumber(Math.Truncate(x.ToDouble()))
        End Function


    End Class

End Namespace
