Option Strict On
Option Explicit On

Namespace Vba

    ''' <summary>
    ''' A VBA run-time error (Err.Number / Err.Description). The VBA macros have
    ''' no error handler, so any such error stops the macro, like the
    ''' "Run-time error" dialog in Excel.
    ''' </summary>
    Public Class VbaRuntimeError
        Inherits Exception

        Public ReadOnly Property Number As Integer

        Public Sub New(number As Integer, description As String)
            MyBase.New($"Run-time error '{number}': {description}")
            Me.Number = number
        End Sub

        Public Shared Function InvalidProcedureCall() As VbaRuntimeError
            Return New VbaRuntimeError(5, "Invalid procedure call or argument")
        End Function

        Public Shared Function Overflow() As VbaRuntimeError
            Return New VbaRuntimeError(6, "Overflow")
        End Function

        Public Shared Function SubscriptOutOfRange() As VbaRuntimeError
            Return New VbaRuntimeError(9, "Subscript out of range")
        End Function

        Public Shared Function DivisionByZero() As VbaRuntimeError
            Return New VbaRuntimeError(11, "Division by zero")
        End Function

        Public Shared Function TypeMismatch() As VbaRuntimeError
            Return New VbaRuntimeError(13, "Type mismatch")
        End Function

        Public Shared Function ApplicationDefined(detail As String) As VbaRuntimeError
            Return New VbaRuntimeError(1004, "Application-defined or object-defined error (" & detail & ")")
        End Function
    End Class

    ''' <summary>
    ''' Raised by converted code for <c>Exit Sub</c> executed inside a GoSub
    ''' block: in VBA it leaves the whole procedure, not only the block.
    ''' </summary>
    Public NotInheritable Class VbaExitProcedure
        Inherits Exception
    End Class

End Namespace
