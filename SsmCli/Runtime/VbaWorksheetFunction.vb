Option Strict On
Option Explicit On

Namespace Vba

    ''' <summary>
    ''' WorksheetFunction members used by the macros. The arguments come from
    ''' cells: as for a range argument in Excel, empty cells, text and Booleans
    ''' are ignored by Max, Min, Sum and Average.
    ''' </summary>
    Public NotInheritable Class VbaWorksheetFunction

        Private Shared Function Numbers(values As VbaValue()) As List(Of Double)
            Dim result As New List(Of Double)()
            For Each v In values
                Select Case v.Kind
                    Case VbaKind.Number
                        result.Add(v.ToDouble())
                    Case VbaKind.Error
                        Throw VbaRuntimeError.ApplicationDefined("WorksheetFunction: error value in the arguments")
                End Select
            Next
            Return result
        End Function

        Public Function Max(ParamArray values As VbaValue()) As VbaValue
            Dim n = Numbers(values)
            Return If(n.Count = 0, 0.0, n.Max())
        End Function

        Public Function Min(ParamArray values As VbaValue()) As VbaValue
            Dim n = Numbers(values)
            Return If(n.Count = 0, 0.0, n.Min())
        End Function

        Public Function Sum(ParamArray values As VbaValue()) As VbaValue
            Return Numbers(values).Sum()
        End Function

        Public Function Average(ParamArray values As VbaValue()) As VbaValue
            Dim n = Numbers(values)
            If n.Count = 0 Then Throw VbaRuntimeError.ApplicationDefined("Unable to get the Average property of the WorksheetFunction class")
            Return n.Average()
        End Function

        ''' <summary>Natural logarithm (Excel LN); error 1004 for x &lt;= 0.</summary>
        Public Function Ln(value As VbaValue) As VbaValue
            Dim x = value.ToDouble()
            If x <= 0 Then Throw VbaRuntimeError.ApplicationDefined("Unable to get the Ln property of the WorksheetFunction class")
            Return Math.Log(x)
        End Function

    End Class

End Namespace
