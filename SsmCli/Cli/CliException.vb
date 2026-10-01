Option Strict On
Option Explicit On

Namespace Cli

    ''' <summary>A command-line usage or input error (exit code 1).</summary>
    Public NotInheritable Class CliException
        Inherits Exception

        Public Sub New(message As String)
            MyBase.New(message)
        End Sub

    End Class

End Namespace
