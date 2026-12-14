Option Strict On
Option Explicit On

Namespace Vba

    ''' <summary>A runnable macro (public parameterless Sub) of a converted workbook.</summary>
    Public NotInheritable Class MacroInfo

        Public ReadOnly Property Slug As String
        Public ReadOnly Property ModuleName As String
        Public ReadOnly Property Name As String
        Private ReadOnly _invoke As Action(Of Workbook)

        Public Sub New(slug As String, moduleName As String, name As String, invoke As Action(Of Workbook))
            Me.Slug = slug
            Me.ModuleName = moduleName
            Me.Name = name
            _invoke = invoke
        End Sub

        Public Sub Invoke(book As Workbook)
            _invoke(book)
        End Sub

        Public Overrides Function ToString() As String
            Return $"slug {Slug}: {ModuleName}.{Name}"
        End Function

    End Class

End Namespace
