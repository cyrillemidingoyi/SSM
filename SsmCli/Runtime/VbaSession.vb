Option Strict On
Option Explicit On

Imports System.Collections.Concurrent
Imports System.IO

Namespace Vba

    ''' <summary>
    ''' State of one macro execution, like the Excel application seen by the
    ''' macro: the workbook holding the macro (ThisWorkbook), the active
    ''' workbook, and the workbooks it opens with Workbooks.Open.
    ''' </summary>
    Public NotInheritable Class VbaSession

        Public ReadOnly Property ThisWorkbook As Workbook
        Public Property ActiveWorkbook As Workbook
        Public ReadOnly Property Application As New VbaApplication()
        Public ReadOnly Property Workbooks As VbaWorkbooks

        Public Sub New(thisWorkbook As Workbook)
            Me.ThisWorkbook = thisWorkbook
            ActiveWorkbook = thisWorkbook
            Workbooks = New VbaWorkbooks(Me)
        End Sub

        Friend Sub Closed(book As Workbook)
            If ActiveWorkbook Is book Then ActiveWorkbook = ThisWorkbook
        End Sub

    End Class

    ''' <summary>The Application members used by the macros (no effect outside Excel).</summary>
    Public NotInheritable Class VbaApplication

        Public Property ScreenUpdating As VbaValue = True
        Public Property DisplayAlerts As VbaValue = True
        Public Property EnableEvents As VbaValue = True

        Public ReadOnly Property WorksheetFunction As New VbaWorksheetFunction()

        Public ReadOnly Property PathSeparator As VbaValue
            Get
                Return "\"
            End Get
        End Property

    End Class

    ''' <summary>
    ''' Workbooks.Open: the workbook is looked up by file name, ignoring case and
    ''' the folder written in the path, among the external workbooks extracted
    ''' with ThisWorkbook (manifest "externalWorkbooks"). A path written for
    ''' another computer (D:\SSM-iCrop2\Weather\...) therefore still works.
    ''' </summary>
    Public NotInheritable Class VbaWorkbooks

        Private Shared ReadOnly Cache As New ConcurrentDictionary(Of String, Lazy(Of Workbook))(StringComparer.Ordinal)
        Private ReadOnly _session As VbaSession

        Friend Sub New(session As VbaSession)
            _session = session
        End Sub

        Public Function Open(fileName As VbaValue, Optional updateLinks As Object = Nothing, Optional [readOnly] As Object = Nothing) As Workbook
            Dim requested = fileName.ToString()
            Dim name = requested.Replace("\"c, "/"c)
            name = name.Substring(name.LastIndexOf("/"c) + 1)
            Dim dir As String = Nothing
            If Not _session.ThisWorkbook.ExternalWorkbooks.TryGetValue(name, dir) Then
                Throw New VbaRuntimeError(1004, $"Sorry, we couldn't find '{requested}'. Is it possible it was moved, renamed or deleted? " &
                                          $"(no external workbook named '{name}' was extracted with {_session.ThisWorkbook.Slug})")
            End If
            Dim loaded = Cache.GetOrAdd(dir, Function(d) New Lazy(Of Workbook)(Function() Workbook.Load(d))).Value
            Dim book = loaded.Clone()
            book.AttachSession(_session)
            _session.ActiveWorkbook = book
            Return book
        End Function

    End Class

End Namespace
