Option Strict On
Option Explicit On

Imports System.Globalization

Namespace Vba

    Public Enum VbaKind As Byte
        Empty = 0
        Number = 1
        Text = 2
        [Boolean] = 3
        [Error] = 4
    End Enum

    ''' <summary>
    ''' Subset of the VBA <c>Variant</c> used by the SSM macros: Empty, numbers
    ''' (all numeric subtypes are held as Double), strings, Booleans and cell
    ''' error values.
    '''
    ''' The operators follow the VBA rules that matter for the models:
    ''' Empty behaves as 0 or "", division by zero raises error 11 (error 6 for
    ''' 0/0), non-finite results raise error 6, a number compares lower than a
    ''' string, and And/Or/Not are bitwise on non-Boolean operands.
    ''' </summary>
    Public Structure VbaValue
        Implements IEquatable(Of VbaValue)

        Private ReadOnly _kind As VbaKind
        Private ReadOnly _number As Double
        Private ReadOnly _text As String
        ' True for a number written in the code (a literal such as 0 or 1.5),
        ' which VBA does not hold in a Variant: comparing it with a string
        ' converts the string to a number (error 13 if it is not numeric),
        ' whereas a Variant number compares lower than any string.
        Private ReadOnly _literal As Boolean

        Private Sub New(kind As VbaKind, number As Double, text As String, Optional literal As Boolean = False)
            _kind = kind
            _number = number
            _text = text
            _literal = literal
        End Sub

        Public Shared ReadOnly Property Empty As VbaValue
            Get
                Return New VbaValue()
            End Get
        End Property

        Public ReadOnly Property Kind As VbaKind
            Get
                Return _kind
            End Get
        End Property

        Public ReadOnly Property IsEmpty As Boolean
            Get
                Return _kind = VbaKind.Empty
            End Get
        End Property

        Public ReadOnly Property IsNumeric As Boolean
            Get
                Return _kind = VbaKind.Number OrElse _kind = VbaKind.Boolean OrElse _kind = VbaKind.Empty
            End Get
        End Property

        ' ------------------------------------------------------------------ factories

        Public Shared Function FromNumber(value As Double) As VbaValue
            If Double.IsNaN(value) OrElse Double.IsInfinity(value) Then Throw VbaRuntimeError.Overflow()
            Return New VbaValue(VbaKind.Number, value, Nothing)
        End Function

        Public Shared Function FromText(value As String) As VbaValue
            Return New VbaValue(VbaKind.Text, 0, If(value, ""))
        End Function

        Public Shared Function FromBoolean(value As Boolean) As VbaValue
            Return New VbaValue(VbaKind.Boolean, If(value, -1.0, 0.0), Nothing)
        End Function

        Public Shared Function FromError(code As String) As VbaValue
            Return New VbaValue(VbaKind.Error, 0, code)
        End Function

        ' ------------------------------------------------------------------ coercions

        Private Shared Function TryParseNumber(text As String, ByRef value As Double) As Boolean
            Dim t = text.Trim()
            If t.Length = 0 Then Return False
            Return Double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, value)
        End Function

        ''' <summary>VBA CDbl.</summary>
        Public Function ToDouble() As Double
            Select Case _kind
                Case VbaKind.Empty
                    Return 0
                Case VbaKind.Number, VbaKind.Boolean
                    Return _number
                Case VbaKind.Text
                    Dim d As Double
                    If TryParseNumber(_text, d) Then Return d
                    If String.Equals(_text, "True", StringComparison.OrdinalIgnoreCase) Then Return -1
                    If String.Equals(_text, "False", StringComparison.OrdinalIgnoreCase) Then Return 0
                    Throw VbaRuntimeError.TypeMismatch()
                Case Else
                    Throw VbaRuntimeError.TypeMismatch()
            End Select
        End Function

        ''' <summary>VBA CLng: banker's rounding, error 6 when out of range.</summary>
        Public Function ToLong() As Long
            Dim d = Math.Round(ToDouble(), MidpointRounding.ToEven)
            If d < Integer.MinValue OrElse d > Integer.MaxValue Then Throw VbaRuntimeError.Overflow()
            Return CLng(d)
        End Function

        Public Function ToInt32() As Integer
            Return CInt(ToLong())
        End Function

        ''' <summary>VBA CBool.</summary>
        Public Function ToBoolean() As Boolean
            If _kind = VbaKind.Boolean Then Return _number <> 0
            Return ToDouble() <> 0
        End Function

        ''' <summary>VBA CStr (numbers use up to 15 significant digits, invariant culture).</summary>
        Public Overrides Function ToString() As String
            Select Case _kind
                Case VbaKind.Empty
                    Return ""
                Case VbaKind.Number
                    Return FormatNumber(_number)
                Case VbaKind.Boolean
                    Return If(_number <> 0, "True", "False")
                Case VbaKind.Text
                    Return _text
                Case Else
                    Throw VbaRuntimeError.TypeMismatch()
            End Select
        End Function

        Friend ReadOnly Property RawText As String
            Get
                Return _text
            End Get
        End Property

        Friend ReadOnly Property RawNumber As Double
            Get
                Return _number
            End Get
        End Property

        Public Shared Function FormatNumber(value As Double) As String
            If value = Math.Truncate(value) AndAlso Math.Abs(value) < 1.0E+15 Then
                Return CLng(value).ToString(CultureInfo.InvariantCulture)
            End If
            Return value.ToString("G15", CultureInfo.InvariantCulture)
        End Function

        ' ------------------------------------------------------------------ conversions

        ' Numbers converted from Double/Integer/Long come from the code (literals,
        ' constants), not from Variant variables: they are marked as literals.
        Public Shared Widening Operator CType(value As Double) As VbaValue
            If Double.IsNaN(value) OrElse Double.IsInfinity(value) Then Throw VbaRuntimeError.Overflow()
            Return New VbaValue(VbaKind.Number, value, Nothing, literal:=True)
        End Operator

        Public Shared Widening Operator CType(value As Integer) As VbaValue
            Return New VbaValue(VbaKind.Number, value, Nothing, literal:=True)
        End Operator

        Public Shared Widening Operator CType(value As Long) As VbaValue
            Return New VbaValue(VbaKind.Number, value, Nothing, literal:=True)
        End Operator

        Public Shared Widening Operator CType(value As String) As VbaValue
            Return FromText(value)
        End Operator

        Public Shared Widening Operator CType(value As Boolean) As VbaValue
            Return FromBoolean(value)
        End Operator

        Public Shared Narrowing Operator CType(value As VbaValue) As Double
            Return value.ToDouble()
        End Operator

        Public Shared Narrowing Operator CType(value As VbaValue) As Integer
            Return value.ToInt32()
        End Operator

        Public Shared Narrowing Operator CType(value As VbaValue) As Long
            Return value.ToLong()
        End Operator

        Public Shared Narrowing Operator CType(value As VbaValue) As String
            Return value.ToString()
        End Operator

        Public Shared Narrowing Operator CType(value As VbaValue) As Boolean
            Return value.ToBoolean()
        End Operator

        Public Shared Operator IsTrue(value As VbaValue) As Boolean
            Return value.ToBoolean()
        End Operator

        Public Shared Operator IsFalse(value As VbaValue) As Boolean
            Return Not value.ToBoolean()
        End Operator

        ' ------------------------------------------------------------------ arithmetic

        Private Shared Sub CheckOperand(value As VbaValue)
            If value._kind = VbaKind.Error Then Throw VbaRuntimeError.TypeMismatch()
        End Sub

        Public Shared Operator +(a As VbaValue, b As VbaValue) As VbaValue
            CheckOperand(a)
            CheckOperand(b)
            ' Variant + Variant concatenates when both hold strings (Empty counts as "").
            If (a._kind = VbaKind.Text AndAlso (b._kind = VbaKind.Text OrElse b._kind = VbaKind.Empty)) OrElse
               (b._kind = VbaKind.Text AndAlso a._kind = VbaKind.Empty) Then
                Return FromText(a.ToString() & b.ToString())
            End If
            Return FromNumber(a.ToDouble() + b.ToDouble())
        End Operator

        Public Shared Operator -(a As VbaValue, b As VbaValue) As VbaValue
            CheckOperand(a)
            CheckOperand(b)
            Return FromNumber(a.ToDouble() - b.ToDouble())
        End Operator

        Public Shared Operator *(a As VbaValue, b As VbaValue) As VbaValue
            CheckOperand(a)
            CheckOperand(b)
            Return FromNumber(a.ToDouble() * b.ToDouble())
        End Operator

        Public Shared Operator /(a As VbaValue, b As VbaValue) As VbaValue
            CheckOperand(a)
            CheckOperand(b)
            Dim x = a.ToDouble()
            Dim y = b.ToDouble()
            If y = 0 Then
                If x = 0 Then Throw VbaRuntimeError.Overflow()
                Throw VbaRuntimeError.DivisionByZero()
            End If
            Return FromNumber(x / y)
        End Operator

        Public Shared Operator \(a As VbaValue, b As VbaValue) As VbaValue
            CheckOperand(a)
            CheckOperand(b)
            Dim y = b.ToLong()
            If y = 0 Then Throw VbaRuntimeError.DivisionByZero()
            Return New VbaValue(VbaKind.Number, a.ToLong() \ y, Nothing)
        End Operator

        Public Shared Operator Mod(a As VbaValue, b As VbaValue) As VbaValue
            CheckOperand(a)
            CheckOperand(b)
            Dim y = b.ToLong()
            If y = 0 Then Throw VbaRuntimeError.DivisionByZero()
            Return New VbaValue(VbaKind.Number, a.ToLong() Mod y, Nothing)
        End Operator

        Public Shared Operator ^(a As VbaValue, b As VbaValue) As VbaValue
            CheckOperand(a)
            CheckOperand(b)
            Dim x = a.ToDouble()
            Dim y = b.ToDouble()
            If x = 0 AndAlso y < 0 Then Throw VbaRuntimeError.InvalidProcedureCall()
            If x < 0 AndAlso y <> Math.Truncate(y) Then Throw VbaRuntimeError.InvalidProcedureCall()
            Return FromNumber(Math.Pow(x, y))
        End Operator

        Public Shared Operator -(a As VbaValue) As VbaValue
            CheckOperand(a)
            Return FromNumber(-a.ToDouble())
        End Operator

        Public Shared Operator +(a As VbaValue) As VbaValue
            Return a
        End Operator

        Public Shared Operator &(a As VbaValue, b As VbaValue) As VbaValue
            CheckOperand(a)
            CheckOperand(b)
            Return FromText(a.ToString() & b.ToString())
        End Operator

        ' ------------------------------------------------------------------ logical (bitwise)

        Public Shared Operator Not(a As VbaValue) As VbaValue
            If a._kind = VbaKind.Boolean Then Return FromBoolean(a._number = 0)
            Return New VbaValue(VbaKind.Number, Not a.ToLong(), Nothing)
        End Operator

        Public Shared Operator And(a As VbaValue, b As VbaValue) As VbaValue
            If a._kind = VbaKind.Boolean AndAlso b._kind = VbaKind.Boolean Then
                Return FromBoolean(a._number <> 0 And b._number <> 0)
            End If
            Return New VbaValue(VbaKind.Number, a.ToLong() And b.ToLong(), Nothing)
        End Operator

        Public Shared Operator Or(a As VbaValue, b As VbaValue) As VbaValue
            If a._kind = VbaKind.Boolean AndAlso b._kind = VbaKind.Boolean Then
                Return FromBoolean(a._number <> 0 Or b._number <> 0)
            End If
            Return New VbaValue(VbaKind.Number, a.ToLong() Or b.ToLong(), Nothing)
        End Operator

        Public Shared Operator Xor(a As VbaValue, b As VbaValue) As VbaValue
            If a._kind = VbaKind.Boolean AndAlso b._kind = VbaKind.Boolean Then
                Return FromBoolean(a._number <> 0 Xor b._number <> 0)
            End If
            Return New VbaValue(VbaKind.Number, a.ToLong() Xor b.ToLong(), Nothing)
        End Operator

        ' ------------------------------------------------------------------ comparison

        ''' <summary>Variant comparison (Option Compare Binary).</summary>
        Public Shared Function Compare(a As VbaValue, b As VbaValue) As Integer
            CheckOperand(a)
            CheckOperand(b)
            Dim aText = a._kind = VbaKind.Text
            Dim bText = b._kind = VbaKind.Text
            If aText AndAlso bText Then Return Math.Sign(String.CompareOrdinal(a._text, b._text))
            ' A string against a number written in the code: numeric comparison,
            ' error 13 when the string is not a number (VBA comparison rules).
            If aText AndAlso b._literal Then Return a.ToDouble().CompareTo(b._number)
            If bText AndAlso a._literal Then Return a._number.CompareTo(b.ToDouble())
            If aText AndAlso b._kind = VbaKind.Empty Then Return Math.Sign(String.CompareOrdinal(a._text, ""))
            If bText AndAlso a._kind = VbaKind.Empty Then Return Math.Sign(String.CompareOrdinal("", b._text))
            If aText Then Return 1   ' a number is always less than a string
            If bText Then Return -1
            Return a.ToDouble().CompareTo(b.ToDouble())
        End Function

        Public Shared Operator =(a As VbaValue, b As VbaValue) As Boolean
            Return Compare(a, b) = 0
        End Operator

        Public Shared Operator <>(a As VbaValue, b As VbaValue) As Boolean
            Return Compare(a, b) <> 0
        End Operator

        Public Shared Operator <(a As VbaValue, b As VbaValue) As Boolean
            Return Compare(a, b) < 0
        End Operator

        Public Shared Operator >(a As VbaValue, b As VbaValue) As Boolean
            Return Compare(a, b) > 0
        End Operator

        Public Shared Operator <=(a As VbaValue, b As VbaValue) As Boolean
            Return Compare(a, b) <= 0
        End Operator

        Public Shared Operator >=(a As VbaValue, b As VbaValue) As Boolean
            Return Compare(a, b) >= 0
        End Operator

        ' ------------------------------------------------------------------ identity (storage)

        Public Overloads Function Equals(other As VbaValue) As Boolean Implements IEquatable(Of VbaValue).Equals
            Return _kind = other._kind AndAlso _number.Equals(other._number) AndAlso String.Equals(_text, other._text)
        End Function

        Public Overrides Function Equals(obj As Object) As Boolean
            Return TypeOf obj Is VbaValue AndAlso Equals(DirectCast(obj, VbaValue))
        End Function

        Public Overrides Function GetHashCode() As Integer
            Return HashCode.Combine(_kind, _number, _text)
        End Function
    End Structure

End Namespace
