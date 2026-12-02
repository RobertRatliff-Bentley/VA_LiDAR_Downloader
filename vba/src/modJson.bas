Attribute VB_Name = "modJson"
' Minimal JSON parser: objects -> Scripting.Dictionary, arrays -> Collection,
' numbers -> Double, true/false -> Boolean, null -> Null.
Option Explicit

Private js As String
Private jp As Long
Private jn As Long

Public Function JsonParse(ByVal text As String) As Object
    js = text: jp = 1: jn = Len(js)
    Dim v As Variant
    ParseValue v
    If IsObject(v) Then Set JsonParse = v Else Set JsonParse = Nothing
    js = vbNullString
End Function

' Safe getter: returns Empty if the key is missing (works on Dictionary only).
Public Function JGet(ByVal obj As Object, ByVal key As String) As Variant
    If obj Is Nothing Then Exit Function
    If TypeName(obj) <> "Dictionary" Then Exit Function
    If obj.Exists(key) Then
        If IsObject(obj(key)) Then Set JGet = obj(key) Else JGet = obj(key)
    End If
End Function

Public Function JStr(ByVal obj As Object, ByVal key As String) As String
    Dim v As Variant
    If obj Is Nothing Then Exit Function
    If TypeName(obj) <> "Dictionary" Then Exit Function
    If Not obj.Exists(key) Then Exit Function
    If IsObject(obj(key)) Then Exit Function
    v = obj(key)
    If IsNull(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbDouble Then
        If v = Int(v) And Abs(v) < 1E+15 Then JStr = Format$(v, "0") Else JStr = CStr(v)
    Else
        JStr = CStr(v)
    End If
End Function

Public Function JObj(ByVal obj As Object, ByVal key As String) As Object
    If obj Is Nothing Then Exit Function
    If TypeName(obj) <> "Dictionary" Then Exit Function
    If obj.Exists(key) Then
        If IsObject(obj(key)) Then Set JObj = obj(key)
    End If
End Function

Private Sub SkipWs()
    Dim c As Integer
    Do While jp <= jn
        c = AscW(Mid$(js, jp, 1))
        If c = 32 Or c = 9 Or c = 10 Or c = 13 Then jp = jp + 1 Else Exit Do
    Loop
End Sub

Private Sub ParseValue(ByRef v As Variant)
    SkipWs
    If jp > jn Then Err.Raise vbObjectError + 701, "JSON", "Unexpected end of JSON"
    Select Case Mid$(js, jp, 1)
    Case "{": Set v = ParseObject()
    Case "[": Set v = ParseArray()
    Case """": v = ParseString()
    Case "t": jp = jp + 4: v = True
    Case "f": jp = jp + 5: v = False
    Case "n": jp = jp + 4: v = Null
    Case Else: v = ParseNumber()
    End Select
End Sub

Private Function ParseObject() As Object
    Dim d As Object, k As String, c As String
    Set d = CreateObject("Scripting.Dictionary")
    jp = jp + 1
    SkipWs
    If Mid$(js, jp, 1) = "}" Then jp = jp + 1: Set ParseObject = d: Exit Function
    Do
        SkipWs
        If Mid$(js, jp, 1) <> """" Then Err.Raise vbObjectError + 702, "JSON", "Expected key at " & jp
        k = ParseString()
        SkipWs
        If Mid$(js, jp, 1) <> ":" Then Err.Raise vbObjectError + 703, "JSON", "Expected ':' at " & jp
        jp = jp + 1
        Dim v As Variant
        v = Empty
        ParseValue v
        If IsObject(v) Then Set d(k) = v Else d(k) = v
        SkipWs
        c = Mid$(js, jp, 1)
        jp = jp + 1
        If c = "}" Then Exit Do
        If c <> "," Then Err.Raise vbObjectError + 704, "JSON", "Expected ',' or '}' at " & (jp - 1)
    Loop
    Set ParseObject = d
End Function

Private Function ParseArray() As Collection
    Dim col As New Collection, c As String
    jp = jp + 1
    SkipWs
    If Mid$(js, jp, 1) = "]" Then jp = jp + 1: Set ParseArray = col: Exit Function
    Do
        Dim v As Variant
        v = Empty
        ParseValue v
        col.Add v
        SkipWs
        c = Mid$(js, jp, 1)
        jp = jp + 1
        If c = "]" Then Exit Do
        If c <> "," Then Err.Raise vbObjectError + 705, "JSON", "Expected ',' or ']' at " & (jp - 1)
    Loop
    Set ParseArray = col
End Function

Private Function ParseString() As String
    Dim out As String, q As Long, b As Long, c As String
    jp = jp + 1  ' opening quote
    Do
        q = InStr(jp, js, """")
        b = InStr(jp, js, "\")
        If q = 0 Then Err.Raise vbObjectError + 706, "JSON", "Unterminated string"
        If b = 0 Or b > q Then
            out = out & Mid$(js, jp, q - jp)
            jp = q + 1
            Exit Do
        End If
        out = out & Mid$(js, jp, b - jp)
        c = Mid$(js, b + 1, 1)
        Select Case c
        Case """": out = out & """"
        Case "\": out = out & "\"
        Case "/": out = out & "/"
        Case "b": out = out & vbBack
        Case "f": out = out & vbFormFeed
        Case "n": out = out & vbLf
        Case "r": out = out & vbCr
        Case "t": out = out & vbTab
        Case "u"
            out = out & ChrW$(CLng("&H" & Mid$(js, b + 2, 4)))
            jp = b + 6
            GoTo NextPart
        Case Else: out = out & c
        End Select
        jp = b + 2
NextPart:
    Loop
    ParseString = out
End Function

Private Function ParseNumber() As Double
    Dim st As Long, c As String
    st = jp
    Do While jp <= jn
        c = Mid$(js, jp, 1)
        If InStr("+-0123456789.eE", c) = 0 Then Exit Do
        jp = jp + 1
    Loop
    If jp = st Then Err.Raise vbObjectError + 707, "JSON", "Bad value at " & st
    ParseNumber = Val(Mid$(js, st, jp - st))
End Function
