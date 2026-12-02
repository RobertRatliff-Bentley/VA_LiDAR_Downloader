Attribute VB_Name = "modNet"
' WinHTTP helpers: text GET with retries, and resumable chunked downloads to <file>.part.
Option Explicit

Private Const CHUNK_BYTES As Long = 8388608   ' 8 MB per ranged request
Private Const MAX_TRIES As Long = 15          ' per chunk; backoff 5,10,20,40,60,120... s (~20 min total)

Public Function UrlEncode(ByVal s As String) As String
    Dim i As Long, c As String, a As Long, out As String
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        a = AscW(c)
        If (a >= 48 And a <= 57) Or (a >= 65 And a <= 90) Or (a >= 97 And a <= 122) Or c = "-" Or c = "_" Or c = "." Or c = "~" Then
            out = out & c
        ElseIf a < 128 And a >= 0 Then
            out = out & "%" & Right$("0" & Hex$(a), 2)
        Else
            out = out & Utf8Escape(c)
        End If
    Next
    UrlEncode = out
End Function

Private Function Utf8Escape(ByVal c As String) As String
    Dim a As Long: a = AscW(c) And &HFFFF&
    If a < &H800& Then
        Utf8Escape = "%" & Hex$(&HC0 Or (a \ 64)) & "%" & Hex$(&H80 Or (a And 63))
    Else
        Utf8Escape = "%" & Hex$(&HE0 Or (a \ 4096)) & "%" & Hex$(&H80 Or ((a \ 64) And 63)) & "%" & Hex$(&H80 Or (a And 63))
    End If
End Function

' Builds "k1=v1&k2=v2" from a Dictionary (insertion order kept).
Public Function BuildQuery(ByVal params As Object) As String
    Dim k As Variant, out As String
    For Each k In params.Keys
        If Len(out) > 0 Then out = out & "&"
        out = out & UrlEncode(CStr(k)) & "=" & UrlEncode(CStr(params(k)))
    Next
    BuildQuery = out
End Function

Private Function NewRequest() As Object
    Set NewRequest = CreateObject("WinHttp.WinHttpRequest.5.1")
End Function

' Waits for an async WinHTTP request while keeping MicroStation and the form responsive.
Private Sub WaitAsync(ByVal req As Object, ByVal timeoutSec As Long)
    Dim t0 As Single: t0 = Timer
    Do
        If req.WaitForResponse(0.1) Then Exit Do
        DoEvents
        If gCancel Then req.Abort: Err.Raise vbObjectError + 800, "HTTP", "Cancelled"
        If Abs(Timer - t0) > timeoutSec Then req.Abort: Err.Raise vbObjectError + 801, "HTTP", "Timed out"
    Loop
End Sub

' GET that returns the body as text (UTF-8). Retries 3 times on network/5xx errors.
Public Function HttpGetText(ByVal url As String, Optional ByVal timeoutSec As Long = 30) As String
    Dim attempt As Long, status As Long, body As String, lastErr As String
    For attempt = 1 To 3
        status = 0
        On Error Resume Next
        status = TryGet(url, timeoutSec, body)
        If Err.Number <> 0 Then lastErr = Err.Description
        On Error GoTo 0
        If status = 200 Then HttpGetText = body: Exit Function
        If gCancel Then Err.Raise vbObjectError + 800, "HTTP", "Cancelled"
        If status <> 0 Then
            lastErr = "HTTP " & status
            If status < 500 And status <> 429 Then Exit For
        End If
        Pause IIf(status = 429, 5# * attempt, 0.6 * attempt)
    Next
    Err.Raise vbObjectError + 802, "HTTP", lastErr & " (" & url & ")"
End Function

Private Function TryGet(ByVal url As String, ByVal timeoutSec As Long, ByRef body As String) As Long
    Dim req As Object
    Set req = NewRequest()
    req.SetTimeouts 15000, 15000, 30000, timeoutSec * 1000&
    req.Open "GET", url, True
    req.SetRequestHeader "User-Agent", USER_AGENT
    req.Send
    WaitAsync req, timeoutSec
    TryGet = req.Status
    If TryGet = 200 Then body = Utf8Decode(req.ResponseBody)
End Function

Public Function Utf8Decode(ByVal body As Variant) As String
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1: st.Open
    st.Write body
    st.Position = 0
    st.Type = 2: st.Charset = "utf-8"
    Utf8Decode = st.ReadText
    st.Close
End Function

Public Sub Pause(ByVal seconds As Double)
    Dim t0 As Single: t0 = Timer
    Do While Abs(Timer - t0) < seconds
        DoEvents
        If gCancel Then Exit Do
    Loop
End Sub

' ------------------------------------------------------------------------------
' Resumable download.
'   Returns: "downloaded", "skipped" (already complete), or raises an error.
'   progressForm may be Nothing; otherwise it must expose SetProgress(pct, message).
' ------------------------------------------------------------------------------
Public Function DownloadWithResume(ByVal url As String, ByVal destPath As String, ByVal label As String, _
                                   ByVal progressForm As Object) As String
    Dim partPath As String, have As Double, total As Double, req As Object
    Dim body() As Byte, rangeHdr As String, st As Long, cr As String, slash As Long
    Dim tries As Long, why As String, waitSec As Double
    partPath = destPath & ".part"

    If FileExists(destPath) Then
        If FileSize(destPath) > 0 Then DownloadWithResume = "skipped": Exit Function
    End If

    have = 0
    If FileExists(partPath) Then have = FileSize(partPath)
    total = -1

    Do
        If gCancel Then Err.Raise vbObjectError + 800, "HTTP", "Cancelled"
        Set req = NewRequest()
        req.SetTimeouts 15000, 15000, 60000, 120000
        req.Open "GET", url, True
        req.SetRequestHeader "User-Agent", USER_AGENT
        rangeHdr = "bytes=" & Format$(have, "0") & "-" & Format$(have + CHUNK_BYTES - 1, "0")
        req.SetRequestHeader "Range", rangeHdr
        st = 0: why = ""
        On Error Resume Next
        req.Send
        WaitAsync req, 300
        If Err.Number = 0 Then st = req.Status Else why = Err.Description
        On Error GoTo 0
        If gCancel Then Err.Raise vbObjectError + 800, "HTTP", "Cancelled"

        ' rate limit, server error or network drop: back off and retry the same chunk
        If st = 0 Or st = 429 Or st >= 500 Then
            tries = tries + 1
            If st <> 0 Then why = "HTTP " & st & " " & req.StatusText
            If tries >= MAX_TRIES Then Err.Raise vbObjectError + 803, "HTTP", why & " after " & tries & " tries (" & url & ")"
            waitSec = 5# * 2 ^ (tries - 1): If waitSec > 120 Then waitSec = 120
            If st = 429 Then waitSec = MaxRetryAfter(req, waitSec)
            LogMessage "Download retry", label & ": " & why & " - waiting " & waitSec & " s"
            If Not progressForm Is Nothing Then progressForm.SetProgress -1, label & "  server busy (" & why & "), retrying in " & waitSec & " s..."
            Pause waitSec
            GoTo NextChunk
        End If
        tries = 0

        If st = 416 Then
            ' Requested past the end: the .part is already complete.
            Exit Do
        ElseIf st = 206 Then
            cr = ""
            On Error Resume Next
            cr = req.GetResponseHeader("Content-Range")
            On Error GoTo 0
            slash = InStrRev(cr, "/")
            If slash > 0 Then
                If Mid$(cr, slash + 1) <> "*" Then total = CDbl(Val(Mid$(cr, slash + 1)))
            End If
            body = req.ResponseBody
            AppendBytes partPath, body, (have = 0)
            have = have + (UBound(body) - LBound(body) + 1)
        ElseIf st = 200 Then
            ' Server ignored Range: take the whole body in one go.
            body = req.ResponseBody
            AppendBytes partPath, body, True
            have = UBound(body) - LBound(body) + 1
            total = have
        Else
            Err.Raise vbObjectError + 803, "HTTP", "HTTP " & st & " " & req.StatusText & " (" & url & ")"
        End If

        If Not progressForm Is Nothing Then
            If total > 0 Then
                progressForm.SetProgress CLng(100# * have / total), label & "  " & Format$(have / 1048576#, "0.0") & " / " & Format$(total / 1048576#, "0.0") & " MB"
            Else
                progressForm.SetProgress -1, label & "  " & Format$(have / 1048576#, "0.0") & " MB"
            End If
        End If
        DoEvents
        If total > 0 And have >= total Then Exit Do
        If st = 200 Then Exit Do
NextChunk:
    Loop

    If FileExists(destPath) Then Kill destPath
    Name partPath As destPath
    DownloadWithResume = "downloaded"
    Err.Clear
End Function

Private Function MaxRetryAfter(ByVal req As Object, ByVal dflt As Double) As Double
    Dim v As String
    On Error Resume Next
    v = req.GetResponseHeader("Retry-After")
    On Error GoTo 0
    If IsNumeric(v) Then
        If CDbl(v) > dflt And CDbl(v) <= 300 Then MaxRetryAfter = CDbl(v): Exit Function
    End If
    MaxRetryAfter = dflt
End Function

Private Sub AppendBytes(ByVal path As String, ByRef data() As Byte, ByVal truncate As Boolean)
    Dim f As Integer
    If truncate And FileExists(path) Then Kill path
    f = FreeFile
    Open path For Binary Access Write As #f
    Put #f, LOF(f) + 1, data
    Close #f
End Sub

' Extracts a .zip next to itself (Windows Shell) and returns a Collection of DEM / point-cloud paths.
Public Function ExtractZipPayload(ByVal zipPath As String) As Collection
    Dim result As New Collection, dest As String, sh As Object, src As Object, dst As Object
    dest = StripExt(zipPath)
    EnsureFolder dest
    Set sh = CreateObject("Shell.Application")
    Set src = sh.Namespace(CVar(zipPath))
    Set dst = sh.Namespace(CVar(dest))
    If src Is Nothing Or dst Is Nothing Then Err.Raise vbObjectError + 810, "Zip", "Cannot open " & zipPath
    dst.CopyHere src.Items, 4 + 16 + 1024
    Pause 0.5
    CollectDataFiles dest, result
    Set ExtractZipPayload = result
End Function

Private Sub CollectDataFiles(ByVal folder As String, ByVal result As Collection)
    Dim fso As Object, f As Object, sf As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    For Each f In fso.GetFolder(folder).Files
        If IsDemFile(f.Path) Or IsPointCloudFile(f.Path) Then result.Add f.Path
    Next
    For Each sf In fso.GetFolder(folder).SubFolders
        CollectDataFiles sf.Path, result
    Next
End Sub
