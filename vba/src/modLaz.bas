Attribute VB_Name = "modLaz"
' Ground (Class 2) filter for LAS/LAZ point clouds. Uses the LASzip DLL (laszip3.dll) that ships with
' MicroStation's RealDWG file handler, so no Python or extra install is needed.
Option Explicit

Public Const GROUND_CLASS As Byte = 2
Private Const GROUND_SUFFIX As String = "_ground"

Private Declare PtrSafe Function LoadLibraryW Lib "kernel32" (ByVal lpFileName As LongPtr) As LongPtr
Private Declare PtrSafe Function GetModuleFileNameW Lib "kernel32" (ByVal hModule As LongPtr, ByVal lpFilename As LongPtr, ByVal nSize As Long) As Long
Private Declare PtrSafe Function lstrlenA Lib "kernel32" (ByVal p As LongPtr) As Long

Private Declare PtrSafe Function laszip_create Lib "laszip3.dll" (ByRef p As LongPtr) As Long
Private Declare PtrSafe Function laszip_destroy Lib "laszip3.dll" (ByVal p As LongPtr) As Long
Private Declare PtrSafe Function laszip_get_error Lib "laszip3.dll" (ByVal p As LongPtr, ByRef s As LongPtr) As Long
Private Declare PtrSafe Function laszip_request_native_extension Lib "laszip3.dll" (ByVal p As LongPtr, ByVal req As Long) As Long
Private Declare PtrSafe Function laszip_open_reader Lib "laszip3.dll" (ByVal p As LongPtr, ByVal fileName As String, ByRef isCompressed As Long) As Long
Private Declare PtrSafe Function laszip_get_header_pointer Lib "laszip3.dll" (ByVal p As LongPtr, ByRef hdr As LongPtr) As Long
Private Declare PtrSafe Function laszip_get_point_pointer Lib "laszip3.dll" (ByVal p As LongPtr, ByRef pt As LongPtr) As Long
Private Declare PtrSafe Function laszip_read_point Lib "laszip3.dll" (ByVal p As LongPtr) As Long
Private Declare PtrSafe Function laszip_close_reader Lib "laszip3.dll" (ByVal p As LongPtr) As Long
Private Declare PtrSafe Function laszip_set_header Lib "laszip3.dll" (ByVal p As LongPtr, ByVal hdr As LongPtr) As Long
Private Declare PtrSafe Function laszip_open_writer Lib "laszip3.dll" (ByVal p As LongPtr, ByVal fileName As String, ByVal compress As Long) As Long
Private Declare PtrSafe Function laszip_set_point Lib "laszip3.dll" (ByVal p As LongPtr, ByVal pt As LongPtr) As Long
Private Declare PtrSafe Function laszip_write_point Lib "laszip3.dll" (ByVal p As LongPtr) As Long
Private Declare PtrSafe Function laszip_update_inventory Lib "laszip3.dll" (ByVal p As LongPtr) As Long
Private Declare PtrSafe Function laszip_close_writer Lib "laszip3.dll" (ByVal p As LongPtr) As Long

Private mLoaded As Boolean

' Path of the ground-only copy written beside a LAS/LAZ.
Public Function GroundPathFor(ByVal path As String) As String
    GroundPathFor = StripExt(path) & GROUND_SUFFIX & ".laz"
End Function

Public Function IsGroundFile(ByVal path As String) As Boolean
    IsGroundFile = LCase$(Right$(StripExt(path), Len(GROUND_SUFFIX))) = GROUND_SUFFIX
End Function

' Loads laszip3.dll from the MicroStation install so the Declare statements resolve to it.
Public Function LaszipAvailable() As Boolean
    Dim exeDir As String, buf As String, n As Long, cand As Variant, sub_ As String, fh As String
    If mLoaded Then LaszipAvailable = True: Exit Function
    buf = String$(1024, vbNullChar)
    n = GetModuleFileNameW(0, StrPtr(buf), 1024)
    exeDir = Left$(buf, n)
    exeDir = Left$(exeDir, InStrRev(exeDir, "\"))
    fh = exeDir & "MdlSys\Filehandler\"
    For Each cand In Array(exeDir & "laszip3.dll", exeDir & "laszip.dll")
        If TryLoad(CStr(cand)) Then LaszipAvailable = True: Exit Function
    Next
    On Error Resume Next
    sub_ = Dir$(fh & "*", vbDirectory)
    Do While Len(sub_) > 0
        If sub_ <> "." And sub_ <> ".." Then
            If TryLoad(fh & sub_ & "\laszip3.dll") Then LaszipAvailable = True: Exit Function
        End If
        sub_ = Dir$()
    Loop
End Function

Private Function TryLoad(ByVal dll As String) As Boolean
    If Not FileExists(dll) Then Exit Function
    If LoadLibraryW(StrPtr(dll)) <> 0 Then mLoaded = True: TryLoad = True
End Function

Private Function LzError(ByVal p As LongPtr, ByVal what As String) As String
    Dim s As LongPtr, n As Long, b() As Byte
    LzError = what
    If p = 0 Then Exit Function
    If laszip_get_error(p, s) <> 0 Or s = 0 Then Exit Function
    n = lstrlenA(s)
    If n <= 0 Then Exit Function
    ReDim b(0 To n - 1)
    CopyMemory b(0), ByVal s, n
    LzError = what & ": " & StrConv(b, vbUnicode)
End Function

' Writes <name>_ground.laz holding only Class 2 (ground) points that are not withheld.
' Reuses an up-to-date copy. Returns the ground file path, or "" when the file has no ground points.
' kept / total receive the point counts. progressForm may be Nothing or expose SetProgress(pct, msg).
Public Function ExtractGroundPoints(ByVal src As String, ByVal progressForm As Object, _
                                    ByRef kept As Double, ByRef total As Double) As String
    Dim dst As String, tmp As String, rd As LongPtr, wr As LongPtr, hdr As LongPtr, pt As LongPtr
    Dim comp As Long, i As Double, b(0 To 8) As Byte, cls As Byte, n32 As Long, n64 As LongLong
    Dim verMinor As Byte, label As String, failMsg As String

    dst = GroundPathFor(src)
    kept = 0: total = 0
    If FileExists(dst) Then
        If FileSize(dst) > 0 And FileDateTime(dst) >= FileDateTime(src) Then ExtractGroundPoints = dst: kept = -1: Exit Function
    End If
    If Not LaszipAvailable() Then Err.Raise vbObjectError + 910, "LAZ", "laszip3.dll was not found in the MicroStation install."

    tmp = dst & ".tmp"
    label = "Ground filter: " & BaseName(src)
    On Error GoTo Fail
    If laszip_create(rd) <> 0 Then failMsg = "laszip_create failed": GoTo Fail
    laszip_request_native_extension rd, 1
    If laszip_open_reader(rd, src, comp) <> 0 Then failMsg = LzError(rd, "Cannot open " & BaseName(src)): GoTo Fail
    laszip_get_header_pointer rd, hdr
    laszip_get_point_pointer rd, pt
    CopyMemory verMinor, ByVal (hdr + 21), 1
    CopyMemory n32, ByVal (hdr + 104), 4
    total = n32
    If total < 0 Then total = total + 4294967296#
    If verMinor >= 4 Then
        CopyMemory n64, ByVal (hdr + 248), 8
        If n64 > 0 Then total = CDbl(n64)
    End If

    If laszip_create(wr) <> 0 Then failMsg = "laszip_create failed": GoTo Fail
    laszip_request_native_extension wr, 1
    If laszip_set_header(wr, hdr) <> 0 Then failMsg = LzError(wr, "Cannot copy the LAS header"): GoTo Fail
    If FileExists(tmp) Then Kill tmp
    If laszip_open_writer(wr, tmp, 1) <> 0 Then failMsg = LzError(wr, "Cannot write " & BaseName(tmp)): GoTo Fail

    For i = 1 To total
        If laszip_read_point(rd) <> 0 Then failMsg = LzError(rd, "Read error at point " & Format$(i, "0")): GoTo Fail
        ' laszip_point: byte 15 = classification(5 bits)|flags, 22 = extended flags, 23 = extended class
        CopyMemory b(0), ByVal (pt + 15), 9
        cls = b(8)
        If cls = 0 Then cls = b(0) And 31
        If cls = GROUND_CLASS Then
            If (b(0) And &H80) = 0 And (b(7) And &H40) = 0 Then
                laszip_set_point wr, pt
                If laszip_write_point(wr) <> 0 Then failMsg = LzError(wr, "Write error"): GoTo Fail
                laszip_update_inventory wr
                kept = kept + 1
            End If
        End If
        If (i Mod 250000) = 0 Then
            If Not progressForm Is Nothing Then progressForm.SetProgress CLng(100 * i / total), label & " " & Format$(i / total, "0%") Else DoEvents
            If gCancel Then failMsg = "Cancelled": GoTo Fail
        End If
    Next

    laszip_close_writer wr: laszip_destroy wr: wr = 0
    laszip_close_reader rd: laszip_destroy rd: rd = 0
    If kept = 0 Then
        Kill tmp
        Exit Function
    End If
    If FileExists(dst) Then Kill dst
    Name tmp As dst
    ExtractGroundPoints = dst
    Exit Function

Fail:
    If Len(failMsg) = 0 Then failMsg = Err.Description
    On Error Resume Next
    If wr <> 0 Then laszip_close_writer wr: laszip_destroy wr
    If rd <> 0 Then laszip_close_reader rd: laszip_destroy rd
    Kill tmp
    On Error GoTo 0
    If failMsg = "Cancelled" Then Err.Raise vbObjectError + 800, "LAZ", "Cancelled"
    Err.Raise vbObjectError + 911, "LAZ", failMsg
End Function
