Attribute VB_Name = "modTiff"
' GeoTIFF reader (window reads of tiled or striped rasters) and a float32 GeoTIFF writer.
' Grids are Single(0 To cols-1, 0 To rows-1); row 0 is the north edge.
Option Explicit

Public Type TiffInfo
    path As String
    le As Boolean
    width As Long
    height As Long
    bps As Long
    fmt As Long          ' 1 uint, 2 int, 3 float
    spp As Long
    comp As Long
    pred As Long
    planar As Long
    tiled As Boolean
    tw As Long           ' tile (or strip) width
    th As Long           ' tile height or rows per strip
    offsets() As Double
    counts() As Double
    originX As Double    ' upper-left corner of pixel (0,0)
    originY As Double
    resX As Double
    resY As Double       ' positive
    epsg As Long
    geographic As Boolean
    linUnit As Long
    vertUnit As Long
    nodata As Double
    hasNodata As Boolean
End Type

Private fh As Integer
Private fle As Boolean

' ---------------------------------------------------------------- byte helpers
Private Function RB(ByVal pos As Double, ByVal n As Long) As Byte()
    Dim b() As Byte
    ReDim b(0 To n - 1)
    Get #fh, pos + 1, b
    RB = b
End Function

Private Function U16(b() As Byte, ByVal i As Long) As Long
    If fle Then U16 = b(i) Or (CLng(b(i + 1)) * 256&) Else U16 = b(i + 1) Or (CLng(b(i)) * 256&)
End Function

Private Function U32(b() As Byte, ByVal i As Long) As Double
    If fle Then
        U32 = b(i) + 256# * b(i + 1) + 65536# * b(i + 2) + 16777216# * b(i + 3)
    Else
        U32 = b(i + 3) + 256# * b(i + 2) + 65536# * b(i + 1) + 16777216# * b(i)
    End If
End Function

Private Function F32(b() As Byte, ByVal i As Long) As Double
    Dim t(0 To 3) As Byte, s As Single, k As Long
    For k = 0 To 3
        If fle Then t(k) = b(i + k) Else t(k) = b(i + 3 - k)
    Next
    If (t(3) And &H7F) = &H7F And (t(2) And &H80) = &H80 Then F32 = -1E+38: Exit Function
    CopyMemory s, t(0), 4
    F32 = s
End Function

Private Function F64(b() As Byte, ByVal i As Long) As Double
    Dim t(0 To 7) As Byte, d As Double, k As Long
    For k = 0 To 7
        If fle Then t(k) = b(i + k) Else t(k) = b(i + 7 - k)
    Next
    If (t(7) And &H7F) = &H7F And (t(6) And &HF0) = &HF0 Then F64 = -1E+38: Exit Function
    CopyMemory d, t(0), 8
    F64 = d
End Function

Private Function TypeSize(ByVal t As Long) As Long
    Select Case t
    Case 1, 2, 6, 7: TypeSize = 1
    Case 3, 8: TypeSize = 2
    Case 4, 9, 11: TypeSize = 4
    Case 5, 10, 12: TypeSize = 8
    Case Else: TypeSize = 1
    End Select
End Function

Private Function TagValues(eb() As Byte, ByVal e As Long, ByRef asText As String) As Double()
    Dim t As Long, cnt As Long, sz As Long, b() As Byte, i As Long, base As Long, v() As Double
    t = U16(eb, e + 2)
    cnt = U32(eb, e + 4)
    sz = TypeSize(t) * cnt
    If sz <= 4 Then
        b = eb: base = e + 8
    Else
        b = RB(U32(eb, e + 8), sz): base = 0
    End If
    If t = 2 Then
        asText = ""
        For i = 0 To cnt - 1
            If b(base + i) = 0 Then Exit For
            asText = asText & Chr$(b(base + i))
        Next
        ReDim v(0 To 0)
        TagValues = v
        Exit Function
    End If
    ReDim v(0 To cnt - 1)
    For i = 0 To cnt - 1
        Select Case t
        Case 1, 7: v(i) = b(base + i)
        Case 6: v(i) = b(base + i): If v(i) > 127 Then v(i) = v(i) - 256
        Case 3: v(i) = U16(b, base + 2 * i)
        Case 8: v(i) = U16(b, base + 2 * i): If v(i) > 32767 Then v(i) = v(i) - 65536
        Case 4: v(i) = U32(b, base + 4 * i)
        Case 9: v(i) = U32(b, base + 4 * i): If v(i) > 2147483647# Then v(i) = v(i) - 4294967296#
        Case 5: If U32(b, base + 8 * i + 4) <> 0 Then v(i) = U32(b, base + 8 * i) / U32(b, base + 8 * i + 4)
        Case 11: v(i) = F32(b, base + 4 * i)
        Case 12: v(i) = F64(b, base + 8 * i)
        End Select
    Next
    TagValues = v
End Function

' ---------------------------------------------------------------- open / header
Public Function TiffOpen(ByVal path As String, ByRef ti As TiffInfo) As Boolean
    Dim h() As Byte, ifd As Double, n As Long, eb() As Byte, i As Long, e As Long, tag As Long
    Dim v() As Double, txt As String, scaleV() As Double, tieV() As Double, keys() As Double, mtx() As Double
    Dim hasScale As Boolean, hasTie As Boolean, hasMtx As Boolean, pixelIsPoint As Boolean

    ti.path = path: ti.spp = 1: ti.bps = 8: ti.fmt = 1: ti.comp = 1: ti.pred = 1: ti.planar = 1
    ti.hasNodata = False: ti.epsg = 0: ti.linUnit = 0: ti.vertUnit = 0: ti.geographic = False
    fh = FreeFile
    Open path For Binary Access Read Shared As #fh
    On Error GoTo Fail
    h = RB(0, 8)
    If h(0) = 73 And h(1) = 73 Then
        fle = True
    ElseIf h(0) = 77 And h(1) = 77 Then
        fle = False
    Else
        Err.Raise vbObjectError + 1000, "TIFF", "Not a TIFF file"
    End If
    ti.le = fle
    If U16(h, 2) = 43 Then Err.Raise vbObjectError + 1001, "TIFF", "BigTIFF is not supported"
    ifd = U32(h, 4)
    h = RB(ifd, 2)
    n = U16(h, 0)
    eb = RB(ifd + 2, n * 12)
    For i = 0 To n - 1
        e = i * 12
        tag = U16(eb, e)
        txt = ""
        v = TagValues(eb, e, txt)
        Select Case tag
        Case 256: ti.width = v(0)
        Case 257: ti.height = v(0)
        Case 258: ti.bps = v(0)
        Case 259: ti.comp = v(0)
        Case 277: ti.spp = v(0)
        Case 278: ti.th = v(0)
        Case 273, 324: ti.offsets = v
        Case 279, 325: ti.counts = v
        Case 284: ti.planar = v(0)
        Case 317: ti.pred = v(0)
        Case 322: ti.tw = v(0): ti.tiled = True
        Case 323: ti.th = v(0): ti.tiled = True
        Case 339: ti.fmt = v(0)
        Case 33550: scaleV = v: hasScale = True
        Case 33922: tieV = v: hasTie = True
        Case 34264: mtx = v: hasMtx = True
        Case 34735: keys = v
        Case 42113
            If Len(Trim$(txt)) > 0 Then
                If LCase$(Trim$(txt)) <> "nan" Then ti.nodata = Val(txt): ti.hasNodata = True
            End If
        End Select
    Next
    If Not ti.tiled Then
        ti.tw = ti.width
        If ti.th <= 0 Or ti.th > ti.height Then ti.th = ti.height
    End If

    ' GeoKeys
    On Error Resume Next
    Dim nk As Long, kid As Long, kloc As Long, kval As Long
    nk = keys(3)
    If Err.Number = 0 Then
        On Error GoTo Fail
        For i = 1 To nk
            kid = keys(4 * i): kloc = keys(4 * i + 1): kval = keys(4 * i + 3)
            If kloc = 0 Then
                Select Case kid
                Case 1024: ti.geographic = (kval = 2)
                Case 1025: pixelIsPoint = (kval = 2)
                Case 2048: If ti.epsg = 0 And kval > 0 And kval < 32767 Then ti.epsg = kval
                Case 3072: If kval > 0 And kval < 32767 Then ti.epsg = kval
                Case 3076: ti.linUnit = kval
                Case 4099: ti.vertUnit = kval
                End Select
            End If
        Next
    End If
    Err.Clear
    On Error GoTo Fail
    If ti.geographic And ti.epsg = 0 Then ti.epsg = 4269

    If hasScale And hasTie Then
        ti.resX = scaleV(0): ti.resY = scaleV(1)
        ti.originX = tieV(3) - tieV(0) * ti.resX
        ti.originY = tieV(4) + tieV(1) * ti.resY
    ElseIf hasMtx Then
        ti.resX = mtx(0): ti.resY = -mtx(5)
        ti.originX = mtx(3): ti.originY = mtx(7)
    Else
        Err.Raise vbObjectError + 1002, "TIFF", "No georeferencing (not a GeoTIFF)"
    End If
    If pixelIsPoint Then
        ti.originX = ti.originX - ti.resX / 2: ti.originY = ti.originY + ti.resY / 2
    End If
    If ti.planar = 2 And ti.spp > 1 Then Err.Raise vbObjectError + 1003, "TIFF", "Planar multi-band TIFF not supported"
    Select Case ti.comp
    Case 1, 5, 8, 32946
    Case Else: Err.Raise vbObjectError + 1004, "TIFF", "Unsupported TIFF compression " & ti.comp
    End Select
    TiffOpen = True
    Exit Function
Fail:
    Dim en As Long, ed As String: en = Err.Number: ed = Err.Description
    Close #fh: fh = 0
    Err.Raise en, "TIFF", ed & " (" & BaseName(path) & ")"
End Function

Public Sub TiffClose()
    If fh <> 0 Then Close #fh
    fh = 0
End Sub

' ---------------------------------------------------------------- block decode
Private Function DecodeBlock(ByRef ti As TiffInfo, ByVal idx As Long, ByVal rowsInBlock As Long) As Single()
    Dim raw() As Byte, dec() As Byte, bpp As Long, rowBytes As Long, nBytes As Long, npx As Long
    Dim out() As Single, r As Long, i As Long, k As Long, base As Long
    bpp = (ti.bps \ 8) * ti.spp
    rowBytes = ti.tw * bpp
    nBytes = rowBytes * rowsInBlock
    npx = ti.tw * rowsInBlock
    ReDim out(0 To npx - 1)
    If ti.counts(idx) <= 0 Then
        For i = 0 To npx - 1: out(i) = NODATA_F: Next
        DecodeBlock = out: Exit Function
    End If
    raw = RB(ti.offsets(idx), CLng(ti.counts(idx)))
    Select Case ti.comp
    Case 1: dec = raw: If UBound(dec) + 1 < nBytes Then ReDim Preserve dec(0 To nBytes - 1)
    Case 5: dec = LzwDecode(raw, nBytes)
    Case Else: dec = InflateBytes(raw, nBytes)
    End Select

    Dim bigEnd As Boolean: bigEnd = Not ti.le
    If ti.pred = 3 Then
        ' Floating-point predictor: undo byte deltas then re-interleave byte planes (MSB plane first).
        Dim tmp() As Byte, bs As Long, wc As Long
        bs = ti.bps \ 8: wc = ti.tw * ti.spp
        ReDim tmp(0 To rowBytes - 1)
        For r = 0 To rowsInBlock - 1
            base = r * rowBytes
            For i = ti.spp To rowBytes - 1
                dec(base + i) = (CLng(dec(base + i)) + dec(base + i - ti.spp)) And 255
            Next
            For i = 0 To rowBytes - 1: tmp(i) = dec(base + i): Next
            For i = 0 To wc - 1
                For k = 0 To bs - 1
                    dec(base + i * bs + k) = tmp((bs - k - 1) * wc + i)
                Next
            Next
        Next
        bigEnd = False
    End If

    Dim sv() As Single, lv() As Long, iv As Long, cnt As Long
    cnt = ti.tw * rowsInBlock
    If ti.fmt = 3 And ti.bps = 32 And ti.spp = 1 And Not bigEnd And ti.pred <> 2 Then
        ReDim sv(0 To cnt - 1): ReDim lv(0 To cnt - 1)
        CopyMemory sv(0), dec(0), cnt * 4
        CopyMemory lv(0), dec(0), cnt * 4
        For i = 0 To cnt - 1
            If (lv(i) And &H7F800000) = &H7F800000 Then
                out(i) = NODATA_F
            Else
                out(i) = sv(i)
            End If
        Next
    Else
        Dim savedLe As Boolean: savedLe = fle
        fle = Not bigEnd
        Dim prev As Double, vv As Double, smp As Long
        For r = 0 To rowsInBlock - 1
            prev = 0
            For i = 0 To ti.tw - 1
                smp = (r * ti.tw + i) * bpp
                Select Case ti.bps
                Case 8: vv = dec(smp): If ti.fmt = 2 And vv > 127 Then vv = vv - 256
                Case 16: vv = U16(dec, smp): If ti.fmt = 2 And vv > 32767 Then vv = vv - 65536
                Case 32
                    If ti.fmt = 3 Then
                        vv = F32(dec, smp)
                    Else
                        vv = U32(dec, smp): If ti.fmt = 2 And vv > 2147483647# Then vv = vv - 4294967296#
                    End If
                Case 64: vv = F64(dec, smp)
                End Select
                If ti.pred = 2 And i > 0 Then
                    vv = vv + prev
                    Select Case ti.bps
                    Case 8: If ti.fmt = 2 Then vv = ((vv + 128) Mod 256 + 256) Mod 256 - 128 Else vv = (vv Mod 256 + 256) Mod 256
                    Case 16: If ti.fmt = 2 Then vv = WrapD(vv + 32768#, 65536#) - 32768# Else vv = WrapD(vv, 65536#)
                    Case 32: If ti.fmt = 2 Then vv = WrapD(vv + 2147483648#, 4294967296#) - 2147483648# Else vv = WrapD(vv, 4294967296#)
                    End Select
                End If
                prev = vv
                If Abs(vv) > 1E+37 Then
                    out(r * ti.tw + i) = NODATA_F
                Else
                    out(r * ti.tw + i) = vv
                End If
            Next
        Next
        fle = savedLe
    End If

    If ti.hasNodata Then
        Dim nd As Single: nd = ti.nodata
        For i = 0 To cnt - 1
            If out(i) = nd Then out(i) = NODATA_F
        Next
    End If
    For i = 0 To cnt - 1
        If out(i) < -1E+20 Then out(i) = NODATA_F
    Next
    DecodeBlock = out
End Function

Private Function WrapD(ByVal v As Double, ByVal m As Double) As Double
    WrapD = v - m * Int(v / m)
End Function

' Reads pixel window [c0..c1] x [r0..r1] (inclusive, clamped) into Single(0..nc-1, 0..nr-1).
Public Function TiffReadWindow(ByRef ti As TiffInfo, ByVal c0 As Long, ByVal r0 As Long, ByVal c1 As Long, ByVal r1 As Long) As Single()
    Dim g() As Single, nc As Long, nr As Long, tx0 As Long, tx1 As Long, ty0 As Long, ty1 As Long
    Dim tx As Long, ty As Long, idx As Long, blk() As Single, rows As Long, tilesAcross As Long
    Dim x As Long, y As Long, gx As Long, gy As Long, bx0 As Long, by0 As Long
    If c0 < 0 Then c0 = 0
    If r0 < 0 Then r0 = 0
    If c1 > ti.width - 1 Then c1 = ti.width - 1
    If r1 > ti.height - 1 Then r1 = ti.height - 1
    nc = c1 - c0 + 1: nr = r1 - r0 + 1
    If nc < 1 Or nr < 1 Then Err.Raise vbObjectError + 1010, "TIFF", "Window outside raster"
    ReDim g(0 To nc - 1, 0 To nr - 1)
    tilesAcross = (ti.width + ti.tw - 1) \ ti.tw
    tx0 = c0 \ ti.tw: tx1 = c1 \ ti.tw
    ty0 = r0 \ ti.th: ty1 = r1 \ ti.th
    For ty = ty0 To ty1
        For tx = tx0 To tx1
            If gCancel Then Err.Raise vbObjectError + 800, "TIFF", "Cancelled"
            If ti.tiled Then
                idx = ty * tilesAcross + tx
                rows = ti.th
            Else
                idx = ty
                rows = ti.th
                If (ty + 1) * ti.th > ti.height Then rows = ti.height - ty * ti.th
            End If
            blk = DecodeBlock(ti, idx, rows)
            bx0 = tx * ti.tw: by0 = ty * ti.th
            For y = MaxL(r0, by0) To MinL(r1, by0 + rows - 1)
                gy = y - r0
                For x = MaxL(c0, bx0) To MinL(c1, bx0 + ti.tw - 1)
                    g(x - c0, gy) = blk((y - by0) * ti.tw + (x - bx0))
                Next
            Next
            DoEvents
        Next
    Next
    TiffReadWindow = g
End Function

Public Function MaxL(ByVal a As Long, ByVal b As Long) As Long
    If a > b Then MaxL = a Else MaxL = b
End Function

Public Function MinL(ByVal a As Long, ByVal b As Long) As Long
    If a < b Then MinL = a Else MinL = b
End Function

' Elevation multiplier to US survey feet.
Public Function ZFactorToFeet(ByRef ti As TiffInfo) As Double
    Dim u As Long: u = ti.vertUnit
    If u = 0 Then
        If ti.linUnit = 9002 Or ti.linUnit = 9003 Then u = ti.linUnit Else u = 9001
    End If
    Select Case u
    Case 9002: ZFactorToFeet = 0.3048 * METERS_TO_US_SURVEY_FEET
    Case 9003: ZFactorToFeet = 1#
    Case Else: ZFactorToFeet = METERS_TO_US_SURVEY_FEET
    End Select
End Function

' ---------------------------------------------------------------- writer
Private Sub PutU16(b() As Byte, ByVal i As Long, ByVal v As Long)
    b(i) = v And 255: b(i + 1) = (v \ 256) And 255
End Sub

Private Sub PutU32(b() As Byte, ByVal i As Long, ByVal v As Double)
    Dim k As Long
    For k = 0 To 3
        b(i + k) = CLng(v - 256# * Int(v / 256#))
        v = Int(v / 256#)
    Next
End Sub

' Writes grid (Single(0..nc-1, 0..nr-1), north row first) as an uncompressed float32 GeoTIFF.
Public Sub WriteGeoTiffF32(ByVal path As String, g() As Single, ByVal originX As Double, ByVal originY As Double, _
                           ByVal cell As Double, ByVal epsg As Long)
    Dim nc As Long, nr As Long, dataBytes As Double, ifdOff As Double, ntags As Long, extra As Long
    Dim hdr() As Byte, ifd() As Byte, f As Integer, e As Long, ext As Long, extBase As Double, i As Long
    Dim ndText As String, gk As Variant, d(0 To 5) As Double, sc(0 To 2) As Double
    nc = UBound(g, 1) + 1: nr = UBound(g, 2) + 1
    dataBytes = CDbl(nc) * nr * 4
    If dataBytes > 2000000000# Then Err.Raise vbObjectError + 1020, "TIFF", "Output grid too large"

    gk = Array(1, 1, 0, 5, 1024, 0, 1, 1, 1025, 0, 1, 1, 3072, 0, 1, epsg, 3076, 0, 1, 9003, 4099, 0, 1, 9003)
    ndText = "-1e+30" & Chr$(0)
    ntags = 15
    ifdOff = 8 + dataBytes
    If ifdOff Mod 2 = 1 Then ifdOff = ifdOff + 1
    extBase = ifdOff + 2 + ntags * 12 + 4
    ' extra area: pixelscale(24) tiepoint(48) geokeys(48) nodata text
    extra = 24 + 48 + (UBound(gk) + 1) * 2 + Len(ndText)
    ReDim ifd(0 To 2 + ntags * 12 + 4 + extra - 1)
    PutU16 ifd, 0, ntags
    e = 2
    ext = 2 + ntags * 12 + 4
    WriteTag ifd, e, 256, 4, 1, nc
    WriteTag ifd, e, 257, 4, 1, nr
    WriteTag ifd, e, 258, 3, 1, 32
    WriteTag ifd, e, 259, 3, 1, 1
    WriteTag ifd, e, 262, 3, 1, 1
    WriteTag ifd, e, 273, 4, 1, 8
    WriteTag ifd, e, 277, 3, 1, 1
    WriteTag ifd, e, 278, 4, 1, nr
    WriteTag ifd, e, 279, 4, 1, dataBytes
    WriteTag ifd, e, 284, 3, 1, 1
    WriteTag ifd, e, 339, 3, 1, 3
    ' 33550 ModelPixelScale
    sc(0) = cell: sc(1) = cell: sc(2) = 0
    WriteTag ifd, e, 33550, 12, 3, extBase + (ext - (2 + ntags * 12 + 4))
    For i = 0 To 2: CopyMemory ifd(ext + 8 * i), sc(i), 8: Next
    ext = ext + 24
    ' 33922 ModelTiepoint
    d(0) = 0: d(1) = 0: d(2) = 0: d(3) = originX: d(4) = originY: d(5) = 0
    WriteTag ifd, e, 33922, 12, 6, extBase + (ext - (2 + ntags * 12 + 4))
    For i = 0 To 5: CopyMemory ifd(ext + 8 * i), d(i), 8: Next
    ext = ext + 48
    ' 34735 GeoKeyDirectory
    WriteTag ifd, e, 34735, 3, UBound(gk) + 1, extBase + (ext - (2 + ntags * 12 + 4))
    For i = 0 To UBound(gk): PutU16 ifd, ext + 2 * i, CLng(gk(i)): Next
    ext = ext + (UBound(gk) + 1) * 2
    ' 42113 GDAL_NODATA
    WriteTag ifd, e, 42113, 2, Len(ndText), extBase + (ext - (2 + ntags * 12 + 4))
    For i = 1 To Len(ndText): ifd(ext + i - 1) = Asc(Mid$(ndText, i, 1)): Next
    PutU32 ifd, 2 + ntags * 12, 0   ' no next IFD

    ReDim hdr(0 To 7)
    hdr(0) = 73: hdr(1) = 73: PutU16 hdr, 2, 42: PutU32 hdr, 4, ifdOff

    If FileExists(path) Then Kill path
    f = FreeFile
    Open path For Binary Access Write As #f
    Put #f, 1, hdr
    Dim row() As Single, r As Long, c As Long
    ReDim row(0 To nc - 1)
    For r = 0 To nr - 1
        For c = 0 To nc - 1: row(c) = g(c, r): Next
        Put #f, 9 + CDbl(r) * nc * 4, row
    Next
    Put #f, ifdOff + 1, ifd
    Close #f
End Sub

Private Sub WriteTag(b() As Byte, ByRef e As Long, ByVal tag As Long, ByVal typ As Long, ByVal cnt As Long, ByVal value As Double)
    PutU16 b, e, tag
    PutU16 b, e + 2, typ
    PutU32 b, e + 4, cnt
    If typ = 3 And cnt = 1 Then
        PutU16 b, e + 8, CLng(value)
    Else
        PutU32 b, e + 8, value
    End If
    e = e + 12
End Sub
