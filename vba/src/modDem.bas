Attribute VB_Name = "modDem"
' Builds an output-CRS (State Plane ftUS) elevation grid over a bbox from one or more GeoTIFF DEMs.
Option Explicit

Private Const COARSE As Long = 16
Private Const MAX_CELLS As Double = 6000000#
Private Const MAX_WINDOW_PX As Double = 16000000#

Public Type DemGrid
    g() As Single        ' (col, row), row 0 = north
    nc As Long
    nr As Long
    originX As Double    ' west edge
    originY As Double    ' north edge
    cell As Double
    epsg As Long
    validCount As Double
End Type

' Picks a cell size close to the requested one but keeping the grid under MAX_CELLS.
Public Function ChooseCell(ByVal w As Double, ByVal h As Double, ByVal wanted As Double) As Double
    Dim c As Double: c = wanted
    If c <= 0 Then c = 3#
    Do While (w / c) * (h / c) > MAX_CELLS
        c = c * 1.25
    Loop
    ChooseCell = c
End Function

Public Function BuildDemGrid(files As Collection, ByVal minX As Double, ByVal minY As Double, ByVal maxX As Double, ByVal maxY As Double, _
                             ByVal outEpsg As Long, ByVal cell As Double, ByVal progressForm As Object) As DemGrid
    Dim dg As DemGrid, i As Long, c As Long, r As Long, f As Variant, k As Long
    cell = ChooseCell(maxX - minX, maxY - minY, cell)
    dg.cell = cell: dg.epsg = outEpsg
    dg.originX = minX: dg.originY = maxY
    dg.nc = Int((maxX - minX) / cell) + 1
    dg.nr = Int((maxY - minY) / cell) + 1
    ReDim dg.g(0 To dg.nc - 1, 0 To dg.nr - 1)
    For r = 0 To dg.nr - 1
        For c = 0 To dg.nc - 1: dg.g(c, r) = NODATA_F: Next
    Next
    k = 0
    For Each f In files
        k = k + 1
        If gCancel Then Err.Raise vbObjectError + 800, "DEM", "Cancelled"
        If Not progressForm Is Nothing Then progressForm.SetProgress CLng(100 * (k - 1) / files.Count), "Reading DEM " & k & "/" & files.Count & ": " & BaseName(CStr(f))
        On Error GoTo FileFail
        AddDemFile dg, CStr(f), progressForm
        On Error GoTo 0
        GoTo NextFile
FileFail:
        WriteLog "DEM skipped " & CStr(f) & ": " & Err.Description
        TiffClose
        If Err.Number = vbObjectError + 800 Then Err.Raise Err.Number, , Err.Description
        Resume NextFile
NextFile:
    Next
    dg.validCount = 0
    For r = 0 To dg.nr - 1
        For c = 0 To dg.nc - 1
            If dg.g(c, r) > -1E+20 Then dg.validCount = dg.validCount + 1
        Next
    Next
    BuildDemGrid = dg
End Function

Private Sub AddDemFile(dg As DemGrid, ByVal path As String, ByVal progressForm As Object)
    Dim ti As TiffInfo, srcEpsg As Long, zf As Double
    Dim mcx As Long, mcy As Long, mx() As Double, my() As Double, i As Long, j As Long
    Dim band0 As Long, bandRows As Long, band1 As Long

    TiffOpen path, ti
    srcEpsg = ti.epsg
    If srcEpsg = 0 Then
        WriteLog "DEM " & BaseName(path) & " has no EPSG code; assuming output CRS"
        srcEpsg = dg.epsg
    End If
    zf = ZFactorToFeet(ti)

    ' Coarse mapping output -> source CRS coordinates.
    mcx = (dg.nc - 1) \ COARSE + 2
    mcy = (dg.nr - 1) \ COARSE + 2
    ReDim mx(0 To mcx - 1, 0 To mcy - 1): ReDim my(0 To mcx - 1, 0 To mcy - 1)
    For j = 0 To mcy - 1
        For i = 0 To mcx - 1
            CrsToCrs dg.epsg, srcEpsg, dg.originX + (i * COARSE + 0.5) * dg.cell, dg.originY - (j * COARSE + 0.5) * dg.cell, mx(i, j), my(i, j)
        Next
        DoEvents
    Next

    bandRows = dg.nr
    band0 = 0
    Do While band0 < dg.nr
        If gCancel Then Err.Raise vbObjectError + 800, "DEM", "Cancelled"
        band1 = band0 + bandRows - 1
        If band1 > dg.nr - 1 Then band1 = dg.nr - 1
        If Not ProcessBand(dg, ti, mx, my, zf, band0, band1) Then
            If bandRows > COARSE Then
                bandRows = MaxL(COARSE, bandRows \ 2)
                GoTo ContinueLoop
            End If
            Err.Raise vbObjectError + 1101, "DEM", "Source window too large; reduce the fence size"
        End If
        band0 = band1 + 1
        If Not progressForm Is Nothing Then progressForm.SetProgress -1, "Resampling " & BaseName(path) & "  row " & band0 & "/" & dg.nr
ContinueLoop:
    Loop
    TiffClose
End Sub

' Returns False if the source window for this band is too large (caller shrinks the band).
Private Function ProcessBand(dg As DemGrid, ti As TiffInfo, mx() As Double, my() As Double, ByVal zf As Double, _
                             ByVal r0 As Long, ByVal r1 As Long) As Boolean
    Dim j0 As Long, j1 As Long, i As Long, j As Long, px As Double, py As Double
    Dim pminX As Double, pmaxX As Double, pminY As Double, pmaxY As Double
    Dim c0 As Long, c1 As Long, w0 As Long, w1 As Long, win() As Single
    Dim c As Long, r As Long, fi As Double, fj As Double, ii As Long, jj As Long, tx As Double, ty As Double
    Dim sx As Double, sy As Double, v As Double

    j0 = r0 \ COARSE: j1 = r1 \ COARSE + 1
    If j1 > UBound(my, 2) Then j1 = UBound(my, 2)
    pminX = 1E+30: pminY = 1E+30: pmaxX = -1E+30: pmaxY = -1E+30
    For j = j0 To j1
        For i = 0 To UBound(mx, 1)
            px = (mx(i, j) - ti.originX) / ti.resX
            py = (ti.originY - my(i, j)) / ti.resY
            If px < pminX Then pminX = px
            If px > pmaxX Then pmaxX = px
            If py < pminY Then pminY = py
            If py > pmaxY Then pmaxY = py
        Next
    Next
    c0 = Int(pminX) - 2: c1 = Int(pmaxX) + 2
    w0 = Int(pminY) - 2: w1 = Int(pmaxY) + 2
    If c1 < 0 Or w1 < 0 Or c0 > ti.width - 1 Or w0 > ti.height - 1 Then ProcessBand = True: Exit Function
    c0 = MaxL(c0, 0): w0 = MaxL(w0, 0): c1 = MinL(c1, ti.width - 1): w1 = MinL(w1, ti.height - 1)
    If CDbl(c1 - c0 + 1) * (w1 - w0 + 1) > MAX_WINDOW_PX Then ProcessBand = False: Exit Function

    win = TiffReadWindow(ti, c0, w0, c1, w1)
    For r = r0 To r1
        fj = r / COARSE: jj = Int(fj): ty = fj - jj
        If jj >= UBound(mx, 2) Then jj = UBound(mx, 2) - 1: ty = 1
        For c = 0 To dg.nc - 1
            If dg.g(c, r) <= -1E+20 Then
                fi = c / COARSE: ii = Int(fi): tx = fi - ii
                If ii >= UBound(mx, 1) Then ii = UBound(mx, 1) - 1: tx = 1
                sx = (mx(ii, jj) * (1 - tx) + mx(ii + 1, jj) * tx) * (1 - ty) + (mx(ii, jj + 1) * (1 - tx) + mx(ii + 1, jj + 1) * tx) * ty
                sy = (my(ii, jj) * (1 - tx) + my(ii + 1, jj) * tx) * (1 - ty) + (my(ii, jj + 1) * (1 - tx) + my(ii + 1, jj + 1) * tx) * ty
                px = (sx - ti.originX) / ti.resX - 0.5 - c0
                py = (ti.originY - sy) / ti.resY - 0.5 - w0
                v = Bilinear(win, px, py)
                If v > -1E+20 Then dg.g(c, r) = v * zf
            End If
        Next
        If (r And 63) = 0 Then DoEvents
    Next
    ProcessBand = True
End Function

Private Function Bilinear(win() As Single, ByVal px As Double, ByVal py As Double) As Double
    Dim x0 As Long, y0 As Long, fx As Double, fy As Double, nx As Long, ny As Long
    Dim a As Single, b As Single, c As Single, d As Single
    nx = UBound(win, 1): ny = UBound(win, 2)
    Bilinear = NODATA_F
    If px < -0.5 Or py < -0.5 Or px > nx + 0.5 Or py > ny + 0.5 Then Exit Function
    x0 = Int(px): y0 = Int(py)
    If x0 < 0 Then x0 = 0
    If y0 < 0 Then y0 = 0
    If x0 > nx - 1 Then x0 = MaxL(nx - 1, 0)
    If y0 > ny - 1 Then y0 = MaxL(ny - 1, 0)
    fx = px - x0: fy = py - y0
    If fx < 0 Then fx = 0
    If fx > 1 Then fx = 1
    If fy < 0 Then fy = 0
    If fy > 1 Then fy = 1
    a = win(x0, y0): b = win(MinL(x0 + 1, nx), y0)
    c = win(x0, MinL(y0 + 1, ny)): d = win(MinL(x0 + 1, nx), MinL(y0 + 1, ny))
    If a > -1E+20 And b > -1E+20 And c > -1E+20 And d > -1E+20 Then
        Bilinear = (a * (1 - fx) + b * fx) * (1 - fy) + (c * (1 - fx) + d * fx) * fy
    Else
        ' nearest valid neighbour
        Dim nxp As Long, nyp As Long
        nxp = MinL(MaxL(CLng(px), 0), nx): nyp = MinL(MaxL(CLng(py), 0), ny)
        If win(nxp, nyp) > -1E+20 Then Bilinear = win(nxp, nyp)
    End If
End Function

' Bounding box (output CRS) of a DEM file - used for index drawing of local files.
Public Function DemFootprintOk(ByVal path As String) As Boolean
    Dim ti As TiffInfo
    On Error GoTo Bad
    TiffOpen path, ti
    TiffClose
    DemFootprintOk = True
    Exit Function
Bad:
    TiffClose
End Function
