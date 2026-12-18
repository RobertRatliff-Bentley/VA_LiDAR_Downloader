Attribute VB_Name = "modTests"
Option Explicit

Private fn As Integer

Private Sub W_(ByVal s As String)
    Print #fn, s
End Sub

Private Sub OpenOut(ByVal name As String)
    fn = FreeFile
    Open Environ$("TEMP") & "\vba_t_" & name & ".txt" For Output As #fn
End Sub

Private Sub CloseOut(ByVal name As String)
    Close #fn
    Dim f As Integer: f = FreeFile
    Open Environ$("TEMP") & "\vba_t_" & name & ".done" For Output As #f: Close #f
End Sub

Public Sub TestBasics()
    On Error GoTo EH
    OpenOut "basics"
    Dim o As Object
    Set o = JsonParse("{""a"":[1,2.5,{""b"":""x\u00e9y""}],""c"":true,""d"":null,""e"":-1.5e2}")
    W_ "json a.count=" & o("a").Count & " a2=" & o("a")(2) & " b=" & o("a")(3)("b") & " c=" & o("c") & " e=" & o("e")
    Dim x As Double, y As Double, lon As Double, lat As Double, ox As Double, oy As Double
    CrsToLL 2284, 11800000#, 3700000#, lon, lat
    W_ "2284->LL " & Format(lon, "0.000000") & " " & Format(lat, "0.000000")
    LLToCrs 2284, lon, lat, x, y
    W_ "LL->2284 " & Format(x, "0.000") & " " & Format(y, "0.000")
    CrsToCrs 26917, 2284, 600000#, 4100000#, ox, oy
    W_ "26917->2284 " & Format(ox, "0.000") & " " & Format(oy, "0.000")
    W_ "EpsgFromDgn=" & EpsgFromDgn() & " masterPerFoot=" & MasterPerFoot()
    W_ "TileIndexLabel: " & TileIndexLabel("USGS_one_meter_x35y406_VA_FEMA_R3_Southwest_A_2016.tif") & " | " & _
      TileIndexLabel("USGS_LPC_VA_FEMA_R3_Southwest_A_2016_E64_LAS_2018 (2018-01-01)")
    W_ "ElevText " & ElevText(1234#) & " IsMajor(1250,50)=" & IsMajor(1250, 50) & " IsMajor(1240,50)=" & IsMajor(1240, 50)
    GoTo Done
EH: W_ "ERROR " & Err.Number & " " & Err.Description & " (" & Err.Source & ")"
Done: CloseOut "basics"
End Sub

Public Sub TestSearch()
    On Error GoTo EH
    OpenOut "search"
    Dim c As Collection, tl As Object, i As Long
    Dim w As Double, s As Double, e As Double, n As Double
    w = -80.06: s = 37.26: e = -80.04: n = 37.28
    Set c = QueryUsgs(w, s, e, n, "DEM")
    W_ "USGS DEM n=" & c.Count
    For i = 1 To MinL(c.Count, 3): Set tl = c(i): W_ "  " & tl("title") & " | " & tl("format") & " | " & tl("size") & " | " & tl("url") & " | " & tl("hasBBox"): Next
    Set c = QueryUsgs(w, s, e, n, "Point Cloud")
    W_ "USGS LPC n=" & c.Count
    For i = 1 To MinL(c.Count, 3): Set tl = c(i): W_ "  " & tl("title") & " | " & tl("url"): Next
    Set c = QueryVgin(w, s, e, n, VGIN_LIDAR_REST_URL, "DEM")
    W_ "VGIN DEM n=" & c.Count
    For i = 1 To MinL(c.Count, 3): Set tl = c(i): W_ "  " & tl("title") & " | " & tl("project") & " | " & tl("url") & " | " & TileIndexLabel(tl("title")): Next
    Set c = QueryVgin(w, s, e, n, VGIN_LIDAR_REST_URL, "Point Cloud")
    W_ "VGIN LPC n=" & c.Count
    For i = 1 To MinL(c.Count, 3): Set tl = c(i): W_ "  " & tl("title") & " | " & tl("project") & " | " & tl("url") & " | " & TileIndexLabel(tl("title")): Next
    GoTo Done
EH: W_ "ERROR " & Err.Number & " " & Err.Description & " (" & Err.Source & ")"
Done: CloseOut "search"
End Sub

Public Sub TestTiff()
    On Error GoTo EH
    OpenOut "tiff"
    Dim ti As TiffInfo, p As String, a() As Single, r As Long, c As Long, sum As Double, cnt As Long
    p = LoadSetting("testDem", "")
    If Not TiffOpen(p, ti) Then W_ "open failed": GoTo Done
    W_ "w=" & ti.width & " h=" & ti.height & " bps=" & ti.bps & " fmt=" & ti.fmt & " comp=" & ti.comp & " pred=" & ti.pred & " tiled=" & ti.tiled & " tw=" & ti.tw & " th=" & ti.th
    W_ "origin=" & ti.originX & "," & ti.originY & " res=" & ti.resX & "," & ti.resY & " epsg=" & ti.epsg & " geo=" & ti.geographic & " lin=" & ti.linUnit & " vert=" & ti.vertUnit & " nodata=" & ti.nodata & " has=" & ti.hasNodata & " zf=" & ZFactorToFeet(ti)
    Dim t0 As Single: t0 = Timer
    a = TiffReadWindow(ti, 5000, 5000, 5099, 5099)
    W_ "read 100x100 in " & Format(Timer - t0, "0.00") & "s"
    For r = 0 To 99: For c = 0 To 99: sum = sum + a(c, r): cnt = cnt + 1: Next: Next
    W_ "mean=" & Format(sum / cnt, "0.0000") & " a(0,0)=" & a(0, 0) & " a(99,0)=" & a(99, 0) & " a(0,99)=" & a(0, 99) & " a(57,33)=" & a(57, 33)
    TiffClose
    GoTo Done
EH: W_ "ERROR " & Err.Number & " " & Err.Description & " (" & Err.Source & ")"
Done: CloseOut "tiff"
End Sub

Public Sub TestDem()
    On Error GoTo EH
    OpenOut "dem"
    Dim ti As TiffInfo, p As String, files As New Collection, cx As Double, cy As Double, x As Double, y As Double
    p = LoadSetting("testDem", "")
    If Not TiffOpen(p, ti) Then W_ "open failed": GoTo Done
    cx = ti.originX + ti.width * ti.resX / 2: cy = ti.originY - ti.height * ti.resY / 2
    TiffClose
    CrsToCrs ti.epsg, 2284, cx, cy, x, y
    files.Add p
    Dim dg As DemGrid, t0 As Single: t0 = Timer
    dg = BuildDemGrid(files, x - 1000, y - 1000, x + 1000, y + 1000, 2284, 0, Nothing)
    W_ "grid nc=" & dg.nc & " nr=" & dg.nr & " cell=" & dg.cell & " valid=" & dg.validCount & " t=" & Format(Timer - t0, "0.0") & "s center=" & dg.g(dg.nc \ 2, dg.nr \ 2)
    Dim minorIv As Double, majorIv As Double, desc As String, slope As Double
    ClassifyTerrain dg, minorIv, majorIv, desc, slope
    W_ "terrain " & desc & " slope=" & Format(slope, "0.0") & " minor=" & minorIv & " major=" & majorIv
    Dim outp As String: outp = Environ$("TEMP") & "\vba_t_dem.tif"
    WriteGeoTiffF32 outp, dg.g, dg.originX, dg.originY, dg.cell, 2284
    Dim t2 As TiffInfo
    If TiffOpen(outp, t2) Then
        Dim a() As Single: a = TiffReadWindow(t2, 0, 0, t2.width - 1, t2.height - 1)
        W_ "readback w=" & t2.width & " h=" & t2.height & " epsg=" & t2.epsg & " origin=" & t2.originX & "," & t2.originY & " res=" & t2.resX & " center=" & a(dg.nc \ 2, dg.nr \ 2)
        TiffClose
    End If
    SmoothGrid dg, 2
    t0 = Timer
    Dim cs As Collection: Set cs = TraceContours(dg, minorIv, Nothing)
    W_ "contours n=" & cs.Count & " t=" & Format(Timer - t0, "0.0") & "s"
    Dim it As Variant, i As Long
    For Each it In cs
        i = i + 1: If i > 3 Then Exit For
        W_ "  item type=" & TypeName(it)
    Next
    GoTo Done
EH: W_ "ERROR " & Err.Number & " " & Err.Description & " (" & Err.Source & ") line " & Erl
Done: CloseOut "dem"
End Sub

Private Function CountOnLevel(ByVal nm As String) As Long
    Dim lv As Level, sc As New ElementScanCriteria, ee As ElementEnumerator
    Set lv = FindLevel(nm): If lv Is Nothing Then Exit Function
    sc.ExcludeAllLevels: sc.IncludeLevel lv
    Set ee = ActiveModelReference.Scan(sc)
    Do While ee.MoveNext: CountOnLevel = CountOnLevel + 1: Loop
End Function

Public Sub TestDgn()
    On Error GoTo EH
    OpenOut "dgn"
    Dim ti As TiffInfo, p As String, files As New Collection, cx As Double, cy As Double, x As Double, y As Double
    p = LoadSetting("testDem", "")
    If Not TiffOpen(p, ti) Then W_ "open failed": GoTo Done
    cx = ti.originX + ti.width * ti.resX / 2: cy = ti.originY - ti.height * ti.resY / 2
    TiffClose
    CrsToCrs ti.epsg, 2284, cx, cy, x, y
    files.Add p
    Dim dg As DemGrid
    dg = BuildDemGrid(files, x - 400, y - 400, x + 400, y + 400, 2284, 0, Nothing)
    SmoothGrid dg, 2
    Dim cs As Collection: Set cs = TraceContours(dg, 10, Nothing)
    W_ "contours=" & cs.Count & " " & PlacementNote()
    Dim nMaj As Long, nMin As Long, nLab As Long
    Dim sym As Variant: sym = DefaultContourSymbology()
    sym(SYM_MAJOR) = Array(CONTOUR_MAJOR_LEVEL_NAME, 3, "3", 4)
    sym(SYM_MINOR_TEXT) = Array(CONTOUR_MINOR_TEXT_LEVEL_NAME, 5, "0", 3)
    WriteContours cs, 2284, 10, 50, True, True, 300, 8, True, 1.5, sym, nMaj, nMin, nLab, Nothing
    W_ "written major=" & nMaj & " minor=" & nMin & " labels=" & nLab
    W_ "on levels: maj=" & CountOnLevel(CONTOUR_MAJOR_LEVEL_NAME) & " majTxt=" & CountOnLevel(CONTOUR_MAJOR_TEXT_LEVEL_NAME) & " min=" & CountOnLevel(CONTOUR_MINOR_LEVEL_NAME) & " minTxt=" & CountOnLevel(CONTOUR_MINOR_TEXT_LEVEL_NAME)
    Dim sc2 As New ElementScanCriteria, ee2 As ElementEnumerator
    sc2.ExcludeAllLevels: sc2.IncludeLevel FindLevel(CONTOUR_MAJOR_LEVEL_NAME)
    Set ee2 = ActiveModelReference.Scan(sc2)
    If ee2.MoveNext Then W_ "first major color=" & ee2.Current.Color & " style=" & ee2.Current.LineStyle.Name & " weight=" & ee2.Current.LineWeight
    Dim tl As Object, lon As Double, lat As Double
    Set tl = NewDict()
    tl("title") = "USGS_one_meter_x35y406_VA_FEMA_R3_Southwest_A_2016.tif": tl("hasBBox") = True
    CrsToLL 2284, x - 300, y - 300, lon, lat: tl("minX") = lon: tl("minY") = lat
    CrsToLL 2284, x + 300, y + 300, lon, lat: tl("maxX") = lon: tl("maxY") = lat
    W_ "footprint=" & DrawTileFootprint(tl, 2284) & " index elems=" & CountOnLevel(INDEX_LEVEL_NAME)
    Dim e As Element, ee As ElementEnumerator, sc As New ElementScanCriteria, rg As Range3d
    sc.ExcludeAllLevels: sc.IncludeLevel FindLevel(CONTOUR_MINOR_TEXT_LEVEL_NAME)
    Set ee = ActiveModelReference.Scan(sc)
    Do While ee.MoveNext
        If ee.Current.IsTextElement Then Exit Do
    Loop
    If Not ee.Current Is Nothing Then
        Set e = ee.Current: rg = e.Range
        W_ "first label type=" & e.Type & " text='" & e.AsTextElement.Text & "' range=" & Format(rg.High.X - rg.Low.X, "0.00") & "x" & Format(rg.High.Y - rg.Low.Y, "0.00") & " z=" & Format(rg.Low.Z, "0.00") & " color=" & e.Color & " weight=" & e.LineWeight & " tsColor=" & e.AsTextElement.TextStyle.Color & " lvl=" & e.Level.Name
    End If
    If LoadSetting("testKeep", "0") <> "1" Then
        W_ "removed contours=" & RemovePreviousContours() & " index=" & RemoveElementsOnLevels(Array(INDEX_LEVEL_NAME))
        W_ "after: maj=" & CountOnLevel(CONTOUR_MAJOR_LEVEL_NAME) & " idx=" & CountOnLevel(INDEX_LEVEL_NAME)
    End If
    GoTo Done
EH: W_ "ERROR " & Err.Number & " " & Err.Description & " (" & Err.Source & ")"
Done: CloseOut "dgn"
End Sub

Private Function RgS(te As TextElement) As String
    Dim r As Range3d: r = te.Range
    RgS = "h=" & te.TextStyle.Height & " w=" & te.TextStyle.Width & " range " & Format(r.High.X - r.Low.X, "0.000") & "x" & Format(r.High.Y - r.Low.Y, "0.000")
End Function

Public Sub TestText()
    On Error GoTo EH
    OpenOut "text"
    Dim te As TextElement, o As Point3d, m As Matrix3d, r As Range3d, k As Double, tx As Variant
    Dim was As Boolean: was = ActiveSettings.AnnotationScaleEnabled: ActiveSettings.AnnotationScaleEnabled = False
    For Each tx In Array("1450", "x35y406", "Fg")
        m = Matrix3dIdentity
        Set te = CreateTextElement1(Nothing, CStr(tx), o, m): te.TextStyle.Height = 8: te.TextStyle.Width = 8
        r = te.Range: k = r.High.Y - r.Low.Y
        W_ tx & " h=8 -> " & RgS(te) & " low.y=" & Format(r.Low.Y, "0.00")
        te.TextStyle.Height = 8 * 8 / k: te.TextStyle.Width = 8 * 8 / k
        W_ "   corrected " & RgS(te)
        m = Matrix3dFromAxisAndRotationAngle(2, 0.5)
        Set te = CreateTextElement1(Nothing, CStr(tx), o, m): te.TextStyle.Height = 4: te.TextStyle.Width = 4
        W_ "   rot h=4 " & RgS(te)
    Next
    ActiveSettings.AnnotationScaleEnabled = was
    W_ "active h=" & ActiveSettings.TextStyle.Height & " ann=" & ActiveSettings.AnnotationScaleEnabled
    GoTo Done
EH: W_ "ERROR " & Err.Number & " " & Err.Description & " (" & Err.Source & ")"
    Resume Next
Done: CloseOut "text"
End Sub
Public Sub RestoreTextSize()
    OpenOut "rts"
    ActiveSettings.TextStyle.Height = 0.01: ActiveSettings.TextStyle.Width = 0.01
    W_ "active h=" & ActiveSettings.TextStyle.Height & " w=" & ActiveSettings.TextStyle.Width
    CloseOut "rts"
End Sub

Public Sub TestTextVis()
    On Error GoTo EH
    OpenOut "vis"
    Dim te As TextElement, o As Point3d, m As Matrix3d, ln As LineElement, a As Point3d, b As Point3d, ids As String
    Dim was As Boolean: was = ActiveSettings.AnnotationScaleEnabled: ActiveSettings.AnnotationScaleEnabled = False
    o.X = 50000: o.Y = 50000
    m = Matrix3dIdentity
    Set te = CreateTextElement1(Nothing, "1450", o, m): te.TextStyle.Height = 8: te.TextStyle.Width = 8 * 0.8
    ActiveModelReference.AddElement te: ids = DLongToString(te.ID)
    a = o: a.X = o.X - 3: b = a: b.Y = a.Y + 8
    Set ln = CreateLineElement2(Nothing, a, b): ActiveModelReference.AddElement ln: ids = ids & "," & DLongToString(ln.ID)
    a = o: a.X = o.X - 5: b = a: b.X = o.X + 30
    Set ln = CreateLineElement2(Nothing, a, b): ActiveModelReference.AddElement ln: ids = ids & "," & DLongToString(ln.ID)
    ActiveSettings.AnnotationScaleEnabled = was
    W_ ids
    GoTo Done
EH: W_ "ERROR " & Err.Number & " " & Err.Description
Done: CloseOut "vis"
End Sub


Public Sub ViewZoomTest()
    OpenOut "vz"
    Dim v As View, c As Point3d, e As Point3d
    Set v = ActiveDesignFile.Views(1)
    Dim svO As Point3d, svE As Point3d: svO = v.Origin: svE = v.Extents
    StoreSetting "svO", svO.X & "|" & svO.Y & "|" & svO.Z: StoreSetting "svE", svE.X & "|" & svE.Y & "|" & svE.Z
    e = v.Extents: e.X = 50: e.Y = 50 * svE.Y / svE.X
    c.X = 50012 - e.X / 2: c.Y = 50002 - e.Y / 2: c.Z = svO.Z
    v.Extents = e: v.Origin = c
    v.Redraw
    W_ "zoomed " & v.Extents.X & " x " & v.Extents.Y & " rot-ok"
    CloseOut "vz"
End Sub

Public Sub ViewRestoreTest()
    Dim v As View, a As Variant, b As Variant, o As Point3d, e As Point3d
    Set v = ActiveDesignFile.Views(1)
    a = Split(LoadSetting("svO", ""), "|"): b = Split(LoadSetting("svE", ""), "|")
    If UBound(a) < 2 Then Exit Sub
    o.X = CDbl(a(0)): o.Y = CDbl(a(1)): o.Z = CDbl(a(2)): e.X = CDbl(b(0)): e.Y = CDbl(b(1)): e.Z = CDbl(b(2))
    v.Extents = e: v.Origin = o: v.Redraw
End Sub

Public Sub DeleteVisTest()
    Dim v As Variant, e As Element
    On Error Resume Next
    For Each v In Array("7641", "7642", "7643")
        Set e = ActiveModelReference.GetElementByID(DLongFromString(CStr(v)))
        If Not e Is Nothing Then ActiveModelReference.RemoveElement e
        Set e = Nothing
    Next
End Sub

Public Sub TestColor()
    On Error GoTo EH
    OpenOut "color"
    Dim te As TextElement, o As Point3d, m As Matrix3d, ts As TextStyle
    m = Matrix3dIdentity
    Set te = CreateTextElement1(Nothing, "1450", o, m)
    W_ "new color=" & te.Color & " ts=" & te.TextStyle.Color
    te.Color = 3: W_ "after Color=3: " & te.Color & " ts=" & te.TextStyle.Color
    te.TextStyle.Height = 8: W_ "after height: " & te.Color & " ts=" & te.TextStyle.Color
    te.TextStyle.Color = 3: W_ "after ts.Color=3: " & te.Color & " ts=" & te.TextStyle.Color
    Set te = CreateTextElement1(Nothing, "1450", o, m)
    te.TextStyle.Height = 8: te.TextStyle.Color = 3: te.Color = 3
    W_ "ts first then color: " & te.Color & " ts=" & te.TextStyle.Color
    GoTo Done
EH: W_ "ERROR " & Err.Number & " " & Err.Description
    Resume Next
Done: CloseOut "color"
End Sub
