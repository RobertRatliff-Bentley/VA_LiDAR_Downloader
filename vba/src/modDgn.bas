Attribute VB_Name = "modDgn"
' DGN output: levels, tile index, contours with labels and halos, removal by level, raster / point-cloud attach.
Option Explicit

Private Const MAX_LINE_VERTS As Long = 4900
Private mClipShape As Element
' Symbology table indexes: each entry is Array(levelName, color, lineStyleName).
Public Const SYM_MAJOR As Long = 0
Public Const SYM_MAJOR_TEXT As Long = 1
Public Const SYM_MINOR As Long = 2
Public Const SYM_MINOR_TEXT As Long = 3


Public Function FindLevel(ByVal name As String) As Level
    Dim lv As Level
    For Each lv In ActiveDesignFile.Levels
        If StrComp(lv.Name, name, vbTextCompare) = 0 Then Set FindLevel = lv: Exit Function
    Next
End Function

Public Function EnsureLevel(ByVal name As String, ByVal color As Long, ByVal weight As Long, Optional ByVal ls As LineStyle = Nothing) As Level
    Dim lv As Level
    Set lv = FindLevel(name)
    If lv Is Nothing Then
        Set lv = ActiveDesignFile.AddNewLevel(name)
        On Error Resume Next
        lv.ElementColor = color
        lv.ElementLineWeight = weight
        If Not ls Is Nothing Then lv.ElementLineStyle = ls
        On Error GoTo 0
        ActiveDesignFile.Levels.Rewrite
    End If
    Set EnsureLevel = lv
End Function

' Line style by name ("0".."7" or any style in the DGN / its libraries). Falls back to solid "0".
Public Function ResolveLineStyle(ByVal name As String) As LineStyle
    Dim ls As LineStyle
    On Error Resume Next
    name = Trim$(name)
    If Len(name) = 0 Then name = "0"
    Set ls = ActiveDesignFile.LineStyles(name)
    If ls Is Nothing Then
        LogMessage "Line style not found", "'" & name & "' - using solid (0).", True
        Set ls = ActiveDesignFile.LineStyles("0")
    End If
    Set ResolveLineStyle = ls
End Function

Private Function P3(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Point3d
    P3.X = x: P3.Y = y: P3.Z = z
End Function

' Adds a linestring (feet coordinates in output CRS), splitting long lines.
Public Function AddPolyline(xs() As Double, ys() As Double, ByVal zFt As Double, ByVal lv As Level, ByVal color As Long, ByVal weight As Long, _
                            Optional ByVal ls As LineStyle = Nothing) As Long
    Dim n As Long, s As Long, e As Long, i As Long, pts() As Point3d, el As LineElement
    n = UBound(xs) + 1
    If n < 2 Then Exit Function
    s = 0
    Do While s < n - 1
        e = s + MAX_LINE_VERTS - 1
        If e > n - 1 Then e = n - 1
        ReDim pts(0 To e - s)
        For i = s To e
            pts(i - s) = ToMaster(xs(i), ys(i), zFt)
        Next
        Set el = CreateLineElement1(Nothing, pts)
        el.Level = lv
        el.Color = color
        el.LineWeight = weight
        If Not ls Is Nothing Then el.LineStyle = ls
        ActiveModelReference.AddElement el
        AddPolyline = AddPolyline + 1
        s = e
    Loop
End Function

' Text centered on (x, y) feet, rotated theta radians.
Public Function AddCenteredText(ByVal txt As String, ByVal x As Double, ByVal y As Double, ByVal zFt As Double, ByVal theta As Double, _
                                ByVal heightFt As Double, ByVal lv As Level, ByVal color As Long, Optional ByVal weight As Long = -1) As Boolean
    Dim te As TextElement, m As Matrix3d, org As Point3d, rg As Range3d, off As Point3d, h As Double, ann As Boolean
    ' Text sizes are model feet; the model's annotation scale would otherwise multiply them (e.g. x600 at 1"=50').
    ann = ActiveSettings.AnnotationScaleEnabled
    If ann Then ActiveSettings.AnnotationScaleEnabled = False
    On Error GoTo Fail
    org = ToMaster(x, y, zFt)
    h = heightFt * MasterPerFoot()
    m = Matrix3dFromAxisAndRotationAngle(2, theta)
    Set te = CreateTextElement1(Nothing, txt, org, m)
    te.TextStyle.Height = h
    te.TextStyle.Width = h * 0.8
    te.TextStyle.Color = color
    te.Level = lv
    te.Color = color
    If weight >= 0 Then te.LineWeight = weight
    rg = te.Range
    off.X = org.X - (rg.Low.X + rg.High.X) / 2
    off.Y = org.Y - (rg.Low.Y + rg.High.Y) / 2
    off.Z = 0
    te.Move off
    If ann Then ActiveSettings.AnnotationScaleEnabled = True
    ActiveModelReference.AddElement te
    AddCenteredText = True
    Exit Function
Fail:
    If ann Then ActiveSettings.AnnotationScaleEnabled = True
    Err.Raise Err.Number, Err.Source, Err.Description
End Function

' Filled rotated rectangle (label halo / mask) centred on (x, y) feet.
Public Sub AddHalo(ByVal x As Double, ByVal y As Double, ByVal zFt As Double, ByVal theta As Double, ByVal halfW As Double, ByVal halfH As Double, ByVal lv As Level)
    Dim pts(0 To 4) As Point3d, lx As Variant, ly As Variant, i As Long, c As Double, s As Double, sh As ShapeElement
    lx = Array(-halfW, halfW, halfW, -halfW, -halfW)
    ly = Array(-halfH, -halfH, halfH, halfH, -halfH)
    c = Cos(theta): s = Sin(theta)
    For i = 0 To 4
        pts(i) = ToMaster(x + lx(i) * c - ly(i) * s, y + lx(i) * s + ly(i) * c, zFt - 0.01)
    Next
    Set sh = CreateShapeElement1(Nothing, pts, msdFillModeFilled)
    sh.Level = lv
    sh.Color = HALO_FILL_COLOR
    On Error Resume Next
    sh.LineStyle = ActiveDesignFile.LineStyles("0")
    sh.FillColor = HALO_FILL_COLOR
    On Error GoTo 0
    ActiveModelReference.AddElement sh
End Sub

' ------------------------------------------------------------------------------ contours
Public Function DefaultContourSymbology() As Variant
    DefaultContourSymbology = Array(Array(CONTOUR_MAJOR_LEVEL_NAME, CONTOUR_MAJOR_COLOR, "0", CONTOUR_MAJOR_WEIGHT), _
                                    Array(CONTOUR_MAJOR_TEXT_LEVEL_NAME, CONTOUR_MAJOR_COLOR, "0", CONTOUR_TEXT_WEIGHT), _
                                    Array(CONTOUR_MINOR_LEVEL_NAME, CONTOUR_MINOR_COLOR, "0", CONTOUR_MINOR_WEIGHT), _
                                    Array(CONTOUR_MINOR_TEXT_LEVEL_NAME, CONTOUR_MINOR_COLOR, "0", CONTOUR_TEXT_WEIGHT))
End Function

' Writes contours on the levels / colors / line styles / weights in sym. Returns major / minor / label counts in the out parameters.
Public Sub WriteContours(contours As Collection, ByVal outEpsg As Long, ByVal minorIv As Double, ByVal majorIv As Double, _
                         ByVal doLabels As Boolean, ByVal doMinorLabels As Boolean, ByVal spacingFt As Double, ByVal textH As Double, _
                         ByVal maskBreak As Boolean, ByVal haloPad As Double, ByVal sym As Variant, _
                         ByRef nMajor As Long, ByRef nMinor As Long, ByRef nLabels As Long, ByVal progressForm As Object)
    Dim lvs(0 To 3) As Level, lss(0 To 3) As LineStyle, clr(0 To 3) As Long, wt(0 To 3) As Long, g As Long
    Dim ct As Variant, elev As Double, isMaj As Boolean, iLine As Long, iText As Long, doLab As Boolean, nLines As Long
    Dim xs() As Double, ys() As Double, total As Double, k As Long, i As Long, nLab As Long, stp As Double
    Dim st() As Double, gs() As Double, ge() As Double, lx() As Double, ly() As Double, lt() As Double
    Dim txt As String, halfW As Double, halfH As Double, charW As Double, pieces As Collection, pc As Variant
    Dim spacing As Double, pad As Double, zFt As Double, is3D As Boolean, sx() As Double, sy() As Double

    nMajor = 0: nMinor = 0: nLabels = 0
    If contours Is Nothing Then Exit Sub
    If contours.Count = 0 Or minorIv <= 0 Then Exit Sub
    If majorIv < minorIv Then
        majorIv = minorIv * 5
    ElseIf Abs(majorIv / minorIv - Round(majorIv / minorIv)) > 0.000001 Then
        LogMessage "Contour interval warning", "Major (" & ShortNum(majorIv) & ") is not a multiple of Minor (" & ShortNum(minorIv) & "); some major contours will be missing.", True
    End If
    If IsEmpty(sym) Then sym = DefaultContourSymbology()

    BeginPlacement outEpsg
    LogMessage "Contour placement", PlacementNote()
    is3D = ActiveModelReference.Is3D
    Dim defSym As Variant, lvName As String: defSym = DefaultContourSymbology()
    For g = 0 To 3
        clr(g) = CLng(sym(g)(1))
        If clr(g) < 0 Or clr(g) > 254 Then clr(g) = CLng(defSym(g)(1))
        wt(g) = -1
        If UBound(sym(g)) >= 3 Then wt(g) = CLng(sym(g)(3))
        If wt(g) < 0 Or wt(g) > 31 Then wt(g) = CLng(defSym(g)(3))
        lvName = Trim$(CStr(sym(g)(0)))
        If Len(lvName) = 0 Then lvName = CStr(defSym(g)(0))
        Set lss(g) = ResolveLineStyle(CStr(sym(g)(2)))
        Set lvs(g) = EnsureLevel(lvName, clr(g), wt(g), lss(g))
        LogMessage "Contour level", lvName & "  color " & clr(g) & "  style " & lss(g).Name & "  weight " & wt(g)
    Next

    textH = MaxD(0.5, textH)
    spacing = MaxD(50#, spacingFt)
    pad = MaxD(0.5, haloPad)
    charW = textH * 0.8

    For Each ct In contours
        k = k + 1
        If (k Mod 50) = 0 Then
            If Not progressForm Is Nothing Then progressForm.SetProgress CLng(100# * k / contours.Count), "Writing contours " & k & "/" & contours.Count
            DoEvents
            If gCancel Then Err.Raise vbObjectError + 800, "Contours", "Cancelled"
        End If
        elev = ct(0): xs = ct(1): ys = ct(2)
        If is3D Then zFt = elev Else zFt = 0
        isMaj = IsMajor(elev, majorIv)
        If isMaj Then
            iLine = SYM_MAJOR: iText = SYM_MAJOR_TEXT: doLab = doLabels
        Else
            iLine = SYM_MINOR: iText = SYM_MINOR_TEXT: doLab = doMinorLabels
        End If
        txt = ElevText(elev)
        total = PolyLength(xs, ys)
        nLab = 0
        If total >= 80# And doLab Then
            If total <= spacing Then
                nLab = 1: ReDim st(0 To 0): st(0) = total * 0.5
            Else
                nLab = Int(total / spacing)
                If nLab < 1 Then nLab = 1
                ReDim st(0 To nLab - 1)
                stp = total / (nLab + 1)
                For i = 0 To nLab - 1: st(i) = stp * (i + 1): Next
            End If
            halfW = (Len(txt) * charW + 2# * pad) * 0.5
            halfH = textH * 0.5 + pad
            ReDim gs(0 To nLab - 1): ReDim ge(0 To nLab - 1)
            ReDim lx(0 To nLab - 1): ReDim ly(0 To nLab - 1): ReDim lt(0 To nLab - 1)
            For i = 0 To nLab - 1
                PointAt xs, ys, st(i), lx(i), ly(i), lt(i)
                If lt(i) > 1.5707963267949 Then
                    lt(i) = lt(i) - 3.14159265358979
                ElseIf lt(i) < -1.5707963267949 Then
                    lt(i) = lt(i) + 3.14159265358979
                End If
                gs(i) = st(i) - halfW: ge(i) = st(i) + halfW
            Next
        End If
        If nLab > 0 And maskBreak Then
            Set pieces = SplitByGaps(xs, ys, gs, ge, nLab)
        Else
            Set pieces = New Collection
            pieces.Add Array(xs, ys)
        End If
        nLines = 0
        For Each pc In pieces
            sx = pc(0): sy = pc(1)
            nLines = nLines + AddPolyline(sx, sy, zFt, lvs(iLine), clr(iLine), wt(iLine), lss(iLine))
        Next
        If isMaj Then nMajor = nMajor + nLines Else nMinor = nMinor + nLines
        For i = 0 To nLab - 1
            If maskBreak Then AddHalo lx(i), ly(i), zFt, lt(i), halfW, halfH, lvs(iText)
            On Error Resume Next
            If AddCenteredText(txt, lx(i), ly(i), zFt, lt(i), textH, lvs(iText), clr(iText), wt(iText)) Then nLabels = nLabels + 1
            If Err.Number <> 0 Then WriteLog "Label failed: " & Err.Description: Err.Clear
            On Error GoTo 0
        Next
    Next
    LogMessage "Generated VDOT Contours & Masked Labels", "Major Segments: " & nMajor & " | Minor: " & nMinor & " | Labels: " & nLabels
End Sub
' ------------------------------------------------------------------------------ removal
Public Function RemoveElementsOnLevels(names As Variant) As Long
    Dim nm As Variant, lv As Level, sc As ElementScanCriteria, ee As ElementEnumerator, arr() As Element, i As Long, any_ As Boolean
    Set sc = New ElementScanCriteria
    sc.ExcludeAllLevels
    For Each nm In names
        Set lv = FindLevel(CStr(nm))
        If Not lv Is Nothing Then sc.IncludeLevel lv: any_ = True
    Next
    If Not any_ Then Exit Function
    Set ee = ActiveModelReference.Scan(sc)
    arr = ee.BuildArrayFromContents
    On Error Resume Next
    For i = LBound(arr) To UBound(arr)
        ActiveModelReference.RemoveElement arr(i)
        If Err.Number = 0 Then RemoveElementsOnLevels = RemoveElementsOnLevels + 1
        Err.Clear
    Next
End Function

' Clears the given contour levels (the four in use), the default GIS_USGS levels and the legacy SURVEY_LiDAR_Contours levels.
Public Function RemovePreviousContours(Optional ByVal levelNames As Variant) As Long
    Dim names As Collection, nm As Variant, arr() As String, i As Long
    Set names = New Collection
    On Error Resume Next
    If Not IsMissing(levelNames) Then
        For Each nm In levelNames
            If Len(Trim$(CStr(nm))) > 0 Then names.Add Trim$(CStr(nm)), LCase$(Trim$(CStr(nm)))
        Next
    End If
    For Each nm In Array(CONTOUR_MAJOR_LEVEL_NAME, CONTOUR_MAJOR_TEXT_LEVEL_NAME, CONTOUR_MINOR_LEVEL_NAME, CONTOUR_MINOR_TEXT_LEVEL_NAME)
        names.Add CStr(nm), LCase$(CStr(nm))
    Next
    For Each nm In Split(LEGACY_CONTOUR_LEVELS, "|")
        names.Add CStr(nm), LCase$(CStr(nm))
    Next
    On Error GoTo 0
    ReDim arr(0 To names.Count - 1)
    For i = 1 To names.Count: arr(i - 1) = names(i): Next
    RemovePreviousContours = RemoveElementsOnLevels(arr)
End Function

' ------------------------------------------------------------------------------ tile index
' Draws the red footprint and centred index label for a tile Dictionary (WGS84 bbox).
Public Function DrawTileFootprint(ByVal t As Object, ByVal outEpsg As Long) As Boolean
    Dim lv As Level, pts(0 To 4) As Point3d, lon As Variant, lat As Variant, i As Long, x As Double, y As Double
    Dim sh As ShapeElement, minX As Double, minY As Double, maxX As Double, maxY As Double, lbl As String, h As Double
    If Not t("hasBBox") Then Exit Function
    lon = Array(t("minX"), t("maxX"), t("maxX"), t("minX"), t("minX"))
    lat = Array(t("minY"), t("minY"), t("maxY"), t("maxY"), t("minY"))
    BeginPlacement outEpsg
    minX = 1E+30: minY = 1E+30: maxX = -1E+30: maxY = -1E+30
    For i = 0 To 4
        LLToCrs outEpsg, CDbl(lon(i)), CDbl(lat(i)), x, y
        pts(i) = ToMaster(x, y, 0)
        If i < 4 Then
            minX = MinD(minX, x): maxX = MaxD(maxX, x): minY = MinD(minY, y): maxY = MaxD(maxY, y)
        End If
    Next
    Set lv = EnsureLevel(INDEX_LEVEL_NAME, TILE_INDEX_COLOR, 2)
    Set sh = CreateShapeElement1(Nothing, pts, msdFillModeNotFilled)
    sh.Level = lv
    sh.Color = TILE_INDEX_COLOR
    sh.LineWeight = 2
    ActiveModelReference.AddElement sh
    lbl = TileIndexLabel(CStr(t("title")))
    If Len(lbl) > 0 Then
        h = MaxD(MinD(maxX - minX, maxY - minY) / 12#, 1#)
        On Error Resume Next
        AddCenteredText lbl, (minX + maxX) / 2, (minY + maxY) / 2, 0, 0, h, lv, TILE_INDEX_COLOR
        If Err.Number <> 0 Then WriteLog "Index label failed: " & Err.Description
        On Error GoTo 0
    End If
    DrawTileFootprint = True
End Function

' ------------------------------------------------------------------------------ attach / clip
Public Function AttachRaster(ByVal path As String) As Boolean
    If Not FileExists(path) Then Exit Function
    EnsureLevel RASTER_DEM_LEVEL_NAME, 2, 0
    CadInputQueue.SendKeyin "ACTIVE LEVEL """ & RASTER_DEM_LEVEL_NAME & """"
    CadInputQueue.SendKeyin "RASTER ATTACH INTERACTIVE OFF """ & path & """"
    LogMessage "DEM Raster Attached", path
    AttachRaster = True
End Function

Public Function PodFor(ByVal path As String) As String
    Dim pod As String
    Select Case ExtOf(path)
    Case ".pod": PodFor = path
    Case ".las", ".laz"
        pod = StripExt(path) & ".pod"
        If FileExists(pod) Then
            If FileSize(pod) > 0 And FileDateTime(pod) >= FileDateTime(path) Then PodFor = pod
        End If
    End Select
End Function

' Attaches a .pod (or the up-to-date .pod beside a LAS/LAZ). LAS/LAZ without a POD open MicroStation's
' POD convert dialog. Returns "attached", "convert", or "".
Public Function AttachPointCloud(ByVal path As String) As String
    Dim pod As String, tmp As String
    If Not FileExists(path) Then Exit Function
    EnsureLevel POINTCLOUD_LEVEL_NAME, 3, 0
    pod = PodFor(path)
    If Len(pod) > 0 Then
        If PointCloudAttached(pod) Then
            LogMessage "Point cloud already attached", pod
            AttachPointCloud = "attached"
            Exit Function
        End If
    End If
    CadInputQueue.SendKeyin "ACTIVE LEVEL """ & POINTCLOUD_LEVEL_NAME & """"
    If Len(pod) > 0 Then
        CadInputQueue.SendKeyin "POINTCLOUD ATTACH """ & pod & """"
        MarkPointCloudAttached pod
        LogMessage "Point Cloud Attach Queued", pod
        AttachPointCloud = "attached"
    Else
        tmp = StripExt(path) & ".pod_tmp"
        If FileExists(tmp) Then
            On Error Resume Next
            Kill tmp
            If Err.Number <> 0 Then LogMessage "Stale POD temp file is locked", "Restart MicroStation and delete " & tmp, True
            On Error GoTo 0
        End If
        CadInputQueue.SendKeyin "POINTCLOUD ATTACH """ & path & """"
        MarkPointCloudAttached StripExt(path) & ".pod"
        LogMessage "POD conversion: choose settings and click OK", "Save the POD next to the source as '" & StripExt(BaseName(path)) & ".pod' so future runs attach it automatically."
        AttachPointCloud = "convert"
    End If
End Function

' VBA cannot read a point cloud attachment's file name, so attachments made by this app are recorded
' per DGN; a record only counts while the model still holds a point cloud element (type 106).
Private Function AttachKey(ByVal pod As String) As String
    AttachKey = LCase$(ActiveDesignFile.FullName & "|" & ActiveModelReference.Name & "|" & pod)
End Function

Public Function PointCloudAttached(ByVal pod As String) As Boolean
    Dim ee As ElementEnumerator, sc As New ElementScanCriteria
    On Error Resume Next
    If GetSetting(REG_APP, "AttachedPointClouds", AttachKey(pod), "") <> "1" Then Exit Function
    sc.ExcludeAllTypes
    sc.IncludeType 106
    Set ee = ActiveModelReference.Scan(sc)
    PointCloudAttached = ee.MoveNext
    Err.Clear
End Function

Private Sub MarkPointCloudAttached(ByVal pod As String)
    On Error Resume Next
    SaveSetting REG_APP, "AttachedPointClouds", AttachKey(pod), "1"
    Err.Clear
End Sub

Public Function ClipRastersToFence() As Boolean
    Dim fc As Fence, rg As Range3d, c As Point3d
    Set fc = ActiveDesignFile.Fence
    If Not fc.IsDefined Then Exit Function
    rg = FenceRange()
    c.X = (rg.Low.X + rg.High.X) / 2: c.Y = (rg.Low.Y + rg.High.Y) / 2: c.Z = 0
    CadInputQueue.SendKeyin "RASTER SELECT ALL"
    CadInputQueue.SendKeyin "RASTER CLIP BOUNDARY FENCE"
    CadInputQueue.SendDataPoint c, 1
    CadInputQueue.SendKeyin "RASTER DESELECT ALL"
    ClipRastersToFence = True
End Function

' Point clouds have no fence clip key-in, so a temporary shape is built from the fence and used with
' POINTCLOUD CLIP ELEMENT ("Apply to all" in the tool settings clips every attached cloud). Everything is
' queued after any pending POINTCLOUD ATTACH, and the shape is removed by a queued macro once clipped.
Public Function ClipPointCloudsToFence() As Boolean
    Dim sh As Element, rg As Range3d, p As Point3d, v() As Point3d
    If Not FenceDefined() Then Exit Function
    Set sh = ActiveDesignFile.Fence.CreateElement
    rg = sh.Range
    If sh.IsShapeElement Then
        v = sh.AsShapeElement.GetVertices()
        p = v(LBound(v))
    Else
        p.X = rg.Low.X: p.Y = (rg.Low.Y + rg.High.Y) / 2: p.Z = rg.Low.Z
    End If
    ZoomViewToRange rg, 1
    ActiveModelReference.AddElement sh
    Set mClipShape = sh
    CadInputQueue.SendKeyin "POINTCLOUD CLIP ELEMENT"
    CadInputQueue.SendDataPoint p, 1
    CadInputQueue.SendDataPoint p, 1
    CadInputQueue.SendReset
    CadInputQueue.SendKeyin "VBA RUN [VA_LiDAR_Downloader]modDgn.RemoveClipShape"
    LogMessage "Point cloud clip to fence queued"
    ClipPointCloudsToFence = True
End Function

Public Sub RemoveClipShape()
    On Error Resume Next
    If mClipShape Is Nothing Then Exit Sub
    ActiveModelReference.RemoveElement ActiveModelReference.GetElementByID(mClipShape.ID)
    Set mClipShape = Nothing
    CadInputQueue.SendKeyin "CHOOSE ELEMENT"
    Err.Clear
End Sub

Public Sub ZoomViewToRange(rg As Range3d, ByVal viewNo As Long)
    Dim vw As View, o As Point3d, e As Point3d, aspect As Double
    On Error Resume Next
    Set vw = ActiveDesignFile.Views(viewNo)
    e = vw.Extents: o = vw.Origin
    aspect = 1.6
    If e.Y > 0 Then aspect = e.X / e.Y
    e.X = (rg.High.X - rg.Low.X) * 1.2: e.Y = (rg.High.Y - rg.Low.Y) * 1.2
    If e.Y <= 0 Or e.X <= 0 Then Exit Sub
    If e.X / e.Y < aspect Then e.X = e.Y * aspect Else e.Y = e.X / aspect
    o.X = (rg.Low.X + rg.High.X) / 2 - e.X / 2: o.Y = (rg.Low.Y + rg.High.Y) / 2 - e.Y / 2
    vw.Extents = e: vw.Origin = o
    vw.Redraw
    Err.Clear
End Sub

' ------------------------------------------------------------------------------ fence / extents
Public Function FenceDefined() As Boolean
    On Error Resume Next
    FenceDefined = ActiveDesignFile.Fence.IsDefined
End Function

Public Function FenceRange() As Range3d
    Dim el As Element
    Set el = ActiveDesignFile.Fence.CreateElement
    FenceRange = el.Range
End Function

' Fills output-CRS bbox from the fence (or model range). Returns False if unavailable.
Public Function ExtentFromFence(ByVal outEpsg As Long, ByRef minX As Double, ByRef minY As Double, ByRef maxX As Double, ByRef maxY As Double) As Boolean
    If Not FenceDefined() Then Exit Function
    ExtentFromFence = RangeToCrs(FenceRange(), outEpsg, minX, minY, maxX, maxY)
End Function

Public Function ExtentFromModel(ByVal outEpsg As Long, ByRef minX As Double, ByRef minY As Double, ByRef maxX As Double, ByRef maxY As Double) As Boolean
    Dim rg As Range3d
    rg = ActiveModelReference.Range(True)
    If rg.High.X <= rg.Low.X Or rg.High.Y <= rg.Low.Y Then Exit Function
    ExtentFromModel = RangeToCrs(rg, outEpsg, minX, minY, maxX, maxY)
End Function

Private Function RangeToCrs(rg As Range3d, ByVal outEpsg As Long, ByRef minX As Double, ByRef minY As Double, ByRef maxX As Double, ByRef maxY As Double) As Boolean
    Dim p As Point3d, i As Long, x As Double, y As Double
    minX = 1E+30: minY = 1E+30: maxX = -1E+30: maxY = -1E+30
    For i = 0 To 3
        p.X = IIf(i = 0 Or i = 3, rg.Low.X, rg.High.X)
        p.Y = IIf(i < 2, rg.Low.Y, rg.High.Y)
        p.Z = 0
        FromMaster p, outEpsg, x, y
        minX = MinD(minX, x): maxX = MaxD(maxX, x): minY = MinD(minY, y): maxY = MaxD(maxY, y)
    Next
    RangeToCrs = (maxX > minX And maxY > minY)
End Function
