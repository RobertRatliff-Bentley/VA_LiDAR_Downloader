Attribute VB_Name = "modGeo"
' Coordinate conversions using MicroStation's GCS engine (no custom projection math).
Option Explicit

Private gcsCache As Object
Private placeEpsg As Long
Private placeDirect As Boolean
Private placeScale As Double
Private placeGcs As GeographicCoordinateSystem

Public Function CrsKeyCandidates(ByVal epsg As Long) As Variant
    Select Case epsg
    Case 2284: CrsKeyCandidates = Array("EPSG:2284", "VA83-SF")
    Case 2283: CrsKeyCandidates = Array("EPSG:2283", "VA83-NF")
    Case 6595: CrsKeyCandidates = Array("VA83/2011-SF", "EPSG:6595")
    Case 6593: CrsKeyCandidates = Array("VA83/2011-NF", "EPSG:6593")
    Case 26917: CrsKeyCandidates = Array("EPSG:26917", "UTM83-17")
    Case 26918: CrsKeyCandidates = Array("EPSG:26918", "UTM83-18")
    Case 4326: CrsKeyCandidates = Array("LL84", "EPSG:4326")
    Case 4269: CrsKeyCandidates = Array("LL83", "EPSG:4269")
    Case Else: CrsKeyCandidates = Array("EPSG:" & epsg)
    End Select
End Function

Public Function GetGcs(ByVal epsg As Long) As GeographicCoordinateSystem
    Dim keys As Variant, i As Long, g As GeographicCoordinateSystem
    If gcsCache Is Nothing Then Set gcsCache = NewDict()
    If gcsCache.Exists(CStr(epsg)) Then Set GetGcs = gcsCache(CStr(epsg)): Exit Function
    keys = CrsKeyCandidates(epsg)
    For i = 0 To UBound(keys)
        Set g = Nothing
        On Error Resume Next
        Set g = CreateGCSFromKeyName(CStr(keys(i)))
        On Error GoTo 0
        If Not g Is Nothing Then Exit For
    Next
    If g Is Nothing Then Err.Raise vbObjectError + 900, "GCS", "Coordinate system EPSG:" & epsg & " is not available in MicroStation."
    gcsCache.Add CStr(epsg), g
    Set GetGcs = g
End Function

Public Function DgnGcs() As GeographicCoordinateSystem
    On Error Resume Next
    Set DgnGcs = ActiveModelReference.GetGCS(True)
End Function

' EPSG code -> CRS projected/geo coordinates (native GCS units) -> lon/lat (in that CRS datum)
Public Sub CrsToLL(ByVal epsg As Long, ByVal x As Double, ByVal y As Double, ByRef lon As Double, ByRef lat As Double)
    Dim p As Point3d, g As GeoPoint3d
    If epsg = 4326 Or epsg = 4269 Then lon = x: lat = y: Exit Sub
    p.X = x: p.Y = y: p.Z = 0
    g = GetGcs(epsg).LatLongFromCartesian(p)
    lon = g.Longitude: lat = g.Latitude
End Sub

Public Sub LLToCrs(ByVal epsg As Long, ByVal lon As Double, ByVal lat As Double, ByRef x As Double, ByRef y As Double)
    Dim p As Point3d, g As GeoPoint3d
    If epsg = 4326 Or epsg = 4269 Then x = lon: y = lat: Exit Sub
    g.Longitude = lon: g.Latitude = lat: g.Elevation = 0
    p = GetGcs(epsg).CartesianFromLatLong(g)
    x = p.X: y = p.Y
End Sub

' Full CRS-to-CRS conversion including datum change.
Public Sub CrsToCrs(ByVal srcEpsg As Long, ByVal dstEpsg As Long, ByVal x As Double, ByVal y As Double, ByRef ox As Double, ByRef oy As Double)
    Dim p As Point3d, g As GeoPoint3d, src As GeographicCoordinateSystem, dst As GeographicCoordinateSystem
    If srcEpsg = dstEpsg Then ox = x: oy = y: Exit Sub
    Set src = GetGcs(srcEpsg): Set dst = GetGcs(dstEpsg)
    p.X = x: p.Y = y
    g = src.LatLongFromCartesian(p)
    If Not dst.HasEquivalentDatum(src) Then g = dst.LatLongFromLatLong(g, src)
    p = dst.CartesianFromLatLong(g)
    ox = p.X: oy = p.Y
End Sub

' ------------------------------------------------------------------------------
' DGN placement: output CRS (State Plane US ft) -> active model master units
' ------------------------------------------------------------------------------

Public Function MasterPerMeter() As Double
    Dim mu As MeasurementUnit
    mu = ActiveModelReference.MasterUnit
    If mu.Base = msdMeasurementBaseMeter And mu.UnitsPerBaseDenominator <> 0 Then
        MasterPerMeter = mu.UnitsPerBaseNumerator / mu.UnitsPerBaseDenominator
    Else
        MasterPerMeter = 1#   ' degree-based or unknown: assume meters
    End If
End Function

Public Function MasterPerFoot() As Double
    MasterPerFoot = MasterPerMeter() * US_SURVEY_FOOT_IN_METERS
End Function

' Call before placing elements. If the DGN has a GCS different from outEpsg each vertex is reprojected.
Public Sub BeginPlacement(ByVal outEpsg As Long)
    placeEpsg = outEpsg
    placeScale = MasterPerFoot()
    Set placeGcs = DgnGcs()
    placeDirect = True
    If Not placeGcs Is Nothing Then
        On Error Resume Next
        placeDirect = placeGcs.IsEquivalent(GetGcs(outEpsg))
        If Err.Number <> 0 Then placeDirect = True
        On Error GoTo 0
    End If
End Sub

Public Function PlacementNote() As String
    If placeGcs Is Nothing Then
        PlacementNote = "DGN has no GCS - output feet placed directly (x" & NumStr(placeScale, 6) & " master/ft)"
    ElseIf placeDirect Then
        PlacementNote = "DGN GCS " & placeGcs.Name & " matches output CRS"
    Else
        PlacementNote = "Reprojecting to DGN GCS " & placeGcs.Name
    End If
End Function

Public Function ToMaster(ByVal x As Double, ByVal y As Double, Optional ByVal z As Double = 0) As Point3d
    Dim p As Point3d, g As GeoPoint3d
    If placeDirect Then
        p.X = x * placeScale: p.Y = y * placeScale: p.Z = z * placeScale
    Else
        p.X = x: p.Y = y: p.Z = 0
        g = GetGcs(placeEpsg).LatLongFromCartesian(p)
        If Not placeGcs.HasEquivalentDatum(GetGcs(placeEpsg)) Then g = placeGcs.LatLongFromLatLong(g, GetGcs(placeEpsg))
        p = placeGcs.MasterUnitsFromLatLong(g)
        p.Z = z * placeScale
    End If
    If Not ActiveModelReference.Is3D Then p.Z = 0
    ToMaster = p
End Function

' Active model master units -> output CRS feet (used for fence/extents).
Public Sub FromMaster(ByRef p As Point3d, ByVal outEpsg As Long, ByRef x As Double, ByRef y As Double)
    Dim g As GeoPoint3d, dg As GeographicCoordinateSystem, og As GeographicCoordinateSystem, q As Point3d, direct As Boolean
    Set dg = DgnGcs()
    direct = True
    If Not dg Is Nothing Then
        Set og = GetGcs(outEpsg)
        On Error Resume Next
        direct = dg.IsEquivalent(og)
        On Error GoTo 0
    End If
    If direct Then
        x = p.X / MasterPerFoot(): y = p.Y / MasterPerFoot()
    Else
        g = dg.LatLongFromMasterUnits(p)
        If Not og.HasEquivalentDatum(dg) Then g = og.LatLongFromLatLong(g, dg)
        q = og.CartesianFromLatLong(g)
        x = q.X: y = q.Y
    End If
End Sub

' Best guess of the output CRS from the DGN's GCS name (VA83-SF -> 2284 etc.).
Public Function EpsgFromDgn() As Long
    Dim g As GeographicCoordinateSystem, n As String
    Set g = DgnGcs()
    If g Is Nothing Then Exit Function
    n = UCase$(g.Name)
    If InStr(n, "2011") > 0 Then
        If InStr(n, "-NF") > 0 Or InStr(n, "NORTH") > 0 Then
            EpsgFromDgn = 6593
        ElseIf InStr(n, "-SF") > 0 Or InStr(n, "SOUTH") > 0 Then
            EpsgFromDgn = 6595
        End If
    Else
        If InStr(n, "VA83-NF") > 0 Or n = "EPSG:2283" Then EpsgFromDgn = 2283
        If InStr(n, "VA83-SF") > 0 Or n = "EPSG:2284" Then EpsgFromDgn = 2284
    End If
    If EpsgFromDgn = 0 Then
        Dim cand As Variant
        For Each cand In Array(2284, 2283, 6595, 6593)
            On Error Resume Next
            If g.IsEquivalent(GetGcs(CLng(cand))) Then EpsgFromDgn = CLng(cand)
            On Error GoTo 0
            If EpsgFromDgn <> 0 Then Exit For
        Next
    End If
End Function

' Output-CRS bbox -> WGS84 lon/lat bbox (samples edges for safety).
Public Sub BBoxToLL(ByVal epsg As Long, ByVal minX As Double, ByVal minY As Double, ByVal maxX As Double, ByVal maxY As Double, _
                    ByRef w As Double, ByRef s As Double, ByRef e As Double, ByRef n As Double)
    Dim i As Long, j As Long, x As Double, y As Double, lon As Double, lat As Double
    w = 1E+30: s = 1E+30: e = -1E+30: n = -1E+30
    For i = 0 To 4
        For j = 0 To 4
            If i = 0 Or i = 4 Or j = 0 Or j = 4 Then
                x = minX + (maxX - minX) * i / 4: y = minY + (maxY - minY) * j / 4
                CrsToLL epsg, x, y, lon, lat
                If lon < w Then w = lon
                If lon > e Then e = lon
                If lat < s Then s = lat
                If lat > n Then n = lat
            End If
        Next
    Next
End Sub
