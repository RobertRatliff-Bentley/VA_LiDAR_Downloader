Attribute VB_Name = "modSearch"
' USGS 3DEP (The National Map) and VGIN (Virginia LiDAR MapServer) tile searches.
' Each tile is a Scripting.Dictionary: source, title, date, format, size, url, hasBBox, minX, minY, maxX, maxY (WGS84),
' project, info_url.
Option Explicit

Public Function UsgsDatasetName(ByVal productLabel As String) As String
    If InStr(1, productLabel, "DEM", vbTextCompare) > 0 Or InStr(1, productLabel, "Elevation Model", vbTextCompare) > 0 Then
        UsgsDatasetName = "Digital Elevation Model (DEM) 1 meter"
    Else
        UsgsDatasetName = "Lidar Point Cloud (LPC)"
    End If
End Function

Private Function BBoxText(ByVal w As Double, ByVal s As Double, ByVal e As Double, ByVal n As Double) As String
    BBoxText = NumStr(w, 6) & "," & NumStr(s, 6) & "," & NumStr(e, 6) & "," & NumStr(n, 6)
End Function

Private Function NewTile(ByVal source As String) As Object
    Dim t As Object: Set t = NewDict()
    t("source") = source: t("title") = "": t("date") = "N/A": t("format") = "": t("size") = "Unknown"
    t("url") = "": t("hasBBox") = False: t("project") = "": t("info_url") = ""
    Set NewTile = t
End Function

Public Function QueryUsgs(ByVal w As Double, ByVal s As Double, ByVal e As Double, ByVal n As Double, _
                          ByVal productLabel As String, Optional ByVal maxItems As Long = 1000) As Collection
    Dim res As New Collection, offset As Long, q As Object, data As Object, page As Object, item As Variant
    Dim total As Double, bb As Object, t As Object, sz As Double
    Do While offset < maxItems
        Set q = NewDict()
        q("datasets") = UsgsDatasetName(productLabel)
        q("bbox") = BBoxText(w, s, e, n)
        q("outputFormat") = "JSON"
        q("max") = CStr(MinL(100, maxItems - offset))
        q("offset") = CStr(offset)
        Set data = JsonParse(HttpGetText(USGS_TNM_API_URL & "?" & BuildQuery(q), 25))
        Set page = JObj(data, "items")
        total = Val(JStr(data, "total"))
        If page Is Nothing Then Exit Do
        For Each item In page
            If Len(JStr(item, "downloadURL")) > 0 Then
                Set t = NewTile("USGS 3DEP")
                t("title") = JStr(item, "title"): If Len(t("title")) = 0 Then t("title") = "USGS_Tile"
                t("date") = JStr(item, "publicationDate"): If Len(t("date")) = 0 Then t("date") = "N/A"
                t("format") = JStr(item, "format"): If Len(t("format")) = 0 Then t("format") = "LAZ/TIF"
                sz = Val(JStr(item, "sizeInBytes"))
                If sz > 0 Then t("size") = Format$(sz / 1048576#, "0.0") & " MB"
                t("url") = JStr(item, "downloadURL")
                Set bb = JObj(item, "boundingBox")
                If Not bb Is Nothing Then
                    If bb.Exists("minX") And bb.Exists("minY") And bb.Exists("maxX") And bb.Exists("maxY") Then
                        t("minX") = CDbl(bb("minX")): t("minY") = CDbl(bb("minY"))
                        t("maxX") = CDbl(bb("maxX")): t("maxY") = CDbl(bb("maxY")): t("hasBBox") = True
                    End If
                End If
                res.Add t
            End If
        Next
        offset = offset + 100
        If page.Count = 0 Or offset >= total Then Exit Do
    Loop
    Set QueryUsgs = res
End Function

' ------------------------------------------------------------------------------ VGIN
Public Function ExtractHref(ByVal value As Variant) As String
    Dim txt As String, re As Object, m As Object
    If IsNull(value) Or IsEmpty(value) Or IsObject(value) Then Exit Function
    txt = Trim$(CStr(value))
    If Len(txt) = 0 Then Exit Function
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "href\s*=\s*[""']([^""']+)[""']"
    re.IgnoreCase = True
    Set m = re.Execute(txt)
    If m.Count > 0 Then
        ExtractHref = Trim$(m(0).SubMatches(0))
    ElseIf LCase$(Left$(txt, 7)) = "http://" Or LCase$(Left$(txt, 8)) = "https://" Or LCase$(Left$(txt, 6)) = "ftp://" Then
        ExtractHref = txt
    End If
End Function

Public Function VginLayerUrl(ByVal restUrl As String, ByVal layerId As Long) As String
    Dim re As Object, m As Object, url As String
    url = Trim$(restUrl)
    If Len(url) = 0 Then url = VGIN_LIDAR_REST_URL
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "/MapServer/\d+(/query)?/?$"
    re.IgnoreCase = True
    Set m = re.Execute(url)
    If m.Count = 0 Then url = VGIN_LIDAR_REST_URL: Set m = re.Execute(url)
    VginLayerUrl = Left$(url, m(0).FirstIndex) & "/MapServer/" & layerId & "/query"
End Function

Private Function VginQuery(ByVal queryUrl As String, ByVal w As Double, ByVal s As Double, ByVal e As Double, ByVal n As Double, _
                           ByVal returnGeometry As Boolean, ByVal maxItems As Long) As Collection
    Dim out As New Collection, offset As Long, q As Object, data As Object, feats As Object, f As Variant
    Dim attempt As Long, txt As String, lastErr As String, ok As Boolean, errObj As Object
    Do While out.Count < maxItems
        Set data = Nothing: lastErr = ""
        For attempt = 0 To 2
            Set q = NewDict()
            q("geometry") = BBoxText(w, s, e, n)
            q("geometryType") = "esriGeometryEnvelope"
            q("inSR") = "4326"
            q("spatialRel") = "esriSpatialRelIntersects"
            q("outFields") = "*"
            q("returnGeometry") = IIf(returnGeometry, "true", "false")
            If returnGeometry Then
                q("outSR") = "4326"
                If Not (attempt = 2 And offset = 0) Then
                    q("resultOffset") = CStr(offset)
                    q("resultRecordCount") = "1000"
                End If
            End If
            q("f") = "json"
            ok = False
            On Error Resume Next
            txt = HttpGetText(queryUrl & "?" & BuildQuery(q), 30)
            If Err.Number = 0 Then
                Set data = JsonParse(txt)
                If Err.Number = 0 Then ok = True
            End If
            If Not ok Then lastErr = Err.Description
            On Error GoTo 0
            If gCancel Then Err.Raise vbObjectError + 800, "VGIN", "Cancelled"
            If ok Then
                Set errObj = JObj(data, "error")
                If errObj Is Nothing Then Exit For
                lastErr = "VGIN REST Error: " & JStr(errObj, "message")
                If attempt = 2 Then Exit For
                Set data = Nothing
            End If
            Pause 0.6 * (attempt + 1)
        Next
        If data Is Nothing Then Err.Raise vbObjectError + 1200, "VGIN", IIf(Len(lastErr) > 0, lastErr, "VGIN REST query failed")
        If Not JObj(data, "error") Is Nothing Then Err.Raise vbObjectError + 1201, "VGIN", lastErr
        Set feats = JObj(data, "features")
        If feats Is Nothing Then Exit Do
        For Each f In feats
            If out.Count < maxItems Then out.Add f
        Next
        If feats.Count = 0 Or Not returnGeometry Then Exit Do
        If JGet(data, "exceededTransferLimit") <> True Then Exit Do
        offset = offset + feats.Count
    Loop
    Set VginQuery = out
End Function

Private Sub FeatureBBox(ByVal feat As Object, ByVal t As Object)
    Dim geom As Object, rings As Object, ring As Variant, pt As Variant, x As Double, y As Double
    Dim minX As Double, minY As Double, maxX As Double, maxY As Double, any_ As Boolean
    Set geom = JObj(feat, "geometry")
    If geom Is Nothing Then Exit Sub
    Set rings = JObj(geom, "rings")
    If rings Is Nothing Then Exit Sub
    minX = 1E+30: minY = 1E+30: maxX = -1E+30: maxY = -1E+30
    For Each ring In rings
        For Each pt In ring
            x = pt(1): y = pt(2)
            If x < minX Then minX = x
            If y < minY Then minY = y
            If x > maxX Then maxX = x
            If y > maxY Then maxY = y
            any_ = True
        Next
    Next
    If any_ Then
        t("minX") = minX: t("minY") = minY: t("maxX") = maxX: t("maxY") = maxY: t("hasBBox") = True
    End If
End Sub

Private Function UrlStem(ByVal url As String) As String
    Dim p As Long
    p = InStr(url, "?"): If p > 0 Then url = Left$(url, p - 1)
    UrlStem = StripExt(Mid$(url, InStrRev(url, "/") + 1))
End Function

Private Function FirstYear(ByVal s As String) As String
    Dim re As Object, m As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "(?:19|20)\d{2}"
    Set m = re.Execute(s)
    If m.Count > 0 Then FirstYear = m(0).Value Else FirstYear = "N/A"
End Function

Private Function AttrStr(ByVal a As Object, ByVal key As String) As String
    AttrStr = Trim$(JStr(a, key))
End Function

Public Function QueryVginProjects(ByVal w As Double, ByVal s As Double, ByVal e As Double, ByVal n As Double, ByVal restUrl As String) As Object
    Dim projects As Object, f As Variant, a As Object, vlpid As String, p As Object, k As Variant, meta As String
    Set projects = NewDict()
    For Each f In VginQuery(VginLayerUrl(restUrl, VGIN_PROJECTS_LAYER_ID), w, s, e, n, False, 500)
        Set a = JObj(f, "attributes")
        vlpid = AttrStr(a, "VLPID")
        If Len(vlpid) > 0 Then
            meta = ""
            For Each k In Array("USGS_FTP", "VGIN_FTP", "NOAA_FTP")
                meta = ExtractHref(JGet(a, CStr(k)))
                If Len(meta) > 0 Then Exit For
            Next
            Set p = NewDict()
            p("name") = AttrStr(a, "ProjectName"): p("year") = AttrStr(a, "ProjectYear")
            p("agency") = AttrStr(a, "ProjectAgency"): p("metadata_url") = meta
            Set projects(vlpid) = p
        End If
    Next
    Set QueryVginProjects = projects
End Function

Public Function QueryVgin(ByVal w As Double, ByVal s As Double, ByVal e As Double, ByVal n As Double, ByVal restUrl As String, _
                          ByVal productLabel As String, Optional ByVal maxItems As Long = 5000) As Collection
    Dim res As New Collection, seen As Object, projects As Object, wantDem As Boolean, f As Variant, a As Object
    Dim url As String, t As Object, nm As String, fmt As String, tileName As String, vlpid As String
    Dim proj As Object, projName As String, yearVal As String, parts As String
    wantDem = InStr(1, productLabel, "DEM", vbTextCompare) > 0 Or InStr(1, productLabel, "ELEVATION MODEL", vbTextCompare) > 0
    Set seen = NewDict()
    On Error Resume Next
    Set projects = QueryVginProjects(w, s, e, n, restUrl)
    On Error GoTo 0
    If projects Is Nothing Then Set projects = NewDict()
    If Len(Trim$(restUrl)) = 0 Then restUrl = VGIN_LIDAR_REST_URL

    If wantDem Then
        Dim demFeats As Collection
        On Error Resume Next
        Set demFeats = VginQuery(VginLayerUrl(restUrl, VGIN_DEM_BLOCKS_LAYER_ID), w, s, e, n, True, maxItems)
        On Error GoTo 0
        If Not demFeats Is Nothing Then
            For Each f In demFeats
                Set a = JObj(f, "attributes")
                url = ExtractHref(JGet(a, "DEMDownload"))
                If Len(url) > 0 And Not seen.Exists(url) Then
                    seen(url) = True
                    nm = UrlStem(url)
                    Set t = NewTile("VGIN Virginia")
                    t("title") = IIf(Len(nm) > 0, nm, "VGIN_DEM_" & JStr(a, "OBJECTID"))
                    t("date") = FirstYear(nm)
                    t("format") = "DEM (TIF)": t("size") = "Varies": t("url") = url
                    FeatureBBox f, t
                    t("project") = Trim$(AttrStr(a, "DEMHost") & " DEM block")
                    res.Add t
                End If
            Next
            If res.Count > 0 Then Set QueryVgin = res: Exit Function
        End If
    End If

    For Each f In VginQuery(restUrl, w, s, e, n, True, maxItems)
        Set a = JObj(f, "attributes")
        If wantDem Then
            url = ExtractHref(JGet(a, "DEMDownload")): fmt = "DEM (TIF)"
        Else
            url = ExtractHref(JGet(a, "PointCloudDownload")): fmt = UCase$(AttrStr(a, "PointCloudFormat"))
            If Len(fmt) = 0 Then fmt = "LAZ"
        End If
        If Len(url) > 0 And Not seen.Exists(url) Then
            seen(url) = True
            tileName = AttrStr(a, "TileName")
            If Len(tileName) = 0 Then tileName = AttrStr(a, "TILE_NAME")
            If Len(tileName) = 0 Then tileName = AttrStr(a, "Name")
            If Len(tileName) = 0 Then tileName = "VGIN_Tile_" & JStr(a, "OBJECTID")
            vlpid = AttrStr(a, "VLPID")
            Set proj = Nothing
            If projects.Exists(vlpid) Then Set proj = projects(vlpid)
            projName = ""
            If Not proj Is Nothing Then projName = proj("name")
            If Len(projName) = 0 And Len(vlpid) > 0 Then projName = "Project " & vlpid
            yearVal = AttrStr(a, "ProjectYear")
            If Len(yearVal) = 0 Then yearVal = AttrStr(a, "YEAR")
            If Len(yearVal) = 0 And Not proj Is Nothing Then yearVal = proj("year")
            If Len(yearVal) = 0 Then yearVal = "N/A"
            Set t = NewTile("VGIN Virginia")
            If wantDem Then
                t("title") = UrlStem(url): If Len(t("title")) = 0 Then t("title") = tileName
            ElseIf Len(projName) > 0 Then
                t("title") = tileName & " (" & projName & ")"
            Else
                t("title") = tileName
            End If
            t("date") = yearVal: t("format") = fmt: t("size") = "Varies": t("url") = url
            FeatureBBox f, t
            parts = projName
            If Not proj Is Nothing Then
                If Len(proj("agency")) > 0 Then parts = parts & IIf(Len(parts) > 0, " - ", "") & proj("agency")
                t("info_url") = proj("metadata_url")
            End If
            If Len(AttrStr(a, "VComment")) > 0 Then parts = parts & IIf(Len(parts) > 0, " - ", "") & AttrStr(a, "VComment")
            t("project") = parts
            res.Add t
        End If
    Next
    Set QueryVgin = res
End Function

' ------------------------------------------------------------------------------ tile index label
Public Function TileIndexLabel(ByVal title As String) As String
    Dim re As Object, m As Object, pats As Variant, i As Long, stem As String
    stem = Trim$(title)
    i = InStr(stem, " (")
    If i > 0 Then stem = Left$(stem, i - 1)
    stem = StripExt(BaseName(stem))
    Set re = CreateObject("VBScript.RegExp")
    pats = Array("(x\d+y\d+)", "_([A-Z]{1,2}\d{1,4})_(?:LAS|LAZ)(?=_|$)", "_([ns]\d{2}[ew]\d{3})(?=_|$)", "_([A-Z]{1,2}\d{1,4})$")
    For i = 0 To UBound(pats)
        re.Pattern = pats(i)
        re.IgnoreCase = True
        Set m = re.Execute(stem)
        If m.Count > 0 Then TileIndexLabel = m(0).SubMatches(0): Exit Function
    Next
    If LCase$(Left$(stem, 10)) = "vgin_tile_" Then
        TileIndexLabel = Mid$(stem, 11)
    ElseIf Len(stem) > 20 Then
        TileIndexLabel = Right$(stem, 20)
    Else
        TileIndexLabel = stem
    End If
End Function
