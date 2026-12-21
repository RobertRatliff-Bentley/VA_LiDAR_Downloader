VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmLidar 
   Caption         =   "Virginia LiDAR & DEM Downloader"
   ClientHeight    =   11840
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   11780
   OleObjectBlob   =   "frmLidar.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmLidar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' frmLidar code-behind (inserted by modBuild after the controls are created)
Option Explicit

Private mTiles As Collection
Private mExtentMode As String      ' "fence" or "model"
Private mBusy As Boolean
Private mDark As Boolean
Private mLoading As Boolean
Private mPicker As clsFencePicker

Private mPresetNames As Variant, mPresetMinor As Variant, mPresetMajor As Variant, mPresetMode As Variant, mPresetDesc As Variant
Private mColorNames As Variant, mColorIdx As Variant

' ============================================================================== setup
Private Sub UserForm_Initialize()
    mLoading = True
    Set mTiles = New Collection
    Me.caption = AppTitle()
    lblTitle.caption = APP_NAME
    lblSub.caption = "Version " & APP_VERSION & " (" & APP_EDITION & ")  |  Build " & APP_BUILD_DATE & "  |  " & APP_AUTHOR

    mPresetNames = Array("Rolling Terrain (2%-10% | 10' Major / 2' Minor) [VDOT CAD Default]", _
        "Auto-Detect Terrain Slope from DEM (VDOT 0-2% Flat | 2-10% Rolling | >10% Steep)", _
        "Flat Terrain (0%-2% | 5' Major / 1' Minor)", _
        "Flat Terrain Alternate (0%-2% | 2' Major / 1' Minor)", _
        "Mountainous / Steep (>10% | 10' Major / 5' Minor)", _
        "Mountainous / Steep Alternate (>10% | 20' Major / 5' Minor)", _
        "Custom User Interval")
    mPresetMinor = Array(2#, 2#, 1#, 1#, 5#, 5#, 1#)
    mPresetMajor = Array(10#, 10#, 5#, 2#, 10#, 20#, 5#)
    mPresetMode = Array("fixed", "auto", "fixed", "fixed", "fixed", "fixed", "custom")
    mPresetDesc = Array("Standard CAD Default: General roadway design, 50-scale plan/profile sheets, and corridor displays.", _
        "Computes median terrain slope (%) from the DEM and automatically applies VDOT Flat, Rolling, or Steep intervals.", _
        "Low-slope site grading, SWM basins, ditch flowlines, ADA curb ramps, and 1""=25' plan sheets.", _
        "Ultra-flat site grading, SWM basins, ditch flowlines, and detailed 1""=25' plan sheets.", _
        "Steep cuts/fills and mountain locations to prevent dense contour lines from obscuring plan graphics.", _
        "Extreme mountain relief to prevent dense contour lines from obscuring other plan graphics.", _
        "Manual override: set custom Minor and Major contour intervals in US Survey Feet.")
    mColorNames = Array("Red", "Green", "Blue", "Yellow", "Violet", "Orange", "Cyan", "White/Black", "Gray", "Brown")
    mColorIdx = Array(3, 2, 1, 4, 5, 6, 7, 0, 9, 36)

    FillCombo cboProvider, Array("Both (USGS 3DEP + VGIN Virginia)", "USGS 3DEP Only (The National Map)", "VGIN Only (Virginia GIS Clearinghouse)")
    FillCombo cboProduct, Array("LiDAR Point Cloud (LAZ/LAS)", "1m Digital Elevation Model (DEM)")
    FillCombo cboCrs, Array("EPSG:2284 (NAD83 / Virginia South - ftUS)", "EPSG:2283 (NAD83 / Virginia North - ftUS)", _
                            "EPSG:6595 (NAD83(2011) / Virginia South - ftUS)", "EPSG:6593 (NAD83(2011) / Virginia North - ftUS)")
    FillCombo cboPreset, mPresetNames
    FillSymbology

    With lstTiles
        .ColumnCount = 5
        .ColumnWidths = "62 pt;250 pt;52 pt;80 pt;100 pt"
        .MultiSelect = fmMultiSelectMulti
        .ListStyle = fmListStyleOption
    End With

    ' defaults
    cboProvider.ListIndex = 0: cboProduct.ListIndex = 1: cboCrs.ListIndex = 0: cboPreset.ListIndex = 0
    SetSymRow "MajLine", CONTOUR_MAJOR_LEVEL_NAME, CONTOUR_MAJOR_COLOR, "0", CONTOUR_MAJOR_WEIGHT
    SetSymRow "MajText", CONTOUR_MAJOR_TEXT_LEVEL_NAME, CONTOUR_MAJOR_COLOR, "0", CONTOUR_TEXT_WEIGHT
    SetSymRow "MinLine", CONTOUR_MINOR_LEVEL_NAME, CONTOUR_MINOR_COLOR, "0", CONTOUR_MINOR_WEIGHT
    SetSymRow "MinText", CONTOUR_MINOR_TEXT_LEVEL_NAME, CONTOUR_MINOR_COLOR, "0", CONTOUR_TEXT_WEIGHT
    chkLabelMinor.value = False
    chkContours.value = True: chkSmooth.value = True: chkWriteDem.value = True: chkRemoveOld.value = True
    chkLabel.value = True: chkMask.value = True: chkAttachPc.value = True: chkGround.value = True
    chkFootprints.value = True: chkAutoAttach.value = True: chkClip.value = True
    txtMinor.text = "2": txtMajor.text = "10": txtCell.text = "3"
    txtSpacing.text = "500": txtTextH.text = "2.5": txtHalo.text = "1.5"
    txtFolder.text = Environ$("USERPROFILE") & "\Documents\VA_LiDAR_Downloads"
    On Error Resume Next
    txtFolder.text = ActiveDesignFile.path & "\LiDAR_Downloads"
    On Error GoTo 0

    LoadSettings
    PreselectCrsFromDgn
    mLoading = False
    ApplyPreset
    ApplyTheme LoadSetting("theme", "light") = "dark"
    mExtentMode = "fence"
    UpdateFenceStatus
    SetProgress 0, "Ready. Place or use a fence, then click Search."
End Sub

Private Sub FillCombo(cb As Object, items As Variant)
    Dim i As Long
    cb.Clear
    For i = LBound(items) To UBound(items): cb.AddItem items(i): Next
    cb.Style = fmStyleDropDownList
End Sub

' ============================================================================== contour symbology
Private Function SymKeys() As Variant
    SymKeys = Array("MajLine", "MajText", "MinLine", "MinText")   ' same order as SYM_MAJOR .. SYM_MINOR_TEXT
End Function

' Fills the editable Level / Color / Line style combos from the active DGN.
Private Sub FillSymbology()
    Dim lvNames As Collection, lsNames As Collection, ls As LineStyle, k As Variant, i As Long, nm As Variant
    Set lvNames = New Collection: Set lsNames = New Collection
    On Error Resume Next
    For Each nm In Array(CONTOUR_MAJOR_LEVEL_NAME, CONTOUR_MAJOR_TEXT_LEVEL_NAME, CONTOUR_MINOR_LEVEL_NAME, CONTOUR_MINOR_TEXT_LEVEL_NAME, _
                "GIS_USGS_LIDAR_MAJOR_INDEX", "GIS_USGS_LIDAR_MAJOR_INDEX_TEXT", "GIS_USGS_LIDAR_MINOR_INDEX", "GIS_USGS_LIDAR_MINOR_INDEX_TEXT", _
                                "GIS_USGS_DEM_MAJOR_INDEX", "GIS_USGS_DEM_MAJOR_INDEX_TEXT", "GIS_USGS_DEM_MINOR_INDEX", "GIS_USGS_DEM_MINOR_INDEX_TEXT")
        lvNames.Add CStr(nm), LCase$(CStr(nm))
    Next
    For Each ls In ActiveDesignFile.LineStyles
        lsNames.Add ls.name, LCase$(ls.name)
    Next
    If lsNames.count = 0 Then
        For i = 0 To 7: lsNames.Add CStr(i), CStr(i): Next
    End If
    On Error GoTo 0
    For Each k In SymKeys()
        With Me.Controls("cboLvl" & k)
            .Clear
            For Each nm In lvNames: .AddItem nm: Next
            .Style = fmStyleDropDownCombo: .MatchEntry = fmMatchEntryComplete
        End With
        With Me.Controls("cboClr" & k)
            .Clear
            For i = LBound(mColorNames) To UBound(mColorNames): .AddItem mColorNames(i) & " (" & mColorIdx(i) & ")": Next
            .Style = fmStyleDropDownCombo: .MatchEntry = fmMatchEntryComplete
        End With
        With Me.Controls("cboLs" & k)
            .Clear
            For Each nm In lsNames: .AddItem nm: Next
            .Style = fmStyleDropDownCombo: .MatchEntry = fmMatchEntryComplete
        End With
        With Me.Controls("cboWt" & k)
            .Clear
            For i = 0 To 31: .AddItem CStr(i): Next
            .Style = fmStyleDropDownCombo: .MatchEntry = fmMatchEntryComplete
        End With
    Next
End Sub

Private Sub SetSymRow(ByVal key As String, ByVal levelName As String, ByVal colorIdx As Long, ByVal styleName As String, ByVal weight As Long)
    Me.Controls("cboLvl" & key).text = levelName
    Me.Controls("cboClr" & key).text = ColorText(colorIdx)
    Me.Controls("cboLs" & key).text = styleName
    Me.Controls("cboWt" & key).text = CStr(weight)
End Sub

' "0".."31" -> weight. Returns -1 when the text is not a valid weight.
Private Function ParseWeight(ByVal s As String) As Long
    ParseWeight = -1
    s = Trim$(s)
    If Len(s) = 0 Or Len(s) > 2 Then Exit Function
    If Not s Like String(Len(s), "#") Then Exit Function
    If Val(s) <= 31 Then ParseWeight = CLng(Val(s))
End Function

Private Function ColorText(ByVal idx As Long) As String
    Dim i As Long
    For i = LBound(mColorIdx) To UBound(mColorIdx)
        If mColorIdx(i) = idx Then ColorText = mColorNames(i) & " (" & idx & ")": Exit Function
    Next
    ColorText = CStr(idx)
End Function

' "Red", "Red (3)" or "3" -> 3. Returns -1 when the text is not a color.
Private Function ParseColor(ByVal s As String) As Long
    Dim i As Long, p As Long
    ParseColor = -1
    s = Trim$(s)
    p = InStr(s, "(")
    If p > 0 Then s = Trim$(Replace(Mid$(s, p + 1), ")", ""))
    If Len(s) = 0 Then Exit Function
    If s Like String(Len(s), "#") Then
        If Val(s) <= 254 Then ParseColor = CLng(Val(s))
        Exit Function
    End If
    For i = LBound(mColorNames) To UBound(mColorNames)
        If StrComp(s, mColorNames(i), vbTextCompare) = 0 Or StrComp(s, Split(mColorNames(i), "/")(0), vbTextCompare) = 0 Then ParseColor = mColorIdx(i): Exit Function
    Next
End Function

' Validates the symbology grid. Returns "" when OK, else a message listing the problems.
Private Function SymbologyProblems() As String
    Dim k As Variant, msg As String, lvn As String, caps As Variant, i As Long
    caps = Array("Major contours", "Major labels", "Minor contours", "Minor labels")
    For Each k In SymKeys()
        lvn = Trim$(Me.Controls("cboLvl" & k).text)
        If Len(lvn) = 0 Then
            msg = msg & "- " & caps(i) & ": level name is empty." & vbCrLf
        ElseIf lvn Like "*[\/:*?""<>|]*" Then
            msg = msg & "- " & caps(i) & ": level name '" & lvn & "' has characters MicroStation does not allow." & vbCrLf
        End If
        If ParseColor(Me.Controls("cboClr" & k).text) < 0 Then msg = msg & "- " & caps(i) & ": color '" & Me.Controls("cboClr" & k).text & "' is not a color name or a number 0-254." & vbCrLf
        If Len(Trim$(Me.Controls("cboLs" & k).text)) = 0 Then msg = msg & "- " & caps(i) & ": line style is empty." & vbCrLf
        If ParseWeight(Me.Controls("cboWt" & k).text) < 0 Then msg = msg & "- " & caps(i) & ": weight '" & Me.Controls("cboWt" & k).text & "' is not a number 0-31." & vbCrLf
        i = i + 1
    Next
    SymbologyProblems = msg
End Function

' Array(levelName, color, lineStyleName, weight) for each row, in SYM_* order.
Private Function ContourSymbology() As Variant
    Dim k As Variant, out(0 To 3) As Variant, i As Long
    For Each k In SymKeys()
        out(i) = Array(Trim$(Me.Controls("cboLvl" & k).text), ParseColor(Me.Controls("cboClr" & k).text), Trim$(Me.Controls("cboLs" & k).text), _
                       ParseWeight(Me.Controls("cboWt" & k).text))
        i = i + 1
    Next
    ContourSymbology = out
End Function

Private Function ContourLevelNames() As Variant
    Dim k As Variant, out(0 To 3) As String, i As Long
    For Each k In SymKeys()
        out(i) = Trim$(Me.Controls("cboLvl" & k).text): i = i + 1
    Next
    ContourLevelNames = out
End Function

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If mBusy Then
        gCancel = True
        Cancel = True
        SetProgress -1, "Cancelling... close again when the current step stops."
        Exit Sub
    End If
    SaveSettings
End Sub

' ============================================================================== settings
Private Function SavedControls() As Variant
    SavedControls = Array("cboProvider", "cboProduct", "cboCrs", "cboPreset", _
        "cboLvlMajLine", "cboClrMajLine", "cboLsMajLine", "cboWtMajLine", "cboLvlMajText", "cboClrMajText", "cboLsMajText", "cboWtMajText", _
        "cboLvlMinLine", "cboClrMinLine", "cboLsMinLine", "cboWtMinLine", "cboLvlMinText", "cboClrMinText", "cboLsMinText", "cboWtMinText", "chkLabelMinor", _
        "chkContours", "chkSmooth", "chkWriteDem", "chkRemoveOld", "chkLabel", "chkMask", "chkAttachPc", "chkGround", _
        "chkFootprints", "chkAutoAttach", "chkClip", "txtMinor", "txtMajor", "txtCell", "txtSpacing", "txtTextH", "txtHalo", "txtFolder")
End Function

Private Sub LoadSettings()
    Dim nm As Variant, c As Object, v As String
    On Error Resume Next
    For Each nm In SavedControls()
        Set c = Me.Controls(CStr(nm))
        v = LoadSetting(CStr(nm), Chr$(1))
        If v <> Chr$(1) Then
            Select Case Left$(nm, 3)
            Case "cbo"
                If c.Style = fmStyleDropDownCombo Then
                    If Len(Trim$(v)) > 0 Then c.text = v
                ElseIf Val(v) >= 0 And Val(v) < c.ListCount Then
                    c.ListIndex = CLng(Val(v))
                End If
            Case "chk": c.value = (v = "1")
            Case "txt": c.text = v
            End Select
        End If
    Next
End Sub

Private Sub SaveSettings()
    Dim nm As Variant, c As Object
    On Error Resume Next
    For Each nm In SavedControls()
        Set c = Me.Controls(CStr(nm))
        Select Case Left$(nm, 3)
        Case "cbo": If c.Style = fmStyleDropDownCombo Then StoreSetting CStr(nm), c.text Else StoreSetting CStr(nm), CStr(c.ListIndex)
        Case "chk": StoreSetting CStr(nm), IIf(c.value, "1", "0")
        Case "txt": StoreSetting CStr(nm), c.text
        End Select
    Next
    StoreSetting "theme", IIf(mDark, "dark", "light")
End Sub

Private Sub PreselectCrsFromDgn()
    Dim e As Long, i As Long
    On Error Resume Next
    e = EpsgFromDgn()
    If e = 0 Then Exit Sub
    For i = 0 To cboCrs.ListCount - 1
        If Left$(cboCrs.List(i), 9) = "EPSG:" & e Then cboCrs.ListIndex = i: Exit Sub
    Next
End Sub

Private Function outEpsg() As Long
    outEpsg = CLng(Val(Mid$(cboCrs.text, 6, 4)))
    If outEpsg = 0 Then outEpsg = 2284
End Function

' ============================================================================== theme
Private Sub btnTheme_Click()
    ApplyTheme Not mDark
    StoreSetting "theme", IIf(mDark, "dark", "light")
End Sub

Private Sub ApplyTheme(ByVal dark As Boolean)
    Dim bg As Long, card As Long, txt As Long, muted As Long, primary As Long, hdr As Long, inp As Long, c As Object, nm As String
    mDark = dark
    If dark Then
        bg = RGB(15, 20, 26): card = RGB(24, 32, 42): txt = RGB(228, 233, 240): muted = RGB(148, 163, 184)
        primary = RGB(59, 142, 230): hdr = RGB(10, 37, 64): inp = RGB(17, 24, 33)
        btnTheme.caption = ChrW$(9728) & " Light Mode"
    Else
        bg = RGB(243, 246, 250): card = RGB(255, 255, 255): txt = RGB(31, 41, 51): muted = RGB(102, 120, 138)
        primary = RGB(11, 92, 173): hdr = RGB(11, 61, 117): inp = RGB(255, 255, 255)
        btnTheme.caption = ChrW$(9790) & " Dark Mode"
    End If
    Me.BackColor = bg
    On Error Resume Next
    For Each c In Me.Controls
        nm = c.name
        Select Case TypeName(c)
        Case "Label"
            c.ForeColor = txt
            c.BackStyle = fmBackStyleTransparent
        Case "CheckBox", "OptionButton"
            c.ForeColor = txt: c.BackColor = card: c.BackStyle = fmBackStyleTransparent
        Case "TextBox", "ComboBox", "ListBox"
            c.ForeColor = txt: c.BackColor = inp
        Case "CommandButton"
            c.ForeColor = txt: c.BackColor = card
        Case "Frame"
            c.ForeColor = txt: c.BackColor = card
        Case "MultiPage"
            c.ForeColor = txt: c.BackColor = card
        End Select
    Next
    fraHeader.BackColor = hdr
    lblTitle.ForeColor = RGB(255, 255, 255): lblSub.ForeColor = RGB(200, 215, 235)
    btnTheme.BackColor = hdr: btnTheme.ForeColor = RGB(255, 255, 255)
    btnDownload.BackColor = primary: btnDownload.ForeColor = RGB(255, 255, 255)
    btnSearch.BackColor = primary: btnSearch.ForeColor = RGB(255, 255, 255)
    btnPlaceFence.BackColor = primary: btnPlaceFence.ForeColor = RGB(255, 255, 255)
    btnCancel.Enabled = True: CancelLook
    mpTabs.ForeColor = RGB(31, 41, 51)
    lblPresetDesc.ForeColor = muted: lblBBox.ForeColor = muted: lblResults.ForeColor = muted
    lblPcNote.ForeColor = muted: lblStatus.ForeColor = muted
    lblBarBack.BackStyle = fmBackStyleOpaque: lblBarBack.BackColor = IIf(dark, RGB(42, 53, 66), RGB(207, 216, 227))
    lblBar.BackStyle = fmBackStyleOpaque: lblBar.BackColor = RGB(31, 157, 85)
    On Error GoTo 0
    PageBack lblPgBg0, card: PageBack lblPgBg1, card: PageBack lblPgBg2, card: PageBack lblPgBg3, card
    UpdateFenceStatus
End Sub

Private Sub PageBack(ByVal L As MSForms.label, ByVal clr As Long)
    L.BackStyle = fmBackStyleOpaque: L.BackColor = clr: L.ZOrder fmZOrderBack
End Sub

' ============================================================================== progress
Public Sub SetProgress(ByVal pct As Long, ByVal msg As String)
    If pct >= 0 Then
        If pct > 100 Then pct = 100
        lblBar.width = MaxD(0.1, lblBarBack.width * pct / 100#)
    End If
    If Len(msg) > 0 Then lblStatus.caption = msg
    DoEvents
End Sub

Private Sub SetBusy(ByVal busy As Boolean)
    Dim nm As Variant
    mBusy = busy
    For Each nm In Array("btnSearch", "btnDownload", "btnPlaceFence", "btnUseFence", "btnModelExtents", "btnDrawIndex", "btnBrowse")
        Me.Controls(CStr(nm)).Enabled = Not busy
    Next
    CancelLook
    If busy Then gCancel = False
End Sub

Private Sub CancelLook()
    ' stays enabled (the disabled look is unreadable in dark mode) - greyed text when idle
    btnCancel.ForeColor = IIf(mBusy, RGB(198, 47, 59), IIf(mDark, RGB(90, 105, 125), RGB(170, 180, 190)))
End Sub

Private Sub btnCancel_Click()
    If Not mBusy Then Exit Sub
    gCancel = True
    SetProgress -1, "Cancelling..."
End Sub

Private Sub btnClose_Click()
    If mBusy Then gCancel = True: Exit Sub
    SaveSettings
    Unload Me
End Sub

' ============================================================================== extent / fence
Private Sub UpdateFenceStatus()
    Dim minX As Double, minY As Double, maxX As Double, maxY As Double, ok As Boolean
    On Error Resume Next
    If mExtentMode = "model" Then
        lblFence.caption = ChrW$(9679) & " Using model extents"
        lblFence.ForeColor = RGB(31, 157, 85)
        ok = ExtentFromModel(outEpsg(), minX, minY, maxX, maxY)
    ElseIf FenceDefined() Then
        lblFence.caption = ChrW$(9679) & " Fence set"
        lblFence.ForeColor = RGB(31, 157, 85)
        ok = ExtentFromFence(outEpsg(), minX, minY, maxX, maxY)
    Else
        lblFence.caption = ChrW$(9679) & " No fence set"
        lblFence.ForeColor = RGB(198, 47, 59)
    End If
    If ok Then
        lblBBox.caption = "EPSG:" & outEpsg() & "  X " & Format$(minX, "0.0") & " to " & Format$(maxX, "0.0") & _
                          "   Y " & Format$(minY, "0.0") & " to " & Format$(maxY, "0.0") & "  (" & _
                          Format$((maxX - minX) * (maxY - minY) / 43560#, "0.0") & " ac)"
    Else
        lblBBox.caption = "Place a fence around the project area, or use the model extents."
    End If
End Sub

Private Function GetExtent(ByRef minX As Double, ByRef minY As Double, ByRef maxX As Double, ByRef maxY As Double) As Boolean
    If mExtentMode = "model" Then
        GetExtent = ExtentFromModel(outEpsg(), minX, minY, maxX, maxY)
    ElseIf FenceDefined() Then
        GetExtent = ExtentFromFence(outEpsg(), minX, minY, maxX, maxY)
    End If
    If Not GetExtent Then MsgBox "No area set. Click 'Place Fence' (or place a fence in MicroStation and click 'Use Active Fence'), or use the model extents.", vbExclamation Or vbMsgBoxSetForeground, APP_NAME
End Function

Private Sub btnPlaceFence_Click()
    On Error GoTo Fail
    mExtentMode = "fence"
    Set mPicker = New clsFencePicker
    Me.Hide
    CommandState.StartPrimitive mPicker
    Exit Sub
Fail:
    Me.Show vbModeless
    ReportError "Place Fence"
End Sub

' Called by clsFencePicker when the fence is placed (ok=True) or the command is reset.
Public Sub FencePicked(ByVal ok As Boolean)
    Set mPicker = Nothing
    Me.Show vbModeless
    UpdateFenceStatus
    If ok Then SetProgress -1, "Fence set. Click Search to find LiDAR tiles." Else SetProgress -1, "Fence placement cancelled."
End Sub

Private Sub btnUseFence_Click()
    mExtentMode = "fence"
    UpdateFenceStatus
    If Not FenceDefined() Then MsgBox "No fence is set in MicroStation.", vbInformation Or vbMsgBoxSetForeground, APP_NAME
End Sub

Private Sub btnModelExtents_Click()
    mExtentMode = "model"
    UpdateFenceStatus
End Sub

Private Sub cboCrs_Change()
    If Not mLoading Then UpdateFenceStatus
End Sub

Private Sub btnVginApp_Click()
    OpenUrl VGIN_LIDAR_APP_URL
End Sub

' ============================================================================== search
Private Sub btnSearch_Click()
    DoSearch
End Sub

Private Function DoSearch() As Boolean
    Dim minX As Double, minY As Double, maxX As Double, maxY As Double, w As Double, s As Double, e As Double, n As Double
    Dim prov As Long, res As Collection, t As Variant, msgs As String
    If mBusy Then Exit Function
    If Not GetExtent(minX, minY, maxX, maxY) Then Exit Function
    SetBusy True
    On Error GoTo Fail
    BBoxToLL outEpsg(), minX, minY, maxX, maxY, w, s, e, n
    Set mTiles = New Collection
    lstTiles.Clear
    prov = cboProvider.ListIndex
    If prov = 0 Or prov = 1 Then
        SetProgress -1, "Searching USGS 3DEP..."
        On Error Resume Next
        Set res = QueryUsgs(w, s, e, n, cboProduct.text)
        If Err.number <> 0 Then msgs = msgs & "USGS: " & Err.description & vbCrLf: Set res = Nothing
        On Error GoTo Fail
        If Not res Is Nothing Then
            For Each t In res: mTiles.Add t: Next
        End If
    End If
    If gCancel Then Err.Raise vbObjectError + 800, , "Cancelled"
    If prov = 0 Or prov = 2 Then
        SetProgress -1, "Searching VGIN Virginia..."
        On Error Resume Next
        Set res = QueryVgin(w, s, e, n, VGIN_LIDAR_REST_URL, cboProduct.text)
        If Err.number <> 0 Then msgs = msgs & "VGIN: " & Err.description & vbCrLf: Set res = Nothing
        On Error GoTo Fail
        If Not res Is Nothing Then
            For Each t In res: mTiles.Add t: Next
        End If
    End If
    For Each t In mTiles
        lstTiles.AddItem t("source")
        lstTiles.List(lstTiles.ListCount - 1, 1) = t("title")
        lstTiles.List(lstTiles.ListCount - 1, 2) = t("date")
        lstTiles.List(lstTiles.ListCount - 1, 3) = t("format")
        lstTiles.List(lstTiles.ListCount - 1, 4) = t("size")
    Next
    lblResults.caption = mTiles.count & " tile(s) found. Check the tiles to download."
    SetProgress 100, "Search complete: " & mTiles.count & " tile(s)."
    If Len(msgs) > 0 Then LogMessage "Search warnings", msgs, True: MsgBox "Some searches failed:" & vbCrLf & msgs, vbExclamation Or vbMsgBoxSetForeground, APP_NAME
    mpTabs.value = 0
    DoSearch = True
    SetBusy False
    Exit Function
Fail:
    SetBusy False
    If Err.number = vbObjectError + 800 Then SetProgress 0, "Search cancelled." Else ReportError "Search"
End Function

Private Sub btnSelectAll_Click()
    Dim i As Long
    For i = 0 To lstTiles.ListCount - 1: lstTiles.Selected(i) = True: Next
End Sub

Private Sub btnSelectNone_Click()
    Dim i As Long
    For i = 0 To lstTiles.ListCount - 1: lstTiles.Selected(i) = False: Next
End Sub

Private Sub lstTiles_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Dim t As Object
    If lstTiles.ListIndex < 0 Then Exit Sub
    Set t = mTiles(lstTiles.ListIndex + 1)
    If Len(t("info_url")) > 0 Then OpenUrl t("info_url") Else OpenUrl t("url")
    Cancel = True
End Sub

' ============================================================================== tile index
Private Sub btnDrawIndex_Click()
    Dim t As Variant, n As Long
    If mBusy Then Exit Sub
    If mTiles.count = 0 Then
        If Not DoSearch() Then Exit Sub
        If mTiles.count = 0 Then MsgBox "No LiDAR tiles found for this area.", vbInformation Or vbMsgBoxSetForeground, APP_NAME: Exit Sub
    End If
    SetBusy True
    On Error GoTo Fail
    For Each t In mTiles
        If DrawTileFootprint(t, outEpsg()) Then n = n + 1
        If (n Mod 10) = 0 Then SetProgress CLng(100# * n / mTiles.count), "Drawing LiDAR index " & n & "/" & mTiles.count
    Next
    SetProgress 100, "Drew " & n & " LiDAR index tile(s) on level " & INDEX_LEVEL_NAME & "."
    LogMessage "LiDAR index drawn", n & " tile(s) on " & INDEX_LEVEL_NAME
    SetBusy False
    Exit Sub
Fail:
    SetBusy False
    ReportError "Draw LiDAR Index"
End Sub

' ============================================================================== DEM tab
Private Sub cboPreset_Change()
    ApplyPreset
End Sub

Private Sub ApplyPreset()
    Dim i As Long, custom As Boolean
    If mLoading Then Exit Sub
    i = cboPreset.ListIndex
    If i < 0 Then Exit Sub
    custom = (mPresetMode(i) = "custom")
    If mPresetMode(i) = "fixed" Then txtMinor.text = ShortNum(mPresetMinor(i)): txtMajor.text = ShortNum(mPresetMajor(i))
    txtMinor.Enabled = custom: txtMajor.Enabled = custom
    lblPresetDesc.caption = mPresetDesc(i)
End Sub

' ============================================================================== output tab
Private Sub btnBrowse_Click()
    Dim sh As Object, f As Object
    Set sh = CreateObject("Shell.Application")
    Set f = sh.BrowseForFolder(0, "Download folder", &H41, 0)
    If Not f Is Nothing Then txtFolder.text = f.Self.path
End Sub

Private Sub btnOpenFolder_Click()
    EnsureFolder txtFolder.text
    OpenUrl txtFolder.text
End Sub

Private Sub btnOpenLog_Click()
    If FileExists(LogPath()) Then OpenUrl LogPath() Else MsgBox "No log yet.", vbInformation Or vbMsgBoxSetForeground, APP_NAME
End Sub

' ============================================================================== download & process
Private Sub btnDownload_Click()
    Dim sel As New Collection, i As Long
    If mBusy Then Exit Sub
    For i = 0 To lstTiles.ListCount - 1
        If lstTiles.Selected(i) Then sel.Add mTiles(i + 1)
    Next
    If sel.count = 0 Then MsgBox "Check at least one tile in the Search tab.", vbExclamation Or vbMsgBoxSetForeground, APP_NAME: Exit Sub
    If chkContours.value Then
        Dim probs As String
        probs = SymbologyProblems()
        If Len(probs) > 0 Then
            mpTabs.value = 1
            MsgBox "Fix the Contour symbology on the DEM & Contours tab:" & vbCrLf & vbCrLf & probs, vbExclamation Or vbMsgBoxSetForeground, APP_NAME
            Exit Sub
        End If
    End If
    SaveSettings
    SetBusy True
    On Error GoTo Fail
    RunWorkflow sel
    SetBusy False
    Exit Sub
Fail:
    SetBusy False
    If Err.number = vbObjectError + 800 Then
        SetProgress 0, "Cancelled. Finished files stay in the download folder."
        LogMessage "Cancelled by user"
    Else
        ReportError "Download & Process"
    End If
End Sub

Private Sub RunWorkflow(sel As Collection)
    Dim folder As String, t As Variant, k As Long, url As String, fname As String, dest As String, st As String
    Dim dems As New Collection, pcs As New Collection, f As Variant, payload As Collection, outE As Long
    Dim minX As Double, minY As Double, maxX As Double, maxY As Double, haveExt As Boolean
    Dim nDown As Long, nSkip As Long, nFail As Long, summary As String, failMsg As String, errText As String

    folder = Trim$(txtFolder.text)
    If Len(folder) = 0 Then Err.Raise vbObjectError + 900, , "Choose a download folder on the Output tab."
    EnsureFolder folder
    outE = outEpsg()
    haveExt = GetExtentQuiet(minX, minY, maxX, maxY)

    ' 1. download (skip finished, resume partial)
    For Each t In sel
        k = k + 1
        If gCancel Then Err.Raise vbObjectError + 800, , "Cancelled"
        url = t("url")
        fname = url
        If InStr(fname, "?") > 0 Then fname = Left$(fname, InStr(fname, "?") - 1)
        fname = SanitizeFilename(Mid$(fname, InStrRev(fname, "/") + 1))
        If Len(fname) = 0 Then fname = SanitizeFilename(t("title"))
        dest = folder & "\" & fname
        On Error Resume Next
        st = DownloadWithResume(url, dest, "(" & k & "/" & sel.count & ") " & fname, Me)
        If Err.number <> 0 Then
            If Err.number = vbObjectError + 800 Then On Error GoTo 0: Err.Raise vbObjectError + 800, , "Cancelled"
            errText = Err.description
            LogMessage "Download failed", fname & ": " & errText, True
            nFail = nFail + 1: st = ""
            failMsg = failMsg & vbCrLf & "  " & fname & ": " & Replace(errText, " (" & url & ")", "")
        End If
        On Error GoTo 0
        If st = "skipped" Then nSkip = nSkip + 1
        If st = "downloaded" Then nDown = nDown + 1
        If Len(st) > 0 Then
            If LCase$(ExtOf(dest)) = ".zip" Then
                SetProgress -1, "Extracting " & fname
                Set payload = ExtractZipPayload(dest)
                For Each f In payload
                    If IsDemFile(CStr(f)) Then dems.Add f
                    If IsPointCloudFile(CStr(f)) Then pcs.Add f
                Next
            ElseIf IsDemFile(dest) Then
                dems.Add dest
            ElseIf IsPointCloudFile(dest) Then
                pcs.Add dest
            End If
            If chkFootprints.value Then
                On Error Resume Next
                DrawTileFootprint t, outE
                If Err.number <> 0 Then WriteLog "Footprint failed: " & Err.description
                On Error GoTo 0
            End If
        End If
    Next
    summary = nDown & " downloaded, " & nSkip & " reused" & IIf(nFail > 0, ", " & nFail & " failed", "")
    If nFail > 0 Then
        summary = summary & failMsg & vbCrLf & "Rerun later to resume; partial files (.part) are kept."
        If InStr(failMsg, "429") > 0 Then summary = summary & vbCrLf & "(HTTP 429 = USGS server is rate-limiting; wait a few minutes.)"
    End If
    LogMessage "Downloads complete", summary

    ' 2. LAZ cannot be decoded in VBA: fetch the matching 1 m DEM so contours can still be made
    If dems.count = 0 And pcs.count > 0 And haveExt And (chkContours.value Or chkWriteDem.value) Then
        summary = summary & vbCrLf & AutoFetchDem(dems, folder, outE, minX, minY, maxX, maxY)
    End If

    ' 2b. DEM -> GeoTIFF + contours
    If dems.count > 0 And (chkContours.value Or chkWriteDem.value) Then
        If Not haveExt Then
            LogMessage "No fence/area set", "DEM processing needs an area; skipped.", True
        Else
            summary = summary & vbCrLf & ProcessDems(dems, folder, outE, minX, minY, maxX, maxY)
        End If
    ElseIf dems.count > 0 And chkAutoAttach.value Then
        For Each f In dems: AttachRaster CStr(f): Next
    End If

    ' 3. point clouds (ground class only)
    If pcs.count > 0 And chkGround.value Then summary = summary & vbCrLf & GroundOnly(pcs)
    If pcs.count > 0 Then
        If chkAttachPc.value And chkAutoAttach.value Then summary = summary & vbCrLf & AttachPointClouds(pcs)
        If chkContours.value And dems.count = 0 Then
            LogMessage "Contours need a DEM", "No 1 m DEM was found for this area. Search for '1m Digital Elevation Model (DEM)' and download it to make contours.", True
            summary = summary & vbCrLf & "Contours skipped: no DEM found for this area."
        End If
    End If

    ' 4. clip
    If chkClip.value And chkAutoAttach.value And FenceDefined() Then
        On Error Resume Next
        ClipRastersToFence
        If pcs.count > 0 And chkAttachPc.value And InStr(summary, "need POD conversion") = 0 Then
            If ClipPointCloudsToFence() Then summary = summary & vbCrLf & "Point cloud clipped to fence."
        End If
        If Err.number <> 0 Then LogMessage "Clip failed", Err.description, True
        On Error GoTo 0
    End If
    SetProgress 100, "Done. " & Replace(summary, vbCrLf, " | ")
    MsgBox "Finished." & vbCrLf & vbCrLf & summary, vbInformation Or vbMsgBoxSetForeground, APP_NAME
End Sub

' Finds and downloads the USGS (then VGIN) DEM tiles covering the area. Prefers tiles already in the
' folder, otherwise the newest survey only. Adds the local files to dems; returns a summary line.
Private Function AutoFetchDem(dems As Collection, ByVal folder As String, ByVal outE As Long, _
                              ByVal minX As Double, ByVal minY As Double, ByVal maxX As Double, ByVal maxY As Double) As String
    Dim w As Double, s As Double, e As Double, n As Double, res As Collection, t As Variant, pick As New Collection
    Dim newest As String, fname As String, dest As String, st As String, k As Long, nGot As Long, f As Variant, payload As Collection

    SetProgress -1, "LAZ can't be read in VBA - finding the matching 1 m DEM for contours..."
    BBoxToLL outE, minX, minY, maxX, maxY, w, s, e, n
    On Error Resume Next
    Set res = QueryUsgs(w, s, e, n, "1m Digital Elevation Model (DEM)")
    If Err.number <> 0 Or res Is Nothing Then Err.Clear: Set res = New Collection
    If res.count = 0 Then Set res = QueryVgin(w, s, e, n, VGIN_LIDAR_REST_URL, "DEM")
    If Err.number <> 0 Or res Is Nothing Then Err.Clear: Set res = New Collection
    On Error GoTo 0
    If res.count = 0 Then AutoFetchDem = "No DEM found for contours.": Exit Function

    For Each t In res
        If FileExists(folder & "\" & TileFileName(t)) Then pick.Add t
    Next
    If pick.count = 0 Then
        For Each t In res
            If t("date") > newest Then newest = t("date")
        Next
        For Each t In res
            If t("date") = newest Then pick.Add t
        Next
    End If

    For Each t In pick
        k = k + 1
        If gCancel Then Err.Raise vbObjectError + 800, , "Cancelled"
        fname = TileFileName(t)
        dest = folder & "\" & fname
        On Error Resume Next
        st = DownloadWithResume(t("url"), dest, "DEM (" & k & "/" & pick.count & ") " & fname, Me)
        If Err.number <> 0 Then
            If Err.number = vbObjectError + 800 Then On Error GoTo 0: Err.Raise vbObjectError + 800, , "Cancelled"
            LogMessage "DEM download failed", fname & ": " & Err.description, True
            st = ""
        End If
        On Error GoTo 0
        If Len(st) > 0 Then
            If LCase$(ExtOf(dest)) = ".zip" Then
                Set payload = ExtractZipPayload(dest)
                For Each f In payload
                    If IsDemFile(CStr(f)) Then dems.Add f: nGot = nGot + 1
                Next
            ElseIf IsDemFile(dest) Then
                dems.Add dest: nGot = nGot + 1
            End If
        End If
    Next
    LogMessage "DEM for contours", nGot & " tile(s) from " & pick(1)("source")
    AutoFetchDem = "DEM for contours: " & nGot & " tile(s) (" & pick(1)("source") & ")"
End Function

Private Function TileFileName(t As Variant) As String
    Dim fname As String
    fname = t("url")
    If InStr(fname, "?") > 0 Then fname = Left$(fname, InStr(fname, "?") - 1)
    fname = SanitizeFilename(Mid$(fname, InStrRev(fname, "/") + 1))
    If Len(fname) = 0 Then fname = SanitizeFilename(t("title"))
    TileFileName = fname
End Function

Private Function GetExtentQuiet(ByRef minX As Double, ByRef minY As Double, ByRef maxX As Double, ByRef maxY As Double) As Boolean
    On Error Resume Next
    If mExtentMode = "model" Then
        GetExtentQuiet = ExtentFromModel(outEpsg(), minX, minY, maxX, maxY)
    ElseIf FenceDefined() Then
        GetExtentQuiet = ExtentFromFence(outEpsg(), minX, minY, maxX, maxY)
    End If
End Function

Private Function ProcessDems(dems As Collection, ByVal folder As String, ByVal outE As Long, _
                             ByVal minX As Double, ByVal minY As Double, ByVal maxX As Double, ByVal maxY As Double) As String
    Dim dg As DemGrid, cellFt As Double, demPath As String, minorIv As Double, majorIv As Double, desc As String, slope As Double
    Dim contours As Collection, nMaj As Long, nMin As Long, nLab As Long, removed As Long, out As String, PI As Long

    cellFt = ParseNum(txtCell.text, 3)
    SetProgress 0, "Building DEM grid..."
    dg = BuildDemGrid(dems, minX, minY, maxX, maxY, outE, cellFt, Me)
    If dg.validCount = 0 Then
        LogMessage "DEM has no data in the area", "The downloaded DEM tiles do not cover the fence.", True
        ProcessDems = "DEM: no data inside the area."
        Exit Function
    End If
    out = "DEM grid " & dg.nc & " x " & dg.nr & " @ " & ShortNum(dg.cell) & " ft"

    If chkWriteDem.value Then
        demPath = folder & "\VA_LiDAR_DEM_EPSG" & outE & "_ft.tif"
        SetProgress -1, "Writing " & BaseName(demPath)
        If FileExists(demPath) Then
            On Error Resume Next
            Kill demPath
            If Err.number <> 0 Then demPath = folder & "\VA_LiDAR_DEM_EPSG" & outE & "_ft_" & Format$(Now, "yyyymmdd_hhnnss") & ".tif"
            On Error GoTo 0
        End If
        WriteGeoTiffF32 demPath, dg.g, dg.originX, dg.originY, dg.cell, outE
        LogMessage "Cropped DEM written", demPath
        If chkAutoAttach.value Then AttachRaster demPath
    End If

    If chkContours.value Then
        PI = cboPreset.ListIndex
        If mPresetMode(PI) = "auto" Then
            ClassifyTerrain dg, minorIv, majorIv, desc, slope
            txtMinor.text = ShortNum(minorIv): txtMajor.text = ShortNum(majorIv)
            LogMessage "Auto terrain", desc & " (median slope " & Format$(slope, "0.0") & "%)"
            out = out & vbCrLf & desc & " - median slope " & Format$(slope, "0.0") & "%"
        Else
            minorIv = ParseNum(txtMinor.text, 2): majorIv = ParseNum(txtMajor.text, 10)
        End If
        If minorIv <= 0 Then minorIv = 2
        If chkSmooth.value Then SetProgress -1, "Smoothing terrain...": SmoothGrid dg, 2
        SetProgress 0, "Tracing contours (" & ShortNum(minorIv) & "' interval)..."
        Set contours = TraceContours(dg, minorIv, Me)
        If chkRemoveOld.value Then
            removed = RemovePreviousContours(ContourLevelNames())
            If removed > 0 Then LogMessage "Removed previous contours", removed & " element(s)"
        End If
        WriteContours contours, outE, minorIv, majorIv, chkLabel.value, chkLabelMinor.value, ParseNum(txtSpacing.text, 500), _
                      ParseNum(txtTextH.text, 2.5), chkMask.value, ParseNum(txtHalo.text, 1.5), ContourSymbology(), nMaj, nMin, nLab, Me
        out = out & vbCrLf & "Contours " & ShortNum(minorIv) & "'/" & ShortNum(majorIv) & "': " & nMaj & " major, " & nMin & " minor, " & nLab & " labels"
        If removed > 0 Then out = out & " (" & removed & " old removed)"
    End If
    ProcessDems = out
End Function

' Replaces each LAS/LAZ in pcs with its ground-only (Class 2) copy. Returns a summary line.
Private Function GroundOnly(pcs As Collection) As String
    Dim f As Variant, g As String, kept As Double, total As Double, out As New Collection
    Dim nNew As Long, nReuse As Long, sumKept As Double, sumTotal As Double, notes As String
    For Each f In pcs
        g = ""
        Select Case LCase$(ExtOf(CStr(f)))
        Case ".las", ".laz"
            If IsGroundFile(CStr(f)) Then
                g = CStr(f): nReuse = nReuse + 1
            Else
                SetProgress 0, "Keeping ground points: " & BaseName(CStr(f))
                On Error Resume Next
                g = ExtractGroundPoints(CStr(f), Me, kept, total)
                If Err.number = vbObjectError + 800 Then On Error GoTo 0: Err.Raise vbObjectError + 800, , "Cancelled"
                If Err.number <> 0 Then
                    LogMessage "Ground filter failed", BaseName(CStr(f)) & ": " & Err.description, True
                    notes = notes & vbCrLf & "  " & BaseName(CStr(f)) & ": ground filter failed - " & Err.description
                    g = CStr(f)
                ElseIf Len(g) = 0 Then
                    LogMessage "No ground points", BaseName(CStr(f)) & " has no Class 2 points; attaching all points.", True
                    notes = notes & vbCrLf & "  " & BaseName(CStr(f)) & ": no Class 2 points, all points kept"
                    g = CStr(f)
                ElseIf kept < 0 Then
                    nReuse = nReuse + 1
                Else
                    nNew = nNew + 1: sumKept = sumKept + kept: sumTotal = sumTotal + total
                    LogMessage "Ground points kept", BaseName(g) & ": " & Format$(kept, "#,##0") & " of " & Format$(total, "#,##0")
                End If
                On Error GoTo 0
            End If
        Case Else
            notes = notes & vbCrLf & "  " & BaseName(CStr(f)) & ": already POD, cannot be filtered"
            g = CStr(f)
        End Select
        If StrComp(g, CStr(f), vbTextCompare) <> 0 Then
            If PointCloudAttached(StripExt(CStr(f)) & ".pod") Then
                notes = notes & vbCrLf & "  The earlier all-points cloud " & StripExt(BaseName(CStr(f))) & ".pod is still attached - detach it in File > Attach > Point Clouds."
                LogMessage "All-points cloud still attached", StripExt(CStr(f)) & ".pod", True
            End If
        End If
        out.Add g
    Next
    Do While pcs.count > 0: pcs.Remove 1: Loop
    For Each f In out: pcs.Add f: Next
    GroundOnly = "Ground points only (Class 2): " & nNew & " filtered" & IIf(nReuse > 0, ", " & nReuse & " reused", "")
    If sumTotal > 0 Then GroundOnly = GroundOnly & " (" & Format$(sumKept, "#,##0") & " of " & Format$(sumTotal, "#,##0") & " points)"
    GroundOnly = GroundOnly & notes
End Function

Private Function AttachPointClouds(pcs As Collection) As String
    Dim f As Variant, r As String, nAtt As Long, nConv As Long, firstConv As String
    For Each f In pcs
        If Len(PodFor(CStr(f))) > 0 Then
            If AttachPointCloud(CStr(f)) = "attached" Then nAtt = nAtt + 1
        ElseIf Len(firstConv) = 0 Then
            firstConv = CStr(f)
        Else
            nConv = nConv + 1
            LogMessage "POD conversion needed", CStr(f), True
        End If
    Next
    If Len(firstConv) > 0 Then
        AttachPointCloud firstConv
        nConv = nConv + 1
    End If
    AttachPointClouds = "Point clouds: " & nAtt & " attached" & IIf(nConv > 0, ", " & nConv & " need POD conversion (dialog opened for the first; rerun after saving each .pod)", "")
End Function


