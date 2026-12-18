Attribute VB_Name = "modBuild"
' Build-time only: creates frmLidar controls, logo and code. Removed from the shipped .mvba.
Option Explicit

Private mDes As Object

Private Function Ctl(parent As Object, ByVal progId As String, ByVal nm As String, ByVal cap As String, _
                     ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, Optional ByVal tip As String = "") As Object
    Dim c As Object
    Set c = parent.Controls.Add(progId, nm, True)
    c.Left = l: c.Top = t: c.Width = w: c.Height = h
    On Error Resume Next
    If Len(cap) > 0 Then c.Caption = cap
    c.FontName = "Segoe UI"
    c.FontSize = 9
    If Len(tip) > 0 Then c.ControlTipText = Replace(tip, "|", vbCrLf)
    On Error GoTo 0
    Set Ctl = c
End Function

Private Function Lbl(p As Object, nm As String, cap As String, l As Single, t As Single, w As Single, Optional h As Single = 14) As Object
    Set Lbl = Ctl(p, "Forms.Label.1", nm, cap, l, t + 2, w, h)
End Function

Private Function Btn(p As Object, nm As String, cap As String, l As Single, t As Single, w As Single, tip As String, Optional h As Single = 24) As Object
    Set Btn = Ctl(p, "Forms.CommandButton.1", nm, cap, l, t, w, h, tip)
End Function

Private Function Chk(p As Object, nm As String, cap As String, l As Single, t As Single, w As Single, tip As String) As Object
    Set Chk = Ctl(p, "Forms.CheckBox.1", nm, cap, l, t, w, 18, tip)
End Function

Private Function Txt(p As Object, nm As String, l As Single, t As Single, w As Single, tip As String) As Object
    Set Txt = Ctl(p, "Forms.TextBox.1", nm, "", l, t, w, 18, tip)
End Function

Private Function Cbo(p As Object, nm As String, l As Single, t As Single, w As Single, tip As String) As Object
    Set Cbo = Ctl(p, "Forms.ComboBox.1", nm, "", l, t, w, 18, tip)
End Function

' One Contour Symbology row: caption + editable Level / Color / Line style / Weight combos.
Private Sub SymRow(pg As Object, ByVal key As String, ByVal cap As String, ByVal t As Single, ByVal what As String, ByVal defLevel As String)
    Lbl pg, "lblSym" & key, cap & ":", 8, t, 100
    Cbo pg, "cboLvl" & key, 110, t, 186, "Level for the " & what & ".|Pick a GIS_USGS level or type another level name (default " & defLevel & ").|A missing level is created with this color, line style and weight."
    Cbo pg, "cboClr" & key, 302, t, 100, "Color for the " & what & ".|Pick a color or type a MicroStation color number (0-254)."
    Cbo pg, "cboLs" & key, 408, t, 108, "Line style for the " & what & ".|Pick a style from the DGN or type its name (0-7 are the standard styles)."
    Cbo pg, "cboWt" & key, 522, t, 48, "Line weight for the " & what & ".|Pick or type a MicroStation weight (0-31)."
End Sub

Public Sub BuildForm()
    Dim proj As Object, comp As Object, src As String, i As Long, d As Object, hdr As Object, ext As Object
    Dim mp As Object, pg As Object, c As Object, code As String, fh As Integer

    src = GetSetting("VA_LiDAR_Downloader_VBA", "Build", "Src", "")
    For Each proj In Application.VBE.VBProjects
        If StrComp(proj.Name, "VA_LiDAR_Downloader", vbTextCompare) = 0 Then Exit For
    Next
    If proj Is Nothing Then Err.Raise 5, , "Project VA_LiDAR_Downloader not loaded"
    On Error Resume Next
    Set comp = proj.VBComponents("frmLidar")
    On Error GoTo 0
    If Not comp Is Nothing Then proj.VBComponents.Remove comp
    Set comp = proj.VBComponents.Add(3)
    comp.Name = "frmLidar"
    comp.Properties("Caption") = "Virginia LiDAR & DEM Downloader"
    comp.Properties("Width") = 600
    comp.Properties("Height") = 620
    Set d = comp.Designer

    ' header
    Set hdr = Ctl(d, "Forms.Frame.1", "fraHeader", "", 0, 0, 600, 50)
    hdr.Caption = "": hdr.BorderStyle = 0: hdr.SpecialEffect = 0
    Set c = Ctl(hdr, "Forms.Image.1", "imgLogo", "", 8, 9, 96, 30, "Virginia Department of Transportation")
    c.BorderStyle = 0: c.BackStyle = 0: c.PictureSizeMode = 3
    If Len(src) > 0 Then c.Picture = LoadPicture(src & "\assets\vdot_logo.bmp")
    Set c = Lbl(hdr, "lblTitle", "Virginia LiDAR & DEM Downloader", 112, 5, 370, 20): c.FontSize = 13: c.FontBold = True
    Lbl hdr, "lblSub", "", 112, 27, 370, 14
    Btn hdr, "btnTheme", "Dark Mode", 494, 12, 94, "Switches the window between light and dark colors.|Your choice is remembered next time."

    ' area of interest
    Set ext = Ctl(d, "Forms.Frame.1", "fraExtent", "Area of Interest", 6, 54, 582, 92)
    Set c = Lbl(ext, "lblFence", "No fence set", 8, 2, 300): c.FontBold = True
    Lbl ext, "lblBBox", "", 8, 20, 566
    Btn ext, "btnPlaceFence", "Place Fence", 8, 42, 100, "Hides this window so you can click two corners of a block fence in a view.|The window returns as soon as the fence is set (Reset cancels)."
    Btn ext, "btnUseFence", "Use Active Fence", 112, 42, 106, "Uses the fence already placed in MicroStation as the search and crop area."
    Btn ext, "btnModelExtents", "Use Model Extents", 222, 42, 110, "Uses the range of all elements in the active model as the search and crop area."
    Btn ext, "btnDrawIndex", "Draw LiDAR Index", 336, 42, 110, "Draws the red outline and index number of every LiDAR tile in the area|on level SURVEY_LiDAR_Index (searches first if needed)."
    Btn ext, "btnVginApp", "VGIN Web App", 450, 42, 124, "Opens the VGIN Virginia LiDAR web app in your browser to view coverage."

    ' tabs
    Set mp = Ctl(d, "Forms.MultiPage.1", "mpTabs", "", 6, 152, 582, 354)
    Do While mp.Pages.Count < 4: mp.Pages.Add: Loop
    mp.Pages(0).Caption = "Search": mp.Pages(0).ControlTipText = "Search for LiDAR tiles in your area and choose which to download."
    mp.Pages(1).Caption = "DEM && Contours": mp.Pages(1).ControlTipText = "DEM processing and VDOT contour and label settings."
    mp.Pages(2).Caption = "Point Cloud": mp.Pages(2).ControlTipText = "Point cloud (LAZ/LAS/POD) attachment."
    mp.Pages(3).Caption = "Output": mp.Pages(3).ControlTipText = "Download folder and how the results are placed in the DGN."
    mp.Pages(1).Caption = "DEM & Contours"

    Set pg = mp.Pages(0)
    Set c = Lbl(pg, "lblPgBg0", "", 0, 0, 582, 354): c.BackStyle = 1: c.ZOrder 1
    Lbl pg, "lblProvider", "Provider:", 8, 8, 60
    Cbo pg, "cboProvider", 66, 8, 236, "Where to search for LiDAR:|- USGS 3DEP - The National Map (nationwide)|- VGIN - Virginia GIS Clearinghouse (Virginia projects)|- Both - search both and combine the results"
    Lbl pg, "lblProduct", "Product:", 312, 8, 50
    Cbo pg, "cboProduct", 362, 8, 208, "Type of data to search for: point clouds (LAZ/LAS) or bare-earth DEM rasters.|Contours are made from the DEM; with point clouds the matching 1 m DEM is fetched automatically."
    Btn pg, "btnSearch", "Search", 8, 32, 100, "Queries USGS 3DEP and/or VGIN for every LiDAR tile that overlaps the fence or area,|and lists them below. Nothing is downloaded yet."
    Btn pg, "btnSelectAll", "Check All", 114, 32, 76, "Checks every tile in the list."
    Btn pg, "btnSelectNone", "Clear", 194, 32, 70, "Unchecks every tile in the list."
    Lbl pg, "lblResults", "", 272, 38, 298
    Set c = Ctl(pg, "Forms.ListBox.1", "lstTiles", "", 8, 62, 562, 260, "Check the tiles to download. Double-click a row to open its metadata page.")

    Set pg = mp.Pages(1)
    Set c = Lbl(pg, "lblPgBg1", "", 0, 0, 582, 354): c.BackStyle = 1: c.ZOrder 1
    Chk pg, "chkContours", "Generate VDOT contours", 8, 6, 250, "Creates 3D major and minor contour lines from the DEM in the active model,|on the levels, colors and line styles set in Contour Symbology below."
    Chk pg, "chkSmooth", "Smooth terrain before contouring", 280, 6, 280, "Lightly smooths the terrain before contouring, which removes jagged,|noisy contour lines. Turn it off to follow the raw data exactly."
    Chk pg, "chkWriteDem", "Save cropped DEM GeoTIFF (State Plane, ft)", 8, 26, 260, "Mosaics, crops and reprojects the DEM tiles to the fence and Target CRS,|with elevations in US Survey Feet, as one GeoTIFF in the download folder."
    Chk pg, "chkRemoveOld", "Remove previous contours before writing", 280, 26, 280, "Deletes everything on the four contour levels below (plus the default GIS_USGS_*|and older SURVEY_LiDAR_Contours levels) in the active model before the new|contours are placed, so reruns don't stack."
    Lbl pg, "lblPreset", "VDOT preset:", 8, 50, 78
    Cbo pg, "cboPreset", 88, 50, 482, "VDOT contour interval standard for the terrain type.|'Auto-Detect' picks Flat / Rolling / Steep from the DEM slope.|'Custom User Interval' lets you type your own minor and major intervals."
    Set c = Lbl(pg, "lblPresetDesc", "", 8, 72, 562, 28): c.WordWrap = True
    Lbl pg, "lblMinor", "Minor (ft):", 8, 104, 64
    Txt pg, "txtMinor", 74, 104, 50, "Elevation difference between minor contour lines, in feet.|Editable when 'Custom User Interval' is selected."
    Lbl pg, "lblMajor", "Major (ft):", 140, 104, 64
    Txt pg, "txtMajor", 206, 104, 50, "Elevation difference between major (index) contour lines, in feet.|Editable when 'Custom User Interval' is selected."
    Lbl pg, "lblCell", "Grid cell (ft):", 280, 104, 80
    Txt pg, "txtCell", 362, 104, 50, "DEM grid spacing used for contouring, in feet. Smaller is more detailed but slower.|It is enlarged automatically for very large areas."
    Set c = Lbl(pg, "lblSymHdr", "Contour symbology", 8, 128, 100): c.FontBold = True
    Set c = Lbl(pg, "lblSymLevel", "Level", 110, 128, 186): c.FontBold = True
    Set c = Lbl(pg, "lblSymColor", "Color", 302, 128, 100): c.FontBold = True
    Set c = Lbl(pg, "lblSymStyle", "Line style", 408, 128, 108): c.FontBold = True
    Set c = Lbl(pg, "lblSymWeight", "Weight", 522, 128, 48): c.FontBold = True
    SymRow pg, "MajLine", "Major contours", 148, "major (index) contour lines", "GIS_USGS_MAJOR_INDEX"
    SymRow pg, "MajText", "Major labels", 170, "major contour elevation labels and their masks", "GIS_USGS_MAJOR_INDEX_TEXT"
    SymRow pg, "MinLine", "Minor contours", 192, "minor (intermediate) contour lines", "GIS_USGS_MINOR_INDEX"
    SymRow pg, "MinText", "Minor labels", 214, "minor contour elevation labels and their masks", "GIS_USGS_MINOR_INDEX_TEXT"
    Chk pg, "chkLabel", "Label major contours", 8, 242, 160, "Places elevation text along the major contour lines,|on the Major labels level."
    Chk pg, "chkLabelMinor", "Label minor contours", 180, 242, 160, "Also places elevation text along the minor contour lines,|on the Minor labels level. Off by default to keep plans readable."
    Lbl pg, "lblSpacing", "Label spacing (ft):", 8, 266, 100
    Txt pg, "txtSpacing", 110, 266, 50, "Distance between elevation labels along each contour, in feet."
    Lbl pg, "lblTextH", "Text height (ft):", 180, 266, 90
    Txt pg, "txtTextH", 272, 266, 50, "Height of the elevation label text, in feet."
    Chk pg, "chkMask", "Break lines and mask under labels", 8, 292, 220, "Breaks the contour line under each label and adds a halo mask|(on the label's level) so the elevation text is easy to read."
    Lbl pg, "lblHalo", "Halo padding (ft):", 240, 292, 100
    Txt pg, "txtHalo", 342, 292, 50, "Extra clear space around each label, in feet."
    Set pg = mp.Pages(2)
    Set c = Lbl(pg, "lblPgBg2", "", 0, 0, 582, 354): c.BackStyle = 1: c.ZOrder 1
    Chk pg, "chkAttachPc", "Attach downloaded point clouds", 8, 8, 400, "Attaches point clouds to the active DGN as POD.|LAS/LAZ files open MicroStation's POD Convert dialog first."
    Chk pg, "chkGround", "Ground points only (Class 2)", 8, 30, 400, "Keeps only ground (Class 2) points: each LAS/LAZ is filtered to '<name>_ground.laz'|with MicroStation's LASzip library, and that file is attached instead.|Vegetation, buildings, noise and unclassified points are removed."
    Set c = Lbl(pg, "lblPcNote", "With 'Ground points only' on, each LAS/LAZ is filtered to <name>_ground.laz (Class 2 only) and that file is attached; " & _
        "the filtered file is reused on later runs. An up-to-date .pod next to the LAS/LAZ is reused; " & _
        "otherwise MicroStation's POD Convert dialog opens - save the .pod beside the source so later runs attach it directly." & vbCrLf & vbCrLf & _
        "Contours are made from the matching USGS 1 m DEM (a bare-earth ground surface), downloaded automatically.", 8, 58, 560, 140)
    c.WordWrap = True

    Set pg = mp.Pages(3)
    Set c = Lbl(pg, "lblPgBg3", "", 0, 0, 582, 354): c.BackStyle = 1: c.ZOrder 1
    Lbl pg, "lblFolder", "Download folder:", 8, 8, 90
    Txt pg, "txtFolder", 100, 8, 372, "Folder where downloaded and processed files are saved.|Tiles already in this folder are reused, and partial downloads resume."
    Btn pg, "btnBrowse", "Browse...", 478, 5, 90, "Choose the download folder.", 22
    Lbl pg, "lblCrs", "Target CRS:", 8, 36, 90
    Cbo pg, "cboCrs", 100, 36, 372, "Coordinate system for the output files: Virginia State Plane North or South (ftUS).|Pre-selected from the active DGN's coordinate system when one is assigned."
    Chk pg, "chkFootprints", "Draw tile footprints (LiDAR index)", 8, 64, 400, "Draws the red outline and index number of each downloaded tile on level SURVEY_LiDAR_Index."
    Chk pg, "chkAutoAttach", "Attach results to the active DGN", 8, 86, 400, "Attaches the results to the active DGN: DEMs as a raster, and point clouds as POD."
    Chk pg, "chkClip", "Clip attached rasters and point clouds to the fence", 8, 108, 400, "Clips the attached rasters and point clouds to the fence, so only the area of interest is displayed."
    Btn pg, "btnOpenFolder", "Open Folder", 8, 140, 110, "Opens the download folder in File Explorer."
    Btn pg, "btnOpenLog", "Open Log", 124, 140, 110, "Opens the VBA edition's log file."

    ' footer
    Lbl d, "lblBarBack", "", 6, 510, 582, 8
    Lbl d, "lblBar", "", 6, 510, 1, 8
    Lbl d, "lblStatus", "", 6, 522, 582
    Set c = Btn(d, "btnDownload", "Download & Process", 6, 544, 180, "Downloads the checked tiles, then crops, reprojects, builds contours and labels,|and attaches the results to the active DGN, using the options on each tab.", 28)
    c.FontBold = True
    Btn d, "btnCancel", "Cancel", 398, 544, 90, "Stops the current search or download after the step in progress.|Files already finished stay in the download folder.", 28
    Btn d, "btnClose", "Close", 498, 544, 90, "Closes the VA LiDAR Downloader. Your options and folder are saved for next time.", 28
    d.Controls("btnCancel").Enabled = False

    ' code-behind
    fh = FreeFile
    Open src & "\src\frmLidar.code.txt" For Binary Access Read As #fh
    code = Space$(LOF(fh))
    Get #fh, , code
    Close #fh
    With comp.CodeModule
        If .CountOfLines > 0 Then .DeleteLines 1, .CountOfLines
        .AddFromString code
    End With
End Sub
