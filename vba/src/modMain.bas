Attribute VB_Name = "modMain"
' ==============================================================================
'  Virginia LiDAR & DEM Downloader  -  MicroStation VBA edition (no Python)
'  Author: Robert Ratliff
'  Run:    vba run [VA_LiDAR_Downloader]modMain.Main
' ==============================================================================
Option Explicit

Public Const APP_NAME As String = "Virginia LiDAR & DEM Downloader"
Public Const APP_AUTHOR As String = "Robert Ratliff"
Public Const APP_VERSION As String = "2.0.0"
Public Const APP_EDITION As String = "VBA"
Public Const APP_BUILD_DATE As String = "2026-12-18"

Public Const REG_APP As String = "VA_LiDAR_Downloader_VBA"
Public Const REG_SEC As String = "Settings"

Public Const METERS_TO_US_SURVEY_FEET As Double = 3937# / 1200#
Public Const US_SURVEY_FOOT_IN_METERS As Double = 1200# / 3937#

Public Const HALO_FILL_COLOR As Long = 255
Public Const CONTOUR_MAJOR_COLOR As Long = 3
Public Const CONTOUR_MINOR_COLOR As Long = 2
Public Const CONTOUR_MAJOR_WEIGHT As Long = 2
Public Const CONTOUR_MINOR_WEIGHT As Long = 0
Public Const TILE_INDEX_COLOR As Long = 3

Public Const USGS_TNM_API_URL As String = "https://tnmaccess.nationalmap.gov/api/v1/products"
Public Const VGIN_LIDAR_REST_URL As String = "https://vginmaps.vdem.virginia.gov/arcgis/rest/services/Download/Virginia_LiDAR_Downloads/MapServer/1/query"
Public Const VGIN_PROJECTS_LAYER_ID As Long = 0
Public Const VGIN_DEM_BLOCKS_LAYER_ID As Long = 2
Public Const VGIN_LIDAR_APP_URL As String = "https://vgin.vdem.virginia.gov/apps/228bf3569142407bbaa5e178d329e1bc/explore"

Public Const INDEX_LEVEL_NAME As String = "SURVEY_LiDAR_Index"
Public Const POINTCLOUD_LEVEL_NAME As String = "SURVEY_LiDAR_PointCloud"
Public Const RASTER_DEM_LEVEL_NAME As String = "SURVEY_LiDAR_DEM_Raster"
Public Const FENCE_CLIP_LEVEL_NAME As String = "SURVEY_LiDAR_ClipBoundary"
' Default contour levels (editable on the DEM & Contours tab). Label masks go on the matching text level.
Public Const CONTOUR_MAJOR_LEVEL_NAME As String = "GIS_USGS_MAJOR_INDEX"
Public Const CONTOUR_MAJOR_TEXT_LEVEL_NAME As String = "GIS_USGS_MAJOR_INDEX_TEXT"
Public Const CONTOUR_MINOR_LEVEL_NAME As String = "GIS_USGS_MINOR_INDEX"
Public Const CONTOUR_MINOR_TEXT_LEVEL_NAME As String = "GIS_USGS_MINOR_INDEX_TEXT"
Public Const CONTOUR_TEXT_WEIGHT As Long = 1
' Levels used by earlier versions; still cleared by "Remove previous contours".
Public Const LEGACY_CONTOUR_LEVELS As String = "SURVEY_LiDAR_Contours_Major|SURVEY_LiDAR_Contours_Minor|SURVEY_LiDAR_Contours_Text|SURVEY_LiDAR_Contours_Text_Mask"

Public Const NODATA_F As Single = -1E+30
' rockyweb.usgs.gov answers non-browser agents with a 429 bot-check page
Public Const USER_AGENT As String = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) VA_LiDAR_Downloader/2.0"

' Set by the Cancel button; long loops poll it after DoEvents.
Public gCancel As Boolean

#If VBA7 Then
Public Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Dest As Any, ByRef Src As Any, ByVal Length As LongPtr)
Public Declare PtrSafe Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hwnd As LongPtr, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As LongPtr
#Else
Public Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Dest As Any, ByRef Src As Any, ByVal Length As Long)
Public Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hwnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long
#End If

' ------------------------------------------------------------------------------
' Entry point
' ------------------------------------------------------------------------------
Public Sub Main()
    On Error GoTo Fail
    frmLidar.Show vbModeless
    Exit Sub
Fail:
    ReportError "Main"
End Sub

Public Function AppTitle() As String
    AppTitle = APP_NAME & "  v" & APP_VERSION & " (" & APP_EDITION & ")"
End Function

' ------------------------------------------------------------------------------
' Settings (HKCU\Software\VB and VBA Program Settings\VA_LiDAR_Downloader_VBA)
' ------------------------------------------------------------------------------
Public Function LoadSetting(ByVal key As String, Optional ByVal defaultValue As String = "") As String
    LoadSetting = GetSetting(REG_APP, REG_SEC, key, defaultValue)
End Function

Public Sub StoreSetting(ByVal key As String, ByVal value As String)
    On Error Resume Next
    SaveSetting REG_APP, REG_SEC, key, value
End Sub

' ------------------------------------------------------------------------------
' Messages / log
' ------------------------------------------------------------------------------
Public Function LogPath() As String
    LogPath = Environ$("TEMP") & "\VA_LiDAR_VBA.log"
End Function

Public Sub WriteLog(ByVal text As String)
    On Error Resume Next
    Dim f As Integer: f = FreeFile
    Open LogPath() For Append As #f
    Print #f, Format$(Now, "yyyy-mm-dd hh:nn:ss") & "  " & text
    Close #f
End Sub

Public Sub LogMessage(ByVal brief As String, Optional ByVal detail As String = "", Optional ByVal isWarning As Boolean = False)
    On Error Resume Next
    WriteLog brief & IIf(Len(detail) > 0, " | " & detail, "")
    If isWarning Then
        ShowMessage brief, detail, msdMessageCenterPriorityWarning
    Else
        ShowMessage brief, detail, msdMessageCenterPriorityInfo
    End If
End Sub

Public Sub ReportError(ByVal context As String)
    Dim msg As String
    msg = context & ": " & Err.Description & " (#" & Err.Number & ")"
    WriteLog "ERROR " & msg
    On Error Resume Next
    ShowMessage "VA LiDAR: " & context & " failed", msg, msdMessageCenterPriorityError
End Sub

' ------------------------------------------------------------------------------
' Small helpers shared by all modules
' ------------------------------------------------------------------------------
Public Function NewDict() As Object
    Set NewDict = CreateObject("Scripting.Dictionary")
End Function

Public Function FileExists(ByVal path As String) As Boolean
    On Error Resume Next
    FileExists = (Len(path) > 0) And ((GetAttr(path) And vbDirectory) = 0)
    If Err.Number <> 0 Then FileExists = False: Err.Clear
End Function

Public Function FolderExists(ByVal path As String) As Boolean
    On Error Resume Next
    FolderExists = (Len(path) > 0) And ((GetAttr(path) And vbDirectory) = vbDirectory)
    If Err.Number <> 0 Then FolderExists = False: Err.Clear
End Function

Public Function FileSize(ByVal path As String) As Double
    On Error Resume Next
    FileSize = 0
    FileSize = FileLen(path)
    Err.Clear
End Function

Public Sub EnsureFolder(ByVal path As String)
    If FolderExists(path) Then Exit Sub
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    Dim parent As String: parent = fso.GetParentFolderName(path)
    If Len(parent) > 0 And Not FolderExists(parent) Then EnsureFolder parent
    MkDir path
End Sub

Public Function BaseName(ByVal path As String) As String
    Dim p As Long: p = InStrRev(Replace(path, "/", "\"), "\")
    BaseName = Mid$(path, p + 1)
End Function

Public Function StripExt(ByVal name As String) As String
    Dim p As Long: p = InStrRev(name, ".")
    If p > 0 And p > InStrRev(name, "\") Then StripExt = Left$(name, p - 1) Else StripExt = name
End Function

Public Function ExtOf(ByVal path As String) As String
    Dim p As Long: p = InStrRev(path, ".")
    If p > 0 And p > InStrRev(path, "\") Then ExtOf = LCase$(Mid$(path, p)) Else ExtOf = ""
End Function

Public Function SanitizeFilename(ByVal name As String) As String
    Dim bad As Variant, i As Long
    bad = Array("<", ">", ":", """", "/", "\", "|", "?", "*")
    For i = 0 To UBound(bad)
        name = Replace(name, bad(i), "_")
    Next
    SanitizeFilename = Trim$(name)
End Function

Public Function IsDemFile(ByVal path As String) As Boolean
    Select Case ExtOf(path)
    Case ".tif", ".tiff", ".img": IsDemFile = True
    End Select
End Function

Public Function IsPointCloudFile(ByVal path As String) As Boolean
    Select Case ExtOf(path)
    Case ".laz", ".las", ".pod": IsPointCloudFile = True
    End Select
End Function

' Locale-independent number formatting ("1234.5").
Public Function NumStr(ByVal v As Double, Optional ByVal decimals As Long = 6) As String
    NumStr = Replace(Format$(v, "0." & String$(decimals, "0")), ",", ".")
End Function

' Strip trailing zeros: 10 -> "10", 2.5 -> "2.5".
Public Function ShortNum(ByVal v As Double) As String
    If Abs(v - Round(v)) < 0.001 Then
        ShortNum = CStr(CLng(Round(v)))
    Else
        ShortNum = Replace(Format$(v, "0.0##"), ",", ".")
    End If
End Function

Public Function ParseNum(ByVal s As String, Optional ByVal defaultValue As Double = 0) As Double
    s = Trim$(Replace(s, ",", "."))
    If Len(s) = 0 Then ParseNum = defaultValue: Exit Function
    If Not (s Like "*#*") Then ParseNum = defaultValue: Exit Function
    ParseNum = Val(s)
End Function

Public Sub OpenUrl(ByVal url As String)
    If Len(url) = 0 Then Exit Sub
    ShellExecute 0, "open", url, vbNullString, vbNullString, 1
End Sub

Public Function MaxD(ByVal a As Double, ByVal b As Double) As Double
    If a > b Then MaxD = a Else MaxD = b
End Function

Public Function MinD(ByVal a As Double, ByVal b As Double) As Double
    If a < b Then MinD = a Else MinD = b
End Function

Public Function Atan2(ByVal y As Double, ByVal x As Double) As Double
    Const PI As Double = 3.14159265358979
    If x > 0 Then
        Atan2 = Atn(y / x)
    ElseIf x < 0 Then
        If y >= 0 Then Atan2 = Atn(y / x) + PI Else Atan2 = Atn(y / x) - PI
    Else
        If y > 0 Then
            Atan2 = PI / 2
        ElseIf y < 0 Then
            Atan2 = -PI / 2
        Else
            Atan2 = 0
        End If
    End If
End Function
