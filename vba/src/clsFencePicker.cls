VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsFencePicker"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Two-click block fence. On completion the fence is defined and the form is shown again.
Option Explicit
Implements IPrimitiveCommandEvents

Private mFirst As Point3d
Private mHaveFirst As Boolean
Private mView As View

Private Function BoxPoints(a As Point3d, b As Point3d) As Point3d()
    Dim p(0 To 4) As Point3d
    p(0).X = a.X: p(0).Y = a.Y: p(0).Z = a.Z
    p(1).X = b.X: p(1).Y = a.Y: p(1).Z = a.Z
    p(2).X = b.X: p(2).Y = b.Y: p(2).Z = a.Z
    p(3).X = a.X: p(3).Y = b.Y: p(3).Z = a.Z
    p(4) = p(0)
    BoxPoints = p
End Function

Private Sub IPrimitiveCommandEvents_Start()
    mHaveFirst = False
    ShowCommand "VA LiDAR: Place Fence"
    ShowPrompt "Enter first corner of the fence (Reset to cancel)"
    CommandState.EnableAccuSnap
End Sub

Private Sub IPrimitiveCommandEvents_DataPoint(Point As Point3d, ByVal View As View)
    Dim pts() As Point3d
    If Not mHaveFirst Then
        mFirst = Point
        Set mView = View
        mHaveFirst = True
        ShowPrompt "Enter opposite corner of the fence"
        CommandState.StartDynamics
        Exit Sub
    End If
    If Abs(Point.X - mFirst.X) < 0.000001 Or Abs(Point.Y - mFirst.Y) < 0.000001 Then
        ShowPrompt "Fence has no area - enter opposite corner"
        Exit Sub
    End If
    pts = BoxPoints(mFirst, Point)
    ReDim Preserve pts(0 To 3)
    CommandState.StopDynamics
    ActiveDesignFile.Fence.DefineFromModelPoints View, pts
    Finish True
End Sub

Private Sub IPrimitiveCommandEvents_Dynamics(Point As Point3d, ByVal View As View, ByVal DrawMode As MsdDrawingMode)
    Dim sh As ShapeElement, pts() As Point3d
    If Not mHaveFirst Then Exit Sub
    If Abs(Point.X - mFirst.X) < 0.000001 Or Abs(Point.Y - mFirst.Y) < 0.000001 Then Exit Sub
    pts = BoxPoints(mFirst, Point)
    Set sh = CreateShapeElement1(Nothing, pts, msdFillModeNotFilled)
    sh.Color = TILE_INDEX_COLOR
    sh.Redraw DrawMode
End Sub

Private Sub IPrimitiveCommandEvents_Reset()
    If mHaveFirst Then
        mHaveFirst = False
        CommandState.StopDynamics
        ShowPrompt "Enter first corner of the fence (Reset to cancel)"
    Else
        Finish False
    End If
End Sub

Private Sub IPrimitiveCommandEvents_Cleanup()
End Sub

Private Sub IPrimitiveCommandEvents_Keyin(ByVal Keyin As String)
End Sub

Private Sub Finish(ByVal ok As Boolean)
    ShowPrompt ""
    ShowCommand ""
    CommandState.StartDefaultCommand
    frmLidar.FencePicked ok
End Sub
