VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "clsAerialAoi"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements IPrimitiveCommandEvents
Implements ILocateCommandEvents

Private mVertices() As Point3d
Private mCount As Long

Private Sub IPrimitiveCommandEvents_Start()
    ShowCommand "Aerial Linework - Draw AOI"
    ShowPrompt "Data point places a corner. Reset finishes after three corners."
    CommandState.EnableAccuSnap
End Sub

Private Sub IPrimitiveCommandEvents_DataPoint(Point As Point3d, ByVal View As View)
    On Error GoTo Failed
    CheckAoiContext
    If mCount > 0 Then
        If mVertices(mCount - 1).X = Point.X And mVertices(mCount - 1).Y = Point.Y Then Exit Sub
    End If
    If mCount = 0 Then
        ReDim mVertices(0 To 0)
    Else
        ReDim Preserve mVertices(0 To mCount)
    End If
    mVertices(mCount) = Point
    mCount = mCount + 1
    If mCount = 1 Then CommandState.StartDynamics
    Exit Sub
Failed:
    ShowPrompt Err.Description
End Sub

Private Sub IPrimitiveCommandEvents_Dynamics(Point As Point3d, ByVal View As View, ByVal DrawMode As MsdDrawingMode)
    Dim preview As LineElement, path() As Point3d, i As Long
    On Error GoTo NoPreview
    If mCount = 0 Then Exit Sub
    ReDim path(0 To mCount + 1)
    For i = 0 To mCount - 1
        path(i) = mVertices(i)
    Next i
    path(mCount) = Point
    path(mCount + 1) = mVertices(0)
    If mCount = 1 Then ReDim Preserve path(0 To 1)
    Set preview = CreateLineElement1(Nothing, path)
    preview.Redraw DrawMode
NoPreview:
End Sub

Private Sub IPrimitiveCommandEvents_Reset()
    On Error GoTo Failed
    If mCount >= 3 Then
        SetAerialAoi mVertices
        FinishAerialAoi
    Else
        CommandState.StartDefaultCommand
    End If
    Exit Sub
Failed:
    ShowPrompt Err.Description
    CommandState.StartDefaultCommand
End Sub

Private Sub IPrimitiveCommandEvents_Cleanup()
End Sub

Private Sub IPrimitiveCommandEvents_Keyin(ByVal Keyin As String)
End Sub

Private Sub ILocateCommandEvents_Start()
    Dim criteria As LocateCriteria
    Set criteria = CommandState.CreateLocateCriteria(False)
    CommandState.SetLocateCriteria criteria
    ShowCommand "Aerial Linework - Select AOI"
    ShowPrompt "Identify and accept a simple closed shape in the active model."
End Sub

Private Sub ILocateCommandEvents_LocateFilter(ByVal Element As Element, Point As Point3d, Accepted As Boolean)
    Accepted = Element.Type = msdElementTypeShape And Element.ModelReference.IsActive _
               And Not Element.ModelReference.IsAttachment
End Sub

Private Sub ILocateCommandEvents_Accept(ByVal Element As Element, Point As Point3d, ByVal View As View)
    Dim vertices() As Point3d
    On Error GoTo Failed
    CheckAoiContext
    Demand Element.Type = msdElementTypeShape And Element.ModelReference.IsActive _
           And Not Element.ModelReference.IsAttachment, "Choose a simple closed shape in the active model."
    vertices = Element.AsVertexList.GetVertices
    SetAerialAoi vertices
    FinishAerialAoi
    Exit Sub
Failed:
    ShowPrompt Err.Description
End Sub

Private Sub ILocateCommandEvents_LocateReset()
    CommandState.StartDefaultCommand
End Sub

Private Sub ILocateCommandEvents_LocateFailed()
    ShowPrompt "No closed shape found in the active model. Reset cancels."
End Sub

Private Sub ILocateCommandEvents_Dynamics(Point As Point3d, ByVal View As View, ByVal DrawMode As MsdDrawingMode)
End Sub

Private Sub ILocateCommandEvents_Cleanup()
End Sub
