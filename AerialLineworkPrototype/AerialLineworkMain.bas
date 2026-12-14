Attribute VB_Name = "AerialLineworkMain"
Option Explicit

Private mPicker As clsAerialAoi
Private mModel As ModelReference
Private mContext As String
Private mBoundary As String
Private mBusy As Boolean

Public Sub Main()
    Dim answer As VbMsgBoxResult
    answer = MsgBox("Yes: draw a polygon." & vbCrLf & "No: select an existing closed shape.", _
                    vbYesNoCancel + vbQuestion, "Aerial Linework Prototype")
    If answer = vbYes Then BeginAoi True
    If answer = vbNo Then BeginAoi False
End Sub

Private Sub BeginAoi(ByVal draw As Boolean)
    On Error GoTo Failed
    Demand Not mBusy, "Close the current review first."
    Demand ActiveModelReference.Type = msdModelTypeNormal And Not ActiveModelReference.Is3D, _
           "Open a 2D design model."
    CommandState.StartDefaultCommand
    Set mModel = ActiveModelReference
    mContext = ModelContext()
    mBoundary = ""
    Set mPicker = New clsAerialAoi
    If draw Then
        CommandState.StartPrimitive mPicker
    Else
        CommandState.StartLocate mPicker
    End If
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, "Aerial Linework Prototype"
End Sub

Public Sub Demand(ByVal condition As Boolean, ByVal message As String)
    If Not condition Then Err.Raise vbObjectError + 2720, "Aerial Linework Prototype", message
End Sub

Private Function MetresPerUnit() As Double
    Dim unit As MeasurementUnit
    unit = ActiveModelReference.MasterUnit
    Demand unit.Base = msdMeasurementBaseMeter And unit.UnitsPerBaseNumerator > 0 _
           And unit.UnitsPerBaseDenominator > 0, "The model needs linear working units."
    MetresPerUnit = unit.UnitsPerBaseDenominator / unit.UnitsPerBaseNumerator
End Function

Private Function GcsValue(ByVal field As String) As String
    Dim model As Object, gcs As Object
    On Error GoTo Unavailable
    Set model = ActiveModelReference
    Set gcs = CallByName(model, "GetGCS", VbMethod, True)
    If Not gcs Is Nothing Then GcsValue = CStr(CallByName(gcs, field, VbGet))
Unavailable:
End Function

Private Function ModelContext() As String
    ModelContext = ActiveDesignFile.FullName & "|" & ActiveModelReference.Name & "|" & _
                   Number(MetresPerUnit()) & "|" & Number(ActiveModelReference.UORsPerMasterUnit) & "|" & _
                   GcsValue("Name") & "|" & GcsValue("Source")
End Function

Public Sub CheckAoiContext()
    Demand Not mModel Is Nothing, "Run Main to capture an AOI first."
    Demand mModel.IsActive, "The active model changed. Capture the AOI again."
    Demand mContext = ModelContext(), "The model or its coordinates changed. Capture the AOI again."
End Sub

Public Sub SetAerialAoi(ByRef points() As Point3d)
    Dim i As Long, xy() As String
    CheckAoiContext
    Demand UBound(points) - LBound(points) >= 2, "Place at least three corners."
    Demand UBound(points) - LBound(points) < 5000, "This AOI has too many vertices."
    ReDim xy(LBound(points) To UBound(points))
    For i = LBound(points) To UBound(points)
        xy(i) = "[" & Number(points(i).X) & "," & Number(points(i).Y) & "]"
    Next i
    mBoundary = "[" & Join(xy, ",") & "]"
    ShowPrompt "AOI captured. Run AerialLineworkMain.TraceReview to choose the aerial and trace."
End Sub

Public Sub TraceReview()
    Dim fs As Object, shell As Object, job As String, image As String, python As String
    Dim script As String, epsg As String, suggested As String, result As Long, context As String
    Dim failure As String
    If mBusy Then Exit Sub
    On Error GoTo Failed
    CheckAoiContext
    Demand Len(mBoundary) > 0, "Run Main and capture an AOI first."
    Set fs = CreateObject("Scripting.FileSystemObject")
    image = ChooseImage(fs)
    If Len(image) = 0 Then Exit Sub
    Demand LocalFile(fs, image), "Choose a GeoTIFF on a local fixed drive."
    Demand LCase$(fs.GetExtensionName(image)) = "tif" Or LCase$(fs.GetExtensionName(image)) = "tiff", _
           "Choose an RGB GeoTIFF (.tif or .tiff)."
    suggested = GcsValue("Source")
    If UCase$(Left$(suggested, 5)) = "EPSG:" Then suggested = Mid$(suggested, 6) Else suggested = ""
    epsg = Trim$(InputBox("Enter the projected EPSG code for the DGN model XY grid." & vbCrLf & _
                         "Detected GCS: " & GcsValue("Name"), "Confirm model coordinates", suggested))
    If epsg = "" Then Exit Sub
    Demand Len(epsg) <= 8 And Not epsg Like "*[!0-9]*", "Enter the numeric EPSG code."
    If MsgBox("Confirm that DGN XY uses this EPSG grid and that the attached aerial uses its embedded " & _
              "georeference without manual shifts, scaling, mirroring, or warping.", _
              vbOKCancel + vbQuestion, "Confirm image alignment") <> vbOK Then Exit Sub
    script = ProjectScript(fs)
    python = DesktopPython(fs)
    If python = "" Then Exit Sub
    Demand LocalFile(fs, python), "Choose a local pythonw.exe with Pillow and Tk installed."
    Set shell = CreateObject("WScript.Shell")
    job = fs.BuildPath(fs.GetSpecialFolder(2), "AerialLineworkPrototype-" & fs.GetTempName)
    fs.CreateFolder job
    context = ModelContext()
    WriteRequest job & "\request.json", "{""image"":" & JsonString(image) & ",""epsg"":" & JsonString(epsg) & _
                  ",""metres_per_unit"":" & Number(MetresPerUnit()) & ",""aoi"":" & mBoundary & "}"
    mBusy = True
    result = shell.Run(Quoted(python) & " " & Quoted(script) & " " & Quoted(job), 1, True)
    If result = 2 Then GoTo CleanUp
    If result <> 0 And fs.FileExists(job & "\error.txt") Then
        failure = fs.OpenTextFile(job & "\error.txt", 1).ReadAll
    End If
    Demand result = 0, "Offline trace or review failed (" & CStr(result) & ")." & vbCrLf & Right$(failure, 850)
    CheckAoiContext
    Demand context = ModelContext(), "The model changed. Run a new review."
    AddReviewed fs, job & "\approved.tsv"
CleanUp:
    mBusy = False
    If Len(job) > 0 Then
        On Error Resume Next
        fs.DeleteFolder job, True
        On Error GoTo 0
    End If
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, "Aerial Linework Prototype"
    Resume CleanUp
End Sub

Private Function ChooseImage(ByVal fs As Object) As String
    Dim images As New Collection, raster As Raster, candidate As String, menu As String
    Dim choice As String, i As Long
    For Each raster In RasterManager.Rasters
        candidate = ""
        On Error Resume Next
        candidate = raster.RasterInformation.Name
        On Error GoTo 0
        candidate = RasterPath(fs, candidate)
        If Len(candidate) > 0 And images.Count < 8 Then images.Add candidate
    Next raster
    For i = 1 To images.Count
        menu = menu & vbCrLf & CStr(i) & ". " & Left$(fs.GetFileName(images(i)), 48)
    Next i
    If Len(menu) > 0 Then
        choice = Trim$(InputBox("Choose an attached local GeoTIFF by number, or enter its full path." & menu, _
                               "Source aerial", "1"))
    Else
        choice = Trim$(InputBox("Enter the full path to a local georeferenced RGB GeoTIFF.", "Source aerial"))
    End If
    If Len(choice) = 1 And choice Like "[1-8]" Then
        Demand CLng(choice) <= images.Count, "Choose a number from the attached raster list."
        ChooseImage = images(CLng(choice))
    Else
        ChooseImage = choice
    End If
End Function

Private Function RasterPath(ByVal fs As Object, ByVal candidate As String) As String
    Dim extension As String
    If Len(candidate) = 0 Or InStr(candidate, "://") > 0 Or Left$(candidate, 2) = "\\" Then Exit Function
    If Len(fs.GetDriveName(candidate)) = 0 Then
        candidate = fs.GetAbsolutePathName(fs.BuildPath(fs.GetParentFolderName(ActiveDesignFile.FullName), candidate))
    End If
    extension = LCase$(fs.GetExtensionName(candidate))
    If extension <> "tif" And extension <> "tiff" Then Exit Function
    If LocalFile(fs, candidate) Then RasterPath = candidate
End Function

Private Function LocalFile(ByVal fs As Object, ByVal path As String) As Boolean
    If Len(path) < 4 Then Exit Function
    If Mid$(path, 2, 2) <> ":\" Or InStr(path, "%") > 0 Then Exit Function
    On Error GoTo Unavailable
    If fs.GetDrive(Left$(path, 2)).DriveType <> 2 Then Exit Function
    LocalFile = fs.FileExists(path)
Unavailable:
End Function

Private Function ProjectScript(ByVal fs As Object) As String
    Dim project As Object, candidate As String
    For Each project In Application.VBE.VBProjects
        If project.Name = "AerialLineworkPrototype" Then
            candidate = fs.BuildPath(fs.GetParentFolderName(project.FileName), "review.py")
            If LocalFile(fs, candidate) Then
                ProjectScript = candidate
                Exit Function
            End If
        End If
    Next project
    Demand False, "Save AerialLineworkPrototype.mvba beside review.py and trace.py."
End Function

Private Function DesktopPython(ByVal fs As Object) As String
    Dim folder As Object, root As String, candidate As String
    root = Environ$("LOCALAPPDATA") & "\Programs\Python"
    If fs.FolderExists(root) Then
        For Each folder In fs.GetFolder(root).SubFolders
            candidate = fs.BuildPath(folder.Path, "pythonw.exe")
            If LocalFile(fs, candidate) Then DesktopPython = candidate
        Next folder
    End If
    DesktopPython = Trim$(InputBox("Confirm the desktop Python executable (Python with Pillow and Tk).", _
                                   "Offline review runtime", DesktopPython))
End Function

Private Sub WriteRequest(ByVal path As String, ByVal request As String)
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2: stream.Charset = "utf-8": stream.Open
    stream.WriteText request
    stream.SaveToFile path, 1
    stream.Close
End Sub

Private Function Number(ByVal value As Double) As String
    Number = Trim$(Str$(value))
    If Left$(Number, 1) = "." Then Number = "0" & Number
    If Left$(Number, 2) = "-." Then Number = "-0" & Mid$(Number, 2)
End Function

Private Function JsonString(ByVal value As String) As String
    JsonString = Chr$(34) & Replace(Replace(value, "\", "\\"), Chr$(34), "\" & Chr$(34)) & Chr$(34)
End Function

Private Function Quoted(ByVal path As String) As String
    Demand InStr(path, Chr$(34)) = 0 And InStr(path, "%") = 0 And InStr(path, vbCr) = 0 And _
           InStr(path, vbLf) = 0, "Unsupported command path."
    Quoted = Chr$(34) & path & Chr$(34)
End Function

Private Sub AddReviewed(ByVal fs As Object, ByVal approvedPath As String)
    Dim stream As Object, fields() As String, xy() As Point3d, i As Long, kind As String
    Dim level As Level, line As LineElement, element As Element, pending As New Collection
    Dim kinds As New Collection, added As New Collection, failure As String
    On Error GoTo Failed
    Set stream = fs.OpenTextFile(approvedPath, 1)
    Do Until stream.AtEndOfStream
        fields = Split(stream.ReadLine, vbTab)
        Demand UBound(fields) >= 4 And UBound(fields) Mod 2 = 0 And UBound(fields) <= 8000, "Invalid reviewed line."
        kind = fields(0)
        Demand kind = "PAVEMENT" Or kind = "CURB" Or kind = "SIDEWALK", "Invalid reviewed feature."
        ReDim xy(0 To UBound(fields) \ 2 - 1)
        For i = 0 To UBound(xy)
            xy(i) = Point3dFromXYZ(Val(fields(2 * i + 1)), Val(fields(2 * i + 2)), 0)
        Next i
        Set line = CreateLineElement1(Nothing, xy)
        pending.Add line
        kinds.Add kind
        Demand pending.Count <= 1500, "Too many reviewed lines."
    Loop
    stream.Close
    If pending.Count = 0 Then Exit Sub
    If MsgBox("Add " & pending.Count & " approved lines to " & ActiveModelReference.Name & "?", _
              vbOKCancel + vbQuestion, "Add approved DGN linework") <> vbOK Then Exit Sub
    CheckAoiContext
    For i = 1 To pending.Count
        Set line = pending(i)
        Set level = ActiveDesignFile.Levels.Find("AERIAL_EX_" & kinds(i), Nothing)
        If level Is Nothing Then Set level = ActiveDesignFile.AddNewLevel("AERIAL_EX_" & kinds(i))
        Demand Not level.IsLocked And level.ElementAccess = msdLevelElementAccessAll, "Output level is not writable: " & level.Name
        Set line.Level = level
        mModel.AddElement line
        added.Add line
    Next i
    mBoundary = ""
    MsgBox CStr(added.Count) & " approved lines added.", vbInformation, "Aerial Linework Prototype"
    Exit Sub
Failed:
    failure = Err.Description
    On Error Resume Next
    For Each element In added
        mModel.RemoveElement element
    Next element
    On Error GoTo 0
    Err.Raise vbObjectError + 2721, "Aerial Linework Prototype", failure
End Sub
