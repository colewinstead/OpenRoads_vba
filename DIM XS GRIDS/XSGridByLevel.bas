Attribute VB_Name = "XSGridByLevel"
Option Explicit

Public Sub BatchCurrentDgnDrawings()
    Dim drawingModel As ModelReference
    Dim criteria As ElementScanCriteria
    Dim elements As ElementEnumerator
    Dim gridLine As Element
    Dim originalModel As ModelReference
    Dim modelName As String, operation As String
    Dim drawings As Long, matched As Long, confirmed As Long

    On Error GoTo BatchFailed
    operation = "opening the current DGN"
    Set originalModel = ActiveModelReference
    Set criteria = New ElementScanCriteria
    For Each drawingModel In ActiveDesignFile.Models
        ' Use the same model filter as the existing XS batch.
        If drawingModel.Type <> msdModelTypeSheet And _
           InStr(drawingModel.Name, "+") > 0 And _
           InStr(1, drawingModel.Name, "[Sheet]", vbTextCompare) = 0 Then
            modelName = drawingModel.Name
            operation = "activating the drawing model"
            drawingModel.Activate
            operation = "scanning the drawing model"
            Set elements = ActiveModelReference.Scan(criteria)
            If elements Is Nothing Then
                Err.Raise 91, "XSGridByLevel", "ORD did not return an element enumerator."
            End If
            drawings = drawings + 1

            operation = "reading grid elements"
            Do While elements.MoveNext
                Set gridLine = elements.Current
                If IsGridElement(gridLine) Then
                    matched = matched + 1
                    If Confirm40PercentTransparency(gridLine) Then
                        confirmed = confirmed + 1
                    End If
                End If
            Loop
        End If
    Next drawingModel

    operation = "restoring the starting model"
    If Not originalModel Is Nothing Then originalModel.Activate

    MsgBox "Cross-section models scanned: " & drawings & vbCrLf & _
           "Grid elements found: " & matched & vbCrLf & _
           "Grid elements confirmed at 40%: " & confirmed & vbCrLf & _
           "Could not confirm 40%: " & (matched - confirmed), _
           vbInformation, "Dim XS Grids"
    Exit Sub

BatchFailed:
    MsgBox "Batch stopped after confirming " & confirmed & " grid elements." & _
           vbCrLf & "Last drawing: " & modelName & vbCrLf & _
           "While " & operation & ": " & Err.Description, vbExclamation, "Dim XS Grids"
    On Error Resume Next
    If Not originalModel Is Nothing Then originalModel.Activate
End Sub

Private Function IsGridElement(ByVal candidate As Element) As Boolean
    Dim elementLevel As Level

    If candidate Is Nothing Then Exit Function
    If Not candidate.IsGraphical Then Exit Function
    Set elementLevel = candidate.Level
    If elementLevel Is Nothing Then Exit Function

    Select Case UCase$(elementLevel.Name)
        Case "XS_SHEET_MINOR_GRIDS", "XS_SHEET_MEDIUM_GRIDS", _
             "XS_SHEET_MAJOR_GRIDS"
            IsGridElement = True
    End Select
End Function

Private Function Confirm40PercentTransparency(ByVal gridLine As Element) As Boolean
    Dim properties As PropertyHandler
    Dim displayValue As String

    On Error GoTo PropertyUnavailable
    Set properties = CreatePropertyHandler(gridLine)
    If Not properties.SelectByAccessString("Transparency") Then Exit Function
    displayValue = Replace$(properties.GetDisplayString(), " ", "")
    If Right$(displayValue, 1) <> "%" Then Exit Function

    If Val(displayValue) <> 40 Then
        If Not properties.SetValue("40%") Then Exit Function
        Set properties = CreatePropertyHandler(gridLine)
        If Not properties.SelectByAccessString("Transparency") Then Exit Function
        displayValue = Replace$(properties.GetDisplayString(), " ", "")
    End If

    Confirm40PercentTransparency = (Right$(displayValue, 1) = "%" And Val(displayValue) = 40)
    Exit Function

PropertyUnavailable:
    Confirm40PercentTransparency = False
End Function
