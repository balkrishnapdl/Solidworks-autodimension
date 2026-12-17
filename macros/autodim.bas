Dim swApp      As Object
Dim Part       As Object
Dim boolstatus As Boolean
Dim longstatus As Long
Dim fNum       As Integer
Dim i          As Integer

Sub main()
    Set swApp = Application.SldWorks
    Set Part  = swApp.ActiveDoc

    fNum = FreeFile()
    Open "{LOGPATH}" For Output As #fNum
    Print #fNum, "AutoDimension via view-select + Nothing-datum approach"
    Print #fNum, "======================================================="

    Dim viewNames(2) As String
    viewNames(0) = "{VIEW0}"
    viewNames(1) = "{VIEW1}"
    viewNames(2) = "{VIEW2}"

    For i = 0 To 2
        If viewNames(i) = "" Then GoTo NextView     

        Print #fNum, ""
        Print #fNum, "=== " & viewNames(i) & " ==="

        ' Step 1: Activate the view and clear selection
        Part.ClearSelection2 True
        Part.ActivateView viewNames(i)
        Part.ForceRebuild3 False

        ' Step 2: Select the view entity as DRAWINGVIEW
        boolstatus = Part.Extension.SelectByID2( viewNames(i), "DRAWINGVIEW", 0, 0, 0,  False, 0, Nothing, 0)
        Print #fNum, "  SelectByID2 = " & boolstatus

        If Not boolstatus Then
            Print #fNum, "  SKIP: could not select view"
            GoTo NextView
        End If

    
        longstatus = Part.AutoDimension(1, 1, -1, 1, 1)
        Print #fNum, "  AutoDimension result = " & longstatus

        Part.ClearSelection2 True

NextView:
    Next i

  
    Part.ForceRebuild3 False
    Print #fNum, ""
    Print #fNum, "Done."
    Close #fNum
End Sub
