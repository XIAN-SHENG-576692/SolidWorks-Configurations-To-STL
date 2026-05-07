Option Explicit

Sub SolidWorksConfigurationsToSTL()
    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim swEqnMgr As SldWorks.EquationMgr
    Dim Part As Object
    Dim swConf As SldWorks.Configuration
    Dim folderPath As String
    Dim defaultFolder As String
    Dim fso As Object
    Dim fld As Object
    Dim fil As Object
    Dim fileNameFull As String
    Dim cfgName As String
    Dim fileObj As Object
    
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then
        MsgBox "No model document is open.", vbCritical
        Exit Sub
    End If
    
    ' Get the current model's folder (if it has been saved)
    defaultFolder = ""
    If swModel.GetPathName <> "" Then
        defaultFolder = Left(swModel.GetPathName, InStrRev(swModel.GetPathName, "\"))
    End If
    
    ' Prompt the user to specify a folder
    folderPath = InputBox("Enter the folder path that contains the equation files (leave blank to use the model's folder)", _
                          "Folder Path", defaultFolder)
    If folderPath = "" Then
        If defaultFolder = "" Then
            MsgBox "The model has not been saved, so its folder cannot be determined. Please specify a folder.", vbExclamation
            Exit Sub
        Else
            folderPath = defaultFolder
        End If
    End If
    
    ' Check whether the folder exists
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(folderPath) Then
        MsgBox "The specified folder does not exist:" & vbCrLf & folderPath, vbCritical
        Exit Sub
    End If
    
    Set Part = swApp.ActiveDoc
    Set fld = fso.GetFolder(folderPath)
    
    ' Loop through all files in the folder (e.g., *.txt)
    For Each fil In fld.Files
        ' Decide which files "match" your rule here, e.g., by extension or naming pattern
        If LCase(Right(fil.Name, 4)) = ".txt" Then
            fileNameFull = fil.Path
            ' Use the file name (without extension) as the configuration name
            cfgName = Left(fil.Name, Len(fil.Name) - 4)
            
            ' Create or get the configuration
            On Error Resume Next
            Set swConf = Part.GetConfigurationByName(cfgName)
            On Error GoTo 0
            
            If swConf Is Nothing Then
                ' Create a new configuration
                Part.AddConfiguration2 cfgName, "", "", True, _
                    False, False, True, 256
                Set swConf = Part.GetConfigurationByName(cfgName)
            End If
            
            ' Switch to that configuration
            swModel.ShowConfiguration2 cfgName
            swModel.ForceRebuild3 False
            
            ' Read file content
            Set fileObj = fso.OpenTextFile(fileNameFull, 1)  ' ForReading = 1
            fileObj.Close
            
            ' Show the configuration file to the processing routine here
            Debug.Print "Configuration " & cfgName

            ApplyEquationsFromFile(fileNameFull)

            DoEvents
        End If
    Next fil
    
    Dim boolstatus As Boolean
    boolstatus = Part.EditRebuild3()

    MsgBox "All configurations have been processed.", vbInformation
End Sub

' ====== Apply equations from the file to the current model ======
Private Sub ApplyEquationsFromFile(filePath As String)
    Dim swApp As SldWorks.SldWorks
    Dim swModel As SldWorks.ModelDoc2
    Dim eqMgr As SldWorks.EquationMgr
    Dim fh As Integer
    Dim lineTxt As String
    Dim lhs As String, rhs As String
    Dim eqStr As String
    Dim idx As Long
    Dim whichCfgOpt As Long
    Dim cfgNames As Variant
    
    On Error GoTo EH

    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then
        MsgBox "Please open a Part or Assembly before running this macro.", vbExclamation
        Exit Sub
    End If
    
    Set eqMgr = swModel.GetEquationMgr
    If eqMgr Is Nothing Then
        MsgBox "This document does not support EquationMgr (it may not be a Part/Assembly).", vbExclamation
        Exit Sub
    End If

    whichCfgOpt = swInConfigurationOpts_e.swThisConfiguration
    cfgNames = Empty

    fh = FreeFile
    Open filePath For Input As #fh
    
    Do While Not EOF(fh)
        Line Input #fh, lineTxt
        lineTxt = Trim$(RemoveBOM(lineTxt))
        If Len(lineTxt) = 0 Then GoTo ContinueNext   ' Skip empty lines
        If Left$(lineTxt, 1) = "'" Then GoTo ContinueNext ' Skip comment lines
        
        If Not SplitAssignment(lineTxt, lhs, rhs) Then GoTo ContinueNext
        
        ' Build the SOLIDWORKS equation string:
        ' 1) Names on both sides must be wrapped with double quotes (use two double quotes inside VBA)
        ' 2) If the right-hand side is numeric → use it directly; if it is a name → wrap with double quotes
        If IsNumeric(rhs) Then
            eqStr = QuoteName(lhs) & " = " & rhs
        Else
            eqStr = QuoteName(lhs) & " = " & QuoteName(rhs)
        End If
        
        ' If an equation with the same LHS exists → modify it; otherwise add a new one
        idx = FindEquationIndexByLhs(eqMgr, lhs)
        If idx >= 0 Then
            eqMgr.SetEquationAndConfigurationOption idx, eqStr, whichCfgOpt, cfgNames
        Else
            idx = eqMgr.Add3(-1, eqStr, True, whichCfgOpt, cfgNames)
            If idx < 0 Then
                Debug.Print "Add failed: "; eqStr
            End If
        End If
        
ContinueNext:
    Loop
    
    Close #fh
    
    ' Recalculate once after everything is processed
    eqMgr.EvaluateAll
    Debug.Print "Done: equations from the file have been applied to the model."
    Exit Sub

EH:
    On Error Resume Next
    If fh <> 0 Then Close #fh
    MsgBox "An error occurred while applying equations:" & vbCrLf & Err.Description, vbCritical
End Sub

' Split a single line into lhs / rhs (outer quotes on both sides are allowed or not)
Private Function SplitAssignment(ByVal s As String, ByRef lhs As String, ByRef rhs As String) As Boolean
    Dim p As Long
    p = InStr(1, s, "=", vbTextCompare)
    If p = 0 Then
        SplitAssignment = False
        Exit Function
    End If
    lhs = Trim$(Left$(s, p - 1))
    rhs = Trim$(Mid$(s, p + 1))
    lhs = StripOuterQuotes(lhs)
    rhs = StripOuterQuotes(rhs)
    SplitAssignment = (Len(lhs) > 0 And Len(rhs) > 0)
End Function

' Remove one outer pair of double quotes from a string (if present)
Private Function StripOuterQuotes(ByVal s As String) As String
    s = Trim$(s)
    If Len(s) >= 2 Then
        If Left$(s, 1) = """" And Right$(s, 1) = """" Then
            StripOuterQuotes = Mid$(s, 2, Len(s) - 2)
            Exit Function
        End If
    End If
    StripOuterQuotes = s
End Function

' Build the name format required by SOLIDWORKS equations: ""Name""
Private Function QuoteName(ByVal nameOnly As String) As String
    QuoteName = """" & nameOnly & """"
End Function

' Find the index of a given LHS name (without outer quotes) in EquationMgr; return -1 if not found
Private Function FindEquationIndexByLhs(eqMgr As SldWorks.EquationMgr, ByVal lhsName As String) As Long
    Dim i As Long
    Dim eqRaw As String
    Dim lhsInEq As String
    FindEquationIndexByLhs = -1
    For i = 0 To eqMgr.GetCount - 1
        eqRaw = eqMgr.Equation(i)      ' e.g.: ""D1@Sketch1"" = ""Aaa""
        lhsInEq = GetLhsName(eqRaw)    ' Parse the LHS name without the outer quotes
        If StrComp(lhsInEq, lhsName, vbTextCompare) = 0 Then
            FindEquationIndexByLhs = i
            Exit Function
        End If
    Next i
End Function

' Get the left-hand-side name from a full equation string (remove outer quotes and spaces)
Private Function GetLhsName(ByVal eqStr As String) As String
    Dim p As Long
    Dim lhs As String
    p = InStr(1, eqStr, "=", vbTextCompare)
    If p = 0 Then
        GetLhsName = ""
        Exit Function
    End If
    lhs = Trim$(Left$(eqStr, p - 1))
    lhs = StripOuterQuotes(lhs)
    GetLhsName = lhs
End Function

' Handle UTF-8 BOM (if the file has a BOM at the start)
Private Function RemoveBOM(ByVal s As String) As String
    If LenB(s) >= 3 Then
        If AscB(LeftB(s, 1)) = &HEF And AscB(MidB(s, 2, 1)) = &HBB And AscB(MidB(s, 3, 1)) = &HBF Then
            RemoveBOM = Mid$(s, 4)
            Exit Function
        End If
    End If
    RemoveBOM = s
End Function
