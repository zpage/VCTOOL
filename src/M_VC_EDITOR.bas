'''M_VC_EDITOR module
'20150708 fix line > 65536 issue, Welcome to office 2010
'20150929 new BAPI to get class char and check overwritten case
'20220803 new: variant table upload, support multi values in one cells
'20220804 new: table upload will check value
'20220805 download variant table and make it a better structure
'20220829 fix data checking bug in table upload
'20220906 try fix no commit issue
'20221027 UI download 20221031 done /upload NOT YET DONE
'20221208 fix table column dictionary object not initialized issue
'20230401 new: now get classification data. class type 300 and for materials only
'20230407 new: profile OD check input/output characteristics
'
Option Explicit
Public objSAPctrl As C_SAP_FUNC_MODULES
Public strSAPid As String
Public objSAPRFC  As Object
'Public bAutoLogon  As Boolean
'Public strSAP_ID As String
'Public SAP_CLIENT As String
'Public SAP_user As String
'Public SAP_pwd As String
Public wkGround As Workbook
Private Sub GET_VCUI()
Dim varEntry As Variant
Dim shtInput As Worksheet
Dim DictEntry As New Collection
Dim lngLineCount As Long
Dim i As Long
Dim objProfile As Object
Dim objCharsInGoups As Object
Dim strMaterial As String
'Dim strProfile As String
Dim strUIname As String
Dim lngCharLine As Long
Dim lngIndexLine As Long
Set shtInput = Sheets("UI")
If shtInput Is Nothing Then Exit Sub
lngLineCount = shtInput.UsedRange.Rows.Count
lngIndexLine = 2
With shtInput
    For i = lngIndexLine To lngLineCount 'collect material
        If Len(.Cells(i, 1).Value) > 0 Then DictEntry.Add Item:=i, Key:=CStr(.Cells(i, 1).Value)
    Next i
    If DictEntry.Count = 0 Then Exit Sub
    On Error Resume Next
    If objSAPctrl Is Nothing Then Set objSAPctrl = New C_SAP_FUNC_MODULES
    If Not objSAPctrl.Logon = vbOK Then Exit Sub 'NO LOGON THEN EXIT
    'GET PROFILE AND UI NAME
    'GET UI NAME /CHAR GROUP/CHAR
    'clear first
    .Range("F2:I2").Resize(.UsedRange.Rows.Count).Clear
    For Each varEntry In DictEntry
        strMaterial = UCase(.Cells(varEntry, 1).Value)
        strUIname = vbNullString
'        strProfile = vbNullString
        If objSAPctrl.GetProfile(EstrConfMat:=strMaterial, EAttr:=objProfile) = vbOK Then
            For i = 1 To objProfile.RowCount
                strUIname = objProfile(i, "DESIGN")
                If Len(strUIname) = 0 Then GoTo NewUI 'exit if no UI name
    '            strProfile =objProfile(i, "C_PROFILE")
                If Len(.Cells(varEntry, 2)) > 0 Then
                    If .Cells(varEntry, 2).Value <> strUIname Then .Cells(varEntry, 2).Value = .Cells(varEntry, 2).Value & ";" & strUIname
                Else
                    .Cells(varEntry, 2).Value = strUIname
                End If
            Next i
        End If 'get profile and UI name
        strUIname = .Cells(varEntry, 2).Value '20221027, not intent to process multi profile and different UI name
        'get UI char group and char
        If objSAPctrl.GetVCUI(EstrUIname:=strUIname, EChars:=objCharsInGoups) = vbOK Then
            DoEvents
            lngCharLine = objCharsInGoups.RowCount
            .Range("F" & lngIndexLine).Resize(lngCharLine, 9) = objCharsInGoups.Data
            .Range("F" & lngIndexLine).Resize(lngCharLine) = strUIname
            lngIndexLine = lngIndexLine + lngCharLine
        End If
NewUI:
    Next 'Profile
    'final re org
    .Range("I2:L" & .UsedRange.Rows.Count).Delete Shift:=xlToLeft
    .Range("J:J").Delete Shift:=xlToLeft
    .Columns("F:I").RemoveDuplicates Columns:=Array(1, 2, 3, 4), Header:=xlYes
    .Cells.EntireColumn.AutoFit
End With 'shtInput
    MsgBox "All done"
End Sub
Private Sub SET_VCUI()
'todo - xxx
DoEvents
End Sub
Private Sub VTabUpload()
    Dim objBAPI_VTAB As Object              'RFC FM object
    Dim objVTAB As Object                   'SAP VC variant table
    Dim objVTAB_ENTRY As Object             'SAP VC variant table line
    Dim objBAPI_commit As Object            'BAPI commit object
    Dim objCharNum As Object
    Dim objCharStr As Object
    Dim bWrongValue As Boolean
    Dim shtInput As Worksheet
    Dim lngLineCount As Long
    Dim i As Long
    Dim lngExcelLine As Long
    Dim lngTableLineNR As Long
    Dim lngTableDataLine As Long
    Dim intTableDataColumn As Integer
    Dim intInputColumn As Integer
    Dim strCell As String
    Dim strCellRemain As String
    Dim strToFind As String
    Dim collectTable As New Collection
    Dim varTable As Variant
    Set shtInput = Sheets("table")
    If shtInput Is Nothing Then Exit Sub
    lngLineCount = shtInput.UsedRange.Rows.Count
    If lngLineCount < 3 Then Exit Sub
    With shtInput
    .Cells.ClearFormats
    For i = 2 To lngLineCount
        If Len(.Cells(i, 1).Value) > 0 Then
            On Error Resume Next
            If Not collectTable(.Cells(i, 1).Value) Then collectTable.Add Item:=i, Key:=.Cells(i, 1).Value
        End If
    Next i
    On Error Resume Next
    If objSAPctrl Is Nothing Then Set objSAPctrl = New C_SAP_FUNC_MODULES
    If Not objSAPctrl.Logon = vbOK Then Exit Sub 'NO LOGON THEN EXIT
    Set objBAPI_VTAB = objSAPRFC.Add("CAMA_TABLE_MAINTAIN_ENTRIES") 'BAPI
'    Set objBAPI_commit = objSAPRFC.Add("BAPI_TRANSACTION_COMMIT")
    For Each varTable In collectTable
        intInputColumn = .Rows(varTable).End(xlToRight).Column 'total column
        'check data
        For intTableDataColumn = 2 To intInputColumn 'check data by column
            .Columns(36).Clear 'clear first, take column 36 for staging, column "AJ"
            If objSAPctrl.GetChar(EstrCharName:=Trim(.Cells(varTable, intTableDataColumn).Value), _
                       ECharNum:=objCharNum, _
                       ECharStr:=objCharStr) = vbOK Then
'                              If objCharNum.RowCount > 0 Then Set objCharValues = objCharNum 'for now we don't check numeric value
                  If objCharStr.RowCount > 0 Then .Columns(36).Resize(objCharStr.RowCount) = objCharStr.Data 'put char value list
            End If
            'value validation
            If objCharStr.RowCount > 0 Then
                'check each row one time
                i = varTable + 1 'data row
                strCellRemain = vbNullString 'clear first
                strCellRemain = .Cells(i, intTableDataColumn).Value 'char value in cell, could be multi-value with ";"
'                    Debug.Print strCellRemain
                Do While Trim(.Cells(i, 1).Value) = Trim(.Cells(varTable, 1).Value) 'still this table, cross check cell input with char value list
                    If InStr(strCellRemain, ";") Then 'multi-value exists
                        strToFind = Trim(Split(strCellRemain, ";")(0))
                        strCellRemain = Right(strCellRemain, Len(strCellRemain) - Len(strToFind) - 1)
                    Else
                        strToFind = strCellRemain
                    End If
'                        Debug.Print "line ", i, "remain str ", strCellRemain, "To find ", strToFind
'                        Debug.Print Trim(.Cells(varTable, intTableDataColumn).Value), strToFind, .Columns(36).Find(strToFind, LookIn:=xlValues).Address
                    On Error Resume Next
                    If Len(.Columns(36).Find(strToFind, LookIn:=xlValues).Address) = 0 Then
                        bWrongValue = True
'                            Debug.Print strToFind, " in ", .Columns(36).Find(.Cells(i, intTableDataColumn).Value, LookIn:=xlValues).Address
                        On Error Resume Next
                        .Cells(i, intTableDataColumn).Interior.Color = vbYellow
                    End If
                    If strToFind = strCellRemain Then
                        i = i + 1
                        strCellRemain = .Cells(i, intTableDataColumn).Value 'char value in next cell '20220829 add to fix data check missing
                    End If
                Loop
                .Columns(36).Clear
                Set objCharStr = Nothing
            End If 'objCharStr.RowCount > 0
         Next intTableDataColumn
        'loading data
        If objVTAB Is Nothing Then Set objVTAB = objBAPI_VTAB.exports("VAR_TABLE") 'TABLE NAME
            objVTAB.Value = Trim(.Cells(varTable, 1).Value)
        If objVTAB_ENTRY Is Nothing Then Set objVTAB_ENTRY = objBAPI_VTAB.TABLES("VAR_TAB_ENTRIES") 'table line
            objVTAB_ENTRY.FreeTable
        lngExcelLine = varTable + 1 'table content from next line after header line
        lngTableLineNR = 1
         Do While Trim(.Cells(lngExcelLine, 1).Value) = Trim(.Cells(varTable, 1).Value) 'still this table
             For intTableDataColumn = 2 To intInputColumn 'char from 2nd column,build data by line
                 strCell = vbNullString 'clear first
                 strCell = .Cells(lngExcelLine, intTableDataColumn).Value 'char value in cell, could be multi-value with ";"
newBAPI_DataLine:
                 objVTAB_ENTRY.Rows.Add 'each row one char!!
                 objVTAB_ENTRY(objVTAB_ENTRY.RowCount, "VTLINENO") = lngTableLineNR
                 objVTAB_ENTRY(objVTAB_ENTRY.RowCount, "VTCHARACT") = Trim(.Cells(varTable, intTableDataColumn).Value) 'char in header line
                 If InStr(strCell, ";") Then 'multi-value exists
                     objVTAB_ENTRY(objVTAB_ENTRY.RowCount, "VTVALUE") = Trim(Split(strCell, ";")(0))
                     strCell = Right(strCell, Len(strCell) - Len(Split(strCell, ";")(0)) - 1)
                     GoTo newBAPI_DataLine
                 Else
                     objVTAB_ENTRY(objVTAB_ENTRY.RowCount, "VTVALUE") = strCell
                 End If 'multi-value
             Next intTableDataColumn
             lngTableLineNR = lngTableLineNR + 1 'new line number in table, not line count!!
             lngExcelLine = lngExcelLine + 1 'new line in excel
        Loop 'still this table
        If Not bWrongValue Then
           If objBAPI_VTAB.Call Then .Cells(varTable, 1).Interior.Color = vbGreen
        Else
            .Cells(varTable, 1).Interior.Color = vbYellow
            MsgBox "Invalid characteristic value highlighted, correct and run again!"
        End If
newTable:
    Next 'table
    End With 'shtInput
End Sub
Private Sub VTabCleanUp()
    Dim objBAPI_VTAB As Object              'RFC FM object
    Dim objVTAB As Object                   'SAP VC variant table
    Dim objTAB_DELETION As Object           'Deletion flag
    Dim objBAPI_commit As Object            'BAPI commit object
    Dim shtInput As Worksheet
    Dim lngLineCount As Long
    Dim i As Long
    Dim collectTable As New Collection
    Dim varTable As Variant
    Set shtInput = Sheets("table")
    If shtInput Is Nothing Then Exit Sub
    lngLineCount = shtInput.UsedRange.Rows.Count
    If lngLineCount < 3 Then Exit Sub
    With shtInput
        .Cells.ClearFormats
        For i = 2 To lngLineCount
            If Len(.Cells(i, 1).Value) > 0 Then
                On Error Resume Next
                If Not collectTable(.Cells(i, 1).Value) Then collectTable.Add Item:=i, Key:=.Cells(i, 1).Value
            End If
        Next i
        On Error Resume Next
        If objSAPctrl Is Nothing Then Set objSAPctrl = New C_SAP_FUNC_MODULES
        If Not objSAPctrl.Logon = vbOK Then Exit Sub 'NO LOGON THEN EXIT
        Set objBAPI_VTAB = objSAPRFC.Add("CAMA_TABLE_MAINTAIN_ENTRIES")
        For Each varTable In collectTable
            If objVTAB Is Nothing Then Set objVTAB = objBAPI_VTAB.exports("VAR_TABLE") 'TABLE NAME
            objVTAB.Value = Trim(.Cells(varTable, 1).Value)
            If objTAB_DELETION Is Nothing Then Set objTAB_DELETION = objBAPI_VTAB.exports("FLDELETE") 'delete all
            objTAB_DELETION.Value = "X"
            If objBAPI_VTAB.Call Then .Cells(varTable, 1).Interior.Color = vbRed
        Next 'table
    End With 'shtInput
End Sub
Private Sub Get_VC_CLASS()
Dim rngInputClass As Range
Dim varEntry As Variant
Set rngInputClass = Sheets("Input").Range("B3:B256")
Dim strClass As String
Dim shtClass As Worksheet
Dim objClassChar As Object
Dim objClassCharValue As Object
Dim i As Long
Dim lngCountChar As Long
Dim lngCountCharValue As Long
Dim DictEntry As New Collection
For Each varEntry In rngInputClass
    If Len(varEntry.Value) > 0 Then
        DictEntry.Add Item:=varEntry.Value
    End If
Next
If DictEntry.Count = 0 Then Exit Sub
On Error Resume Next
If objSAPctrl Is Nothing Then Set objSAPctrl = New C_SAP_FUNC_MODULES
If Not objSAPctrl.Logon = vbOK Then Exit Sub 'NO LOGON THEN EXIT
For Each varEntry In DictEntry
    strClass = UCase(varEntry)
    On Error Resume Next
    Set shtClass = Sheets("Class " & strClass)
    If shtClass Is Nothing Then
        If objSAPctrl.GetClassChar(EstrClassNR:=strClass, _
                                   EClassChar:=objClassChar, _
                                   EClassCharValue:=objClassCharValue) = vbOK Then
            'successfully get Class charateristics
            Set shtClass = Worksheets.Add
            With shtClass
                .Cells.NumberFormatLocal = "@"
                .Name = "Class " & strClass
                '--char level
                lngCountChar = objClassChar.RowCount
                .Range("A1:V" & lngCountChar) = objClassChar.Data
                .Range("C:T").Delete
                .Rows(1).EntireRow.Insert
                .Cells(1, 1) = strClass & " Characteristics"
                .Cells(1, 2) = "Char. Description"
                .Cells(1, 3) = "Char. Overwritten"
                .Cells(1, 4) = "Value Overwritten"
                .Cells(1, 5).Value = "O.D for Char"
                .Cells(1, 6).Value = "O.D for Char"
                .Cells(1, 7).Value = "O.D for Char"
                '--value level
                lngCountCharValue = objClassCharValue.RowCount
                .Range("A1:H" & lngCountCharValue).Offset(lngCountChar + 3) = objClassCharValue.Data
                .Range("A1:H" & lngCountCharValue).Offset(lngCountChar + 3, 2).Resize(, 5).Delete Shift:=xlToLeft
                .Range("A1").Offset(lngCountChar + 2).Value = "Characteristics"
                .Range("A1").Offset(lngCountChar + 2, 1).Value = "Values"
                .Range("A1").Offset(lngCountChar + 2, 2).Value = "Value descriptions"
                .Range("A1").Offset(lngCountChar + 2, 3).Value = "O.D for Value"
                .Range("A1").Offset(lngCountChar + 2, 4).Value = "O.D for Value"
                .Range("A1").Offset(lngCountChar + 2, 5).Value = "O.D for Value"
                For i = 1 To lngCountChar
                    If Len(.Cells(i, "C").Value) > 0 Then DoEvents 'Char level overwritten
                Next i 'char
                '--classification
                DoEvents
                '--
                .Cells.EntireColumn.AutoFit
            End With 'shtClass
        End If 'GetClassChar
    Else
        shtClass.Activate
    End If 'shtClass is nothing
    Set shtClass = Nothing
Next 'class
End Sub
Private Sub Get_VC_CLASSIFICATION()
Dim rngInputClass As Range
Dim varEntry As Variant
Set rngInputClass = Sheets("Input").Range("B3:B256")
Dim strClass As String
Dim shtClassification As Worksheet
Dim ObjAllocValueChar As Object
Dim ObjAllocationList As Object
Dim i As Long
Dim lngCountAllocation As Long
Dim DictEntry As New Collection
For Each varEntry In rngInputClass
    If Len(varEntry.Value) > 0 Then
        DictEntry.Add Item:=varEntry.Value
    End If
Next
If DictEntry.Count = 0 Then Exit Sub
On Error Resume Next
If objSAPctrl Is Nothing Then Set objSAPctrl = New C_SAP_FUNC_MODULES
If Not objSAPctrl.Logon = vbOK Then Exit Sub 'NO LOGON THEN EXIT
For Each varEntry In DictEntry
    strClass = UCase(varEntry)
    On Error Resume Next
    Set shtClassification = Sheets("CLMM " & strClass)
    If shtClassification Is Nothing Then
        If objSAPctrl.GetClassfiedObjects(EstrClassNR:=strClass, _
                                   EAllocationList:=ObjAllocationList) = vbOK Then
            'successfully get Class charateristics
            Set shtClassification = Worksheets.Add
            With shtClassification
                .Cells.NumberFormatLocal = "@"
                .Name = "-CLMM " & strClass
                lngCountAllocation = 0
                lngCountAllocation = ObjAllocationList.RowCount
                .Range("A1:F" & lngCountAllocation) = ObjAllocationList.Data
                '--
                For i = 1 To lngCountAllocation
                    If objSAPctrl.GetClassfiedDetails(EstrClassNR:=strClass, _
                                      EStrClassifiedObject:=.Cells(i, "A").Value, _
                                       EAllocValueChar:=ObjAllocValueChar) = vbOK Then
                      DoEvents
                      .Range("F1:G1").Offset(i - 1) = ObjAllocValueChar.Data
                    End If 'GetClassfiedObjects
                Next i
                ''todo -- insert top row
                .Range("A1").EntireRow.Insert
                .Cells(1, "A").Value = "Objects"
                .Cells(1, "B").Value = "Status"
                .Cells(1, "C").Value = "ObjectType"
                .Cells(1, "D").Value = "ClassName"
                .Cells(1, "E").Value = "ClassType"
                .Cells(1, "F").Value = "Char"
                .Cells(1, "G").Value = "CharValue"
                .Cells.EntireColumn.AutoFit
            End With 'shtClassification
        End If 'GetClassfiedObjects
    Else
        shtClassification.Activate
    End If 'shtClassification is nothing
    Set shtClassification = Nothing
Next 'class
End Sub
Private Sub Get_VC_BOM()
Dim rngInputBOM As Range
Dim varEntry As Variant
Set rngInputBOM = Sheets("Input").Range("C3:C256")
Dim strBOM As String
Dim strPlant As String
Dim shtBOM As Worksheet
Dim objStpo As Object
Dim lngItemCount As Long
Dim lngItemIndex As Long
Dim objDepOrder As Object
Dim lngDepOrderCount As Long
Dim lngDepOrderCurrent As Long
Dim lngDepOrderIndex As Long
Dim intDepPerItem As Integer
Dim objDepSrc As Object
Dim strODName As String
Dim DictEntry As New Collection
For Each varEntry In rngInputBOM
    If Len(varEntry.Value) > 0 Then
        DictEntry.Add Item:=varEntry.Value & "|" & varEntry.Offset(0, 1).Value
    End If
Next
If DictEntry.Count = 0 Then Exit Sub
On Error Resume Next
If objSAPctrl Is Nothing Then Set objSAPctrl = New C_SAP_FUNC_MODULES
If Not objSAPctrl.Logon = vbOK Then Exit Sub 'NO LOGON THEN EXIT
For Each varEntry In DictEntry
    strBOM = UCase(Split(varEntry, "|")(0)) 'function split return array {"MATERRIAL",'PLANT"}, and array(0) is "MATERIAL"
    strPlant = UCase(Right(varEntry, 4))
    On Error Resume Next
    Set shtBOM = Sheets("BOM " & strBOM)
    If shtBOM Is Nothing Then
        If objSAPctrl.GetBOM(EstrBOMname:=strBOM, _
                            EstrBOMPlant:=strPlant, _
                            EstrBOMusage:="3", _
                            EStpo:=objStpo, _
                            EDepOrder:=objDepOrder, _
                            EDepSrc:=objDepSrc) = vbOK Then
            'successfully get BOM data
            Set shtBOM = Worksheets.Add
            With shtBOM
                .Name = "BOM " & strBOM
                .Cells.NumberFormatLocal = "@"  '20230105 to prevent issue with leading '= 'text
                ''basic structure
                .Cells(1, 1) = strBOM
                .Cells(2, 1) = strPlant
                ''align  select conditon and/or procedure to BOM item
                lngItemCount = objStpo.RowCount
                lngDepOrderCount = objDepOrder.RowCount
                lngDepOrderCurrent = 1
                intDepPerItem = 0
                '20221010 add class item ---- start
                .Range("B1:F" & lngItemCount).Resize(, 60) = objStpo.Data
                .Range("G:BH").Delete Shift:=xlToLeft
                For lngItemCount = 1 To lngItemCount
                    If .Cells(lngItemCount, "B").Value = "K" Then .Cells(lngItemCount, "D").Value = .Cells(lngItemCount, "G").Value '20221010 copy class item to component
                Next lngItemCount
                .Range("G:G").Delete Shift:=xlToLeft
                '20221010 add class item ---- end
                .Rows(1).EntireRow.Insert
                .Cells(1, 1).Value = "BOM info."
                .Cells(1, 2).Value = "ICt"
                .Cells(1, 3).Value = "Item NO."
                .Cells(1, 4).Value = "Component"
                .Cells(1, 5).Value = "QTY"
                .Cells(1, 6).Value = "Unit"
                .Cells(1, 7).Value = "OD"
                .Range("R1:Z" & objDepSrc.RowCount) = objDepSrc.Data
                .Range("R:V").Delete Shift:=xlToLeft
                For lngItemIndex = 1 To lngItemCount
                    For lngDepOrderIndex = lngDepOrderCurrent To lngDepOrderCount
                        If objDepOrder(lngDepOrderIndex, "ITEM_NODE") = objStpo(lngItemIndex, "ITEM_NODE") Then
                            intDepPerItem = intDepPerItem + 1
                            strODName = objDepOrder(lngDepOrderIndex, "DEP_INTERN")
                            .Cells(1 + lngItemIndex, 6 + intDepPerItem) = strODName
                            ' create link
                            .Hyperlinks.Add Anchor:=.Cells(1 + lngItemIndex, 6 + intDepPerItem), Address:="", _
                                        SubAddress:="'" & .Name & "'!" & .Range("R:R").Find(What:=strODName).Address, _
                                        TextToDisplay:=strODName
                            lngDepOrderCurrent = lngDepOrderCurrent + 1
                        Else
                            intDepPerItem = 0
                            Exit For
                        End If
                    Next lngDepOrderIndex
                Next lngItemIndex
                .Cells.EntireColumn.AutoFit
            End With 'shtBOM
        End If 'GetBOM
    Else
        shtBOM.Activate
    End If 'shtBOM is nothing
    Set shtBOM = Nothing
Next 'BOM
End Sub
Private Sub Get_VC_PROF()
Dim rngInputProfile As Range
Dim varEntry As Variant
Set rngInputProfile = Sheets("Input").Range("E3:E256")
Dim strProfile As String
Dim shtProfile As Worksheet
Dim objDepData As Object
Dim objDepOrder As Object
Dim objDepSrc As Object
Dim indexDepNET As Long
Dim strDep As String
Dim lngCNETCount As Long
Dim objCnetList As Object
Dim indexConstraint As Long
Dim objCnetDepSrc As Object
Dim lngSrcLines As Long
Dim lngProfileLines As Long
Dim lngProfileLineIndex As Long
Dim lngConstraintsLines As Long
Dim lngConstraintsLineIndex As Long
Dim DictEntry As New Collection
Dim DictOD As New Collection
Dim DictInput As New Collection
Dim DictOutput As New Collection
Dim lngProfileODLines As Long
Dim lngProfileODLineIndex As Long
Dim strCurrentLineText As String
Dim strCurrent As String
Dim i As Long
Dim j As Long
For Each varEntry In rngInputProfile
    If Len(varEntry.Value) > 0 Then
        DictEntry.Add Item:=varEntry.Value
    End If
Next
If DictEntry.Count = 0 Then Exit Sub
On Error Resume Next
If objSAPctrl Is Nothing Then Set objSAPctrl = New C_SAP_FUNC_MODULES
If Not objSAPctrl.Logon = vbOK Then Exit Sub 'NO LOGON THEN EXIT
For Each varEntry In DictEntry
    strProfile = UCase(varEntry)
    On Error Resume Next
    Set shtProfile = Sheets("Profile " & strProfile)
    If shtProfile Is Nothing Then
        If objSAPctrl.GetProfile(EstrConfMat:=strProfile, _
                                EDepData:=objDepData, _
                                EDepOrder:=objDepOrder, _
                                EDepSrc:=objDepSrc) = vbOK Then
            'successfully get Profile data
            Set shtProfile = Worksheets.Add
            With shtProfile
                .Name = "Profile " & strProfile
                .Cells.NumberFormatLocal = "@"  '20230105 to prevent issue with leading '= 'text or "'"
                .Cells(1, 1) = strProfile
                .Range("B1").Resize(objDepOrder.RowCount, 4) = objDepOrder.Data
                .Range("I1").Resize(objDepData.RowCount, 7) = objDepData.Data
                .Range("Q1").Resize(objDepSrc.RowCount, 5) = objDepSrc.Data
                .Range("D:D,F:K,M:N,Q:Q,S:S").Delete Shift:=xlToLeft
                .Range("E1").Sort Key1:=Range("D1"), Order1:=xlAscending 'PROC OR CNET
                .Range("D1").Sort Key1:=Range("D1"), Order1:=xlAscending 'SORT NO.
                lngCNETCount = 0
                For indexDepNET = 1 To objDepData.RowCount
                    strDep = .Cells(indexDepNET, 5).Value & .Cells(indexDepNET, 6).Value
                    If strDep = "CNET1" Then 'constraint net, and status is '1', released
                        strDep = .Cells(indexDepNET, 3).Value
                        .Range("L1").Offset(lngCNETCount, 0) = .Cells(indexDepNET, 3)
                        If objSAPctrl.GetConstraintList(EstrCNet:=strDep, _
                                                        ECnetCons:=objCnetList) = vbOK Then
                            'successfully get Constraint List data
                            .Range("M1").Offset(lngCNETCount, 0).Resize(objCnetList.RowCount, 1) = objCnetList.Data
                            lngCNETCount = lngCNETCount + objCnetList.RowCount
                        End If 'GetConstraintList
                    ElseIf .Cells(indexDepNET, 4).Value > 0 And strDep Like "PROC#" Then Exit For
                    End If 'constraint net
                Next indexDepNET
                If lngCNETCount > 0 Then
                    lngCNETCount = .Range("M1").End(xlDown).Row
                    If lngCNETCount >= 65536 Then lngCNETCount = 1
                    lngSrcLines = 0
                   For indexConstraint = 1 To lngCNETCount
                        strDep = .Range("M1").Offset(indexConstraint - 1, 0).Value
                        If objSAPctrl.GetConstraint(EstrCons:=strDep, _
                                                    ECnetDepSrc:=objCnetDepSrc) = vbOK Then
                            'successfully get Constraint source data
                            .Range("O1").Offset(lngSrcLines, 0).Resize(objCnetDepSrc.RowCount, 1) = strDep
                            .Range("P1").Offset(lngSrcLines, 0).Resize(objCnetDepSrc.RowCount, 2) = objCnetDepSrc.Data
                            lngSrcLines = lngSrcLines + objCnetDepSrc.RowCount
                        End If 'GetConstraint
                    Next indexConstraint
                    lngCNETCount = 0
                    lngSrcLines = 0
                End If 'lngCnetCount
                .Range("A1:F1").Insert Shift:=xlDown
                .Cells(1, 1).Value = "Material"
                .Cells(1, 2).Value = "Profile Name"
                .Cells(1, 3).Value = "Rltnship"
                .Cells(1, 4).Value = "Sort"
                .Cells(1, 5).Value = "Type"
                .Cells(1, 6).Value = "Status"
                '.Cells.Font.Name = "??"
                lngProfileLines = .Range("C1").End(xlDown).Row
                If lngProfileLines >= 65536 Then lngProfileLines = 1
                ' create link from profile line to procedure content
                For lngProfileLineIndex = 2 To lngProfileLines
                    If .Cells(lngProfileLineIndex, 5).Value = "CNET" Then 'dependency nets
                        .Hyperlinks.Add Anchor:=.Cells(lngProfileLineIndex, 3), Address:="", _
                                        SubAddress:="'" & .Name & "'!" & .Range("L:L").Find(What:=.Cells(lngProfileLineIndex, 3).Value).Address, _
                                        TextToDisplay:=.Cells(lngProfileLineIndex, 3).Value
                    Else
                    'procedure
                        .Hyperlinks.Add Anchor:=.Cells(lngProfileLineIndex, 3), Address:="", _
                                        SubAddress:="'" & .Name & "'!" & .Range("H:H").Find(What:=.Cells(lngProfileLineIndex, 3).Value).Address, _
                                        TextToDisplay:=.Cells(lngProfileLineIndex, 3).Value
                    End If
                Next lngProfileLineIndex
                'link constraints net
                lngConstraintsLines = .Range("M1").End(xlDown).Row
                If lngConstraintsLines >= 65536 Then lngConstraintsLines = 1
                For lngConstraintsLineIndex = 1 To lngConstraintsLines
                        .Hyperlinks.Add Anchor:=.Cells(lngConstraintsLineIndex, 13), Address:="", _
                                        SubAddress:="'" & .Name & "'!" & .Range("O:O").Find(What:=.Cells(lngConstraintsLineIndex, 13).Value).Address, _
                                        TextToDisplay:=.Cells(lngConstraintsLineIndex, 13).Value
                Next lngConstraintsLineIndex
                .Cells.EntireColumn.AutoFit
            End With 'shtProfile
        End If 'GetProfile
    Else
        shtProfile.Activate
    End If 'shtProfile is nothing
    Set shtProfile = Nothing
Next 'varEntry as Profile name
End Sub
Private Sub SET_OD_CHECK()
Dim rngInputProfile As Range
Dim varEntry As Variant
Set rngInputProfile = Sheets("Input").Range("E3:E256")
Dim strProfile As String
Dim shtProfile As Worksheet
Dim DictEntry As New Collection
Dim DictOD As New Collection
Dim DictInput As New Collection
Dim DictOutput As New Collection
Dim lngODLines As Long
Dim lngODTextLines As Long
Dim strODLine As String
Dim strODName As String
Dim strBlock As String
Dim isBlockEnd As Boolean
Dim isInput As Boolean
Dim isCondition As Boolean
Dim isFuncTable As Boolean
Dim strCurrent As String
Dim strNext As String
Dim strTokenText() As String
Dim strTokenType() As String
Dim intIn As Integer
Dim intOut As Integer
Dim intSort As Integer
Dim lngTokenIndex As Long
Dim lngBlockPos As Long
Dim i As Long
Dim j As Long
For Each varEntry In rngInputProfile
    If Len(varEntry.Value) > 0 Then
        DictEntry.Add Item:=varEntry.Value
    End If
Next
If DictEntry.Count = 0 Then Exit Sub
For Each varEntry In DictEntry
    strProfile = UCase(varEntry)
    On Error Resume Next
    Set shtProfile = Sheets("Profile " & strProfile)
    If Not shtProfile Is Nothing Then 'profile downloaded
    With shtProfile
    'collect profile name and sorting number
    lngODLines = .Range("C1").End(xlDown).Row
    If lngODLines >= 65536 Then lngODLines = 1
    For lngODTextLines = 1 To lngODLines
        'Only collect procedure since constraints don't have sequence issue
        If .Cells(lngODTextLines, "E").Value = "PROC" Then
            DictOD.Add Item:=.Cells(lngODTextLines, "D").Value, Key:=.Cells(lngODTextLines, "C").Value
        End If
    Next lngODTextLines
    'procedure source code
    lngODLines = .Range("H1").End(xlDown).Row
'    If lngODLines >= 65536 Then lngODLines = 1
    lngODTextLines = 1
    Do
        strODLine = UCase(.Cells(lngODTextLines, "J").PrefixCharacter & .Cells(lngODTextLines, "J").Value) 'OD source code line, .PrefixCharacter is take back *smart* omitte leading quote "'"
        strODName = .Cells(lngODTextLines, "H").Value
'        .Cells(lngODTextLines, "H").Value = DictOD(strODName) & .Cells(lngODTextLines, "H").Value 'ADD SORTING
        If Len(strODLine) > 0 And Left(strODLine, 1) <> "*" Then strBlock = strBlock & Space(1) & strODLine
        'determin block end -->
        If .Cells(lngODTextLines + 1, "H").Value <> strODName Then isBlockEnd = True 'end of OD
        If Len(Replace(strBlock, "(", "")) + Len(Replace(strBlock, "£¨", "")) + Len(Replace(strBlock, "[", "")) = _
           Len(Replace(strBlock, ")", "")) + Len(Replace(strBlock, "£©", "")) + Len(Replace(strBlock, "]", "")) _
           And Right(strBlock, 1) = "," Then isBlockEnd = True  'there's no open parenthesis£¨([])£© and last char is comma --> a complete source block
        If isBlockEnd Then
            strBlock = Trim(strBlock)
            ReDim strTokenText(32)
            ReDim strTokenType(32)
            lngTokenIndex = 1
            j = 0
            For lngBlockPos = 1 To Len(strBlock)
                strCurrent = Mid(strBlock, lngBlockPos, 1)
                strNext = Mid(strBlock, lngBlockPos + 1, 1)
'                Debug.Print Mid(strBlock, lngTokenIndex, lngBlockPos - lngTokenIndex)
                Select Case strCurrent
                    Case "'"
                        strTokenText(j) = Trim(Mid(strBlock, lngBlockPos, InStr(lngBlockPos + 1, strBlock, "'") - lngBlockPos + 1))
                        strTokenType(j) = MatchToken(strTokenText(j))
                        lngBlockPos = lngBlockPos + Len(strTokenText(j)) - 1
                        lngTokenIndex = lngBlockPos + 1 'new start
                        j = j + 1
                    Case "." ' handle floating point number
                        If IsNumeric(strNext) Then
                            DoEvents
                        Else
                            strTokenText(j) = Trim(Mid(strBlock, lngTokenIndex, lngBlockPos - lngTokenIndex))
                            strTokenType(j) = MatchToken(strTokenText(j))
                            If Len(strTokenText(j)) > 0 Then j = j + 1
                            lngTokenIndex = lngBlockPos + 1 'new start
                        End If
                    Case Space(1), "(", ")", ",", "=", "+", "-", "*", "/"  ' process 1 char operator like char
                        strTokenText(j) = Trim(Mid(strBlock, lngTokenIndex, lngBlockPos - lngTokenIndex))
                        strTokenType(j) = MatchToken(strTokenText(j))
                        If strTokenType(j) = "FUNTAB" Then
                            isFuncTable = True
                        ElseIf isFuncTable Then
                            isFuncTable = False
                            strTokenType(j) = "FUNTAB" 'fun/table name consider FUNTAB too
                        End If
                        If Len(strTokenText(j)) > 0 Then j = j + 1
                        strTokenText(j) = Trim(strCurrent)
                        If Len(strTokenText(j)) > 0 Then strTokenType(j) = MatchToken(strTokenText(j))
                        If Len(strTokenText(j)) > 0 Then j = j + 1
                        lngTokenIndex = lngBlockPos + 1 'new start
                    Case ">", "<", "?", "|" ' process 2 char operators
                        strTokenText(j) = Trim(Mid(strBlock, lngTokenIndex, lngBlockPos - lngTokenIndex))
                        strTokenType(j) = MatchToken(strTokenText(j))
                        If Len(strTokenText(j)) > 0 Then j = j + 1
                        If strNext = "=" Or strNext = ">" Or strNext = "<" Or strNext = "|" Then
                            strTokenText(j) = Trim(strCurrent & strNext)
                            strTokenType(j) = MatchToken(strTokenText(j))
                            lngBlockPos = lngBlockPos + 1
                        Else
                            strTokenText(j) = Trim(strCurrent)
                            strTokenType(j) = MatchToken(strTokenText(j))
                        End If
'                        If strTokenText(j) = "?=" Then isInput = True
                        If Len(strTokenText(j)) > 0 Then j = j + 1
                        lngTokenIndex = lngBlockPos + 1 'new start
                    Case Else:
                        If lngBlockPos = Len(strBlock) Then
                            strTokenText(j) = Trim(Mid(strBlock, lngTokenIndex, lngBlockPos - lngTokenIndex + 1)) 'if current char is the ending
                            strTokenType(j) = MatchToken(strTokenText(j))
                        End If
                End Select
                If j >= UBound(strTokenText) Then
                    ReDim Preserve strTokenText(UBound(strTokenText) + 32) ' if reach half way, increase array size
                    ReDim Preserve strTokenType(UBound(strTokenType) + 32) ' if reach half way, increase array size
                End If
            Next lngBlockPos
'            isFuncTable = False
'            Debug.Print Join(strTokenText)
'            Debug.Print Join(strTokenType)
            strCurrent = vbNullString
            strNext = vbNullString
            intSort = DictOD(strODName)
            For i = LBound(strTokenType) To UBound(strTokenType)
                strCurrent = strTokenType(i)
                If Len(strCurrent) = 0 Then Exit For
                strNext = strTokenType(i + 1)
                Select Case strCurrent
                    Case "FUNTAB": isFuncTable = True
                    Case "VALUE": isInput = False
                    Case "OP":
                        If strTokenText(i) = "IF" Then isCondition = True
                        isInput = (strTokenText(i) <> ",") 'comma consider a restart
                    Case "VAR": 'overwrite last token as output
                        intIn = 0
                        intIn = DictInput(strTokenText(i))
                        intOut = 0
                        intOut = DictOutput(strTokenText(i))
'                        If Not IsEmpty(intIn) Then intIn = DictInput(strTokenText(i))
'                        If Not IsEmpty(DictOutput(strTokenText(i))) Then intOut = DictOutput(strTokenText(i))
                        If Not isCondition And isFuncTable And strNext = "PAIR" Then 'in function/table clause
                            If intSort < intOut Then DictOutput.Remove intOut
                            DictOutput.Add intSort, strTokenText(i)
                            intOut = intSort
'                            Debug.Print "OUTPUT:"; strTokenText(i); " - "; intSort; strODName
                            isFuncTable = False
                            isInput = False
                        ElseIf strTokenType(i - 1) = "INSTANCE" Then
                            If isInput Or isCondition Or isFuncTable Then
                                isInput = False
                                If intIn > intSort Then DictInput.Remove intIn
                                DictInput.Add intSort, strTokenText(i)
                                intIn = intSort
'                                Debug.Print "INPUT:"; strTokenText(i); " - "; intSort; strODName
                            Else
                                If intSort < intOut Then DictOutput.Remove intOut
                                DictOutput.Add intSort, strTokenText(i)
                                intOut = intSort
'                                Debug.Print "OUTPUT:"; strTokenText(i); " - "; intSort; strODName
                            End If 'function, table, or VAR after =, ?=
                        End If
                        If intOut > intIn And intOut > 0 And intIn > 0 And Not (strTokenText(i) Like "TXT_BOM_ITEM*") And Not (strTokenText(i) Like "VAL_TRANSFER*") Then
                            Debug.Print "!------->CHAR "; strTokenText(i); "--OUTPUT@ "; intOut; "REQ@ "; intIn; vbNewLine
                            .Range("I" & lngODTextLines).Value = "!!->CHAR " & strTokenText(i) & "--Output@ " & intOut & "--Request@ " & intIn
                            .Range("H" & lngODTextLines).Resize(, 3).Interior.Color = vbYellow
'                            DictCheck.Add "CHAR " & strTokenText(i) & "--OUTPUT@ " & intOut & "REQ@ " & intIn
                        End If
                    Case Else:
                        DoEvents
'                        isInput = False
                End Select
            Next i
'
            isBlockEnd = False
            isInput = False
            isFuncTable = False
            isCondition = False
            Erase strTokenText
            Erase strTokenType
            strBlock = vbNullString
            strODLine = vbNullString
        End If 'Not isBlockEnd
        lngODTextLines = lngODTextLines + 1
    Loop Until lngODTextLines = lngODLines
'    .Range("A:F").RemoveDuplicates Columns:=Array(1, 2, 3, 4, 5, 6), Header:=xlYes
    End With 'shtProfile
    End If 'shtProfile is nothing
    intIn = 0
    intOut = 0
    i = 0
    j = 0
    lngODLines = 0
    lngODTextLines = 0
'Dim strODLine As String
'Dim strODName As String
'Dim strBlock As String
'Dim isBlockEnd As Boolean
'Dim isInput As Boolean
'Dim isCondition As Boolean
'Dim isFuncTable As Boolean
'Dim strCurrent As String
'Dim strNext As String
'Dim strTokenText() As String
'Dim strTokenType() As String
'Dim intIn As Integer
'Dim intOut As Integer
'Dim intSort As Integer
'Dim lngTokenIndex As Long
'Dim lngBlockPos As Long
'Dim i As Long
'Dim j As Long
    Set shtProfile = Nothing
Next 'Profile
MsgBox "Check done"
End Sub
'
Function MatchToken(ByRef strToDetermine As String) As String
    Select Case True
        Case Len(strToDetermine) = 0
            MatchToken = "NULL"
        Case IsNumeric(strToDetermine), Left(strToDetermine, 1) = "'"
            MatchToken = "VALUE"
        Case MatchFunction(strToDetermine)
            MatchToken = "FUNTAB"
        Case MatchOp(strToDetermine)
            MatchToken = "OP"
        Case MatchInstance(strToDetermine)
            MatchToken = "INSTANCE"
        Case MatchPair(strToDetermine)
            MatchToken = "PAIR"
        Case Else 'not defined
'            Debug.Print "case else:" & strToDetermine
            MatchToken = "VAR"
    End Select
End Function
Function MatchFunction(ByRef strToDetermine As String) As Boolean
    Select Case strToDetermine
        Case "FUNCTION", "PFUNCTION", "TABLE": MatchFunction = True
        Case Else 'not defined
'            Debug.Print "case else:" & strToDetermine
    End Select
End Function
Function MatchOp(ByRef strToDetermine As String) As Boolean
    Select Case strToDetermine
        Case "IF", "MDATA", "SPECIFIED", "AND", "OR", "NOT", "GT", "GE", "LT", "LE", "EQ", "NE", "INVISIBLE", _
        ",", ".", "/", "+", "-", "<", ">", "||", "*", "=", "?=", ">=", "<=", "<>", _
        "SIN", "COS", "TAN", "EXP", "LN", "ABS", "SQRT", "LOG10", "ARCSIN", "ARCCOS", "ARCTAN", "SIGN", "FRAC", "CEIL", "TRUNC", "FLOOR", _
        "UC", "LC", "$SET_PRICING_FACTOR", "$SET_DEFAULT", "$DEL_DEFAULT", _
        "IN", "TYPE_OF": MatchOp = True
        Case Else 'not defined
'            Debug.Print "case else:" & strToDetermine
    End Select
End Function
Function MatchInstance(ByRef strToDetermine As String) As Boolean
    Select Case strToDetermine
        Case "$SELF", "$PARENT", "$ROOT": MatchInstance = True
        Case Else 'not defined
'            Debug.Print "case else:" & strToDetermine
    End Select
End Function
Function MatchPair(ByRef strToDetermine As String) As Boolean
    Select Case strToDetermine
        Case "(", ")": MatchPair = True
        Case Else 'not defined
'            Debug.Print "case else:" & strToDetermine
    End Select
End Function
Private Sub Get_VC_OD()
Dim rngInputDep As Range
Dim varEntry As Variant
Set rngInputDep = Sheets("Input").Range("F3:F2256")
Dim strDep As String
Dim shtCNET As Worksheet
Dim shtDep As Worksheet
Dim lngDepCount As Long
Dim lngCNETCount As Long
Dim objDepSrc As Object
Dim objCnetDepSrc As Object
Dim DictEntry As New Collection
For Each varEntry In rngInputDep
    If Len(varEntry.Value) > 0 Then
        DictEntry.Add Item:=varEntry.Value
    End If
Next
If DictEntry.Count = 0 Then Exit Sub
On Error Resume Next
If objSAPctrl Is Nothing Then Set objSAPctrl = New C_SAP_FUNC_MODULES
If Not objSAPctrl.Logon = vbOK Then Exit Sub 'NO LOGON THEN EXIT
lngDepCount = 0
lngCNETCount = 0
On Error Resume Next
Set shtDep = Sheets("Obj. Dependencies")
If shtDep Is Nothing Then
    Set shtDep = Worksheets.Add
    shtDep.Name = "Obj. Dependencies"
Else
    shtDep.Activate
End If 'shtDep is nothing
shtDep.Cells.Clear
For Each varEntry In DictEntry
    strDep = UCase(varEntry)
    'single dependency in batch
    With shtDep
        .Cells.NumberFormatLocal = "@"  '20230105 to prevent issue with leading '= 'text or "'"
        If objSAPctrl.GetDependency(EstrDep:=strDep, _
                                    EDepSrc:=objDepSrc) = vbOK Then
            If objDepSrc.RowCount = 0 Then GoTo CNET 'BAPI OK without source code, should be constraints net
            'successfully get Dependency data
            .Range("A1").Offset(0, lngDepCount + 1) = strDep
            .Range("A2").Offset(0, lngDepCount).Resize(objDepSrc.RowCount, 2) = objDepSrc.Data
            .Range("A1").Offset(0, lngDepCount).EntireColumn.Delete
            lngDepCount = lngDepCount + 1
            GoTo ODnext
        End If 'GetDependency
    End With 'shtDep
    'constraints net part
CNET:
    On Error Resume Next
    Set shtCNET = Sheets(strDep)
    If shtCNET Is Nothing Then
        Set shtCNET = Worksheets.Add
        shtCNET.Name = strDep
        shtCNET.Cells.NumberFormatLocal = "@"  '20230105 to prevent issue with leading '= 'text
        If objSAPctrl.GetConstraintList(EstrCNet:=strDep, _
                                ECnetCons:=objDepSrc) = vbOK Then
            'successfully get Constraint source data
            With shtCNET
            .Cells(1, 1) = strDep
            .Range("A2").Resize(objDepSrc.RowCount, 1) = objDepSrc.Data
            For lngCNETCount = 1 To objDepSrc.RowCount
                If objSAPctrl.GetConstraint(EstrCons:=.Cells(lngCNETCount + 1, 1).Value, _
                                            ECnetDepSrc:=objCnetDepSrc) = vbOK Then
                    'successfully get Constraint source data
                    .Range("B1").Offset(0, lngCNETCount + 1) = .Cells(lngCNETCount + 1, 1).Value
                    .Range("B1").Offset(1, lngCNETCount).Resize(objCnetDepSrc.RowCount, 2) = objCnetDepSrc.Data
                    .Range("B1").Offset(0, lngCNETCount).EntireColumn.Delete
                End If 'GetConstraint
            Next lngCNETCount
            .Cells.EntireColumn.AutoFit
            End With
            Set shtCNET = Nothing
            lngCNETCount = 0
        End If 'GetConstraint
    Else
        shtCNET.Activate
    End If 'shtCNET is nothing
ODnext:
Next 'Dependency
shtDep.Cells.EntireColumn.AutoFit
Set shtDep = Nothing
End Sub
Private Sub Get_VC_VT()
Dim rngInputVTab As Range
Dim varEntry As Variant
Set rngInputVTab = Sheets("Input").Range("G3:G256")
Dim strVTab As String
Dim shtVTab As Worksheet
Dim objVTabStruc As Object
Dim objVTabEntries As Object
Dim lngVTabRow As Long
Dim iVTabLine As Long
Dim i As Long
Dim strChar As String
Dim strCharValue As String
Dim iVTabColumn As Long
Dim DictEntry As New Collection
Dim DictTabColumn As New Collection '20220805 better structure
For Each varEntry In rngInputVTab
    If Len(varEntry.Value) > 0 Then
        DictEntry.Add Item:=varEntry.Value
    End If
Next
If DictEntry.Count = 0 Then Exit Sub
On Error Resume Next
If objSAPctrl Is Nothing Then Set objSAPctrl = New C_SAP_FUNC_MODULES
If Not objSAPctrl.Logon = vbOK Then Exit Sub 'NO LOGON THEN EXIT
For Each varEntry In DictEntry
    strVTab = UCase(varEntry)
    On Error Resume Next
    Set shtVTab = Sheets("Table " & strVTab)
    If shtVTab Is Nothing Then
        If objSAPctrl.GetVariantTable(EstrVTAB:=strVTab, _
                       EVTabStructure:=objVTabStruc, _
                       EVTabEntries:=objVTabEntries) = vbOK Then
            'successfully get VTab structure and data
            Set shtVTab = Worksheets.Add
            With shtVTab
                .Name = "Table " & strVTab
                .Range("A1:G" & objVTabEntries.RowCount) = objVTabEntries.Data
                .Rows(1).Insert
                .Cells(1, "B").Value = "Tab Char."
                .Cells(1, "E").Value = "Tab Value"
                .Columns("C:D").Delete
'XXX TODO, transpose to a better structure, easy to read and understatnd
            lngVTabRow = .UsedRange.Rows.Count ' total line
            If DictTabColumn.Count > 0 Then Set DictTabColumn = New Collection 'reset collection before restructure ''20221208 fix table column dictionary object not initialized issue
            For i = 2 To lngVTabRow
                iVTabLine = .Cells(i, 1).Value 'table line
                If Len(.Cells(iVTabLine + 1, "F").Value) = 0 Then .Cells(iVTabLine + 1, "F").Value = iVTabLine 'table line
                If Len(.Cells(iVTabLine + 1, "G").Value) = 0 Then .Cells(iVTabLine + 1, "G").Value = strVTab 'table name
                strChar = .Cells(i, 2).Value
                strCharValue = .Cells(i, 3).Value
                iVTabColumn = 0
                On Error Resume Next
                iVTabColumn = DictTabColumn(strChar)
                If iVTabColumn = 0 Then 'header line not created, put header line first
                    DictTabColumn.Add Item:=DictTabColumn.Count + 1, Key:=strChar 'add to dictionary
                    .Cells(1, "G").Offset(, DictTabColumn(strChar)).Value = strChar 'table column char
                End If
                On Error Resume Next
                iVTabColumn = DictTabColumn(strChar)
'                Debug.Print iVTabLine, strChar, strCharValue
                If iVTabColumn > 0 Then 'header line crated already then put value
                    If Len(.Cells(iVTabLine + 1, "G").Offset(, iVTabColumn).Value) > 0 Then 'value exists, add ";"
                        .Cells(iVTabLine + 1, "G").Offset(, iVTabColumn).Value = .Cells(iVTabLine + 1, "G").Offset(, iVTabColumn).Value & ";" & strCharValue
                    Else
                        .Cells(iVTabLine + 1, "G").Offset(, iVTabColumn).Value = strCharValue 'table column char value
                    End If 'value exists
                End If
            Next i
'XXX TODO, transpose to a better structure, easy to read and understatnd
                .Cells(1, "G").Value = strVTab 'table name
                .Cells.EntireColumn.AutoFit
            End With 'shtVTab
        End If 'GetVariantTable
    Else
        shtVTab.Activate
    End If 'shtVTab is nothing
    Set shtVTab = Nothing
Next 'VTab
End Sub
Private Sub Get_VC_ALL()
    Get_VC_CLASS
    Get_VC_CLASSIFICATION
    Get_VC_BOM
    Get_VC_PROF
    Get_VC_OD
    Get_VC_VT
End Sub
'Private Sub Compare_VTAB()
'
'Dim rngSource As Range, rngTarget As Range
'On Error Resume Next
'Set rngSource = Application.InputBox("Select source worksheet range to compare:", Title:="Select Source Range", Type:=8)
'If rngSource Is Nothing Then
'    MsgBox ("Nothing selected. Program will Exit.")
'    Exit Sub
'End If
'
'On Error Resume Next
'Set rngTarget = Application.InputBox("Select target worksheet range to compare:", Title:="Select Target Range", Type:=8)
'If rngTarget Is Nothing Then
'    MsgBox ("Nothing selected. Program will Exit.")
'    Exit Sub
'End If
'
'
'
'DoEvents
'End Sub
'
'Private Sub Compare_VC_OBJ()
'DoEvents
'End Sub
Public Sub wk_init()
    Workbooks.Add
    ThisWorkbook.Sheets("UI").Copy Before:=ActiveWorkbook.Sheets(1)
    ThisWorkbook.Sheets("table").Copy Before:=ActiveWorkbook.Sheets(1)
    ThisWorkbook.Sheets("Input").Copy Before:=ActiveWorkbook.Sheets(1)
End Sub
'Callback for  onAction
Private Sub BtnOnActionCall(control As IRibbonControl)
    Select Case control.ID
        Case "CLASS": Call Get_VC_CLASS
        Case "CLMM": Call Get_VC_CLASSIFICATION
        Case "BOM": Call Get_VC_BOM
        Case "PROF": Call Get_VC_PROF
        Case "OD": Call Get_VC_OD
        Case "VT": Call Get_VC_VT
        Case "All": Call Get_VC_ALL
        Case "VTAB": Call VTabUpload
        Case "CTAB": Call VTabCleanUp
        Case "GET_VCUI": Call GET_VCUI
        Case "SET_VCUI": Call SET_VCUI
        Case "SET_OD_CHECK": Call SET_OD_CHECK
        Case "Init":  Call wk_init
        Case Else: Debug.Print control.ID
    End Select
End Sub
''Callback for Auto onAction
'Sub CboxOnActionChecked(control As IRibbonControl, pressed As Boolean)
'
'    Select Case control.ID
'        Case "Auto": bAutoLogon = pressed
'        Case Else:
'            Debug.Print control.ID
'    End Select
'
'End Sub
'
''Callback for onChange
'Private Sub EboxOnChangeSetText(control As IRibbonControl, text As String)
'
'    Select Case control.ID
'        Case "Auto": bAutoLogon = True
'        Case "SAP_ID": strSAP_ID = text
'        Case "SAP_CLIENT": SAP_CLIENT = text
'        Case "SAP_user": SAP_user = text
'        Case "SAP_pwd": SAP_pwd = text
'        Case Else:
'            Debug.Print control.ID
'    End Select
'
'End Sub