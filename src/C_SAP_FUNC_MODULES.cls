Attribute VB_TemplateDerived = False
'''C_SAP_FUNC_MODULES class
Option Explicit
Function Logon() As Long
    Logon = vbCancel
    On Error Resume Next
    If objSAPRFC.Connection.IsConnected = 1 Then ' use existed connection
        If Err = 0 Then
            Logon = MsgBox("Already logged on to " & objSAPRFC.Connection.systemid & Chr(13) & "Use current logon?", vbYesNo)
        Else
            Logon = vbNo
        End If
        On Error GoTo 0
        If Logon = vbYes Then
            Logon = vbOK
            strSAPid = objSAPRFC.Connection.System
            Exit Function
        ElseIf Logon = vbCancel Then
            Exit Function
        End If
    End If
    'SAP Connenction
    Set objSAPRFC = Nothing
'    objSAPRFC.Connection.ApplicationServer = "sap.example.com"
'    objSAPRFC.Connection.System = "ECC"
'    objSAPRFC.Connection.Client = "000"
'    objSAPRFC.Connection.User = "USERNAME"
'    objSAPRFC.Connection.Password = "*"
'    objSAPRFC.Connection.Language = "EN"
'    objSAPRFC.Connection.SystemNumber = "20"
'
'    If objSAPRFC.Connection.Logon(0, True) <> True Then Exit Sub
    'Preparation for connect
    Set objSAPRFC = CreateObject("SAP.Functions.Unicode")
    If objSAPRFC.Connection.Logon(0, False) <> True Then
        Logon = vbCancel
        Exit Function
    End If
'    If objSAPRFC.Connection.LogOn(0, True) <> True Then
'        LogOn = vbCancel
'        Exit Function
'    End If
    strSAPid = objSAPRFC.Connection.System
    Logon = vbOK
End Function
Function LogOnWith(ByVal strSAPsys As String, _
                              ByVal strSAPclient As String, _
                              ByVal strSAPuser As String, _
                              ByVal strSAPpwd As String) As Long
    LogOnWith = vbCancel
    On Error Resume Next
    If objSAPRFC.Connection.IsConnected = 1 Then ' use existed connection
        If Err = 0 Then
            LogOnWith = MsgBox("Already logged on to " & objSAPRFC.Connection.systemid & Chr(13) & "Use current LogOnWith?", vbYesNo)
        Else
            LogOnWith = vbNo
        End If
        On Error GoTo 0
        If LogOnWith = vbYes Then
            LogOnWith = vbOK
            strSAPid = objSAPRFC.Connection.System
            Exit Function
        ElseIf LogOnWith = vbCancel Then
            Exit Function
        End If
    End If
    'SAP Connenction
    Set objSAPRFC = Nothing
    'Preparation for connect
    Set objSAPRFC = CreateObject("SAP.Functions.Unicode")
    If objSAPRFC.Connection.Logon(0, True) <> True Then
        LogOnWith = vbCancel
        Exit Function
    End If
    strSAPid = objSAPRFC.Connection.System
    LogOnWith = vbOK
End Function
Function LogOff() As Long
    'SAP Disconnection
    On Error GoTo EXITLOGOFF
    objSAPRFC.Connection.LogOff
    Set objSAPRFC = Nothing
EXITLOGOFF:
End Function
' <*--------------------------------------------------------------------------------------
' SAP RFC functional Modules
' Sturcture:
' ----------------------------------------------------------------------------------------
' -Function 'FUNCTIONAL MODULE NAME' (IMPORTED PARAMETER(S), [OPTIONAL] EXPORTED PARAMETER)
' --- OBJECT : FUNCTIONAL MODULE
' --- OBJECT : FUNCTIONAL MODULE IMPORTED PARAMETER(S)
' --- OBJECT : FUNCTIONAL MODULE EXPORTED PARAMETER(S)
' ----------------------------------------------------------------------------------------
Function GetBOM(EstrBOMname As String, _
                EstrBOMPlant As String, _
                EstrBOMusage As String, _
                Optional EStpo As Object, _
                Optional EStko As Object, _
                Optional EDepData As Object, _
                Optional EDepOrder As Object, _
                Optional EDepSrc As Object _
                ) As Long 'Read BOM Data
    Dim objBAPI_BOM As Object   'RFC object
    Dim objMaterial As Object   'BOM material number
    Dim objPlant As Object      'Plant where material stores
    Dim objBomUsage As Object   'BOM Usage
    GetBOM = vbCancel
    Set objBAPI_BOM = objSAPRFC.Add("CSAP_MAT_BOM_READ") 'API modules for BOM: Read data
    Set objMaterial = objBAPI_BOM.exports("MATERIAL")
        objMaterial.Value = UCase(EstrBOMname)  'BOM material name
    Set objPlant = objBAPI_BOM.exports("PLANT")
        objPlant.Value = UCase(EstrBOMPlant)    'Plant where material stores
    Set objBomUsage = objBAPI_BOM.exports("BOM_USAGE")
        objBomUsage.Value = UCase(EstrBOMusage) ' Always "K" now
    Set EStpo = objBAPI_BOM.TABLES("T_STPO") 'BOM Item data
        EStpo.FreeTable
    Set EStko = objBAPI_BOM.TABLES("T_STKO") 'BOM Header
        EStko.FreeTable
    Set EDepData = objBAPI_BOM.TABLES("T_DEP_DATA") 'Basic Data and Identifiers of Dependency
        EDepData.FreeTable
    Set EDepOrder = objBAPI_BOM.TABLES("T_DEP_ORDER") 'Sort Sequence for Object Dependencies
        EDepOrder.FreeTable
    Set EDepSrc = objBAPI_BOM.TABLES("T_DEP_SOURCE") 'Source Code and Identifiers of Object Dependencies
        EDepSrc.FreeTable
    If objBAPI_BOM.Call = False Then
        MsgBox "Fail to get BOM: " & EstrBOMname
        Exit Function
    End If
    GetBOM = vbOK
End Function 'CSAP_MAT_BOM_READ
Function GetProfile(EstrConfMat As String, _
                    Optional EAttr As Object, _
                    Optional EDepDescr As Object, _
                    Optional EDepData As Object, _
                    Optional EDepOrder As Object, _
                    Optional EDepSrc As Object _
                    ) As Long    'Read Configuration Profile Data
    Dim objBAPI_Profile As Object   'RFC object
    Dim objObjectType As Object     'object type, material or network or something else
    Dim objObjectIDtable As Object  'object id to what RFC would get
    GetProfile = vbCancel
    Set objBAPI_Profile = objSAPRFC.Add("CARD_CON_PROFILE_READ") 'API modules for Profile: Read data
    Set objObjectIDtable = objBAPI_Profile.TABLES("CON_OBJECT_KEY")
        objObjectIDtable.Rows.Add 'imported user input
            objObjectIDtable(1, "KEY_FELD") = "MATNR" 'data type, 'MATNR' for material number
            objObjectIDtable(1, "KPARA_VALU") = UCase(EstrConfMat) 'Material number
    Set objObjectType = objBAPI_Profile.exports("OBJECT_TYPE")
        objObjectType.Value = "MARA"    ' 'MARA' looking for configuration profile of material but not network or something else
    Set EAttr = objBAPI_Profile.TABLES("CON_PRO_ATTRIBUTES") 'Attributes of Profile 'profile/design name included
        EAttr.FreeTable
    Set EDepDescr = objBAPI_Profile.TABLES("CON_PRO_DEPENDENCY_DESCR") 'Profile dependency desctription
        EDepDescr.FreeTable
    Set EDepData = objBAPI_Profile.TABLES("CON_PRO_DEPENDENCY_DATA") 'Profile dependency basic data
        EDepData.FreeTable
    Set EDepOrder = objBAPI_Profile.TABLES("CON_PRO_DEPENDENCY_ORDER") 'Sort sequence of dependency
        EDepOrder.FreeTable
    Set EDepSrc = objBAPI_Profile.TABLES("CON_PRO_DEPENDENCY_SOURCE") 'Profile dependency source code
        EDepSrc.FreeTable
    If objBAPI_Profile.Call = False Then
        MsgBox "Fail to get Profile: " & EstrConfMat
        Exit Function
    End If
    GetProfile = vbOK
End Function 'CARD_CON_PROFILE_READ
Function GetVCUI(EstrUIname As String, _
                Optional ECharGroups As Object, _
                Optional EChars As Object) As Long  'Read VC UI Data
    Dim objBAPI_VCUI As Object   'RFC object
    Dim objDesignName As Object     'object to collect UI name
    GetVCUI = vbCancel
    Set objBAPI_VCUI = objSAPRFC.Add("BAPI_UI_GETDETAIL")
    Set objDesignName = objBAPI_VCUI.exports("DESIGNNAME")
        objDesignName.Value = EstrUIname
    Set ECharGroups = objBAPI_VCUI.TABLES("CHARGROUPS") 'Characteristics group
        ECharGroups.FreeTable
    Set EChars = objBAPI_VCUI.TABLES("CHARS") 'Characteristics
        EChars.FreeTable
    If objBAPI_VCUI.Call = False Then
        MsgBox "Fail to get UI " & EstrUIname
        Exit Function
    End If
    GetVCUI = vbOK
End Function 'BAPI_UI_GETDETAIL
Function SetVCUI(EstrUIname As String, _
                Optional ECharGroups As Object, _
                Optional EChars As Object) As Long  'Read VC UI Data
    'todo xxx
    Dim objBAPI_VCUI As Object   'RFC object
    Dim objDesignName As Object     'object to collect UI name
    GetVCUI = vbCancel
    Set objBAPI_VCUI = objSAPRFC.Add("BAPI_UI_GETDETAIL")
    Set objDesignName = objBAPI_VCUI.exports("DESIGNNAME")
        objDesignName.Value = EstrUIname
    Set ECharGroups = objBAPI_VCUI.TABLES("CHARGROUPS") 'Characteristics group
        ECharGroups.FreeTable
    Set EChars = objBAPI_VCUI.TABLES("CHARS") 'Characteristics
        EChars.FreeTable
    If objBAPI_VCUI.Call = False Then
        MsgBox "Fail to get UI " & EstrUIname
        Exit Function
    End If
    GetVCUI = vbOK
End Function 'BAPI_UI_GETDETAIL
Function GetConstraintList(EstrCNet As String, _
                           Optional ECnetCons As Object _
                           ) As Long 'Read Constraints list in constraints net
    Dim objBAPI_CNet As Object  'RFC object
    Dim objCnetName As Object   'constraint net object
    GetConstraintList = vbCancel
    Set objBAPI_CNet = objSAPRFC.Add("CARD_CONSTRAINT_NET_READ")
    Set objCnetName = objBAPI_CNet.exports("CONSTRAINT_NET") 'Constraints net name
        objCnetName.Value = UCase(EstrCNet)
    Set ECnetCons = objBAPI_CNet.TABLES("CONSTRAINTS") 'Constraints data
        ECnetCons.FreeTable
    If objBAPI_CNet.Call = False Then
        MsgBox "Fail to get Constraints Net: " & EstrCNet
        Exit Function
    End If
    GetConstraintList = vbOK
End Function 'CARD_CONSTRAINT_NET_READ
Function GetConstraint(EstrCons As String, _
                       Optional ECnetDepDescr As Object, _
                       Optional ECnetDepSrc As Object _
                       ) As Long 'Read every single Constraints in constraints net
    Dim objBAPI_CNetCons As Object  'RFC object
    Dim objConsName As Object       'constraint object
    GetConstraint = vbCancel
    Set objBAPI_CNetCons = objSAPRFC.Add("CARD_CNET_CONSTRAINT_READ")
    Set objConsName = objBAPI_CNetCons.exports("CONSTRAINT") 'constraint name
        objConsName.Value = UCase(EstrCons)
    Set ECnetDepDescr = objBAPI_CNetCons.TABLES("DESCRIPTION") 'constraint description
        ECnetDepDescr.FreeTable
    Set ECnetDepSrc = objBAPI_CNetCons.TABLES("SOURCE") 'constraint source code
        ECnetDepSrc.FreeTable
    If objBAPI_CNetCons.Call = False Then
        MsgBox "Fail to get Constraint: " & EstrCons
        Exit Function
    End If
    GetConstraint = vbOK
End Function 'CARD_CNET_CONSTRAINT_READ
Function GetDependency(EstrDep As String, _
                       Optional EDepSrc As Object _
                       ) As Long  'Read Single Dependency source code, can be used to get constraint data as well
    Dim objBAPI_DEP As Object       'RFC object
    Dim objDepName As Object        'Dependency object
    Dim objFlagReadSrc As Object    'flag setting for reading source or basic data or something else
    GetDependency = vbCancel
    Set objBAPI_DEP = objSAPRFC.Add("CARD_DEPENDENCY_READ")
    Set objDepName = objBAPI_DEP.exports("DEPENDENCY") 'Dependency name
        objDepName.Value = UCase(EstrDep)
    Set objFlagReadSrc = objBAPI_DEP.exports("FL_WITH_SOURCE") 'Dependency source code
        objFlagReadSrc.Value = "X"
    Set EDepSrc = objBAPI_DEP.TABLES("SOURCE")
        EDepSrc.FreeTable
    If objBAPI_DEP.Call = False Then
        MsgBox "Fail to get Dependency: " & EstrDep
        Exit Function
    End If
    GetDependency = vbOK
End Function 'CARD_DEPENDENCY_READ
Function GetClassChar(EstrClassNR As String, _
                      Optional EClassChar As Object, _
                      Optional EClassCharValue As Object _
                      ) As Long 'get characteristics via class name
    Dim objBAPI_Class As Object 'class RFC object
    Dim objClassNR As Object    'class name
    Dim objClassType As Object  'class type
    GetClassChar = vbCancel
    Set objBAPI_Class = objSAPRFC.Add("BAPI_CLASS_GETDETAIL")
    Set objClassNR = objBAPI_Class.exports("CLASSNUM") 'class name
        objClassNR.Value = UCase(EstrClassNR)
    Set objClassType = objBAPI_Class.exports("CLASSTYPE")
        objClassType.Value = "000" 'Always now
    Set EClassChar = objBAPI_Class.TABLES("CLASSCHARACTERISTICS") 'characteristics data
        EClassChar.FreeTable
    Set EClassCharValue = objBAPI_Class.TABLES("CLASSCHARVALUES") 'char. values data
        EClassCharValue.FreeTable
    If objBAPI_Class.Call = False Then
        MsgBox "Fail to get Class: " & EstrClassNR
        Exit Function
    End If
    GetClassChar = vbOK
End Function 'BAPI_CLASS_GET_CHARACTERISTICS
Function GetClassfiedObjects(EstrClassNR As String, _
                      Optional EAllocationList As Object _
                      ) As Long 'get objects via class name
    Dim objBAPI_ClassifyObj As Object 'class RFC object
    Dim objClassNR As Object    'class name
    GetClassfiedObjects = vbCancel
    Set objBAPI_ClassifyObj = objSAPRFC.Add("BAPI_OBJCL_GETOBJECTS")
        objBAPI_ClassifyObj.exports("CLASSTYPE").Value = "000" 'variant
        objBAPI_ClassifyObj.exports("STATUS").Value = "1" 'class in released status
        objBAPI_ClassifyObj.exports("MAXROWS").Value = "9999" 'Maximum Number of Assignments
    Set objClassNR = objBAPI_ClassifyObj.TABLES("CLASSNUMRANGE") 'class data
        objClassNR.FreeTable
        objClassNR.Rows.Add 'imported user input
            objClassNR(1, "SIGN") = "I" ' '  I - include, E - exclude
            objClassNR(1, "OPTION") = "EQ"  ' EQ - equals to
            objClassNR(1, "LOW") = EstrClassNR 'class name
    Set EAllocationList = objBAPI_ClassifyObj.TABLES("ALLOCLIST") 'char. values data
        EAllocationList.FreeTable
    If objBAPI_ClassifyObj.Call = False Then
        MsgBox "Fail to get allocations of : " & EstrClassNR
        Exit Function
    End If
    GetClassfiedObjects = vbOK
End Function 'BAPI_OBJCL_GETOBJECTS
Function GetClassfiedDetails(EstrClassNR As String, _
                      EStrClassifiedObject As String, _
                      Optional EAllocValueChar As Object _
                      ) As Long 'get objects via class name
    Dim objBAPI_ClassifyDetail As Object 'class RFC object
    Dim objClassNR As Object    'class name
    GetClassfiedDetails = vbCancel
    Set objBAPI_ClassifyDetail = objSAPRFC.Add("BAPI_OBJCL_GETDETAIL")
        objBAPI_ClassifyDetail.exports("OBJECTKEY").Value = EStrClassifiedObject 'classified object, material
        objBAPI_ClassifyDetail.exports("CLASSTYPE").Value = "000" 'variant
        objBAPI_ClassifyDetail.exports("OBJECTTABLE").Value = "MARA" 'material table
        objBAPI_ClassifyDetail.exports("CLASSNUM").Value = EstrClassNR 'class name
    Set EAllocValueChar = objBAPI_ClassifyDetail.TABLES("ALLOCVALUESCHAR") 'char. values data
        EAllocValueChar.FreeTable
    If objBAPI_ClassifyDetail.Call = False Then
        MsgBox "Fail to get allocated characteristic and value of : " & EstrClassNR
        Exit Function
    End If
    GetClassfiedDetails = vbOK
End Function 'BAPI_OBJCL_GETDETAIL
'BAPI_CLASS_GET_CLASSIFICATIONS
Function GetChar(EstrCharName As String, _
                      Optional ECharNum As Object, _
                      Optional ECharStr As Object _
                      ) As Long  'get characteristics via char name
    Dim objBAPI_Char As Object   'char RFC object
    Dim objCharName As Object    'char name
    GetChar = vbCancel
    Set objBAPI_Char = objSAPRFC.Add("BAPI_CHARACT_GETDETAIL")
    Set objCharName = objBAPI_Char.exports("CHARACTNAME") 'Char name
        objCharName.Value = UCase(EstrCharName)
    Set ECharNum = objBAPI_Char.TABLES("CHARACTVALUESNUM") 'characteristics num values
        ECharNum.FreeTable
    Set ECharStr = objBAPI_Char.TABLES("CHARACTVALUESCHAR") 'characteristics string values
        ECharStr.FreeTable
    If objBAPI_Char.Call = False Then
        MsgBox "Fail to get Characteristics: " & EstrCharName
        Exit Function
    End If
    GetChar = vbOK
End Function 'BAPI_CHARACT_GETDETAIL
Function GetClassCharValuePrecondition(EstrClassNR As String, _
                     EstrCharName As String, _
                     EstrCharValue As String, _
                      Optional EClassReturn As Object, _
                      Optional EClassCharAlloc As Object _
                      ) As Long 'get characteristics via class name
    Dim objBAPI_Class As Object 'class RFC object
    Dim objClassNR As Object    'class name
    Dim objClassType As Object  'class type
    Dim objCharName As Object   'Characteristic Name
    Dim objCharValue As Object  'Characteristic Values
    Dim StrFlagGlobalDepListTransfer As Object
    Dim StrFlagLocalDepListTransfer As Object
    GetClassCharValuePrecondition = vbCancel
    Set objBAPI_Class = objSAPRFC.Add("BAPI_CLASS_CHARVALUE_READ_ALLO")
    Set objClassNR = objBAPI_Class.exports("CLASSNUM") 'class name
        objClassNR.Value = UCase(EstrClassNR)
    Set objClassType = objBAPI_Class.exports("CLASSTYPE")
        objClassType.Value = "000" 'Always now
    Set objCharName = objBAPI_Class.exports("CHARACTERISTIC")
        objCharName.Value = UCase(EstrCharName)
    Set objCharValue = objBAPI_Class.exports("CHARACTERISTICVALUE")
        objCharValue.Value = UCase(EstrCharValue)
    Set StrFlagGlobalDepListTransfer = objBAPI_Class.exports("LISTALLGLOBAL")
        StrFlagGlobalDepListTransfer.Value = "X"
'    Set StrFlagLocalDepListTransfer = objBAPI_Class.exports("LISTALLLOCAL")
'        StrFlagLocalDepListTransfer.Value = "X"
'
    Set EClassCharAlloc = objBAPI_Class.TABLES("ALLOCATIONDEP") 'List of Dependencies Found
        EClassCharAlloc.FreeTable
    Set EClassReturn = objBAPI_Class.TABLES("RETURN") 'Return Parameters
        EClassReturn.FreeTable
    If objBAPI_Class.Call = False Then
        MsgBox "Fail to get Class Value's Dep: " & EstrClassNR & "-" & EstrCharName & "-" & EstrCharValue
        Exit Function
    End If
    GetClassCharValuePrecondition = vbOK
End Function 'BAPI_CLASS_CHARVALUE_READ_ALLO
Function GetClassCharPrecondition(EstrClassNR As String, _
                     EstrCharName As String, _
                      Optional EClassReturn As Object, _
                      Optional EClassCharAlloc As Object _
                      ) As Long 'get characteristics via class name
    Dim objBAPI_Class As Object 'class RFC object
    Dim objClassNR As Object    'class name
    Dim objClassType As Object  'class type
    Dim objCharName As Object   'Characteristic Name
    Dim StrFlagGlobalDepListTransfer As Object
    Dim StrFlagLocalDepListTransfer As Object
    GetClassCharPrecondition = vbCancel
    Set objBAPI_Class = objSAPRFC.Add("BAPI_CLASS_CHAR_READ_ALLOC")
    Set objClassNR = objBAPI_Class.exports("CLASSNUM") 'class name
        objClassNR.Value = UCase(EstrClassNR)
    Set objClassType = objBAPI_Class.exports("CLASSTYPE")
        objClassType.Value = "000" 'Always now
    Set objCharName = objBAPI_Class.exports("CHARACTNAME")
        objCharName.Value = UCase(EstrCharName)
    Set StrFlagGlobalDepListTransfer = objBAPI_Class.exports("LISTALLGLOBAL")
        StrFlagGlobalDepListTransfer.Value = "X"
'
'    Set StrFlagLocalDepListTransfer = objBAPI_Class.exports("LISTALLLOCAL")
'        StrFlagLocalDepListTransfer.Value = "X"
    Set EClassReturn = objBAPI_Class.TABLES("RETURN") 'Return Parameters
        EClassReturn.FreeTable
    Set EClassCharAlloc = objBAPI_Class.TABLES("ALLOCATIONDEP") 'List of Dependencies Found
        EClassCharAlloc.FreeTable
    If objBAPI_Class.Call = False Then
        MsgBox "Fail to get Class Char's Dep: " & EstrClassNR & "-" & EstrCharName
        Exit Function
    End If
    GetClassCharPrecondition = vbOK
End Function 'BAPI_CLASS_CHAR_READ_ALLOC
Function GetClassDep(EstrClassNR As String, _
                      Optional EClassCharAlloc As Object _
                      ) As Long 'get characteristics via class name
    Dim objBAPI_Class As Object 'class RFC object
    Dim objClassNR As Object    'class name
    Dim objClassType As Object  'class type
'    Dim objCharName As Object   'Characteristic Name
    Dim idtListFound As Object
    GetClassDep = vbCancel
    Set objBAPI_Class = objSAPRFC.Add("BAPI_CLASS_READ_ALLOC")
    Set objClassNR = objBAPI_Class.exports("CLASSNUM") 'class name
        objClassNR.Value = UCase(EstrClassNR)
    Set objClassType = objBAPI_Class.exports("CLASSTYPE")
        objClassType.Value = "000" 'Always now
'    Set objCharName = objBAPI_Class.exports("CHARACTNAME")
'        objCharName.Value = UCase(EstrCharName)
    Set idtListFound = objBAPI_Class.exports("LISTALLGLOBAL")
        idtListFound.Value = "X"
    Set EClassCharAlloc = objBAPI_Class.TABLES("ALLOCATIONDEP") 'List of Dependencies Found
        EClassCharAlloc.FreeTable
    If objBAPI_Class.Call = False Then
        MsgBox "Fail to get Class Dep: " & EstrClassNR
        Exit Function
    End If
    GetClassDep = vbOK
End Function 'BAPI_CLASS_CHAR_READ_ALLOC
Function GetVariantTable(EstrVTAB As String, _
                Optional EVTabStructure As Object, _
                Optional EVTabEntries As Object _
                ) As Long 'Read Variant Table data
    Dim objRFC_VAR_TAB_Struc As Object 'RFC object structure
    Dim objRFC_VAR_TAB_Data As Object 'RFC object data
    Dim objVAR_TAB As Object   'Variant table name
    GetVariantTable = vbCancel
    Set objRFC_VAR_TAB_Struc = objSAPRFC.Add("CARD_TABLE_READ_STRUCTURE") 'API modules for Variant Table, data
    Set objVAR_TAB = objRFC_VAR_TAB_Struc.exports("VAR_TAB")
        objVAR_TAB.Value = UCase(EstrVTAB)
    Set EVTabStructure = objRFC_VAR_TAB_Struc.TABLES("CHARACTERISTICS")
        EVTabStructure.FreeTable
    If objRFC_VAR_TAB_Struc.Call = False Then
        MsgBox "Fail to get Variant Table Structure" & EstrVTAB
        Exit Function
    End If
    Set objRFC_VAR_TAB_Data = objSAPRFC.Add("CARD_TABLE_READ_ENTRIES") 'API modules for Variant Table, data
    Set objVAR_TAB = objRFC_VAR_TAB_Data.exports("VAR_TABLE")
        objVAR_TAB.Value = UCase(EstrVTAB)
    Set EVTabEntries = objRFC_VAR_TAB_Data.TABLES("VAR_TAB_ENTRIES")
        EVTabEntries.FreeTable
    If objRFC_VAR_TAB_Data.Call = False Then
        MsgBox "Fail to get Variant Table data" & EstrVTAB
        Exit Function
    End If
    GetVariantTable = vbOK
End Function 'CARD_TABLE_READ_STRUCTURE, CARD_TABLE_READ_ENTRIES
' -----------------------------------
' SAP RFC functional Modules
' --------------------------------------------------------------------------------------*>