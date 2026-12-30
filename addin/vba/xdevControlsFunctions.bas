Attribute VB_Name = "xdevControlsFunctions"
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
' Licensed under the MapeXlsm License 1.1
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Module name   :   xdevCodeFunctions
' Purpose       :   controls handling helpers
' Depends on    :   gpcDictionary
'
'------------------------------------------------------------------------------

Option Explicit

Private c As Collection
Private n As Integer


'--------------------------------------
' Methods
'--------------------------------------

'----------------------------------------------------------
'-- Purpose       : DEV : dumps every control of ufFormatting2 onto the active sheet, pages
'                   included, with the container each one sits in
'-- Prerequisites : the form is LOADED - dynamic controls (threshold rows, cloned level
'                   pages) exist only once built, so open it and land on the page to inspect.
'                   The active sheet must NOT be a MapeXlsm sheet : the dump starts at A1
'-- Invoked       : manually
'-- Args          : none
'----------------------------------------------------------
Public Sub xdevListFormattingControls()

    Dim dct As gpcDictionary
    Dim c   As Collection
    Dim av() As Variant
    Dim v   As Variant
    Dim i   As Long

    Set dct = New gpcDictionary
    Set c = New Collection
    xdevDumpFormControls ufFormatting2.Controls, dct, c
    If c.Count = 0 Then Debug.Print "!! no control - is the form loaded ?": Exit Sub

    '-- one array, one write : never a cell at a time
    ReDim av(1 To c.Count + 1, 1 To 4)
    av(1, 1) = "Type": av(1, 2) = "Name": av(1, 3) = "Container": av(1, 4) = "Caption"
    i = 1
    For Each v In c
        i = i + 1
        av(i, 1) = v(0): av(i, 2) = v(1): av(i, 3) = v(2): av(i, 4) = v(3)
    Next

    With ActiveSheet
        .Range("A1").Resize(UBound(av, 1), UBound(av, 2)).Value = av
        .Rows(1).Font.Bold = True
        .Columns("A:D").AutoFit
    End With
    Debug.Print "-- " & c.Count & " controls written on " & ActiveSheet.Name

End Sub


'----------------------------------------------------------
'-- Purpose       : DEV : recursive helper of xdevListFormattingControls
'-- Prerequisites : none
'-- Invoked       : Me>xdevListFormattingControls
'-- Args          : oCtrls - a Controls collection ; dct - names already collected ;
'                   c - accumulator, one Array(type, name, container, caption) per control
'-- N.B           : only PAGES are descended into : a Controls collection is flat for the
'                   other containers, so the dictionary is what prevents duplicates
'----------------------------------------------------------
Private Sub xdevDumpFormControls(ByRef oCtrls As Object, ByRef dct As gpcDictionary, ByRef c As Collection)

    Dim oCtrl As MSForms.control
    Dim oPage As MSForms.Page

    For Each oCtrl In oCtrls
        If Not dct.Exists(oCtrl.Name) Then
            dct(oCtrl.Name) = vbNullString
            c.Add Array(TypeName(oCtrl), oCtrl.Name, oCtrl.Parent.Name, vbNullString)
        End If
        If TypeOf oCtrl Is MSForms.MultiPage Then
            For Each oPage In oCtrl.Pages
                c.Add Array("Page", oPage.Name, oCtrl.Name, oPage.Caption)
                xdevDumpFormControls oPage.Controls, dct, c
            Next
        End If
    Next

End Sub

'----------------------------------------------------------
'-- Purpose       : DEV : lists the controls whose name does NOT carry the five segments
'                   CopyControls requires - Type_Function_Level_DShpType_Serial
'-- Prerequisites : the form is loaded
'-- Invoked       : by hand, from the Immediate window
'-- Args          : oCtrls - a Controls collection (start with ufFormatting2.Controls)
'----------------------------------------------------------
Public Sub xdevCheckControlNames(ByRef oCtrls As Object)

    Dim oCtrl As MSForms.control
    Dim oPage As MSForms.Page
    Dim sSep  As String

    sSep = ThisWorkbook.PROJECTSTRINGSPLITTER

    For Each oCtrl In oCtrls
        If UBound(Split(oCtrl.Name, sSep)) <> 4 Then _
            Debug.Print "!! " & Left$(oCtrl.Name & Space$(40), 40) & _
                        UBound(Split(oCtrl.Name, sSep)) + 1 & " segments  (in " & _
                        oCtrl.Parent.Name & ")"
        If TypeOf oCtrl Is MSForms.MultiPage Then
            For Each oPage In oCtrl.Pages
                If UBound(Split(oPage.Name, sSep)) <> 4 Then _
                    Debug.Print "!! PAGE " & oPage.Name
                xdevCheckControlNames oPage.Controls
            Next
        End If
    Next

End Sub


'----------------------------------------------------------
'-- Purpose       : Lists into the active sheet the controls of ufFormatting2 : the pages of a
'                   multipage with their captions, every other control with its own
'-- Prerequisites : none
'-- Invoked       : -
'-- Args          : none
'----------------------------------------------------------
Private Sub ListControls()

Dim obj As Object
Dim cControl As control, p As control
Dim sPrefixOld As String, sPrefixNew As String, sSuffix As String
Dim n As Long

    n = 1 '0000

    For Each obj In ThisWorkbook.VBProject.VBComponents
        If obj.Type = 3 And obj.Name = "ufFormatting2" Then '3 = vbext_ct_MSForm
            For Each cControl In obj.Designer.Controls
                If cControl.Name Like "CMlt" & "*" Then
                    For Each p In cControl.Pages
                        Cells(n + 1, 1) = cControl.Name
                        Cells(n + 1, 2) = p.Name
                        Cells(n + 1, 3) = p.Caption
'                        Cells(n + 1, 1) = cControl.Name
'                        On Error Resume Next
'                        Cells(n + 1, 2) = cControl.Caption
'                        On Error GoTo 0
                        n = n + 1
                    Next
                Else
                        'Cells(n + 1, 1) = obj.Name
                        Cells(n + 1, 1) = cControl.Name
                        On Error Resume Next
                        Cells(n + 1, 2) = cControl.Caption
                        On Error GoTo 0
                        n = n + 1
                End If
            Next
        Exit For
        End If
    Next obj

End Sub


'----------------------------------------------------------
'-- Purpose       : Counts the control dispatchers still registered, and how many of them are
'                   advised on a DESTROYED control
'-- Prerequisites : ufDataChoice is loaded and registered on the active map
'-- Invoked       : xdevSmokeTest>SmokeModifyRepresentation
'-- N.B           : touching a member of a destroyed MSForms control raises RPC_E_SERVER_DIED
'                   (-2147418105). That is the whole test : a dispatcher that raises is one
'                   whose control was removed without its registration being dropped
'----------------------------------------------------------
Public Sub SmokeDumpMxControls(ByVal sWhen As String)

Dim cMxCtrls As Collection
Dim mxCtrl   As mxUfCtrlEventsDispatcher
Dim sName    As String
Dim lTotal   As Long, lDead As Long

'-- Reachability tested FIRST and separately : an On Error Resume Next around the whole probe
'   turns "could not reach the collection" into a perfectly plausible "0 registered"
    If ThisWorkbook.Maps.ActiveMap Is Nothing Then
        Debug.Print "-- MxControls " & sWhen & " : no active map"
        Exit Sub
    End If

    On Error Resume Next
    Set cMxCtrls = ThisWorkbook.Maps.ActiveMap.UForms("ufDataChoice").UserFormMxControls
    On Error GoTo 0
    If cMxCtrls Is Nothing Then
        Debug.Print "-- MxControls " & sWhen & " : ufDataChoice not registered on the map"
        Exit Sub
    End If

    For Each mxCtrl In cMxCtrls
        lTotal = lTotal + 1
        On Error Resume Next
        Err.Clear
        sName = mxCtrl.CurrentControl.Name
        If Err.Number <> 0 Then lDead = lDead + 1
        On Error GoTo 0
    Next

    Debug.Print "-- MxControls " & sWhen & " : " & lTotal & " registered, " & lDead & " on destroyed controls"

End Sub

'Private Sub LaunchCopyControls()
'
'Dim vbc As VBComponent
'Dim oAllUfControls As Controls
'Dim i As Integer
'Dim sTargetType As String, sTargetType2 As String
'
'    Set vbc = ThisWorkbook.VBProject.VBComponents("ufFormatting2")
'    Set oAllUfControls = vbc.Designer.Controls
'    sTargetType = "sctLbl_TMP"
'    sTargetType2 = "sctLbl_TMP"
'
'
''    Dim p As MultiPage
''    Set p = oAllUfControls("CMltpg_Objects_6_" & sTargetType)
''    p.Pages.Add "ClPage_Objects_6_" & sTargetType, "All objects", 1
'
'    CopyControls _
'        oAllUfControls, _
'        oAllUfControls("CMltpg_Actions_6_autLbl_TMP").Pages("ClPage_SetWdth_6_autLbl_TMP"), _
'        oAllUfControls("CMltpg_Actions_6_" & sTargetType2).Pages("ClPage_SetWdth_6_" & sTargetType), _
'        sTargetType
'
'
''    For i = 1 To 4
''        CopyControls _
''        oAllUfControls, _
''        oAllUfControls("CMltpg_AllLvls_A_sctClrs").Pages(0), _
''        oAllUfControls("CMltpg_AllLvls_A_sctClrs").Pages(6), _
''        "sctClrs", 6
''    Next i
'
'
'End Sub
'

'----------------------------------------------------------
'-- Purpose       : Copies the controls of a form into a target container, deriving each target name
'                   from the source name, the target data type and, when given, the target level
'-- Prerequisites : none
'-- Invoked       : -
'-- Args          : oAllUfControls      - the form controls
'                   o                   - the source container
'                   oTargetControlsRoot - the target container
'                   sTargetDataType     - the target data type
'                   sTargetLevel        - the target level
'----------------------------------------------------------
Private Sub CopyControls( _
    ByRef oAllUfControls As Object, _
    ByRef o As Object, _
    ByRef oTargetControlsRoot As Object, _
    ByVal sTargetDataType As String, _
    Optional ByVal sTargetLevel As Variant)

Dim aCtl()
Dim oTargetCtl As control
Dim oCtls As Controls
Dim aTmp() As String
Dim aTmp2() As String, aTmp3() As String

Dim sSrcCtlName As String, sSrcCtlParentName As String, sSrcCtlUfLvl As String
Dim sSrcCtlType As String, sSrcCtlFunction As String, sSrcCtlLvl As String, sSrcCtlDataType As String
Dim sSrcCtlParentType As String, sSrcCtlParentFunction As String, sSrcCtlParentLvl As String, sSrcCtlParentDataType As String
Dim sSrcCtlPrefix As String, sSrcCtlParentPrefix As String
Dim sSrcCtlDataTypeRadix As String, sSrcCtlDataTypeSerial As String

Dim sTargetCtlName As String, sTargetCtlParentName As String
Dim sTargetCtlLvl As String, sTargetCtlParentLvl As String
Dim sTargetCtlDataTypeRadix As String, sTargetCtlDataTypeSerial As String

Dim i As Long, j As Long

Dim oSourceContainer As Controls
Dim oTargetContainer As Object


    Set c = New Collection

    Set oTargetContainer = oTargetControlsRoot

    Set oCtls = o.Controls
    aCtl = GetControlsBylevel(o)
    For i = LBound(aCtl) To UBound(aCtl)

        aTmp = Split(aCtl(i), ".")
        sSrcCtlUfLvl = aTmp(0)
        sSrcCtlName = aTmp(1)
        sSrcCtlParentName = aTmp(2)

        aTmp2 = Split(sSrcCtlName, "_")
        sSrcCtlType = aTmp2(0)
        sSrcCtlFunction = aTmp2(1)
        sSrcCtlLvl = aTmp2(2)
        sSrcCtlDataType = aTmp2(3) & "_" & aTmp2(4)
        sSrcCtlPrefix = Left(sSrcCtlName, Len(sSrcCtlName) - Len(sSrcCtlDataType) - Len(sSrcCtlLvl) - 1)
        sSrcCtlDataTypeRadix = Left(sSrcCtlDataType, Len(sSrcCtlDataType) - 4)
        sSrcCtlDataTypeSerial = Right(sSrcCtlDataType, 4)

        aTmp3 = Split(sSrcCtlParentName, "_")
        sSrcCtlParentType = aTmp3(0)
        sSrcCtlParentFunction = aTmp3(1)
        sSrcCtlParentLvl = aTmp3(2)
        sSrcCtlParentPrefix = Left(sSrcCtlParentName, Len(sSrcCtlParentName) - Len(sSrcCtlDataType) - Len(sSrcCtlLvl) - 1)

        If Not IsMissing(sTargetLevel) Then
            sTargetCtlLvl = sTargetLevel
            sTargetCtlParentLvl = sTargetLevel
        Else
            sTargetCtlLvl = sSrcCtlLvl
            sTargetCtlParentLvl = sSrcCtlParentLvl
        End If


        sTargetCtlDataTypeRadix = Left(sTargetDataType, Len(sTargetDataType) - 4)
        sTargetCtlDataTypeSerial = Right(sTargetDataType, 4)
        sTargetCtlName = sSrcCtlPrefix & sTargetCtlLvl & "_" & sTargetCtlDataTypeRadix & sTargetCtlDataTypeSerial


        If sSrcCtlType <> "ClPage" Then

            sTargetCtlParentName = sSrcCtlParentPrefix & sTargetCtlParentLvl & "_" & sTargetCtlDataTypeRadix & sTargetCtlDataTypeSerial

            If oTargetContainer.Name = sTargetCtlParentName Then
            Else
                If sSrcCtlParentType = "ClPage" Then
                    For j = 0 To oAllUfControls(c(sTargetCtlParentName)).Pages.Count - 1
                        If oAllUfControls(c(sTargetCtlParentName)).Pages(j).Name = sTargetCtlParentName Then
                            Set oTargetContainer = oAllUfControls(c(sTargetCtlParentName)).Pages(j)
                        End If
                    Next
                Else
                    Set oTargetContainer = oAllUfControls(sTargetCtlParentName)
                End If
            End If

            With oTargetContainer

                On Error Resume Next
                Set oTargetCtl = .Item(sTargetCtlName)

                If Err.Number <> 0 Then

                    Err.Clear
                    On Error GoTo 0

                    Set oTargetCtl = .Add("Forms." & TypeName(oCtls(sSrcCtlName)) & ".1", sTargetCtlName)
                    With oTargetCtl

                        .top = oCtls(sSrcCtlName).top
                        .Left = oCtls(sSrcCtlName).Left
                        .Height = oCtls(sSrcCtlName).Height
                        .Width = oCtls(sSrcCtlName).Width
                        .Visible = oCtls(sSrcCtlName).Visible
                        .Enabled = oCtls(sSrcCtlName).Enabled


                        Select Case sSrcCtlType

                            Case "CMltpg"
                                .Style = oCtls(sSrcCtlName).Style
                                .TabOrientation = oCtls(sSrcCtlName).TabOrientation
                                .TabFixedWidth = oCtls(sSrcCtlName).TabFixedWidth
                                Dim iPageCount As Integer
                                iPageCount = oAllUfControls(sSrcCtlName).Pages.Count
                                For j = 1 To .Pages.Count - 1
                                    .Pages.Remove j
                                Next
                                For j = 1 To iPageCount - 1
                                    .Pages.Add
                                Next
                                For j = 0 To iPageCount - 1
                                    .Pages(j).Name = Replace(oAllUfControls(sSrcCtlName).Pages(j).Name, _
                                        sSrcCtlDataType, sTargetDataType)
                                    If Not IsMissing(sTargetLevel) Then
                                        Dim sPageLevel As String
                                        sPageLevel = Right(Left(.Pages(j).Name, Len(.Pages(j).Name) - Len(sSrcCtlDataType) - 1), 1)
                                        .Pages(j).Name = Replace(.Pages(j).Name, sPageLevel, sTargetLevel)
                                    End If
                                    .Pages(j).Caption = oAllUfControls(sSrcCtlName).Pages(j).Caption
                                    c.Add oTargetCtl.Name, .Pages(j).Name
                                Next

                            Case "FrameC", "CmdBtn", "ChkBox", "COptBn"
                                .Caption = oCtls(sSrcCtlName).Caption
                                .TabStop = oCtls(sSrcCtlName).TabStop

                            Case "ChkBox"
                                .TextAlign = fmTextAlignCenter 'octls(sSrcCtlName).TextAlign
                                .TabStop = oCtls(sSrcCtlName).TabStop
                                .Value = oCtls(sSrcCtlName).Value

                            Case "CLabel", "LabelC"
                                .Caption = oCtls(sSrcCtlName).Caption
                                .TextAlign = oCtls(sSrcCtlName).TextAlign
                                '.TabStop = octls(sSrcCtlName).TabStop

                            Case "CSpBtn"
                                .Orientation = oCtls(sSrcCtlName).Orientation
                                .TabStop = oCtls(sSrcCtlName).TabStop

                        End Select

                    End With

                End If

            End With

        End If

    Next i

End Sub

'----------------------------------------------------------
'-- Purpose       :
'-- Prerequisites :
'-- Invoked       : Me>CopyControls
'-- Args          :
'-- Returns       :
'----------------------------------------------------------
Private Function GetControlsBylevel(ByRef o As Object) As Variant

Dim oCtls As Controls
Dim oCtrl As control
Dim aCtl()
Dim m As Long
Dim i As Integer

    If TypeName(o) = "Page" Then c.Add o.Parent.Name, o.Name
    ReDim aCtl(0 To o.Count - 1)
    Set oCtls = o.Controls
    For Each oCtrl In oCtls
        n = 0
        GetLevel oCtrl
        aCtl(m) = IIf(n < 10, "0", "") & n & "." & oCtrl.Name & "." & oCtrl.Parent.Name
        If TypeName(oCtrl) = "MultiPage" Then
            m = m + 1
            ReDim Preserve aCtl(LBound(aCtl) To UBound(aCtl) + oCtrl.Pages.Count)
            For i = 0 To oCtrl.Pages.Count - 1
                aCtl(m) = IIf(n + 1 < 10, "0", "") & n + 1 & "." & oCtrl.Pages(i).Name & "." & oCtrl.Name
                c.Add oCtrl.Name, oCtrl.Pages(i).Name
                m = m + 1
            Next i
        Else
            m = m + 1
        End If
    Next

    GetControlsBylevel = fmodArraysFunctions.Sort(aCtl, LBound(aCtl), UBound(aCtl))
    'Debug
    '[A1].Resize(UBound(aCtl) + 1) = Application.Transpose(aCtl)

End Function

'----------------------------------------------------------
'-- Purpose       : Counts, into the module-level n, the depth of a control in its container chain
'-- Prerequisites : none
'-- Invoked       : Me>GetControlsBylevel
'-- Args          : oCtrl - the control
'-- N.B           : recursive
'----------------------------------------------------------
Private Sub GetLevel(ByRef oCtrl As control)

Dim oCtlParent As control

    On Error Resume Next
    Set oCtlParent = oCtrl.Parent
    On Error GoTo 0
    If Not oCtlParent Is Nothing Then
        GetLevel oCtlParent
        n = n + 1
    End If

End Sub


'
'Private Sub renamecontrolPrefix()
'
'Dim obj As Object
'Dim cControl As control
'Dim tmpcName As String
'Dim sPrefixOld As String, sPrefixNew As String, sInFix As String
'Dim sSuffixNew As String, sSuffixOld As String
'
'Dim p
'
'    sPrefixOld = "CPageDonnees"
'    sPrefixNew = "CPage_Data"
'
'    For Each obj In ActiveWorkbook.VBProject.VBComponents
'        'uncomment if needed: If obj.Type = vbext_ct_MSForm Then
'            For Each cControl In obj.Designer.Controls
'                If cControl.Name Like "CMltpg" & "*" Then
'                    For Each p In cControl.Pages
'                        sInFix = Mid(p.Name, Len(sPrefixOld) + 1)
'                        p.Name = sPrefixNew & sInFix
'                    Next
'                End If
'            Next
'        'End If
'    Next obj
'
'End Sub
'
'Private Sub renamecontrolSuffix()
'
'Dim obj As Object
'Dim oCtrls As Controls
'Dim oCtrl As control
'Dim p
'Dim tmpcName As String
'Dim sUFormName As String
'Dim sPrefix As String
'Dim sSuffixNew As String, sSuffixOld As String
'Dim n As Long
'Dim bRenamePages As Boolean
'
'
'    sUFormName = "ufFormatting2"
'    sSuffixOld = "_AAA"
'    sSuffixNew = "_TMP"
'    bRenamePages = False
'
'    Set oCtrls = ThisWorkbook.VBProject.VBComponents(sUFormName).Designer.Controls( _
'        "CMltpg_AllLvls_A_autLbl_TMP").Pages(1).Controls
'
'    For Each oCtrl In oCtrls
'        If bRenamePages Then
'            If oCtrl.Name Like "CMltpg" & "*" Then
'                For Each p In oCtrl.Pages
'                    If p.Name Like "*" & sSuffixOld Then
'                    sPrefix = Left(p.Name, Len(p.Name) - Len(sSuffixOld))
'                    p.Name = sPrefix & sSuffixNew
'                    n = n + 1
'                    End If
'                Next
'            End If
'        Else
'            If oCtrl.Name Like "*" & sSuffixOld & "*" Then
'                oCtrl.Name = Replace(oCtrl.Name, sSuffixOld, sSuffixNew)
'                n = n + 1
'            End If
'        End If
'    Next
'
'    Debug.Print n & " replacement(s)"
'
'End Sub
'
'Private Sub renamePages()
'
'Dim obj As Object
'Dim cControl As control
'Dim tmpcName As String
'Dim sPrefix As String
'Dim sSuffixNew As String, sSuffixOld As String
'Dim n As Long
'Dim p
'
'    sSuffixOld = "_autLbls"
'    sSuffixNew = "_autLblA"
'
'    For Each obj In ThisWorkbook.VBProject.VBComponents
'        If obj.Type = vbext_ct_MSForm And obj.Name = "ufFormatting2" Then
'            For Each cControl In obj.Designer.Controls
'                If cControl.Name Like "CMltpg" & "*" Then
'                    For Each p In cControl.Pages
'                        If p.Name Like "*" & sSuffixOld Then
'                        sPrefix = Left(p.Name, Len(p.Name) - Len(sSuffixOld))
'                        p.Name = sPrefix & sSuffixNew
'                        n = n + 1
'                        End If
'                    Next
'                End If
'            Next
'        End If
'    Next obj
'    Debug.Print n & " replacement(s)"
'
'End Sub
'
'Private Sub renamecontrolFromList()
'
'Dim obj As Object
'Dim cControl As control
'Dim tmpcName As String
'Dim sPrefixOld As String, sPrefixNew As String, sSuffix As String
'Dim n As Long, i As Integer
'
'Dim oDictnry As Object
'
'    Set oDictnry = New gpcDictionary
'
'    For i = 2 To 1042
'    oDictnry(ActiveSheet.Cells(i, 4).Value) = ActiveSheet.Cells(i, 5).Value
'    Next i
'
'    n = 1
'    For Each obj In ActiveWorkbook.VBProject.VBComponents
'        'If obj.Type = vbext_ct_MSForm And obj.Name = "ufFormatting2" Then
'            For Each cControl In obj.Designer.Controls
'                cControl.Name = oDictnry(cControl.Name)
'                n = n + 1
'            Next
'        'End If
'    Next obj
'
'End Sub
'
'Private Sub renamecontrolinCodeFromList()
'
'Dim vbc As Object 'VBComponent
'Dim cControl As control
'Dim s As String, searched As String
'Dim i As Integer, j As Integer
'Dim iLine As Integer
'Dim Found As String
'Dim sl As Long, EL As Long, sc As Long, EC As Long
'Dim oDictnry As Object
'
'    Set oDictnry = New gpcDictionary
'
'    For i = 2 To 1041 '1042
'    oDictnry(ActiveSheet.Cells(i, 4).Value) = ActiveSheet.Cells(i, 5).Value
'    Next i
'
'    For Each vbc In ActiveWorkbook.VBProject.VBComponents
'        'If vbc.Type = vbext_ct_MSForm And vbc.Name = "ufFormatting2" Then
'            For i = 2 To 100
'                searched = ActiveSheet.Cells(i, 4).Value
'                With vbc.CodeModule
'                    sl = 1
'                    sc = 1
'                    EL = .CountOfLines
'                    EC = 999
'                    Found = True
'                    While Found = True
'                    Found = .Find(searched, sl, sc, EL, EC, True, False, False) 'Target, StartLine, StartColumn, EndLine, EndColumn, WholeWord, MatchCase, PatternSearch
'                    If sl < iLine Then Found = False
'                    If Found = True Then
'                        s = .Lines(sl, 1)
'                        s = Replace(s, searched, oDictnry(searched))
'                        .ReplaceLine sl, s
'                    sl = sl + 1
'                    iLine = sl
'                    End If
'                    Wend
'                End With
'            Next
'        'End If
'    Next vbc
'
'End Sub
'
'Private Sub FindcontrolinCode()
'
'Dim vbc As Object 'VBComponent
'Dim cControl As control
'Dim s As String, searched As String
'Dim i As Integer, j As Integer
'Dim iLine As Integer
'Dim Found As String
'Dim sl As Long, EL As Long, sc As Long, EC As Long
'
'
'    For Each vbc In ActiveWorkbook.VBProject.VBComponents
'        'If vbc.Type = vbext_ct_MSForm And vbc.Name = "ufFormatting2" Then
'                With vbc.CodeModule
'                    sl = 1
'                    sc = 1
'                    EL = .CountOfLines
'                    EC = 999
'                    Found = True
'                    While Found = True
'                    Found = .Find("Me.* ", sl, sc, EL, EC, False, False, True)
'                    If sl < iLine Then Found = False
'                    If Found = True Then
'                        s = Mid(.Lines(sl, 1), sc, EC - sc)
'                        ActiveSheet.Cells(sl, 4).Value = s
'                    sl = sl + 1
'                    iLine = sl
'                    End If
'                    Wend
'                End With
'        'End If
'    Next vbc
'
'End Sub
'
'Private Sub RenameControls()
'
'Dim vbc As VBComponent
'Dim o As Controls
'Dim oCtrl As control
'Dim v
'
'    Set vbc = ThisWorkbook.VBProject.VBComponents("ufFormatting2")
'    Set o = vbc.Designer.Controls
'
'    For Each oCtrl In o
'        'If TypeName(o(oCtrl.Name)) = "MultiPage" And oCtrl.Name = "CMltpg_Objects_6_sctClrs" Then
'        '    For Each v In oCtrl.Pages
'        '        If v.Name Like "*" & "_sctClr1" & "*" Then
'        '            v.Name = Replace(v.Name, "_sctClr1", "_sctClrs")
'        '        End If
'        '    Next
'        'Else
'            If oCtrl.Name Like "*" & "DsplPct" & "*" Then oCtrl.Name = Replace(oCtrl.Name, "DsplPct", "LblPcnt")
'        'End If
'    Next
'
'End Sub
'
'
'Private Sub PrintCaptions()
'
'Dim vbc As VBComponent
'Dim o As Controls
'Dim a()
'Dim oCtrl As control
'Dim v, n
'Dim sCaptn As String
'
'    Set vbc = ThisWorkbook.VBProject.VBComponents("ufFormatting2")
'    Set o = vbc.Designer.Controls
'
'    For Each oCtrl In o
'        ReDim Preserve a(0 To n)
'        On Error Resume Next
'        sCaptn = oCtrl.Caption
'        On Error GoTo 0
'        If Err.Number <> 0 Then sCaptn = ""
'        Err.Clear
'        a(n) = oCtrl.Name & "," & sCaptn
'        n = n + 1
'        sCaptn = ""
'    Next
'
'    [A1].Resize(UBound(a) + 1) = Application.transpose(a)
'
'End Sub
'
'

