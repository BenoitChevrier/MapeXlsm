Attribute VB_Name = "xdevI18nFunctions"
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.0
' Licensed under the MapeXlsm License 1.0
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Module name   :   xdevI18nFunctions
' Purpose       :   i18n auditinng functions
' Depends on    :   mxMapsLocalizer, mxMapIDsHandler, gpcDictionary
'
'------------------------------------------------------------------------------

Option Explicit

'----- Module constants
Const msNOLOCTAG As String = "NoLoc"         'twin of mxMapsLocalizer's private constant
Const msNATIVELANG As String = "1036"        'the language the forms are laid out in
Const msngTOLERANCE As Single = 0.5          'points : a smaller excess does not show
Const msngFRAMEINSET As Single = 12          'points a frame's caption cannot use, both ends
Const msngTABINSET As Single = 12            'points a tab adds around its caption


'--------------------------------------
' Methods
'--------------------------------------

'----------------------------------------------------------
'-- Purpose       : dev : audits the i18n keys the forms derive from their controls' names - the ones
'                   no grep of GetText("...") literals can see. Every form that localizes itself is
'                   read in its designer, never loaded, and walked with the rules of
'                   mxMapsLocalizer>LocalizeForm ; the findings go to a fresh uf_keys_audit sheet of
'                   the active workbook :
'                   MISSING  - a mandatory key that does not exist : LocalizeForm raises there, the
'                              form does not open
'                   ABSENT   - a page caption without a key : allowed, the designer text stays
'                   ORPHAN ? - a title or control key of an audited form that no control derives and
'                              no module quotes : a renamed or deleted control. To check before
'                              purging, never purged on this report alone
'                   DYNAMIC ? - an orphan the form presumably builds at run time : its module adds
'                              controls (.Controls.Add) and quotes the enum member of the key's
'                              function (pe<Function>, e.g. peCatFill for CHKBOX_CATFILL)
'-- Prerequisites : trust access to the VBA project
'-- Invoked       : by hand, immediate window :  xdevAuditFormI18nKeys                  (every form)
'                                                xdevAuditFormI18nKeys "ufFormatting2"  (one form)
'-- Args          : sFormName - optional : the one form to audit ; every form when empty
'-- N.B           : the designer, not a loaded instance : loading runs UserForm_Initialize, and
'                   unloading runs QueryClose, which acts - ufAddNewMapSource deletes the active
'                   sheet, ufMapeXlsmObjects runs its pending action, ufFormatting2 saves the map
'-- N.B           : controls built at run time are not in the designer. A copy keeps the key of its
'                   model as long as it keeps its type and function (GetControlTypeAndFunction drops
'                   level and suffix). A control built from enums (ufReloadShapesAttributes>
'                   BuildSection) has no model : its key shows as DYNAMIC ?, and a MISSING one
'                   cannot be seen at all - LocalizeForm alone raises
'-- N.B           : a form's container name is read in its own code (UfI18nID = peI18N_...) and
'                   turned into its token by mxMapsLocalizer>SetI18nKey itself, through the enum's
'                   value read in mxMapsLocalizer (Me>xdevContainerNames) : no token typed here
'----------------------------------------------------------
Public Sub xdevAuditFormI18nKeys(Optional ByVal sFormName As String = vbNullString)

Dim cForms      As Collection
Dim cRows       As Collection
Dim oComp       As Object, oDesigner As Object, oRe As Object, oMs As Object
Dim wsOut       As Worksheet
Dim oLoc        As mxMapsLocalizer
Dim oIDsH       As mxMapIDsHandler
Dim dKeys       As gpcDictionary            'every key of Localized_Strings
Dim dNames      As gpcDictionary            'container-name enum member -> value
Dim dSeen       As gpcDictionary            'controls already walked, per form
Dim dWanted     As gpcDictionary            'keys the form derives, per form
Dim av()        As Variant
Dim vK          As Variant, v As Variant
Dim asTitle()   As String, asCtl() As String, asParts() As String
Dim sSep        As String, sCode As String, sModule As String, sKey As String, sFunction As String
Dim eForm       As peI18N_CONTAINER_NAMES
Dim bBuilds     As Boolean
Dim lMissing    As Long, lAbsent As Long, lOrphans As Long, lDynamic As Long, lForms As Long, i As Long
Const csOUT     As String = "uf_keys_audit"
Const csCALL    As String = "LocalizeForm Me"


    Set oLoc = ThisWorkbook.Maps.MapsLocalizer
    Set oIDsH = New mxMapIDsHandler
    Set dKeys = oLoc.LocalizedStringsTable.RowsHeaders
    Set dNames = xdevContainerNames()
    sSep = ThisWorkbook.PROJECTSTRINGSPLITTER
    Set cRows = New Collection

    Set oRe = CreateObject("VBScript.RegExp")
    oRe.IgnoreCase = True
    oRe.Pattern = "UfI18nID\s*=\s*(peI18N_CONTAINER_NAME_\w+)"

    '---- 1. the code of every module (for the ORPHAN check), and the forms that localize themselves
    '        (component type 3 = vbext_ct_MSForm)
    Set cForms = New Collection
    For Each oComp In ThisWorkbook.VBProject.VBComponents
        With oComp.CodeModule
            If .CountOfLines > 0 Then
                sModule = .Lines(1, .CountOfLines)
                sCode = sCode & vbLf & sModule
                If oComp.Type = 3 And InStr(1, sModule, csCALL, vbTextCompare) > 0 Then
                    If Len(sFormName) = 0 Or StrComp(oComp.Name, sFormName, vbTextCompare) = 0 Then cForms.Add oComp
                End If
            End If
        End With
    Next oComp
    If cForms.Count = 0 Then Err.Raise vbObjectError + 970, "xdevI18nFunctions.xdevAuditFormI18nKeys", _
        "No form that localizes itself" & IIf(Len(sFormName) > 0, " is named " & sFormName, vbNullString)

    '---- 2. each form, in its designer
    For Each oComp In cForms

        '-- its container name, read in its own code ; whether it builds controls at run time
        sModule = oComp.CodeModule.Lines(1, oComp.CodeModule.CountOfLines)
        bBuilds = InStr(1, sModule, ".Controls.Add", vbTextCompare) > 0
        Set oMs = oRe.Execute(sModule)
        If oMs.Count = 0 Then Err.Raise vbObjectError + 971, "xdevI18nFunctions.xdevAuditFormI18nKeys", _
            oComp.Name & " localizes itself but has no UfI18nID = peI18N_CONTAINER_NAME_..."
        If Not dNames.Exists(oMs(0).SubMatches(0)) Then Err.Raise vbObjectError + 972, _
            "xdevI18nFunctions.xdevAuditFormI18nKeys", oComp.Name & " : unknown " & oMs(0).SubMatches(0)
        eForm = dNames(oMs(0).SubMatches(0))

        Set oDesigner = oComp.Designer
        If oDesigner Is Nothing Then Err.Raise vbObjectError + 973, "xdevI18nFunctions.xdevAuditFormI18nKeys", _
            oComp.Name & " : designer not reachable"

        Set dSeen = New gpcDictionary
        Set dWanted = New gpcDictionary

        '-- the title : mandatory, LocalizeForm raises before touching a single control
        sKey = oLoc.SetI18nKey(pei18N_CONTAINER_TYPE_UFM, eForm, peI18N_OBJECT_TYPE_FORM, peI18N_TEXT_TYPE_TITLE, "TITLE")
        dWanted(sKey) = True
        If Not dKeys.Exists(sKey) Then
            cRows.Add Array(oComp.Name, "(title)", "UserForm", sKey, "MISSING", "LocalizeForm raises : the form does not open")
        End If

        xdevAuditControls oDesigner.Controls, oComp.Name, eForm, dKeys, dSeen, dWanted, cRows, oLoc, oIDsH

        '-- ORPHAN ? / DYNAMIC ? : the title and control keys of this form that nothing derives nor
        '   quotes. The tokens come from two derived keys : the title's, and a control caption's
        asTitle = Split(sKey, sSep, 5)
        asCtl = Split(oLoc.SetI18nKey(pei18N_CONTAINER_TYPE_UFM, eForm, peI18N_OBJECT_TYPE_CONTROL, _
                                      peI18N_TEXT_TYPE_CAPTION, "X"), sSep, 5)
        For Each vK In dKeys.Keys
            asParts = Split(CStr(vK), sSep, 5)
            If UBound(asParts) >= 2 Then
                If asParts(0) = asTitle(0) And asParts(1) = asTitle(1) _
                   And (asParts(2) = asTitle(2) Or asParts(2) = asCtl(2)) Then
                    If Not dWanted.Exists(CStr(vK)) Then
                        If InStr(1, sCode, """" & CStr(vK) & """", vbBinaryCompare) = 0 Then
                            '-- the key's text ID is type<sep>FUNCTION : the function after the first separator
                            sFunction = Mid$(asParts(4), InStr(asParts(4), oIDsH.IDsDefaultSeparator) + 1)
                            If bBuilds And InStr(1, sModule, "pe" & sFunction, vbTextCompare) > 0 Then
                                cRows.Add Array(oComp.Name, "-", "-", CStr(vK), "DYNAMIC ?", _
                                                "presumably built at run time : the form adds controls and quotes pe" & sFunction)
                            Else
                                cRows.Add Array(oComp.Name, "-", "-", CStr(vK), "ORPHAN ?", _
                                                "no control derives it, no module quotes it")
                            End If
                        End If
                    End If
                End If
            End If
        Next vK
        lForms = lForms + 1

    Next oComp

    '---- 3. fresh output sheet, one write
    Application.DisplayAlerts = False
    On Error Resume Next: ActiveWorkbook.Worksheets(csOUT).Delete: On Error GoTo 0
    Application.DisplayAlerts = True
    Set wsOut = ActiveWorkbook.Worksheets.Add
    wsOut.Name = csOUT

    ReDim av(1 To cRows.Count + 1, 1 To 6)
    av(1, 1) = "Form": av(1, 2) = "Control": av(1, 3) = "VBA type"
    av(1, 4) = "Key": av(1, 5) = "Status": av(1, 6) = "Note"
    i = 1
    For Each v In cRows
        i = i + 1
        av(i, 1) = v(0): av(i, 2) = v(1): av(i, 3) = v(2): av(i, 4) = v(3): av(i, 5) = v(4): av(i, 6) = v(5)
        Select Case v(4)
            Case "MISSING":   lMissing = lMissing + 1
            Case "ABSENT":    lAbsent = lAbsent + 1
            Case "ORPHAN ?":  lOrphans = lOrphans + 1
            Case "DYNAMIC ?": lDynamic = lDynamic + 1
        End Select
    Next v
    With wsOut
        .Range("A1").Resize(UBound(av, 1), UBound(av, 2)).Value = av
        .Rows(1).Font.Bold = True
        .Columns("A:F").AutoFit
    End With

    MsgBox "Forms keys audit : " & lForms & " form(s)  ->  " & lMissing & " MISSING, " & lAbsent & _
           " ABSENT, " & lOrphans & " ORPHAN ?, " & lDynamic & " DYNAMIC ? (sheet '" & csOUT & "').", vbInformation

End Sub

'----------------------------------------------------------
'-- Purpose       : dev : recursive helper of xdevAuditFormI18nKeys - walks a designer's controls with
'                   the rules of mxMapsLocalizer>LocalizeControls, and records the MISSING and ABSENT
'                   keys, and every key derived (for the ORPHAN check)
'-- Prerequisites : none
'-- Invoked       : Me>xdevAuditFormI18nKeys, Me (recursion)
'-- Args          : oCtrls    - the controls to walk
'                   sForm     - the form's name, for the report
'                   eForm     - the form's container name
'                   dKeys     - every key of Localized_Strings
'                   dSeen     - controls already walked (the flat collection and the recursion overlap)
'                   dWanted   - collects every key derived
'                   cRows     - collects the report rows
'                   oLoc      - the localizer
'                   oIDsH     - an IDs handler
'-- N.B           : twin of mxMapsLocalizer>LocalizeControls, which is delivered code : any change there
'                   is to be carried here. Its rules :
'                   - skipped : Tag "NoLoc" (its private msNOLOCTAG), the CLabel prefix ;
'                   - mandatory caption : Label, CheckBox, CommandButton, OptionButton, ToggleButton,
'                     and Frame - unless the frame's name yields a data-shape label ;
'                   - optional : page captions, every tooltip ;
'                   - recursion into frames and pages
'----------------------------------------------------------
Private Sub xdevAuditControls(ByVal oCtrls As Object, ByVal sForm As String, _
                              ByVal eForm As peI18N_CONTAINER_NAMES, ByVal dKeys As gpcDictionary, _
                              ByVal dSeen As gpcDictionary, ByVal dWanted As gpcDictionary, _
                              ByVal cRows As Collection, ByVal oLoc As mxMapsLocalizer, _
                              ByVal oIDsH As mxMapIDsHandler)


Dim oCtrl   As MSForms.control
Dim oPage   As MSForms.Page
Dim sKey    As String, sTAF As String

    For Each oCtrl In oCtrls

        If dSeen.Exists(oCtrl.Name) Then GoTo NextControl
        dSeen.Add oCtrl.Name, True
        If oCtrl.Tag = msNOLOCTAG Then GoTo NextControl
        If oIDsH.HasControlPrefix(oCtrl.Name, peCLabel) Then GoTo NextControl

        sTAF = oIDsH.GetControlTypeAndFunction(oCtrl.Name)

        Select Case TypeName(oCtrl)

            Case "Frame"
                sKey = oLoc.SetI18nKey(pei18N_CONTAINER_TYPE_UFM, eForm, peI18N_OBJECT_TYPE_CONTROL, peI18N_TEXT_TYPE_CAPTION, sTAF)
                dWanted(sKey) = True
                If Not dKeys.Exists(sKey) Then
                    If Len(oIDsH.GetLabelFromSuffix(oIDsH.GetDataShapeTypeFromID(oCtrl.Name))) = 0 Then _
                        cRows.Add Array(sForm, oCtrl.Name, "Frame", sKey, "MISSING", "LocalizeForm raises : the form does not open")
                End If
                xdevAuditControls oCtrl.Controls, sForm, eForm, dKeys, dSeen, dWanted, cRows, oLoc, oIDsH

            Case "Label", "CheckBox", "CommandButton", "OptionButton", "ToggleButton"
                sKey = oLoc.SetI18nKey(pei18N_CONTAINER_TYPE_UFM, eForm, peI18N_OBJECT_TYPE_CONTROL, peI18N_TEXT_TYPE_CAPTION, sTAF)
                dWanted(sKey) = True
                If Not dKeys.Exists(sKey) Then _
                    cRows.Add Array(sForm, oCtrl.Name, TypeName(oCtrl), sKey, "MISSING", "LocalizeForm raises : the form does not open")

            Case "MultiPage"
                For Each oPage In oCtrl.Pages
                    sKey = oLoc.SetI18nKey(pei18N_CONTAINER_TYPE_UFM, eForm, peI18N_OBJECT_TYPE_CONTROL, _
                                           peI18N_TEXT_TYPE_CAPTION, oIDsH.GetControlTypeAndFunction(oPage.Name))
                    dWanted(sKey) = True
                    If Not dKeys.Exists(sKey) Then _
                        cRows.Add Array(sForm, oPage.Name, "Page", sKey, "ABSENT", "allowed : the designer caption stays")
                    xdevAuditControls oPage.Controls, sForm, eForm, dKeys, dSeen, dWanted, cRows, oLoc, oIDsH
                Next oPage

        End Select

        '-- tooltip : optional for every type ; derived all the same, for the ORPHAN check
        dWanted(oLoc.SetI18nKey(pei18N_CONTAINER_TYPE_UFM, eForm, peI18N_OBJECT_TYPE_CONTROL, peI18N_TEXT_TYPE_TOOLTIP, sTAF)) = True

NextControl:
    Next oCtrl

End Sub

'----------------------------------------------------------
'-- Purpose       : dev : lists the controls whose text does not fit, in one language of Localized_Strings.
'                   Every form that localizes itself is read in its designer, never loaded ; each text is
'                   set in a scratch control of the same type, font and width, sized by AutoSize. The
'                   findings go to a fresh uf_overflow_<language> sheet of the active workbook :
'                   OVERFLOW          - the text does not fit, the native one does
'                   WORSE THAN NATIVE - neither fits, and this one asks for more
'                   AS NATIVE         - neither fits, and this one asks for no more
'-- Prerequisites : trust access to the VBA project ; the language is a column of Localized_Strings
'-- Invoked       : by hand, immediate window :  xdevAuditUiOverflow "1031"
'                                                xdevAuditUiOverflow "1031", "ufFormatting2"
'-- Args          : sLang     - the language to measure
'                   sFormName - optional : the one form to measure ; every form when empty
'-- N.B           : adds a throwaway UserForm to the project and removes it, even on error
'-- N.B           : captions only. Tooltips, list values and messages have no fixed width, and a control
'                   built at run time is not in the designer : both are read on screen
'----------------------------------------------------------
Public Sub xdevAuditUiOverflow(ByVal sLang As String, Optional ByVal sFormName As String = vbNullString)

    On Error GoTo ErrH:

Const ciVBEXT_CT_MSFORM As Long = 3
Const csOUT             As String = "uf_overflow_"

Dim cForms      As Collection
Dim cRows       As Collection
Dim oComp       As Object
Dim oScratch    As Object
Dim oRe         As Object
Dim oMs         As Object
Dim oLoc        As mxMapsLocalizer
Dim dNames      As gpcDictionary
Dim dRulers     As gpcDictionary            'control type -> its scratch control
Dim dSeen       As gpcDictionary
Dim wsOut       As Worksheet
Dim av()        As Variant
Dim vForm       As Variant
Dim vRow        As Variant
Dim lMeasured   As Long
Dim lOver       As Long
Dim lErrN       As Long
Dim sErrDesc    As String
Dim i           As Long
Dim j           As Long

    Set oLoc = ThisWorkbook.Maps.MapsLocalizer
    If Not oLoc.LocalizedStringsTable.ContainsList(sLang) Then _
        Err.Raise vbObjectError + 976, "xdevI18nFunctions.xdevAuditUiOverflow", _
            "Localized_Strings has no column '" & sLang & "'"

'---- 1. the forms that localize themselves, listed before the scratch form joins the project
    Set dNames = xdevContainerNames()
    Set cForms = New Collection
    Set oRe = CreateObject("VBScript.RegExp")
    oRe.IgnoreCase = True
    oRe.Pattern = "UfI18nID\s*=\s*(peI18N_CONTAINER_NAME_\w+)"
    For Each oComp In ThisWorkbook.VBProject.VBComponents
        If oComp.Type = ciVBEXT_CT_MSFORM And (Len(sFormName) = 0 Or StrComp(oComp.Name, sFormName, vbTextCompare) = 0) Then
            If oComp.CodeModule.CountOfLines > 0 Then
                Set oMs = oRe.Execute(oComp.CodeModule.Lines(1, oComp.CodeModule.CountOfLines))
                If oMs.Count > 0 Then cForms.Add Array(oComp, dNames(oMs(0).SubMatches(0)))
            End If
        End If
    Next oComp

'---- 2. each form, against the scratch controls
    Set cRows = New Collection
    Set dRulers = New gpcDictionary
    Set oScratch = ThisWorkbook.VBProject.VBComponents.Add(ciVBEXT_CT_MSFORM)
    For Each vForm In cForms
        Set oComp = vForm(0)
        Set dSeen = New gpcDictionary
        xdevMeasureControls oComp.Designer.Controls, oComp.Name, CLng(vForm(1)), sLang, _
                            oScratch.Designer, dRulers, dSeen, cRows, lMeasured
    Next vForm
    Set dRulers = Nothing
    ThisWorkbook.VBProject.VBComponents.Remove oScratch
    Set oScratch = Nothing
    If lMeasured = 0 Then Err.Raise vbObjectError + 977, "xdevI18nFunctions.xdevAuditUiOverflow", _
        "no text measured" & IIf(Len(sFormName) > 0, " : is " & sFormName & " a form that localizes itself ?", vbNullString)

'---- 3. fresh output sheet, one write
    Application.DisplayAlerts = False
    On Error Resume Next
    ActiveWorkbook.Worksheets(csOUT & sLang).Delete
    On Error GoTo ErrH:
    Application.DisplayAlerts = True
    Set wsOut = ActiveWorkbook.Worksheets.Add
    wsOut.Name = csOUT & sLang

    ReDim av(1 To cRows.Count + 1, 1 To 12)
    vRow = Array("Form", "Control", "VBA type", "Key", "Text", "Native text", "Needed width", "Available width", _
                 "Needed height", "Available height", "Native width", "Status")
    For j = 0 To 11
        av(1, j + 1) = vRow(j)
    Next j
    i = 1
    For Each vRow In cRows
        i = i + 1
        For j = 0 To 11
            av(i, j + 1) = vRow(j)
        Next j
        If vRow(11) = "OVERFLOW" Then lOver = lOver + 1
    Next vRow
    With wsOut
        .Columns("A:F").NumberFormat = "@"
        .Range("A1").Resize(UBound(av, 1), UBound(av, 2)).Value = av
        .Rows(1).Font.Bold = True
        .Columns("A:L").AutoFit
    End With

    MsgBox "Overflow audit " & sLang & " : " & cForms.Count & " form(s), " & lMeasured & " text(s) measured  ->  " & _
           lOver & " OVERFLOW, " & (cRows.Count - lOver) & " already too long natively (sheet '" & csOUT & sLang & "').", vbInformation

    Exit Sub

ErrH:
    lErrN = Err.Number
    sErrDesc = Err.Description
    On Error Resume Next
    Application.DisplayAlerts = True
    Set dRulers = Nothing
    If Not oScratch Is Nothing Then ThisWorkbook.VBProject.VBComponents.Remove oScratch
    On Error GoTo 0
    Err.Raise lErrN, "xdevI18nFunctions.xdevAuditUiOverflow", sErrDesc

End Sub

'----------------------------------------------------------
'-- Purpose       : dev : recursive helper of xdevAuditUiOverflow - measures the captions of a designer's
'                   controls, with the skips and the key rule of mxMapsLocalizer>LocalizeControls
'-- Prerequisites : none
'-- Invoked       : Me>xdevAuditUiOverflow, Me (recursion)
'-- Args          : oCtrls    - the controls to walk
'                   sForm     - the form's name, for the report
'                   eForm     - the form's container name
'                   sLang     - the language to measure
'                   oDesigner - the scratch form's designer
'                   dRulers   - the scratch controls, by type
'                   dSeen     - controls already walked
'                   cRows     - collects the report rows
'                   lMeasured - counts the texts measured
'-- N.B           : same twin duty as Me>xdevAuditControls : a change to LocalizeControls is carried here
'----------------------------------------------------------
Private Sub xdevMeasureControls(ByVal oCtrls As Object, ByVal sForm As String, _
                                ByVal eForm As peI18N_CONTAINER_NAMES, ByVal sLang As String, _
                                ByVal oDesigner As Object, ByVal dRulers As gpcDictionary, _
                                ByVal dSeen As gpcDictionary, ByVal cRows As Collection, _
                                ByRef lMeasured As Long)

Dim oCtrl       As Object
Dim oPage       As Object
Dim oLoc        As mxMapsLocalizer
Dim oIDsH       As mxMapIDsHandler
Dim dKeys       As gpcDictionary
Dim avSize      As Variant
Dim avNative    As Variant
Dim sngTabs     As Single
Dim sngNative   As Single
Dim sKey        As String
Dim sTabs       As String
Dim sText       As String
Dim sNative     As String

    Set oLoc = ThisWorkbook.Maps.MapsLocalizer
    Set oIDsH = New mxMapIDsHandler
    Set dKeys = oLoc.LocalizedStringsTable.RowsHeaders

    For Each oCtrl In oCtrls

        If dSeen.Exists(oCtrl.Name) Then GoTo NextControl
        dSeen.Add oCtrl.Name, True
        If oCtrl.Tag = msNOLOCTAG Then GoTo NextControl
        If oIDsH.HasControlPrefix(oCtrl.Name, peCLabel) Then GoTo NextControl

        sKey = oLoc.SetI18nKey(pei18N_CONTAINER_TYPE_UFM, eForm, peI18N_OBJECT_TYPE_CONTROL, _
                               peI18N_TEXT_TYPE_CAPTION, oIDsH.GetControlTypeAndFunction(oCtrl.Name))
        sText = vbNullString
        If dKeys.Exists(sKey) Then
            sText = oLoc.LocalizedStringsTable(sLang, sKey)
            sNative = oLoc.LocalizedStringsTable(msNATIVELANG, sKey)
        End If

        Select Case TypeName(oCtrl)

            Case "Label", "CheckBox", "CommandButton", "OptionButton", "ToggleButton"
                If Len(sText) > 0 Then
                    lMeasured = lMeasured + 1
                    avSize = xdevTextSize(oDesigner, dRulers, TypeName(oCtrl), oCtrl.Font, oCtrl.WordWrap, oCtrl.Width, sText)
                    avNative = xdevTextSize(oDesigner, dRulers, TypeName(oCtrl), oCtrl.Font, oCtrl.WordWrap, oCtrl.Width, sNative)
                    xdevReportOverflow cRows, Array(sForm, oCtrl.Name, TypeName(oCtrl), sKey, sText, sNative), _
                                       avSize, avNative, oCtrl.Width, oCtrl.Height
                End If

            Case "Frame"
                If Len(sText) > 0 Then
                    lMeasured = lMeasured + 1
                    avSize = xdevTextSize(oDesigner, dRulers, "Label", oCtrl.Font, False, oCtrl.Width, sText)
                    avNative = xdevTextSize(oDesigner, dRulers, "Label", oCtrl.Font, False, oCtrl.Width, sNative)
                    xdevReportOverflow cRows, Array(sForm, oCtrl.Name, "Frame", sKey, sText, sNative), _
                                       avSize, avNative, oCtrl.Width - msngFRAMEINSET, 0
                End If
                xdevMeasureControls oCtrl.Controls, sForm, eForm, sLang, oDesigner, dRulers, dSeen, cRows, lMeasured

            Case "MultiPage"
                '-- the tabs share one row : their widths are added up
                sngTabs = 0
                sngNative = 0
                sTabs = vbNullString
                For Each oPage In oCtrl.Pages
                    sKey = oLoc.SetI18nKey(pei18N_CONTAINER_TYPE_UFM, eForm, peI18N_OBJECT_TYPE_CONTROL, _
                                           peI18N_TEXT_TYPE_CAPTION, oIDsH.GetControlTypeAndFunction(oPage.Name))
                    If dKeys.Exists(sKey) Then
                        sText = oLoc.LocalizedStringsTable(sLang, sKey)
                        sNative = oLoc.LocalizedStringsTable(msNATIVELANG, sKey)
                        lMeasured = lMeasured + 1
                        avSize = xdevTextSize(oDesigner, dRulers, "Label", oCtrl.Font, False, oCtrl.Width, sText)
                        avNative = xdevTextSize(oDesigner, dRulers, "Label", oCtrl.Font, False, oCtrl.Width, sNative)
                        sngTabs = sngTabs + avSize(0) + msngTABINSET
                        sngNative = sngNative + avNative(0) + msngTABINSET
                        sTabs = sTabs & "[" & sText & "] "
                    End If
                    xdevMeasureControls oPage.Controls, sForm, eForm, sLang, oDesigner, dRulers, dSeen, cRows, lMeasured
                Next oPage
                If sngTabs > 0 Then _
                    xdevReportOverflow cRows, Array(sForm, oCtrl.Name, "MultiPage", "(tabs)", sTabs, vbNullString), _
                                       Array(sngTabs, 0), Array(sngNative, 0), oCtrl.Width, 0

        End Select

NextControl:
    Next oCtrl

End Sub

'----------------------------------------------------------
'-- Purpose       : dev : the size a text needs in a control of a given type, font and width
'-- Prerequisites : none
'-- Invoked       : Me>xdevMeasureControls
'-- Args          : oDesigner - the scratch form's designer
'                   dRulers   - the scratch controls, by type ; completed here
'                   sType     - the control type, as TypeName gives it
'                   oFont     - the font of the control measured
'                   bWrap     - its WordWrap : the width is then kept and the height grows
'                   sngWidth  - its width
'                   sText     - the text
'-- Returns       : Array(width, height), in points
'-- N.B           : AutoSize counts the box, the glyph and the padding of the type : no constant to guess
'----------------------------------------------------------
Private Function xdevTextSize(ByVal oDesigner As Object, ByVal dRulers As gpcDictionary, ByVal sType As String, _
                              ByVal oFont As Object, ByVal bWrap As Boolean, ByVal sngWidth As Single, _
                              ByVal sText As String) As Variant

Dim oRuler As Object

    If Not dRulers.Exists(sType) Then dRulers.Add sType, oDesigner.Controls.Add("Forms." & sType & ".1", "Ruler" & sType, True)
    Set oRuler = dRulers.Item(sType)

    With oRuler
        .AutoSize = False
        .Font.Name = oFont.Name
        .Font.Size = oFont.Size
        .Font.Bold = oFont.Bold
        .WordWrap = bWrap
        .Width = sngWidth
        .Caption = sText
        .AutoSize = True
        xdevTextSize = Array(.Width, .Height)
    End With

End Function

'----------------------------------------------------------
'-- Purpose       : dev : adds a report row when a text does not fit its control
'-- Prerequisites : none
'-- Invoked       : Me>xdevMeasureControls
'-- Args          : cRows     - collects the report rows
'                   avWho     - form, control, type, key, text, native text
'                   avSize    - the width and height the text needs
'                   avNative  - the same for the native text
'                   sngWidth  - the width available
'                   sngHeight - the height available ; 0 when only the width counts
'----------------------------------------------------------
Private Sub xdevReportOverflow(ByVal cRows As Collection, ByVal avWho As Variant, ByVal avSize As Variant, _
                               ByVal avNative As Variant, ByVal sngWidth As Single, ByVal sngHeight As Single)

Dim bOver       As Boolean
Dim bNative     As Boolean
Dim sStatus     As String

    bOver = avSize(0) > sngWidth + msngTOLERANCE
    bNative = avNative(0) > sngWidth + msngTOLERANCE
    If sngHeight > 0 Then
        bOver = bOver Or avSize(1) > sngHeight + msngTOLERANCE
        bNative = bNative Or avNative(1) > sngHeight + msngTOLERANCE
    End If
    If Not bOver Then Exit Sub

    If Not bNative Then
        sStatus = "OVERFLOW"
    ElseIf avSize(0) > avNative(0) + msngTOLERANCE Or avSize(1) > avNative(1) + msngTOLERANCE Then
        sStatus = "WORSE THAN NATIVE"
    Else
        sStatus = "AS NATIVE"
    End If

    cRows.Add Array(avWho(0), avWho(1), avWho(2), avWho(3), avWho(4), avWho(5), avSize(0), sngWidth, _
                    avSize(1), sngHeight, avNative(0), sStatus)

End Sub

'----------------------------------------------------------
'-- Purpose       : dev : the members of mxMapsLocalizer's peI18N_CONTAINER_NAMES and their values,
'                   read in its declaration - so that a form's UfI18nID, read as text in its code,
'                   can be handed to mxMapsLocalizer>SetI18nKey as the enum value it is
'-- Prerequisites : trust access to the VBA project
'-- Invoked       : Me>xdevAuditFormI18nKeys, >xdevAuditUiOverflow
'-- Args          : none
'-- Returns       : member name -> value
'-- N.B           : a member takes its explicit value (" = n") or the previous one plus 1, from 0 -
'                   VBA's own rule
'----------------------------------------------------------
Private Function xdevContainerNames() As gpcDictionary

    Const csMODULE  As String = "mxMapsLocalizer"
    Const csENUM    As String = "Public Enum peI18N_CONTAINER_NAMES"

    Dim dNames  As gpcDictionary
    Dim oMod    As Object
    Dim sLine   As String
    Dim lLine   As Long, lStart As Long, lValue As Long, lEqual As Long

    Set dNames = New gpcDictionary
    Set oMod = ThisWorkbook.VBProject.VBComponents(csMODULE).CodeModule

    For lLine = 1 To oMod.CountOfLines
        If InStr(1, oMod.Lines(lLine, 1), csENUM, vbBinaryCompare) = 1 Then lStart = lLine: Exit For
    Next lLine
    If lStart = 0 Then Err.Raise vbObjectError + 974, "xdevI18nFunctions.xdevContainerNames", _
        "'" & csENUM & "' not found in " & csMODULE

    lValue = -1
    For lLine = lStart + 1 To oMod.CountOfLines
        sLine = oMod.Lines(lLine, 1)
        If InStr(sLine, "'") > 0 Then sLine = Left$(sLine, InStr(sLine, "'") - 1)
        sLine = Trim$(sLine)
        If sLine = "End Enum" Then
            Set xdevContainerNames = dNames
            Exit Function
        End If
        If Len(sLine) > 0 Then
            lEqual = InStr(sLine, "=")
            If lEqual > 0 Then
                lValue = CLng(Trim$(Mid$(sLine, lEqual + 1)))
                sLine = Trim$(Left$(sLine, lEqual - 1))
            Else
                lValue = lValue + 1
            End If
            dNames.Add sLine, lValue
        End If
    Next lLine

    Err.Raise vbObjectError + 975, "xdevI18nFunctions.xdevContainerNames", _
        "no End Enum after '" & csENUM & "' in " & csMODULE

End Function

'----------------------------------------------------------
'-- Purpose       : Scans every code module for GetText("KEY") literals, compares them with the
'                   StringID column of Localized_Strings, and writes the missing keys (used in code,
'                   absent from the sheet) and the extra ones (in the sheet, no GetText literal) into
'                   a fresh i18n_audit sheet of the active workbook
'-- Prerequisites : none
'-- Invoked       : -
'-- Args          : none
'----------------------------------------------------------
Public Sub xdevAuditLocalizedStrings()

    Const csSHEET  As String = "Localized_Strings"
    Const csHEADER As String = "String ID"
    Const csOUT    As String = "i18n_audit"

    Dim dCode As gpcDictionary, dSheet As gpcDictionary
    Dim oComp As Object, oMod As Object, oRe As Object, oMs As Object, m As Object
    Dim ws As Worksheet, wsOut As Worksheet
    Dim avUsed As Variant, r As Long, c As Long, lCol As Long, lHdrRow As Long
    Dim sKey As String, vK As Variant, lRow As Long, lRow2 As Long

    Set dCode = New gpcDictionary
    Set dSheet = New gpcDictionary

    '---- 1. GetText("...") literals across every module
    Set oRe = CreateObject("VBScript.RegExp")
    oRe.Global = True: oRe.IgnoreCase = True
    oRe.Pattern = "GetText(?:With)?\s*\(\s*""([^""]+)"""
    For Each oComp In ThisWorkbook.VBProject.VBComponents
        Set oMod = oComp.CodeModule
        If oMod.CountOfLines > 0 Then
            Set oMs = oRe.Execute(oMod.Lines(1, oMod.CountOfLines))
            For Each m In oMs
                sKey = m.SubMatches(0)
                If Not dCode.Exists(sKey) Then dCode.Add sKey, oComp.Name
            Next m
        End If
    Next oComp

    '---- 2. StringID column of Localized_Strings
    Set ws = ThisWorkbook.Worksheets(csSHEET)
    avUsed = ws.UsedRange.Value
    For r = 1 To UBound(avUsed, 1)
        For c = 1 To UBound(avUsed, 2)
            If StrComp(Trim$(CStr(avUsed(r, c))), csHEADER, vbTextCompare) = 0 Then lCol = c: lHdrRow = r: Exit For
        Next c
        If lCol > 0 Then Exit For
    Next r
    If lCol = 0 Then MsgBox "'" & csHEADER & "' header not found in " & csSHEET, vbExclamation: Exit Sub
    For r = lHdrRow + 1 To UBound(avUsed, 1)
        sKey = Trim$(CStr(avUsed(r, lCol)))
        If Len(sKey) > 0 And Not dSheet.Exists(sKey) Then dSheet.Add sKey, True
    Next r

    '---- 3. fresh output sheet
    Application.DisplayAlerts = False
    On Error Resume Next: ActiveWorkbook.Worksheets(csOUT).Delete: On Error GoTo 0
    Application.DisplayAlerts = True
    Set wsOut = ActiveWorkbook.Worksheets.Add
    wsOut.Name = csOUT

    wsOut.Cells(1, 1) = "MISSING (used in code, absent from " & csSHEET & ")"
    wsOut.Cells(1, 2) = "module"
    wsOut.Cells(1, 4) = "EXTRA (in " & csSHEET & ", no GetText literal)"
    lRow = 2
    For Each vK In dCode.Keys
        If Not dSheet.Exists(vK) Then wsOut.Cells(lRow, 1) = vK: wsOut.Cells(lRow, 2) = dCode(vK): lRow = lRow + 1
    Next vK
    lRow2 = 2
    For Each vK In dSheet.Keys
        If Not dCode.Exists(vK) Then wsOut.Cells(lRow2, 4) = vK: lRow2 = lRow2 + 1
    Next vK

    MsgBox "i18n audit : " & dCode.Count & " code keys, " & dSheet.Count & " in " & csSHEET & _
           "  ->  " & (lRow - 2) & " MISSING, " & (lRow2 - 2) & " EXTRA (sheet '" & csOUT & "').", vbInformation
End Sub
