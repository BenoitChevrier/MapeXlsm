Attribute VB_Name = "xdevProjectObjectsTests"
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
' Licensed under the MapeXlsm License 1.1
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Module name   :   xdevProjectObjectsTests
' Purpose       :   tests project's objects
' Depends on    :   mxMap, mxMapSourceSheet, mxMapIDsHandler, gpcDictionary
'
'------------------------------------------------------------------------------

Option Explicit


'--------------------------------------
' Methods
'--------------------------------------

#If mxDEBUG Then

'----------------------------------------------------------
'-- Purpose       : Dev probe : does a groups list fit the map it is offered on ? Tells apart, without
'                   drawing, the two candidate mechanisms of the empty-sectors bug : what PadGroupID does
'                   to each GroupID, and how many top-level sectors the list matches
'-- Prerequisites : none
'-- Invoked       : -
'-- Args          : sSourceCodeName   - the map source
'                   sGrpsListCodeName - the groups list
'-- N.B           : run : xdevProbeGroupWidth "MapS0005", "Grps0002" (Germany x large regions of
'-- N.B           : Europe)
'----------------------------------------------------------
Public Sub xdevProbeGroupWidth(ByVal sSourceCodeName As String, ByVal sGrpsListCodeName As String)

    On Error GoTo ErrH:

Dim oMap        As mxMap
Dim oSrc        As mxMapSourceSheet
Dim dctGroups   As gpcDictionary
Dim avGroups    As Variant
Dim sRaw        As String, sPad As String, sSpace As String
Dim bOut        As Boolean
Dim i           As Long

    Set oMap = New mxMap
    Set oMap.Parent = ThisWorkbook.Maps
    Set oSrc = oMap.MapSourceSheet
    Set oSrc.Parent = oMap
    Set oSrc.ParentMap = oMap
    oSrc.SetSourceSheetIdentity _
        ThisWorkbook.Maps.MapsLibraries.RequiredSheetByCodeName(sSourceCodeName)
    oSrc.LoadMapSourceSettingsArray
    oSrc.SetPaddedIDLength

    sSpace = oSrc.GetSettingsCodeSpaceOfLevel(1)
    Debug.Print "--- " & sSourceCodeName & " x " & sGrpsListCodeName & " ---"
    Debug.Print "PaddedIDLength   = " & oSrc.PaddedIDLength & _
                "   GroupIDLength = " & oSrc.MapIDsHandler.GetGroupIDLength
    Debug.Print "code space lvl1 = [" & sSpace & "]"
    Debug.Print "key column      = [" & _
        ThisWorkbook.Maps.MapsGroupsListSheet.GroupsListKeyColumnHeader(sGrpsListCodeName, sSpace) & "]"

    avGroups = ThisWorkbook.Maps.MapsGroupsListSheet.GetGroupsList(sGrpsListCodeName)
    For i = LBound(avGroups, 1) To UBound(avGroups, 1)
        sRaw = CStr(avGroups(i, peFCT_GLISTS_COLINDX_SOURCEID))
        If Len(sRaw) > 0 Then
            sPad = oSrc.MapIDsHandler.PadGroupID(sRaw)
            Debug.Print "  [" & sRaw & "] len=" & Len(sRaw) & " -> [" & sPad & "] len=" & Len(sPad) & _
                IIf(Len(sPad) <> oSrc.MapIDsHandler.GetGroupIDLength, "   *** too long ***", "")
        End If
    Next i

    Set dctGroups = oSrc.GetNewMapGroupsBySourceID(sGrpsListCodeName, vbNullString, bOut)
    Debug.Print "top-level sectors matched = " & dctGroups.Count & "   out of group = " & bOut

    oMap.ReleaseMap
    Exit Sub

ErrH:
    Debug.Print "PROBE ERR #" & Err.Number & " " & Err.Source & " : " & Err.Description
    If Not oMap Is Nothing Then oMap.ReleaseMap
End Sub

'----------------------------------------------------------
'-- Purpose       : Dev probe : reads the reference data through its service and prints it - every space
'                   with its label, code lengths and parent, then each territory with its sectors types
'                   and the spaces coding them - and ends on what the service must refuse
'-- Prerequisites : the three dictionary sheets are in the reference library
'-- Invoked       : -
'-- Args          : sLang - label language ; "" = the interface language
'-- N.B           : run : xdevProbeCodeSpaces   then   xdevProbeCodeSpaces "1033"
'-- N.B           : the last line raises on purpose (an unknown space asked for its lengths) : the probe
'                   must end on PROBE ERR with the announced number
'----------------------------------------------------------
Public Sub xdevProbeCodeSpaces(Optional ByVal sLang As String)

    On Error GoTo ErrH:

Dim dctTerritories  As gpcDictionary
Dim vSpace          As Variant, vType As Variant, vTerritory As Variant
Dim sTerritory      As String, sParent As String, sSpaces As String
Const sWORLD        As String = "(world)"

    With ThisWorkbook.Maps.MapsCodeSpacesSheet
        .ClearCache
        Set dctTerritories = New gpcDictionary

        Debug.Print "--- code spaces ---"
        For Each vSpace In .GetCodeSpaces
            sParent = .GetParentCodeSpace(CStr(vSpace))
            Debug.Print "  " & vSpace & "  [" & .GetCodeSpaceLabel(CStr(vSpace), sLang) & "]  " & _
                .GetCodeLengthMin(CStr(vSpace)) & "-" & .GetCodeLengthMax(CStr(vSpace)) & _
                IIf(Len(sParent) > 0, "  in " & sParent, vbNullString)
            For Each vType In .GetCodeSpaceSectorsTypes(CStr(vSpace))
                sTerritory = .GetSectorsTypeTerritory(CStr(vType))
                If Len(sTerritory) = 0 Then sTerritory = sWORLD
                If Not dctTerritories.Exists(sTerritory) Then dctTerritories.Add sTerritory, vbNullString
            Next vType
        Next vSpace

        Debug.Print "--- sectors types by territory ---"
        For Each vTerritory In dctTerritories.Keys
            sTerritory = IIf(CStr(vTerritory) = sWORLD, vbNullString, CStr(vTerritory))
            Debug.Print "  " & IIf(Len(sTerritory) = 0, sWORLD, _
                ThisWorkbook.Maps.MapsTaxonomySheet.GetNodeLabel(sTerritory, sLang) & "  [" & sTerritory & "]")
            For Each vType In .GetSectorsTypes(sTerritory)
                sSpaces = vbNullString
                For Each vSpace In .GetSectorsTypeCodeSpaces(CStr(vType))
                    sSpaces = sSpaces & IIf(Len(sSpaces) > 0, ", ", vbNullString) & vSpace
                Next vSpace
                Debug.Print "    " & vType & "  [" & .GetSectorsTypeLabel(CStr(vType), sLang) & "] : " & sSpaces
            Next vType
        Next vTerritory

        Debug.Print "--- what must be refused ---"
        Debug.Print "  CodeSpaceExists(EU-NUTS-2024-L03)   = " & .CodeSpaceExists("EU-NUTS-2024-L03") & "   (expected False)"
        Debug.Print "  GetCodeSpaceLabel(EU-NUTS-2024-L03) = [" & .GetCodeSpaceLabel("EU-NUTS-2024-L03") & "]   (expected empty)"
        Debug.Print "  UnknownCodeSpacesOf(1=FR-INSEE-DEP|2=FR-INSEE-DEPT) = [" & _
            .UnknownCodeSpacesOf("1=FR-INSEE-DEP|2=FR-INSEE-DEPT") & "]   (expected FR-INSEE-DEPT)"
        Debug.Print "  GetCodeLengthMin(EU-NUTS-2024-L03)  : the next line must be PROBE ERR #" & (vbObjectError + 826)
        Debug.Print .GetCodeLengthMin("EU-NUTS-2024-L03")
    End With
    Exit Sub

ErrH:
    Debug.Print "PROBE ERR #" & Err.Number & " " & Err.Source & " : " & Err.Description
End Sub

'----------------------------------------------------------
'-- Purpose       : Dev probe : loads every code list through its service, tells which dictionary spaces
'                   have one, then checks known codes against what the official data says (0 unknown, 1
'                   current, 2 retired) - and ends on a space with no list
'-- Prerequisites : the dictionary and the code-list sheets are in the reference library
'-- Invoked       : -
'-- N.B           : run : xdevProbeCodeLists
'-- N.B           : the last line raises on purpose (UN-M49 has no list) : the probe must end on
'                   PROBE ERR with the announced number
'----------------------------------------------------------
Public Sub xdevProbeCodeLists()

    On Error GoTo ErrH:

Dim vSpace  As Variant, vCase As Variant
Dim asCase() As String
Dim sStatus As String

    With ThisWorkbook.Maps.MapsCodeListsSheet
        .ClearCache

        Debug.Print "--- code lists of the dictionary spaces ---"
        For Each vSpace In ThisWorkbook.Maps.MapsCodeSpacesSheet.GetCodeSpaces
            Debug.Print "  " & vSpace & " : " & IIf(.HasCodeList(CStr(vSpace)), "list", "no list")
        Next vSpace

        Debug.Print "--- statuses : 0 unknown, 1 current, 2 retired ---"
        For Each vCase In Array("FR-INSEE-DEP|2A|1", "FR-INSEE-COG|75056|1", "FR-INSEE-COG|75101|1", _
                                "FR-INSEE-COG|14011|2", "ISO-3166-1-A3|ESH|1", "ISO-3166-1-A3|SAH|0", _
                                "ISO-3166-1-A3|ANT|2", "ISO-3166-2|LU-D|2", "ISO-3166-2|LU-CA|1", _
                                "EU-NUTS-2024-L3|FRK21|1", "EU-NUTS-2024-L0|AD|0")
            asCase = Split(vCase, "|")
            sStatus = CStr(.CodeStatus(asCase(0), asCase(1)))
            Debug.Print "  " & asCase(0) & " " & asCase(1) & " = " & sStatus & _
                IIf(sStatus = asCase(2), "   ok", "   *** expected " & asCase(2) & " ***") & _
                "   [" & .GetCodeLabel(asCase(0), asCase(1)) & "] parent [" & .GetParentCode(asCase(0), asCase(1)) & _
                "] until [" & .GetCodeValidTo(asCase(0), asCase(1)) & "]"
        Next vCase

        Debug.Print "  CodeStatus on UN-M49 (no list) : the next line must be PROBE ERR #" & (vbObjectError + 828)
        Debug.Print .CodeStatus("UN-M49", "250")
    End With
    Exit Sub

ErrH:
    Debug.Print "PROBE ERR #" & Err.Number & " " & Err.Source & " : " & Err.Description
End Sub

'----------------------------------------------------------
'-- Purpose       : Dev probe : runs the space detection on every level of a source and prints the three
'                   best candidates next to what the source declares
'-- Prerequisites : the dictionary and the code lists are in the reference library
'-- Invoked       : -
'-- Args          : sSourceCodeName - the map source codename
'-- N.B           : run : xdevProbeDetectCodeSpaces "MapS0020" (French regions : the regions as Insee
'                   codes them, FR-INSEE-REG, come before the departments, FR-INSEE-DEP, on the share) ;
'                   "MapS0019" (NUTS 2021, 4 levels) ; "MapS0008" (French municipalities)
'----------------------------------------------------------
Public Sub xdevProbeDetectCodeSpaces(ByVal sSourceCodeName As String)

    On Error GoTo ErrH:

Dim oMap        As mxMap
Dim oSrc        As mxMapSourceSheet
Dim avLevels    As Variant, avSectors As Variant, avRanks As Variant
Dim cCodes      As Collection
Dim i           As Long, j As Long, k As Long

    Set oMap = New mxMap
    Set oMap.Parent = ThisWorkbook.Maps
    Set oSrc = oMap.MapSourceSheet
    Set oSrc.Parent = oMap
    Set oSrc.ParentMap = oMap
    oSrc.SetSourceSheetIdentity ThisWorkbook.Maps.MapsLibraries.RequiredSheetByCodeName(sSourceCodeName)
    oSrc.LoadMapSourceSettingsArray

    Debug.Print "--- " & sSourceCodeName & " : declares [" & oSrc.GetSettingsLevelCodeSpaces & "] ---"
    avLevels = oSrc.GetSourceLevels
    If IsArray(avLevels) Then
        For i = LBound(avLevels, 1) To UBound(avLevels, 1)
            If Not IsEmpty(avLevels(i, 1)) Then
                Set cCodes = New Collection
                avSectors = oSrc.GetSourceSectorsAtLevel(CInt(avLevels(i, 1)))
                If IsArray(avSectors) Then
                    For j = LBound(avSectors, 1) To UBound(avSectors, 1)
                        If Not IsEmpty(avSectors(j, 1)) Then cCodes.Add CStr(avSectors(j, 1))
                    Next j
                End If
                Debug.Print "  level " & avLevels(i, 1) & " (" & avLevels(i, 2) & ") : " & cCodes.Count & " codes"
                avRanks = ThisWorkbook.Maps.MapsCodeListsSheet.DetectCodeSpaces(cCodes)
                If IsArray(avRanks) Then
                    For k = LBound(avRanks, 1) To IIf(UBound(avRanks, 1) < 3, UBound(avRanks, 1), 3)
                        Debug.Print "    " & avRanks(k, peFCT_CDLIST_DETECTION_COL_SPACE) & _
                            "   coverage " & Format$(avRanks(k, peFCT_CDLIST_DETECTION_COL_COVERAGE), "0.0%") & _
                            "   share " & Format$(avRanks(k, peFCT_CDLIST_DETECTION_COL_SHARE), "0.0%") & _
                            "   (" & avRanks(k, peFCT_CDLIST_DETECTION_COL_MATCHED) & " found, " & _
                            avRanks(k, peFCT_CDLIST_DETECTION_COL_RETIRED) & " retired)"
                    Next k
                Else
                    Debug.Print "    no list holds these codes"
                End If
            End If
        Next i
    End If

    oMap.ReleaseMap
    Exit Sub

ErrH:
    Debug.Print "PROBE ERR #" & Err.Number & " " & Err.Source & " : " & Err.Description
    If Not oMap Is Nothing Then oMap.ReleaseMap
End Sub

'----------------------------------------------------------
'-- Purpose       : Dev probe : crossing of languages. Group labels of lists whose native
'--                 languages differ must all answer in the asked language. Two lists are native
'--                 in 1033, two in 1036 : a leak shows up as an English label next to a French one
'-- Prerequisites : the Sources library is open (this probe opens nothing)
'-- Invoked       : -
'-- Args          : sLang - the LCID to ask for. Default 1040 (Italian), chosen because it is
'--                 neither of the two natives in play : a fallback cannot hide behind it
'-- N.B           : run : xdevProbeGroupLabelCrossing            (Italian, the real test)
'--                       xdevProbeGroupLabelCrossing "1033"     (English, half must be native)
'--                       xdevProbeGroupLabelCrossing "1036"     (French, the other half)
'----------------------------------------------------------
Public Sub xdevProbeGroupLabelCrossing(Optional ByVal sLang As String = "1040")

    On Error GoTo ErrH:

Dim avCases()   As Variant
Dim asKeys()    As String
Dim oWbk        As Workbook
Dim sGot        As String
Dim i           As Long, j As Long

    '-- groups list codename | its GrpT sheet codename | its native language | three group keys.
    '   The keys are GroupShortIDs, never GroupIDs : a groups matrix is indexed by the short one
    avCases = Array( _
        Array("Grps0003", "GrpT0000", "1033", "AFR|AME|ASI"), _
        Array("Grps0004", "GrpT0002", "1033", "ANZ|ATC|CAM"), _
        Array("Grps0002", "GrpT0003", "1036", "EUN|EUW|EUS"), _
        Array("Grps0001", "GrpT0001", "1036", "AIE|AR8|ASE"))

    Debug.Print "--- lot 6 crossing, asked language " & sLang & " ---"
    For i = LBound(avCases) To UBound(avCases)
        Set oWbk = ThisWorkbook.Maps.MapsGroupsListSheet.GroupsListTranslationWorkbook(CStr(avCases(i)(0)))
        asKeys = Split(CStr(avCases(i)(3)), "|")
        For j = LBound(asKeys) To UBound(asKeys)
            '-- the default text is a sentinel on purpose : passing the native text here, as every
            '   production caller does, would mask the fallback - which is what this probe hunts
            sGot = CStr(ThisWorkbook.Maps.MapsLocalizer.GetLocalizedMapItemText( _
                       oWbk, CStr(avCases(i)(1)), sLang, asKeys(j), _
                       peOBJ_MAPSRC_TXTTYPE_LONGGROUPLABEL, "<<FALLBACK>>"))
            Debug.Print "  " & CStr(avCases(i)(0)) & " (native " & CStr(avCases(i)(2)) & ") " & _
                        asKeys(j) & " -> " & sGot
        Next j
    Next i
    Exit Sub

ErrH:
    Debug.Print "PROBE ERR #" & Err.Number & " " & Err.Source & " : " & Err.Description
End Sub

'----------------------------------------------------------
'-- Purpose       : Dev probe : lists the controls of every delivered UserForm,
'--                 written to a TSV. Serves two jobs : the tooltip
'--                 enrichment and the caption-width survey
'-- Prerequisites : trust access to the VBA project (the dev environment has it : xdevBuildAddIn
'--                 already drives VBComponents). Reads the designer, so no form is loaded
'--                 and no UserForm_Initialize runs - none of them needs a map to answer
'-- Invoked       : -
'-- Args          : sOutPath    - the TSV to write ; default = Desktop\mx_controls.tsv
'--                 bInputsOnly - True (default) keeps ComboBox, TextBox and SpinButton, the
'--                 controls whose caption cannot say what they expect ; False keeps them all
'-- N.B           : run : xdevListFormControls                 (the three input types)
'--                       xdevListFormControls "", False       (everything, for the widths)
'----------------------------------------------------------
Public Sub xdevListFormControls(Optional ByVal sOutPath As String = vbNullString, _
                                Optional ByVal bInputsOnly As Boolean = True)

    On Error GoTo ErrH:

Const ciVBEXT_CT_MSFORM As Long = 3      'vbext_ct_MSForm, in figures : no VBIDE reference needed

Dim oComp       As Object
Dim oCtrl       As Object
Dim oIDs        As mxMapIDsHandler
Dim sType       As String
Dim sCaption    As String
Dim sTip        As String
Dim sFont       As String
Dim sSize       As String
Dim lFile       As Long
Dim lForms      As Long
Dim lCtrls      As Long

    If Len(sOutPath) = 0 Then sOutPath = Environ$("USERPROFILE") & "\Desktop\mx_controls.tsv"
    Set oIDs = New mxMapIDsHandler

    lFile = FreeFile
    Open sOutPath For Output As #lFile
    Print #lFile, "Form" & vbTab & "Control" & vbTab & "Type" & vbTab & "Width" & _
                  vbTab & "Height" & vbTab & "Font" & vbTab & "Size" & _
                  vbTab & "Caption" & vbTab & "Tip" & vbTab & "TAF"
                  
    For Each oComp In ThisWorkbook.VBProject.VBComponents
        If oComp.Type = ciVBEXT_CT_MSFORM Then
            If Left$(oComp.Name, 2) = "uf" Then
                lForms = lForms + 1
                '-- the form's own font first : it is what a control posted at design time
                '   inherits, so changing the controls without it would leave a trap behind
                sFont = vbNullString: sSize = vbNullString
                On Error Resume Next
                sFont = CStr(oComp.Designer.Font.Name)
                sSize = Format$(oComp.Designer.Font.Size, "0.0")
                Err.Clear: On Error GoTo ErrH:
                Print #lFile, oComp.Name & vbTab & "(the form itself)" & vbTab & "UserForm" & _
                      vbTab & vbTab & vbTab & sFont & vbTab & sSize & vbTab & vbTab & vbTab
                For Each oCtrl In oComp.Designer.Controls
                sType = TypeName(oCtrl)
                    If (Not bInputsOnly) _
                       Or sType = "ComboBox" Or sType = "TextBox" Or sType = "SpinButton" Then
                        '-- a TextBox has no Caption and a Label no ControlTipText : both are
                        '   asked for anyway and the miss is swallowed, per control, here only
                        sCaption = vbNullString: sTip = vbNullString
                        On Error Resume Next
                        sCaption = vbNullString: sTip = vbNullString
                        sFont = vbNullString: sSize = vbNullString
                        '-- a SpinButton has no Font, a TextBox no Caption, a Label no
                        '   ControlTipText : all four are asked for anyway and the miss is
                        '   swallowed, per control, here only
                        On Error Resume Next
                        sCaption = CStr(oCtrl.Caption)
                        sTip = CStr(oCtrl.ControlTipText)
                        sFont = CStr(oCtrl.Font.Name)
                        sSize = Format$(oCtrl.Font.Size, "0.0")
                        Err.Clear: On Error GoTo ErrH:
                        Print #lFile, oComp.Name & vbTab & oCtrl.Name & vbTab & sType & _
                              vbTab & Format$(oCtrl.Width, "0.0") & _
                              vbTab & Format$(oCtrl.Height, "0.0") & _
                              vbTab & sFont & vbTab & sSize & _
                              vbTab & Replace$(sCaption, vbTab, " ") & _
                              vbTab & Replace$(sTip, vbTab, " ") & _
                              vbTab & oIDs.GetControlTypeAndFunction(oCtrl.Name)
                        lCtrls = lCtrls + 1
                    End If
                Next oCtrl
            End If
        End If
    Next oComp

    Close #lFile
    Debug.Print "xdevListFormControls : " & lForms & " forms, " & lCtrls & " controls -> " & sOutPath
    Exit Sub

ErrH:
    If lFile > 0 Then Close #lFile
    Debug.Print "PROBE ERR #" & Err.Number & " " & Err.Source & " : " & Err.Description
End Sub

'----------------------------------------------------------
'-- Purpose       : Dev probe : measures a list of strings in one named font.
'--                 Knows nothing about controls - it is handed (Id, Text) and returns
'--                 (Id, Width), so the same probe serves the font decision, the caption-width
'--                 survey and the translations
'-- Prerequisites : an input TSV in cp1252 (VBA's Open For Input reads ANSI, not UTF-8) whose
'--                 first line is a header and whose rows are Id<TAB>Text
'-- Invoked       : -
'-- Args          : sInPath  - the TSV to read ; default Desktop\mx_tomeasure.tsv
'--                 sFont    - the font to measure in ; sngSize - its size in points
'--                 sOutPath - the TSV to write ; default derived from the font name
'-- N.B           : measures text width, not control width : an AutoSize label carries a
'--                 constant internal padding, measured once on an empty caption and subtracted.
'--                 ?? Adds a throwaway UserForm to the project and removes it, even on error
'----------------------------------------------------------
Public Sub xdevMeasureStrings(Optional ByVal sFont As String = "Segoe UI", _
                              Optional ByVal sngSize As Single = 9, _
                              Optional ByVal sInPath As String = vbNullString, _
                              Optional ByVal sOutPath As String = vbNullString)

    On Error GoTo ErrH:

Const ciVBEXT_CT_MSFORM As Long = 3

Dim oScratch    As Object
Dim oLabel      As Object
Dim sLine       As String
Dim asCells()   As String
Dim sngPad      As Single
Dim lIn         As Long
Dim lOut        As Long
Dim lCount      As Long

    If Len(sInPath) = 0 Then sInPath = Environ$("USERPROFILE") & "\Desktop\mx_tomeasure.tsv"
    If Len(sOutPath) = 0 Then sOutPath = Environ$("USERPROFILE") & "\Desktop\mx_width_" & _
                  Replace$(sFont, " ", "") & "_" & Replace$(CStr(sngSize), ",", "-") & ".tsv"

    Set oScratch = ThisWorkbook.VBProject.VBComponents.Add(ciVBEXT_CT_MSFORM)
    Set oLabel = oScratch.Designer.Controls.Add("Forms.Label.1", "L", True)
    oLabel.AutoSize = True
    oLabel.WordWrap = False
    oLabel.Font.Name = sFont
    oLabel.Font.Size = sngSize

    '-- the padding is a property of the font, so it is measured once, here
    oLabel.Caption = vbNullString
    sngPad = oLabel.Width

    lIn = FreeFile
    Open sInPath For Input As #lIn
    lOut = FreeFile
    Open sOutPath For Output As #lOut
    Print #lOut, "Id" & vbTab & "Width"

    Line Input #lIn, sLine                      '-- the header, discarded
    Do Until EOF(lIn)
        Line Input #lIn, sLine
        If Len(sLine) > 0 Then
            asCells = Split(sLine, vbTab)
            If UBound(asCells) >= 1 Then
                oLabel.Caption = asCells(1)
                Print #lOut, asCells(0) & vbTab & Format$(oLabel.Width - sngPad, "0.00")
                lCount = lCount + 1
            End If
        End If
    Loop

    Close #lIn
    Close #lOut
    ThisWorkbook.VBProject.VBComponents.Remove oScratch
    '-- a silent empty result is the failure mode this probe actually had : Line Input needs
    '   CR or CRLF, and an LF-only file is swallowed whole by the header read
    If lCount = 0 Then
        Debug.Print "xdevMeasureStrings : *** 0 STRING MEASURED *** - check that " & _
                    sInPath & " has CRLF line endings"
    Else
        Debug.Print "xdevMeasureStrings : " & lCount & " strings in " & sFont & " " & sngSize & _
                    " pt (padding " & Format$(sngPad, "0.00") & ") -> " & sOutPath
    End If
    Exit Sub

ErrH:
    If lIn > 0 Then Close #lIn
    If lOut > 0 Then Close #lOut
    On Error Resume Next
    If Not oScratch Is Nothing Then ThisWorkbook.VBProject.VBComponents.Remove oScratch
    On Error GoTo 0
    Debug.Print "PROBE ERR #" & Err.Number & " " & Err.Source & " : " & Err.Description
End Sub

'----------------------------------------------------------
'-- Purpose       : Dev one-shot : puts every delivered UserForm on Segoe UI 9,
'--                 gives one size to the near-identical ones, and
'--                 widens the two controls the new font overflows
'-- Prerequisites : trust access to the VBA project. Writes into the designers : the .frm
'--                 and .frx of all 18 forms change. Run the dry run first, and re-export
'--                 addin\vba afterwards
'-- Invoked       : -
'-- Args          : bDryRun - True (default) lists what would change and writes nothing
'--                 two overflows against Tahoma 8, both under 2 points, both widened here
'----------------------------------------------------------
Public Sub xdevApplyUiFont(Optional ByVal bDryRun As Boolean = True, _
                           Optional ByVal sFont As String = "Segoe UI", _
                           Optional ByVal sngSize As Single = 9)

    On Error GoTo ErrH:

Const ciVBEXT_CT_MSFORM As Long = 3
Const csKEEPFONT        As String = "ufLicence|TxtBox_LicCode"   'Consolas : a licence code is
                                                                 'read character by character,
                                                                 'O and 0 must differ
'-- target width, never a delta : this one-shot may be re-run after a failure, and a delta
'   would widen twice
Const csWIDEN           As String = "ufAddNewMapSource|LabelC_DPrntFt|118|" & _
                                    "ufMapChoice|ChkBox_BkgFrme|76|"
Dim oComp       As Object
Dim oCtrl       As Object
Dim oPage       As Object
Dim asWiden()   As String
Dim sID         As String
Dim sngWas      As Single
Dim sngWant     As Single
Dim lSetup        As Long
Dim sWhere      As String
Dim lScaled     As Long
Dim lKept       As Long
Dim lNoFont     As Long
Dim lWide       As Long
Dim i           As Long

    Debug.Print IIf(bDryRun, "-- DRY RUN, nothing written --", "-- WRITING --") & _
                " target " & sFont & " " & sngSize & " pt"

    For Each oComp In ThisWorkbook.VBProject.VBComponents
        If oComp.Type = ciVBEXT_CT_MSFORM Then
            If Left$(oComp.Name, 2) = "uf" Then
                sWhere = oComp.Name & " (the form itself)"
                Debug.Print "== " & oComp.Name

                '---- the form itself : it is what a control posted later inherits
                On Error Resume Next
                sngWas = 0: sngWas = CSng(oComp.Designer.Font.Size)
                Err.Clear: On Error GoTo ErrH:
                If sngWas > 0 Then
                    If Not bDryRun Then
                        oComp.Designer.Font.Name = sFont
                        oComp.Designer.Font.Size = sngSize
                    End If
                    lSetup = lSetup + 1
                End If

                For Each oCtrl In oComp.Designer.Controls
                    sID = oComp.Name & "|" & oCtrl.Name
                    sWhere = sID & " [" & TypeName(oCtrl) & "]"
                    sngWas = 0
                    On Error Resume Next
                    sngWas = CSng(oCtrl.Font.Size)
                    Err.Clear: On Error GoTo ErrH:

                    If sngWas = 0 Then
                        '-- a SpinButton and a ScrollBar have no Font at all : 46 of them
                        lNoFont = lNoFont + 1
                    Else
                        '-- a size clearly above the 8-ish crowd is deliberate (the « + »
                        '   button is at 14,1) : it is scaled, not flattened
                        If sngWas >= 10 Then
                            sngWant = Int(sngWas * sngSize / 8 * 2 + 0.5) / 2
                            lScaled = lScaled + 1
                            Debug.Print "   scaled  " & sID & " " & sngWas & " -> " & sngWant
                        Else
                            sngWant = sngSize
                            lSetup = lSetup + 1
                        End If

                        If Not bDryRun Then
                            If sID <> csKEEPFONT Then oCtrl.Font.Name = sFont
                            oCtrl.Font.Size = sngWant
                        End If
                        If sID = csKEEPFONT Then
                            lKept = lKept + 1
                            Debug.Print "   kept    " & sID & " font untouched (" & _
                                        oCtrl.Font.Name & "), size -> " & sngWant
                        End If
                    End If

                    '---- a MultiPage's Pages have no Font of their own : the tab captions
                    '     are drawn in the MultiPage's own font, already set just above.
                    '     Asking oPage.Font raises 438

                    '---- the two controls Segoe UI 9 overflows, measured not guessed.
                    '     Idempotent : the target width is absolute, and a control already
                    '     wide enough is left alone
                    asWiden = Split(csWIDEN, "|")
                    For i = LBound(asWiden) To UBound(asWiden) - 2 Step 3
                        If asWiden(i) = oComp.Name And asWiden(i + 1) = oCtrl.Name Then
                            If oCtrl.Width < CSng(asWiden(i + 2)) Then
                                If Not bDryRun Then oCtrl.Width = CSng(asWiden(i + 2))
                                lWide = lWide + 1
                                Debug.Print "   widened " & sID & " -> " & asWiden(i + 2) & " pt"
                            Else
                                Debug.Print "   already wide enough " & sID & " (" & _
                                            oCtrl.Width & " pt)"
                            End If
                        End If
                    Next i
                Next oCtrl
            End If
        End If
    Next oComp

    Debug.Print "-- " & lSetup & " set to " & sngSize & " pt | " & lScaled & " scaled | " & _
                lKept & " font kept | " & lWide & " widened | " & lNoFont & " have no font"
    Exit Sub

ErrH:
    '-- a one-shot that writes into 18 designers must say where it stopped : without this,
    '   the half-converted project gives no clue which control refused
    Debug.Print "!! stopped on : " & sWhere
    fmodErrors_DisplayError Err.Number, Err.Source, _
        "xdevProjectObjectsTests.xdevApplyUiFont", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : dev : size distribution of the drawn shapes, and the 4-node subset within each
'                   bucket. Answers the only question that matters before setting a minimum-island
'                   threshold : where do the slivers stop and the real islets begin ?
'-- Prerequisites : the active sheet holds the drawn shapes
'-- Invoked       : by hand, immediate window :  xdevShapeSizeHistogram
'-- Args          : none
'-- N.B           : read only. Size alone cannot tell the residues from the islands, their distribution is
'                   continuous (Malta itself is under 3 pt on a map of Europe) ; a 4-node ring under a
'                   tenth of a point is a simplification residue
'-- N.B           : the bucket edges are a variant array - Array() yields Variants, and assigning
'                   it to a Double() is a type mismatch (#13)
'----------------------------------------------------------
Public Sub xdevShapeSizeHistogram()

    On Error GoTo ErrH:

Dim oSheet      As Worksheet
Dim oShape      As Shape
Dim avEdge      As Variant
Dim alCount()   As Long
Dim alTri()     As Long
Dim dblSize     As Double
Dim lNodes      As Long
Dim i           As Long, lBucket As Long, lLast As Long
Dim sEdge       As String

    Set oSheet = ActiveSheet
    avEdge = Array(0.05, 0.1, 0.25, 0.5, 1, 2, 3, 5, 10, 25)
    lLast = UBound(avEdge) + 1                'one more bucket : everything above the last edge
    ReDim alCount(0 To lLast)
    ReDim alTri(0 To lLast)

    For Each oShape In oSheet.Shapes
        dblSize = oShape.Width
        If oShape.Height > dblSize Then dblSize = oShape.Height

        lBucket = lLast
        For i = 0 To UBound(avEdge)
            If dblSize <= avEdge(i) Then
                lBucket = i
                Exit For
            End If
        Next i
        alCount(lBucket) = alCount(lBucket) + 1

        lNodes = 99
        On Error Resume Next
        lNodes = oShape.Nodes.Count           'not every shape type has Nodes
        On Error GoTo ErrH:
        If lNodes <= 4 Then alTri(lBucket) = alTri(lBucket) + 1
    Next oShape

    Debug.Print String$(62, "-")
    Debug.Print "SHAPE SIZES on " & oSheet.Name & "   " & oSheet.Shapes.Count & " shapes"
    Debug.Print "  longest edge      count    of which 4 nodes or fewer"
    For i = 0 To lLast
        If alCount(i) > 0 Then
            If i > UBound(avEdge) Then
                sEdge = "  > " & avEdge(UBound(avEdge)) & " pt"
            Else
                sEdge = " <= " & avEdge(i) & " pt"
            End If
            Debug.Print "  " & Right$(Space$(12) & sEdge, 12) & _
                        Right$(Space$(9) & alCount(i), 9) & _
                        Right$(Space$(12) & alTri(i), 12)
        End If
    Next i
    Debug.Print String$(62, "-")

    Exit Sub

ErrH:
    Debug.Print "  !! stopped : #" & Err.Number & " " & Err.Description

End Sub

'----------------------------------------------------------
'-- Purpose       : dev : census of the sheet's tiny shapes - the specks that appear in the sea on
'                   Coord_EUR_LAEA_NUTS-2024 (NUTS0 to NUTS3). Says whether they are degenerate freeforms
'                   produced by DrawFreeForm or legitimate small islands
'-- Prerequisites : the active sheet holds the drawn shapes
'-- Invoked       : by hand, immediate window :  xdevListTinyShapes 3
'-- Args          : dblMaxSize - report every shape whose width and height are under this, points
'-- N.B           : read only. It walks Shapes directly - no ShapeRange, no selection
'----------------------------------------------------------
Public Sub xdevListTinyShapes(Optional ByVal dblMaxSize As Double = 3)

    On Error GoTo ErrH:

Dim oSheet  As Worksheet
Dim oShape  As Shape
Dim lFound  As Long
Dim lNodes  As Long

    Set oSheet = ActiveSheet
    Debug.Print String$(78, "-")
    Debug.Print "TINY SHAPES under " & dblMaxSize & " pt, on " & oSheet.Name & _
                " (" & oSheet.Shapes.Count & " shapes)"

    For Each oShape In oSheet.Shapes
        If oShape.Width < dblMaxSize And oShape.Height < dblMaxSize Then
            lFound = lFound + 1
            lNodes = -1
            On Error Resume Next
            lNodes = oShape.Nodes.Count       'not every shape type has Nodes
            On Error GoTo ErrH:
            If lFound <= 40 Then _
                Debug.Print "  " & Format$(oShape.Width, "0.00") & " x " & _
                            Format$(oShape.Height, "0.00") & "   " & lNodes & " nodes   " & _
                            Format$(oShape.Left, "0.0") & " ; " & Format$(oShape.top, "0.0") & _
                            "   " & oShape.Name
        End If
    Next oShape

    Debug.Print "  TOTAL " & lFound & IIf(lFound > 40, "  (first 40 listed)", "")
    Debug.Print String$(78, "-")

    Exit Sub

ErrH:
    Debug.Print "  !! stopped : #" & Err.Number & " " & Err.Description

End Sub


#End If


