VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ufSourceCodeSpaces 
   Caption         =   "ufSourceCodeSpaces"
   ClientHeight    =   5500
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   8580.001
   OleObjectBlob   =   "ufSourceCodeSpaces.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "ufSourceCodeSpaces"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False






'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.0
' Licensed under the MapeXlsm License 1.0
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Class name    : ufSourceCodeSpaces
' Purpose       : asks the code space of each level of a source that declares none, at control,
'                 One editable combo per level, the spaces detected by the code lists first,
'                 then the dictionary spaces whose lengths admit every code of the level. A unique best
'                 candidate is preselected, a tie preselects nothing. Declaring writes the "Code spaces"
'                 setting ; any other close writes nothing, and the question comes back at the next
'                 control. A typed space the dictionary lacks is left to check 17
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' UfI18nID                              peI18N_CONTAINER_NAMES              Read Only   : uf as peI18N_CONTAINER_NAME
' MapSourceSheet                        mxMapSourceSheet                    Read-Write  : the source being controlled ; set between Load and Show
'--------------------------------------

'--------------------------------------
' Events (UserForm)
'--------------------------------------
' Private UserForm_Activate             ()                                              : uf activation : localizes, one combo per level held
' Private UserForm_QueryClose           (Cancel As Integer, CloseMode As Integer)       : uf closing : writes the declaration when Declare was pressed
'--------------------------------------

'--------------------------------------
' Events (Controls)
'--------------------------------------
' Private CmdBtn_Declare_Click          ()                                              : checks the typed spaces, then closes to declare
' Private CmdBtn_SkipDcl_Click          ()                                              : closes without declaring
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Private FillLevel                     (ByVal iRow As Integer, ByVal iLvl As Integer, _
'                                        ByVal sLevelLabel As String)                   : the caption and the candidate spaces of one level
' Private GetText                       (ByVal sText As String) As String               : wrapper for ThisWorkbook.Maps.MapsLocalizer.GetText function
'--------------------------------------

Option Explicit

'---- Class constants
'     The designer holds one caption + combo pair per possible level (CLabel_LvlCap<row>,
'     CmbBox_CdSpce<row>), ciROW_PITCH apart from ciFIRST_ROW_TOP, as xdevTmpBuildUfSourceCodeSpaces drew them
Private Const ciMAX_ROWS                As Integer = 4
Private Const ciFIRST_ROW_TOP           As Integer = 62
Private Const ciROW_PITCH               As Integer = 44
Private Const ciBOTTOM_MARGIN           As Integer = 10

'---- Class variables
Private cpMapSourceSheet                As mxMapSourceSheet
Private cbFilled                        As Boolean      'the rows are filled : Activate may fire again, the user's choices stay
Private cbDeclare                       As Boolean      'Declare was pressed : closing writes
Private caiRowLevel(1 To ciMAX_ROWS)    As Integer      'the level each row stands for ; 0 = row unused


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get UfI18nID() As peI18N_CONTAINER_NAMES
    UfI18nID = peI18N_CONTAINER_NAME_UFSOURCECDSPC
End Property

Public Property Set MapSourceSheet(ByVal mxSrcSht As mxMapSourceSheet)
    Set cpMapSourceSheet = mxSrcSht
End Property

Public Property Get MapSourceSheet() As mxMapSourceSheet
    Set MapSourceSheet = cpMapSourceSheet
End Property


'----------------------------------------------------------
' Events (UserForm)
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Localizes the form, fills one row per level the source holds, hides the others and
'                   brings the buttons up under the last row
'-- Prerequisites : Me>MapSourceSheet set between Load and Show ; the source holds at least one level
'                   (the caller tests it) and its ParentedIDs are written (WriteDerivedIDs)
'-- Invoked       : event
'-- N.B           : levels are absolute : a fragment may hold levels 2 and 3 only, shown on rows 1 and 2
'----------------------------------------------------------
Private Sub UserForm_Activate()

    On Error GoTo ErrH:

Dim avLevels    As Variant
Dim iRow        As Integer
Dim iRows       As Integer
Dim sngTop      As Single

    If cbFilled Then Exit Sub

    ThisWorkbook.Maps.MapsLocalizer.LocalizeForm Me

    For iRow = 1 To ciMAX_ROWS
        caiRowLevel(iRow) = 0
        Me.Controls("CLabel_LvlCap" & iRow).Visible = False
        Me.Controls("CmbBox_CdSpce" & iRow).Visible = False
    Next iRow

    avLevels = cpMapSourceSheet.GetSourceLevels
    iRows = UBound(avLevels, 1)
    For iRow = 1 To iRows
        FillLevel iRow, CInt(avLevels(iRow, 1)), CStr(avLevels(iRow, 2))
    Next iRow

    sngTop = ciFIRST_ROW_TOP + iRows * ciROW_PITCH
    Me.CmdBtn_Declare.top = sngTop
    Me.CmdBtn_SkipDcl.top = sngTop
    Me.Height = (Me.Height - Me.InsideHeight) + sngTop + Me.CmdBtn_Declare.Height + ciBOTTOM_MARGIN

    cbFilled = True

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Activate", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Writes the declaration - "<level>=<space>" for every row not left empty - when Declare
'                   was pressed ; any other close writes nothing
'-- Prerequisites : Me>MapSourceSheet set
'-- Invoked       : event
'-- N.B           : pressing the button unloads the form, and the writing lives here. The close box is not
'                   a validation on this form : closing it means "not now". Spaces are written upper case,
'                   as GetSettingsCodeSpaceOfLevel reads them
'----------------------------------------------------------
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)

    On Error GoTo ErrH:

Dim sDeclaration    As String
Dim sSpace          As String
Dim iRow            As Integer

    If Not cbDeclare Then Exit Sub

    For iRow = 1 To ciMAX_ROWS
        If caiRowLevel(iRow) > 0 Then
            sSpace = UCase$(Trim$(Me.Controls("CmbBox_CdSpce" & iRow).Text))
            If Len(sSpace) > 0 Then
                If Len(sDeclaration) > 0 Then sDeclaration = sDeclaration & ThisWorkbook.PROJECTFIELDSPLITTER
                sDeclaration = sDeclaration & caiRowLevel(iRow) & ThisWorkbook.PROJECTPAIRSPLITTER & sSpace
            End If
        End If
    Next iRow

    If Len(sDeclaration) > 0 Then cpMapSourceSheet.SetSettingsLevelCodeSpaces sDeclaration

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_QueryClose", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Events (Controls)
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Refuses a typed space holding a declaration separator, then closes to declare
'-- Prerequisites : none
'-- Invoked       : event
'-- N.B           : only the separators are refused here : "1=A|2=B" typed in one combo would write a
'                   declaration of the wrong shape, which every later reading would raise on. A space the
'                   dictionary lacks is written as typed and refused by check 17 right after.
'----------------------------------------------------------
Private Sub CmdBtn_Declare_Click()

    On Error GoTo ErrH:

Dim sSpace  As String
Dim iRow    As Integer

    For iRow = 1 To ciMAX_ROWS
        If caiRowLevel(iRow) > 0 Then
            sSpace = Me.Controls("CmbBox_CdSpce" & iRow).Text
            If InStr(sSpace, ThisWorkbook.PROJECTFIELDSPLITTER) > 0 Or _
               InStr(sSpace, ThisWorkbook.PROJECTPAIRSPLITTER) > 0 Then
                MsgBox GetText("MBX_USRWARNG_MSG_TEXT_CODESPACESEPARATOR"), vbExclamation
                Exit Sub
            End If
        End If
    Next iRow

    cbDeclare = True
    Unload Me

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".CmdBtn_Declare_Click", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Closes without declaring : the control goes on, the question comes back next time
'-- Prerequisites : none
'-- Invoked       : event
'----------------------------------------------------------
Private Sub CmdBtn_SkipDcl_Click()
    Unload Me
End Sub


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Fills one row : the caption (level, its label, its number of sectors) and the combo -
'                   the spaces detected by the code lists, ranked, then the other dictionary spaces whose
'                   lengths admit every code of the level. Preselects the best detected space when it is
'                   the only best
'-- Prerequisites : Me>MapSourceSheet set
'-- Invoked       : Me>UserForm_Activate
'-- Args          : iRow        - the designer row, 1 to ciMAX_ROWS
'                   iLvl        - the level the row stands for
'                   sLevelLabel - the label the source gives that level
'-- N.B           : a tie is the runner-up scoring exactly as the best, on coverage and share (NUTS 2021 /
'                   2024 on France) : every tied space is marked and nothing is preselected - the user
'                   picks, never the code.
'-- N.B           : the combo is filled in one .List assignment, sized to the candidates found : a row
'                   left empty in the array would show as a blank item
'----------------------------------------------------------
Private Sub FillLevel(ByVal iRow As Integer, ByVal iLvl As Integer, ByVal sLevelLabel As String)

    On Error GoTo ErrH:

Dim avSectors   As Variant
Dim avRanks     As Variant
Dim avItems()   As Variant
Dim avList()    As Variant
Dim cCodes      As Collection
Dim dctListed   As gpcDictionary
Dim vSpace      As Variant
Dim sCode       As String, sText As String
Dim lMinLen     As Long, lMaxLen As Long
Dim n           As Long, i As Long
Dim bRanked     As Boolean, bTie As Boolean

    caiRowLevel(iRow) = iLvl

'---- the codes of the level, and the span of their lengths
    Set cCodes = New Collection
    avSectors = cpMapSourceSheet.GetSourceSectorsAtLevel(iLvl)
    If IsArray(avSectors) Then
        For i = LBound(avSectors, 1) To UBound(avSectors, 1)
            If Not IsEmpty(avSectors(i, 1)) Then
                sCode = CStr(avSectors(i, 1))
                cCodes.Add sCode
                If cCodes.Count = 1 Or Len(sCode) < lMinLen Then lMinLen = Len(sCode)
                If Len(sCode) > lMaxLen Then lMaxLen = Len(sCode)
            End If
        Next i
    End If

    Me.Controls("CLabel_LvlCap" & iRow).Caption = _
        GetText("UFM_UFSRCCSP_MSG_TEXT_LEVEL") & " " & iLvl & _
        IIf(Len(sLevelLabel) > 0, " - " & sLevelLabel, vbNullString) & _
        " - " & cCodes.Count & " " & GetText("UFM_UFSRCCSP_MSG_TEXT_SECTORS")

    Set dctListed = New gpcDictionary
    ReDim avItems(1 To ThisWorkbook.Maps.MapsCodeSpacesSheet.GetCodeSpaces.Count, 1 To 2)

'---- the detected spaces, best first
    If cCodes.Count > 0 Then avRanks = ThisWorkbook.Maps.MapsCodeListsSheet.DetectCodeSpaces(cCodes)
    bRanked = IsArray(avRanks)
    If bRanked Then
        If UBound(avRanks, 1) > 1 Then
            bTie = (avRanks(2, peFCT_CDLIST_DETECTION_COL_COVERAGE) = avRanks(1, peFCT_CDLIST_DETECTION_COL_COVERAGE) _
                    And avRanks(2, peFCT_CDLIST_DETECTION_COL_SHARE) = avRanks(1, peFCT_CDLIST_DETECTION_COL_SHARE))
        End If
        For i = LBound(avRanks, 1) To UBound(avRanks, 1)
            sText = GetText("UFM_UFSRCCSP_MSG_TEXT_DETECTED")
            If bTie Then
                If avRanks(i, peFCT_CDLIST_DETECTION_COL_COVERAGE) = avRanks(1, peFCT_CDLIST_DETECTION_COL_COVERAGE) _
                   And avRanks(i, peFCT_CDLIST_DETECTION_COL_SHARE) = avRanks(1, peFCT_CDLIST_DETECTION_COL_SHARE) Then _
                    sText = sText & " (" & GetText("UFM_UFSRCCSP_MSG_TEXT_TIE") & ")"
            End If
            n = n + 1
            avItems(n, 1) = CStr(avRanks(i, peFCT_CDLIST_DETECTION_COL_SPACE))
            avItems(n, 2) = sText & " - " & _
                Format$(avRanks(i, peFCT_CDLIST_DETECTION_COL_COVERAGE), "0%") & " " & GetText("UFM_UFSRCCSP_MSG_TEXT_OFCODES") & ", " & _
                Format$(avRanks(i, peFCT_CDLIST_DETECTION_COL_SHARE), "0%") & " " & GetText("UFM_UFSRCCSP_MSG_TEXT_OFLIST")
            dctListed.Add CStr(avItems(n, 1)), vbNullString
        Next i
    End If

'---- then the other spaces whose lengths admit every code of the level - those without a list included
    If cCodes.Count > 0 Then
        With ThisWorkbook.Maps.MapsCodeSpacesSheet
            For Each vSpace In .GetCodeSpaces
                If Not dctListed.Exists(CStr(vSpace)) Then
                    If .GetCodeLengthMin(CStr(vSpace)) <= lMinLen And lMaxLen <= .GetCodeLengthMax(CStr(vSpace)) Then
                        n = n + 1
                        avItems(n, 1) = CStr(vSpace)
                        avItems(n, 2) = .GetCodeSpaceLabel(CStr(vSpace))
                    End If
                End If
            Next vSpace
        End With
    End If

    With Me.Controls("CmbBox_CdSpce" & iRow)
        .Clear
        If n > 0 Then
            ReDim avList(1 To n, 1 To 2)
            For i = 1 To n
                avList(i, 1) = avItems(i, 1)
                avList(i, 2) = avItems(i, 2)
            Next i
            .List = avList
            If bRanked And Not bTie Then .ListIndex = 0
        End If
        .Visible = True
    End With
    Me.Controls("CLabel_LvlCap" & iRow).Visible = True

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".FillLevel", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Wrapper for ThisWorkbook.Maps.MapsLocalizer.GetText function
'-- Prerequisites : None
'-- Invoked       : Me>CmdBtn_Declare_Click, >FillLevel
'-- Args          : text ID
'-- Returns       : localized text
'----------------------------------------------------------
Private Function GetText(ByVal sText As String) As String
    GetText = ThisWorkbook.Maps.MapsLocalizer.GetText(sText)
End Function

