VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ufAddNewGroupsMatrix 
   Caption         =   "MapeXlsm"
   ClientHeight    =   8310.001
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   6490
   OleObjectBlob   =   "ufAddNewGroupsMatrix.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "ufAddNewGroupsMatrix"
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
' Class name    :   ufAddNewGroupsMatrix
' Purpose       :   Collects what the authoring needs to know before the groups matrix sheet is created :
'                   the source and the level whose sectors will be listed, the reading mode,
'                   the grouping's name and the language of its labels.
'                   The mode comes first on purpose : it decides what the controls will demand of the table,
'                   so it must be settled before a single row is typed
' Depends on    :   mxMaps, mxMapsLibraries, mxMapsLocalizer, mxMapSourceSheet, mxMapsGroupsListSheet
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' UfI18nID                              peI18N_CONTAINER_NAMES              Read Only   : uf as peI18N_CONTAINER_NAME
'--------------------------------------

'--------------------------------------
' Events (UserForm)
'--------------------------------------
' Private UserForm_Activate             ()                                              : uf activation : localizes, fills sources, languages and code spaces
' Private UserForm_QueryClose           (Cancel As Integer, CloseMode As Integer)       : uf closing : nothing to undo (only the create button makes the sheet)
'--------------------------------------

'--------------------------------------
' Events (Controls)
'--------------------------------------
' Private CmbBox_SrcSlct_Change         ()                                              : source chosen : fills its levels
' Private CmbBox_LvlSlct_Change         ()                                              : level chosen : code space warning, create button state
' Private CmbBox_GrpLang_Change         ()                                              : language chosen : create button state
' Private CTxBox_GrpTitl_Change         ()                                              : name typed : create button state
' Private CmdBtn_CnclGMx_Click          ()                                              : 'cancel' button : closes the form
' Private CmdBtn_CrtGMtx_Click          ()                                              : 'create' button : creates the groups matrix sheet
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Private SelectedSourceKey             () As String                                    : the composite key of the selected source
' Private SelectedSource                () As mxMapSourceSheet                          : a wrapper on the selected source, settings loaded
' Private SelectedLevel                 () As Integer                                   : the level number behind the selected level label
' Private RefreshLevelCodeSpaces        ()                                              : the level's code space shown, the sensible groups spaces offered
' Private SetCreateEnabled              ()                                              : the creation button lives on the four answers the sheet cannot be built without
'--------------------------------------
Option Explicit

'----- Class variables
Private cbCreated       As Boolean      'True once the sheet has been created : QueryClose reads it
Private cbFilling       As Boolean      'guards the Change handlers while combos are (re)filled

'----- Class constants
Private Const csMODE_TAGS       As String = "TAGS"
Private Const csMODE_PARTITION  As String = "PARTITION"


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get UfI18nID() As peI18N_CONTAINER_NAMES
    UfI18nID = peI18N_CONTAINER_NAME_UFNEWGRPSMATRIX
End Property


'----------------------------------------------------------
' Events (UserForm)
'----------------------------------------------------------

Private Sub UserForm_Activate()

    On Error GoTo ErrH:

Dim avSources   As Variant
Dim vLang       As Variant
Dim i           As Long
Dim vSpace      As Variant

    ThisWorkbook.Maps.MapsLocalizer.LocalizeForm Me

    cbFilling = True

'---- Sources : label displayed, composite key hidden, holder library in the third column
    avSources = ThisWorkbook.Maps.GetAvailableMapSources(False)
    With Me.CmbBox_SrcSlct
        .Clear
        If Not fmodArraysFunctions.IsArrayEmpty(avSources) Then .List = avSources
    End With

'---- Languages : the content languages, interface language preselected
    With Me.CmbBox_GrpLang
        .Clear
        For Each vLang In ThisWorkbook.Maps.MapsLocalizer.ContentLanguages
            .AddItem ThisWorkbook.Maps.MapsLocalizer.GetLanguageLabel(CStr(vLang))
            .List(.ListCount - 1, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = CStr(vLang)
        Next vLang

        '-- Same entry as in ufAddNewMapSource : a list whose group labels carry several languages
        '   at once declares the reserved source-language code. It also makes the preselection
        '   below able to find a source that declares it.
        .AddItem ThisWorkbook.Maps.MapsLocalizer.GetText("PJT_MAPSLANG_OBJ_LBEL_MULTILINGUAL")
        .List(.ListCount - 1, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = ThisWorkbook.Maps.MapsLocalizer.SourceLanguageCode

        For i = 0 To .ListCount - 1
            If .List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = ThisWorkbook.Maps.MapsLocalizer.Language Then
                .ListIndex = i
                Exit For
            End If
        Next i
    End With

'---- Group code spaces : two columns, the space and its label ; the value is the space. The content
'     depends on the source and the level - RefreshLevelCodeSpaces fills it - and the combo stays
'     editable : a space typed outside the reference data is refused by the matrix control
    With Me.CmbBox_GrpCdSp
        .ColumnCount = 2
        .ColumnWidths = "110 pt;230 pt"
        .ListWidth = 340
        .BoundColumn = 1
        .TextColumn = 1
    End With

    Me.CmbBox_LvlSlct.Clear
    RefreshLevelCodeSpaces
    
    cbFilling = False
    SetCreateEnabled

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Activate", Err.Description, Erl

End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    
    On Error GoTo ErrH:
    
    '-- nothing to undo : no sheet exists before the validation button creates the matrix
    If Not cbCreated Then ThisWorkbook.Maps.MapDrawingCanceled = False

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "ufAddNewGroupsMatrix.UserForm_QueryClose", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Events (Controls)
'----------------------------------------------------------

Private Sub CmbBox_SrcSlct_Change()

    On Error GoTo ErrH:

Dim mxSrcSht    As mxMapSourceSheet
Dim avLevels    As Variant
Dim i           As Long

    If cbFilling Then Exit Sub
    If Me.CmbBox_SrcSlct.ListIndex = -1 Then Exit Sub

    cbFilling = True

    Set mxSrcSht = SelectedSource
    avLevels = mxSrcSht.GetSourceLevels

'---- Levels : label displayed, level number hidden
    With Me.CmbBox_LvlSlct
        .Clear
        If Not fmodArraysFunctions.IsArrayEmpty(avLevels) Then
            For i = LBound(avLevels, 1) To UBound(avLevels, 1)
                .AddItem CStr(avLevels(i, 2))
                .List(.ListCount - 1, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = CStr(avLevels(i, 1))
            Next i
            '-- the topmost level is where membership is decided : the sane default
            .ListIndex = 0
        End If
    End With

'---- The language the source itself uses is the best guess for the labels to come
    For i = 0 To Me.CmbBox_GrpLang.ListCount - 1
        If Me.CmbBox_GrpLang.List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = mxSrcSht.GetSettingsMapLanguage Then
            Me.CmbBox_GrpLang.ListIndex = i
            Exit For
        End If
    Next i

    cbFilling = False

    RefreshLevelCodeSpaces
    SetCreateEnabled

    Exit Sub

ErrH:
    cbFilling = False
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".CmbBox_SrcSlct_Change", Err.Description, Erl

End Sub

Private Sub CmbBox_LvlSlct_Change()
    If cbFilling Then Exit Sub
    RefreshLevelCodeSpaces
    SetCreateEnabled
End Sub

Private Sub CmbBox_GrpLang_Change()
    If cbFilling Then Exit Sub
    SetCreateEnabled
End Sub

Private Sub CTxBox_GrpTitl_Change()
    If cbFilling Then Exit Sub
    SetCreateEnabled
End Sub

Private Sub CmdBtn_CnclGMx_Click()
    Unload Me
End Sub

Private Sub CmdBtn_CrtGMtx_Click()

    On Error GoTo ErrH:

Dim sCodeName As String

    '-- the group code space is optional : .Value, not .List(ListIndex) - the combo is
    '   editable and the user may name a space the catalogue does not carry yet
    sCodeName = ThisWorkbook.Maps.MapsGroupsListSheet.CreateGroupsMatrixSheet( _
                    SelectedSourceKey, _
                    SelectedLevel, _
                    IIf(Me.COptBt_ModePrt.Value, csMODE_PARTITION, csMODE_TAGS), _
                    Trim$(Me.CTxBox_GrpTitl.Value), _
                    CStr(Me.CmbBox_GrpLang.List(Me.CmbBox_GrpLang.ListIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL)), _
                    Trim$(CStr(Me.CmbBox_GrpCdSp.Value & vbNullString)))
                    
    cbCreated = (Len(sCodeName) > 0)

    If cbCreated Then
        Me.Hide
        MsgBox ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFNWGMTX_MSG_TEXT_MATRIXSHEETADDED"), vbInformation
    End If
    
    Unload Me

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "ufAddNewGroupsMatrix.CmdBtn_CrtGMtx_Click", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : The composite key of the selected source - the identity that survives two
'                   libraries holding the same codename
'-- Invoked       : Me>CmdBtn_CrtGMtx_Click, >SelectedSource
'----------------------------------------------------------
Private Function SelectedSourceKey() As String
    If Me.CmbBox_SrcSlct.ListIndex = -1 Then Exit Function
    SelectedSourceKey = CStr(Me.CmbBox_SrcSlct.List( _
        Me.CmbBox_SrcSlct.ListIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL))
End Function

'----------------------------------------------------------
'-- Purpose       : A wrapper on the selected source, settings loaded
'-- Invoked       : Me>CmbBox_SrcSlct_Change, >RefreshLevelCodeSpaces
'----------------------------------------------------------
Private Function SelectedSource() As mxMapSourceSheet

    On Error GoTo ErrH:

Dim sUID As String, sFolder As String, sFile As String, sCode As String

    ThisWorkbook.Maps.MapsLibraries.GetMapSourceKeyComponents SelectedSourceKey, sUID, sFolder, sFile, sCode
    Set SelectedSource = New mxMapSourceSheet
    SelectedSource.SetSourceSheetIdentity _
        ThisWorkbook.Maps.MapsLibraries.SheetByFullKey(sUID, sFolder, sFile, sCode)
    SelectedSource.LoadMapSourceSettingsArray

    Exit Function

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".SelectedSource", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The level number behind the selected level label ; 0 when none is selected
'-- Invoked       : Me>CmdBtn_CrtGMtx_Click, >RefreshLevelCodeSpaces
'----------------------------------------------------------
Private Function SelectedLevel() As Integer
    If Me.CmbBox_LvlSlct.ListIndex = -1 Then Exit Function
    SelectedLevel = CInt(Me.CmbBox_LvlSlct.List( _
        Me.CmbBox_LvlSlct.ListIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL))
End Function

'----------------------------------------------------------
'-- Purpose       : Shows the code space of the chosen level, and offers as groups code spaces the
'                   ones that make sense over it (mxMapsCodeSpacesSheet>GroupsCodeSpaceCandidates)
'-- Prerequisites : none
'-- Invoked       : Me>CmbBox_LvlSlct_Change, >CmbBox_SrcSlct_Change, >UserForm_Activate
'-- N.B           : replaces ShowCodeSpaceWarning. The warning stays for a level with no
'                   declared space - and then nothing is offered for the groups either : a list keyed on
'                   no space pairs with no map
'-- N.B           : the groups combo always starts with an empty item, the legitimate "my groups are a
'                   code space of nothing", and nothing is preselected.
'                   It stays editable : an MX- space may be typed, the matrix control
'                   refuses one the reference data lack (CodeSpaceExists)
'----------------------------------------------------------
Private Sub RefreshLevelCodeSpaces()

    On Error GoTo ErrH:

Dim mxSrcSht        As mxMapSourceSheet
Dim sSectorsSpace   As String
Dim vSpace          As Variant

    Me.LabelC_LvlCdSp.Caption = vbNullString
    With Me.CmbBox_GrpCdSp
        .Clear
        .AddItem vbNullString
        .ListIndex = 0
    End With
    If Me.CmbBox_SrcSlct.ListIndex = -1 Or Me.CmbBox_LvlSlct.ListIndex = -1 Then Exit Sub

    Set mxSrcSht = SelectedSource
    sSectorsSpace = mxSrcSht.GetSettingsCodeSpaceOfLevel(SelectedLevel)

    If Len(sSectorsSpace) = 0 Then
        Me.LabelC_LvlCdSp.Caption = ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFNWGMTX_MSG_TEXT_SECTORSCODESPACE") & " " & _
                                    ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFNWGMTX_MSG_TEXT_SECTORSCODESPACENONE")
        Exit Sub
    End If

    Me.LabelC_LvlCdSp.Caption = ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFNWGMTX_MSG_TEXT_SECTORSCODESPACE") & " " & _
                                sSectorsSpace
    With ThisWorkbook.Maps.MapsCodeSpacesSheet
        For Each vSpace In .GroupsCodeSpaceCandidates(mxSrcSht.GetSettingsMapTaxonomyID, sSectorsSpace)
            Me.CmbBox_GrpCdSp.AddItem CStr(vSpace)
            Me.CmbBox_GrpCdSp.List(Me.CmbBox_GrpCdSp.ListCount - 1, 1) = .GetCodeSpaceLabel(CStr(vSpace))
        Next vSpace
    End With

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".RefreshLevelCodeSpaces", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The creation button lives on the four answers the sheet cannot be built
'                   without : source, level, name and language
'-- Invoked       : Me>CmbBox_GrpLang_Change, >CmbBox_LvlSlct_Change, >CmbBox_SrcSlct_Change,
'                   >CTxBox_GrpTitl_Change, >UserForm_Activate
'----------------------------------------------------------
Private Sub SetCreateEnabled()
    Me.CmdBtn_CrtGMtx.Enabled = _
        (Me.CmbBox_SrcSlct.ListIndex > -1) _
        And (Me.CmbBox_LvlSlct.ListIndex > -1) _
        And (Len(Trim$(Me.CTxBox_GrpTitl.Value)) > 0) _
        And (Me.CmbBox_GrpLang.ListIndex > -1)
End Sub

