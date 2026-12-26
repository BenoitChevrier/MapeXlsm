VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ufMapeXlsmObjects 
   Caption         =   "Gestion des objects MapeXlsm"
   ClientHeight    =   4650
   ClientLeft      =   100
   ClientTop       =   420
   ClientWidth     =   5610
   OleObjectBlob   =   "ufMapeXlsmObjects.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "ufMapeXlsmObjects"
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
' Class name    : ufMapeXlsmObjects
' Purpose       : the objects selector : the user picks what to do with map sources or groups lists, and
'                 their translation matrices ; the form hides when the choice is made, and the caller
'                 runs it (mxMaps>ProcessMapSources, mxMapsGroupsListSheet>ProcessGroupsLists)
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' UfI18nID                              peI18N_CONTAINER_NAMES              Read Only   : uf as peI18N_CONTAINER_NAME
' AuthoringMode                         peFCT_MAPSHT_ACTTYPES               Read-Write  : authoring mode, either groups list or map source
' ChosenAction                          peFCT_MAPSHT_ACTTYPES               Read Only   : the action chosen ; none when closed by the cross
' ChosenKey                             String                              Read Only   : the key of the object it applies to, when it needs one
'--------------------------------------

'--------------------------------------
' Events (UserForm)
'--------------------------------------
' Private UserForm_Activate             ()                                                : uf activation
' Private UserForm_QueryClose           (Cancel As Integer, CloseMode As Integer)         : the cross hides, with no action chosen
'--------------------------------------

'--------------------------------------
' Events (Controls)
'--------------------------------------
' Private COptBt_MShtAdd_Click          ()                                                : records the add-a-source / add-a-groups-matrix action
' Private COptBt_MSMdify_Click          ()                                                : records the modify-a-source / modify-a-groups-list action
' Private COptBt_MSUnAct_Click          ()                                                : records the deactivate-a-map-source action
' Private COptBt_TMtEdit_Click          ()                                                : records the edit-a-translation-matrix action
' Private COptBt_TMtxAdd_Click          ()                                                : records the add-a-translation-matrix action
' Private CmdBtn_MxObjts_Click          ()                                                : checks the choice is complete, then hides
'--------------------------------------

Option Explicit

'----- Class properties variables
Private cpAuthMode As peFCT_MAPSHT_ACTTYPES

'----- Class variables
Private cpChosenAction  As peFCT_MAPSHT_ACTTYPES    'what the user chose ; none until then
Private cpChosenKey     As String                   'the key of the object the action applies to


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get UfI18nID() As peI18N_CONTAINER_NAMES
    UfI18nID = peI18N_CONTAINER_NAME_UFMXOBJECTS
End Property

Public Property Let AuthoringMode(ByVal eAuthMode As peFCT_MAPSHT_ACTTYPES)
    cpAuthMode = eAuthMode
End Property

Public Property Get AuthoringMode() As peFCT_MAPSHT_ACTTYPES
    AuthoringMode = cpAuthMode
End Property

Public Property Get ChosenAction() As peFCT_MAPSHT_ACTTYPES
    ChosenAction = cpChosenAction
End Property

Public Property Get ChosenKey() As String
    ChosenKey = cpChosenKey
End Property


'----------------------------------------------------------
' Events (UserForm)
'----------------------------------------------------------

Private Sub UserForm_Activate()

    On Error GoTo ErrH:

Dim vMtx As Variant
Dim vSrcNoMtx As Variant
Dim bGroups As Boolean

'---- Sets controls specificities according to authoring mode
    bGroups = (Me.AuthoringMode = peFCT_MAPSHT_ACTTYPE_GROUPSLISTSAUTHORING)

    Me.CmbBox_GLstMdf.Visible = bGroups
    If bGroups Then
        CmbBox_GLstMdf.ColumnWidths = "120pt ; 0pt"
        Dim vLists As Variant
        vLists = ThisWorkbook.Maps.MapsGroupsListSheet.GetAvailableGroupsLists
        If IsArray(vLists) Then Me.CmbBox_GLstMdf.List = vLists
        Me.CmbBox_GLstMdf.Visible = True
        COptBt_MSUnAct.Visible = False
    Else
        Me.CmbBox_GLstMdf.Visible = False
        COptBt_MSUnAct.Visible = True
    End If

'---- Translation matrices
    With ThisWorkbook.Maps
    .MapsLocalizer.LocalizeForm Me
        With .MapsTranslationAuthoring
        If Me.AuthoringMode = peFCT_MAPSHT_ACTTYPE_SOURCESAUTHORING Then
            vMtx = .GetEditableTranslationMatrices(peOBJ_MTYPES_SHTTYPE_MAPSOURCE)
            vSrcNoMtx = .GetOwnersWithoutTranslationMatrix(peOBJ_MTYPES_SHTTYPE_MAPSOURCE)
        Else
            vMtx = .GetEditableTranslationMatrices(peOBJ_MTYPES_SHTTYPE_GROUPS)
            vSrcNoMtx = .GetOwnersWithoutTranslationMatrix(peOBJ_MTYPES_SHTTYPE_GROUPS)
        End If
        End With
    End With
    
    If IsArray(vMtx) Then Me.CmbBox_TMtxSel.List = vMtx
    If IsArray(vSrcNoMtx) Then Me.CmbBox_TMtxAdd.List = vSrcNoMtx
    
    If bGroups Then
        Me.FrameC_Objects.Caption = ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFMXOBJS_MSG_TEXT_FRAMEGROUPSLISTS")
    Else
        Me.FrameC_Objects.Caption = ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFMXOBJS_MSG_TEXT_FRAMEMAPSOURCES")
    End If
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Activate", Err.Description, Erl

End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)

'---- The cross only hides, with no action chosen : the caller reads the choice, then unloads. An
'     unload from code (CloseMode = vbFormCode) is the caller's own, and goes through
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        cpChosenAction = peFCT_MAPSHT_ACTTYPE_NONE
        cpChosenKey = vbNullString
        Me.Hide
    End If

End Sub


'----------------------------------------------------------
' Events (Controls)
'----------------------------------------------------------

Private Sub COptBt_MShtAdd_Click()
'-- the label is generic, the action is not : the form serves two kinds of library sheet
    If Me.AuthoringMode = peFCT_MAPSHT_ACTTYPE_GROUPSLISTSAUTHORING Then
        cpChosenAction = peFCT_MAPSHT_ACTTYPE_ADDGROUPSLIST
    Else
        cpChosenAction = peFCT_MAPSHT_ACTTYPE_ADDMAPSOURCE
    End If
End Sub

Private Sub COptBt_MSMdify_Click()
    If Me.AuthoringMode = peFCT_MAPSHT_ACTTYPE_GROUPSLISTSAUTHORING Then
        If Me.CmbBox_GLstMdf.ListCount <= 0 Then
            MsgBox ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFMXOBJS_MSG_TEXT_NOGROUPSLIST"), vbInformation
            Exit Sub
        End If
        cpChosenAction = peFCT_MAPSHT_ACTTYPE_MODIFYGROUPSLIST
    Else
        cpChosenAction = peFCT_MAPSHT_ACTTYPE_MODIFYMAPSOURCE
    End If
End Sub

Private Sub COptBt_MSUnAct_Click()
    cpChosenAction = peFCT_MAPSHT_ACTTYPE_ACTIVATEMAPSOURCE
End Sub

Private Sub COptBt_TMtEdit_Click()
    If Me.CmbBox_TMtxSel.ListCount <= 0 Then
        MsgBox ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFMXOBJS_MSG_TEXT_NOEDITABLEMATRIX"), vbInformation
        Exit Sub
    End If
    cpChosenAction = peFCT_MAPSHT_ACTTYPE_EDITTRANSMATRIX
End Sub

Private Sub COptBt_TMtxAdd_Click()
    If Me.CmbBox_TMtxAdd.ListCount <= 0 Then
        MsgBox ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFMXOBJS_MSG_TEXT_NOSOURCEWITHOUTMATRIX"), vbInformation
        Exit Sub
    End If
    cpChosenAction = peFCT_MAPSHT_ACTTYPE_ADDTRANSMATRIX
End Sub

Private Sub CmdBtn_MxObjts_Click()

    On Error GoTo ErrH:

'---- The choice must be complete : an action, and the object of the actions that need one. A missing
'     piece keeps the form open
    With ThisWorkbook.Maps.MapsLocalizer

    Select Case cpChosenAction

        Case peFCT_MAPSHT_ACTTYPE_NONE
            MsgBox .GetText("UFM_UFMXOBJS_MSG_TEXT_SELECTORCLOSE"), vbInformation, _
                   .GetText("UFM_UFMXOBJS_MSG_TITL_SELECTORCLOSE")
            Exit Sub

        Case peFCT_MAPSHT_ACTTYPE_MODIFYGROUPSLIST
            If Me.CmbBox_GLstMdf.ListIndex < 0 Then
                MsgBox .GetText("UFM_UFMXOBJS_MSG_TEXT_NOGROUPSLISTCHOSEN"), vbInformation
                Exit Sub
            End If
            cpChosenKey = CStr(Me.CmbBox_GLstMdf.List(Me.CmbBox_GLstMdf.ListIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL))

        Case peFCT_MAPSHT_ACTTYPE_EDITTRANSMATRIX
            If Me.CmbBox_TMtxSel.ListIndex < 0 Then
                MsgBox .GetText("UFM_UFMXOBJS_MSG_TEXT_NOEDITABLEMATRIX"), vbInformation
                Exit Sub
            End If
            '-- the matrix comes keyed on its library and codename (GetEditableTranslationMatrices)
            cpChosenKey = CStr(Me.CmbBox_TMtxSel.List(Me.CmbBox_TMtxSel.ListIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL))

        Case peFCT_MAPSHT_ACTTYPE_ADDTRANSMATRIX
            If Me.CmbBox_TMtxAdd.ListIndex < 0 Then
                MsgBox .GetText("UFM_UFMXOBJS_MSG_TEXT_NOSOURCEWITHOUTMATRIX"), vbInformation
                Exit Sub
            End If
            cpChosenKey = CStr(Me.CmbBox_TMtxAdd.List(Me.CmbBox_TMtxAdd.ListIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL))

    End Select

    End With

'---- The choice is made : the form hides, its caller runs it
    Me.Hide

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".CmdBtn_MxObjts_Click", Err.Description, Erl

End Sub


