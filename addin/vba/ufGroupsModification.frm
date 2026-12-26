VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ufGroupsModification 
   Caption         =   "Modifier les regroupements de secteurs"
   ClientHeight    =   5170
   ClientLeft      =   90
   ClientTop       =   420
   ClientWidth     =   6010
   OleObjectBlob   =   "ufGroupsModification.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "ufGroupsModification"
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
' Class name    : ufGroupsModification
' Purpose       : allows to change sectors groups
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' MxControls                            Collection                          Read-Only   : collection of uf controls as mxControls
' UfI18nID                              peI18N_CONTAINER_NAMES              Read Only   : uf as peI18N_CONTAINER_NAME
'--------------------------------------

'--------------------------------------
' Events (UserForm)
'--------------------------------------
' Private UserForm_Initialize         ()                                                : uf initialization
' Private UserForm_Layout             ()                                                : uf layout : starts the control-events watcher (bridge)
' Private UserForm_Activate           ()                                                : uf activation : widens the form, fills the group listboxes / labels, wires controls
' Private UserForm_QueryClose         (Cancel As Integer, CloseMode As Integer)         : uf closing : applies the group modifications (or cancels)
' Private UserForm_Terminate          ()                                                : uf termination : stops the watcher, cleans up
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Private GetText                     (ByVal sText As String)                           : wrapper for Maps>GetText i18n function
'--------------------------------------

Option Explicit

'----- Class property variables
Private cpMxControls                    As Collection


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get MxControls() As Collection
    Set MxControls = cpMxControls
End Property

Public Property Get UfI18nID() As peI18N_CONTAINER_NAMES
    UfI18nID = peI18N_CONTAINER_NAME_UFGROUPSMODIFY
End Property


'----------------------------------------------------------
' Events (UserForm)
'----------------------------------------------------------

Private Sub UserForm_Initialize()

    On Error GoTo ErrH:
    
    Set cpMxControls = New Collection

'---- Localizes form
    ThisWorkbook.Maps.MapsLocalizer.LocalizeForm Me
    
'---- Initializes Map>UForms.ActiveUForm
    If Not ThisWorkbook.Maps.ActiveMap Is Nothing Then
        Set ThisWorkbook.Maps.ActiveMap.UForms.ActiveUForm = Me
    Else
        MsgBox GetText("UFM_UFGRMDFY_MSG_TEXT_LOADINGERROR"), vbExclamation
    End If
    
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Initialize", Err.Description, Erl

End Sub

Private Sub UserForm_Layout()

    On Error GoTo ErrH:

Dim sUfName As String

    sUfName = Me.Name
    With ThisWorkbook.Maps.ActiveMap.UForms(sUfName).CtrlEventsBridge
    If Not .IsRunning Then .RunControlEventsWatcher Me
    End With

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, sUfName & ".UserForm_Layout", Err.Description, Erl

End Sub

Private Sub UserForm_Activate()

    On Error GoTo ErrH:

Dim mxSct       As mxSector
Dim mxSctGrp    As mxSectorsGroup
Dim sLstBxPrefx As String, sLstLblTxtBxPrefx As String
Dim i           As Long, j As Long

    With ThisWorkbook.Maps.ActiveMap

'---- Changes UForm width according to groups count : the form has a narrow two-slot layout and
'     a wide four-slot one. This is about the layout, not about a limit on groups
    If .GroupsCount > 2 Then
        Me.Width = 620
        CmdBtn_GrpsMdf_0_grpShp_AAA.Left = CmdBtn_GrpsMdf_0_grpShp_AAA.Left + 155
        CmdBtn_CnclMdf_0_grpShp_AAA.Left = CmdBtn_CnclMdf_0_grpShp_AAA.Left + 155
    End If

'---- Adding is offered while a free slot remains
    CmdBtn_AddGrps_0_grpShp_AAA.Visible = _
        (.GroupsCount < ThisWorkbook.Maps.MapsMaxGroupsCountForModifctn)

'---- Fills listboxes
    sLstBxPrefx = .MapIDsHandler.SetControlName(peCLstBx, peLstMdfy, peLevel0, peGroup, peShape, peGroupObjType, "0")
    sLstLblTxtBxPrefx = .MapIDsHandler.SetControlName(peCTxBox, peGrpLabl, peLevel0, peGroup, peShape, peGroupObjType, "0")
    i = 1
    For Each mxSctGrp In .SectorsGroups
        j = 0
        'Fills listbox
        For Each mxSct In .Sectors
            If .MapIDsHandler.HasIDPrefix(mxSct.GroupedID, mxSctGrp.GroupID) Then
                With Me.Controls(sLstBxPrefx & i)
                .AddItem mxSct.GetLabel
                .List(j, peCTL_CLSTBX_COLINDX_UFGMOD_SECTRPARENTEDID) = mxSct.ParentedID
                j = j + 1
                End With
            End If
        Next
        'Sorts listbox
        If Me.Controls(sLstBxPrefx & i).ListCount > 1 Then
            With Me.Controls(sLstBxPrefx & i)
                .List = fmodArraysFunctions.SortedRowsByTextColumn(.List, 0)
            End With
        End If
        'Fills textbox associated with list box
        Me.Controls(sLstLblTxtBxPrefx & i).Value = mxSctGrp.GetLabel(peFCT_UFFRMT_LBLSETG_SHORTLBL)
        'Increments counter
        i = i + 1
    Next
    
    With .UForms(Me.Name)

'---- Initializes Map>UForms(Me).EventsEnabled
    .EventsEnabled = True

'---- Sets controls events (except OnEnter)
    .RegisterControlsAsMxControl Me.MxControls
        
'---- Instantiates Map>UForms(Me).UserFormMxControls
    Set .UserFormMxControls = Me.MxControls

    End With
    End With

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Activate", Err.Description, Erl

End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)

    On Error GoTo ErrH:

Dim oCtrl       As MSForms.control
Dim cLstBoxes   As Collection
Dim cTxtBoxes   As Collection

    With ThisWorkbook.Maps.ActiveMap

'---- Cases when Uform is unloaded and nothing happens
    
    '-- Closing from upper right UForm x
    If CloseMode <> 1 Then ' =1 means unloading from Unload statement, =0 means upper right x was used
        MsgBox GetText("UFM_UFGRMDFY_MSG_TEXT_NOMODIFICATION"), vbInformation
        Exit Sub
    End If

    '-- Cancel command button was hit
    If Not .UForms(Me.Name).CallerControl Is Nothing Then
        If .MapIDsHandler.HasControlPrefix(.UForms(Me.Name).CallerControl.Name, peCmdBtn, peCnclMdf) Then
            MsgBox GetText("UFM_UFGRMDFY_MSG_TEXT_NOMODIFICATION"), vbInformation
            Exit Sub
        End If
    End If
    
'---- Modifies groups or exits without modification if form is not properly filled
    Set cLstBoxes = New Collection
    Set cTxtBoxes = New Collection
    For Each oCtrl In Me.Controls
        If TypeOf oCtrl Is MSForms.ListBox Then cLstBoxes.Add oCtrl, oCtrl.Name
        If TypeOf oCtrl Is MSForms.TextBox Then cTxtBoxes.Add oCtrl, oCtrl.Name
    Next
    Cancel = .SectorsGroups.ModifyGroups(cLstBoxes, cTxtBoxes)

    End With

    GoTo ExitSub:

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_QueryClose", Err.Description, Erl

ExitSub:
'---- Unhooks the control event sinks while the controls are still alive. Releases nothing :
'     the wrapper's teardown is deferred. Skipped when ModifyGroups cancelled the close
    If Cancel = 0 Then
        On Error Resume Next
        ThisWorkbook.Maps.ActiveMap.UForms(Me.Name).ReleaseControls
        On Error GoTo 0
    End If

End Sub

Private Sub UserForm_Terminate()

    On Error GoTo ErrH:
    
    With ThisWorkbook.Maps.ActiveMap.UForms
        .Item(Me.Name).CtrlEventsBridge.EndControlEventsWatcher
        .Remove Me.Name
        Set .ActiveUForm = Nothing
    End With

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Terminate", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Wrapper for ThisWorkbook.Maps.MapsLocalizer.GetText function
'-- Prerequisites : None
'-- Invoked       : Me>UserForm_Initialize, >UserForm_QueryClose
'-- Args          : text ID
'-- Returns       : localized text
'----------------------------------------------------------
Private Function GetText(ByVal sText As String) As String
    GetText = ThisWorkbook.Maps.MapsLocalizer.GetText(sText)
End Function



