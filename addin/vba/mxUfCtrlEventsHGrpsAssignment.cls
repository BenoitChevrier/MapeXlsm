VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxUfCtrlEventsHGrpsAssignment"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
' Licensed under the MapeXlsm License 1.1
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Class name    :   mxUfCtrlEventsHGrpsAssignment
' Hierarchy     :   ThisWorkbook > mxMaps > mxMap > mxUForms > mxUForm > mxUfCtrlEventsHGrpsAssignment
' Purpose       :   Per-userform control-event action handler for ufGroupsAssignment : routes the
'                   clicks and the label edits to the form, which owns the rows it builds
' Depends on    :   mxUfCtrlEventsHandlerI, mxUForm, mxMap, mxMapIDsHandler, ufGroupsAssignment, MSForms
' Implements    :   mxUfCtrlEventsHandlerI
'------------------------------------------------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' ParentMxUForm                         mxUForm                             Read-Write  : owning userform wrapper (set via the mxUfCtrlEventsHandlerI contract)
' ParentMap                             mxMap                               Read-Only   : shortcut for ParentMxUForm.ParentMap
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : shortcut for ParentMxUForm.MapIDsHandler
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' === Interface entry (mxUfCtrlEventsHandlerI) ===
' Private mxUfCtrlEventsHandlerI_HandleControlEvent  : dispatches a control event, by eventName, to a Route* router
'
' === Routers ===
' Private RouteCmdBtnClick            (ByVal oCtrl As MSForms.control)                  : routes a command-button Click to its action
' Private RouteCTgBtnClick            (ByVal oCtrl As MSForms.control)                  : routes a toggle-button Click to its action
' Private RouteCTxBoxChange           (ByVal oCtrl As MSForms.control)                  : routes a textbox Change to its action
'
' === Actions ===
' Private AddGrps                     ()                                                : CmdBtn_Click : adds an empty group row
' Private CnclMdf                     (ByRef oArgCtrl As MSForms.control)               : CmdBtn_Click : cancels, closes the userform
' Private GrpsMdf                     ()                                                : CmdBtn_Click : validates, closes the userform
' Private GrpTggl                     (ByVal oCtrl As MSForms.control)                  : CTgBtn_Click : deactivates / reactivates a group
' Private GrpLabl                     (ByVal oCtrl As MSForms.control)                  : CTxBox_Change : shows the label in every sector list
'--------------------------------------

Option Explicit

Implements mxUfCtrlEventsHandlerI


'----- Class properties variables
Private cpParentMxUForm                 As mxUForm


'----------------------------------------------------------
' Properties : Interface implementation : mxUfCtrlEventsHandlerI
'----------------------------------------------------------

''''''''''''''
' ParentMxUForm
''''''''''''''
Private Property Set mxUfCtrlEventsHandlerI_ParentMxUForm(ByVal mxUf As mxUForm)
    Set cpParentMxUForm = mxUf
End Property

Private Property Get mxUfCtrlEventsHandlerI_ParentMxUForm() As mxUForm
    Set mxUfCtrlEventsHandlerI_ParentMxUForm = cpParentMxUForm
End Property

Public Property Get ParentMxUForm() As mxUForm
    Set ParentMxUForm = cpParentMxUForm
End Property

''''''''''''''
' ParentMap
''''''''''''''
Private Property Get mxUfCtrlEventsHandlerI_ParentMap() As mxMap
    Set mxUfCtrlEventsHandlerI_ParentMap = cpParentMxUForm.ParentMap
End Property

Public Property Get ParentMap() As mxMap
    Set ParentMap = mxUfCtrlEventsHandlerI_ParentMap
End Property

''''''''''''''
' MapIDsHandler
''''''''''''''
Private Property Get mxUfCtrlEventsHandlerI_MapIDsHandler() As mxMapIDsHandler
    Set mxUfCtrlEventsHandlerI_MapIDsHandler = cpParentMxUForm.MapIDsHandler
End Property

Public Property Get MapIDsHandler() As mxMapIDsHandler
    Set MapIDsHandler = mxUfCtrlEventsHandlerI_MapIDsHandler
End Property


'----------------------------------------------------------
' Methods : Interface implementation : mxUfCtrlEventsHandlerI
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Interface contract implementation : dispatches the event, by eventName, to the
'                   matching Route* router ; nothing runs while the form is being built
'-- Prerequisites : ParentMxUForm set
'-- Invoked       : mxUfCtrlEventsDispatcher (control WithEvents sinks)
'-- Args          : eventName - the event key (e.g. "CmdBtn_Click")
'                   oCtrl     - the control that raised it
'                   avArgs    - optional extra event args (unused here)
'-- N.B           : no OnEnter / OnExit here : the ActiveControl watcher sees the form's own controls,
'                   not those inside a frame, and every editable control of this form sits in a frame
'----------------------------------------------------------
Private Sub mxUfCtrlEventsHandlerI_HandleControlEvent( _
    ByVal eventName As String, _
    ByVal oCtrl As MSForms.control, _
    Optional ByVal avArgs As Variant)

    On Error GoTo ErrH:

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    Select Case eventName
        Case "CmdBtn_Click"
            RouteCmdBtnClick oCtrl
        Case "CTgBtn_Click"
            RouteCTgBtnClick oCtrl
        Case "CTxBox_Change"
            RouteCTxBoxChange oCtrl
    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHGrpsAssignment.mxUfCtrlEventsHandlerI_HandleControlEvent", Err.Description, Erl

End Sub


'--------------------------
' Routers
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Routes a command-button Click to its action, by control function
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl - the control that raised the event
'----------------------------------------------------------
Private Sub RouteCmdBtnClick(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

    Select Case Me.MapIDsHandler.GetControlFunction(oCtrl.Name)
        Case "AddGrps"
            AddGrps
        Case "CnclMdf"
            CnclMdf oCtrl
        Case "GrpsMdf"
            GrpsMdf
    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHGrpsAssignment.RouteCmdBtnClick", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Routes a toggle-button Click to its action, by control function
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl - the control that raised the event
'----------------------------------------------------------
Private Sub RouteCTgBtnClick(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

    Select Case Me.MapIDsHandler.GetControlFunction(oCtrl.Name)
        Case "GrpTggl"
            GrpTggl oCtrl
    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHGrpsAssignment.RouteCTgBtnClick", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Routes a textbox Change to its action, by control function
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl - the control that raised the event
'----------------------------------------------------------
Private Sub RouteCTxBoxChange(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

    Select Case Me.MapIDsHandler.GetControlFunction(oCtrl.Name)
        Case "GrpLabl"
            GrpLabl oCtrl
    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHGrpsAssignment.RouteCTxBoxChange", Err.Description, Erl

End Sub


'--------------------------
' Actions
'--------------------------

'----------------------------------------------------------
'-- Purpose       : CmdBtn_Click action : adds an empty, active group row
'-- Prerequisites : none
'-- Invoked       : Me>RouteCmdBtnClick
'----------------------------------------------------------
Private Sub AddGrps()

    On Error GoTo ErrH:

    Me.ParentMxUForm.UserForm.AddGroupRow

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHGrpsAssignment.AddGrps", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : CmdBtn_Click action : cancels the modification and closes the userform
'-- Prerequisites : none
'-- Invoked       : Me>RouteCmdBtnClick
'-- Args          : oArgCtrl - the Cancel button : ufGroupsAssignment>UserForm_QueryClose reads it
'----------------------------------------------------------
Private Sub CnclMdf(ByRef oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    Set Me.ParentMxUForm.CallerControl = oArgCtrl
    Set Me.ParentMxUForm.CallerControlParentMxUForm = Me.ParentMxUForm
    Unload Me.ParentMxUForm.UserForm
    Set Me.ParentMxUForm.CallerControl = Nothing

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHGrpsAssignment.CnclMdf", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : CmdBtn_Click action : validates by closing the userform (the assignment is applied
'                   on unload, or the form stays open when it is incomplete)
'-- Prerequisites : none
'-- Invoked       : Me>RouteCmdBtnClick
'----------------------------------------------------------
Private Sub GrpsMdf()

    On Error GoTo ErrH:

    Unload Me.ParentMxUForm.UserForm

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHGrpsAssignment.GrpsMdf", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : CTgBtn_Click action : deactivates or reactivates a group row
'-- Prerequisites : none
'-- Invoked       : Me>RouteCTgBtnClick
'-- Args          : oCtrl - the toggle button of the row
'----------------------------------------------------------
Private Sub GrpTggl(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

    Me.ParentMxUForm.UserForm.ToggleGroupRow oCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHGrpsAssignment.GrpTggl", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : CTxBox_Change action : the label being typed shows at once in every sector list
'-- Prerequisites : none
'-- Invoked       : Me>RouteCTxBoxChange
'-- Args          : oCtrl - the label textbox of the row
'----------------------------------------------------------
Private Sub GrpLabl(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

    Me.ParentMxUForm.UserForm.RenameGroupRow oCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHGrpsAssignment.GrpLabl", Err.Description, Erl

End Sub
