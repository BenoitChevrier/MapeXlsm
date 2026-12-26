VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxUfCtrlEventsHReloadShpAttribs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.0
' Licensed under the MapeXlsm License 1.0
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Class name    :   mxUfCtrlEventsHReloadShpAttribs
' Hierarchy     :   ThisWorkbook > mxMaps > mxMap > mxUForms > mxUForm > mxUfCtrlEventsHReloadShpAttribs
' Purpose       :   Per-userform control-event action handler for ufReloadShapesAttributes
' Depends on    :   mxUfCtrlEventsHandlerI, mxUForm, mxMap, mxMapIDsHandler, mxMapShapes,
'                   gpcDictionary, MSForms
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
'
'-- Interface entry (mxUfCtrlEventsHandlerI)
' Private mxUfCtrlEventsHandlerI_HandleControlEvent                                     : dispatches a control event, by eventName, to a Route* router
'
'-- Router
' Private RouteCmdBtnClick            (ByVal oCtrl As MSForms.control)                  : routes a command-button Click to its action
'
'-- Actions
' Private ToggleCells                 (ByVal oForm As Object, ByVal sFunction As String, _
'                                      ByVal sRowKey As String)                         : (un)ticks a row or a column of the grid
' Private ApplyReload                 (ByVal oCtrl As MSForms.control)                  : LoadFmt : applies the selected categories' snapshot restore, then closes
'
'--------------------------------------

Option Explicit

Implements mxUfCtrlEventsHandlerI


Private cpParentMxUForm             As mxUForm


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
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Interface contract implementation : dispatches the control event,
'                   by eventName, to the matching Route* router (only CmdBtn_Click here).
'-- Prerequisites : ParentMxUForm set.
'-- Invoked       : mxUfCtrlEventsDispatcher (control WithEvents sinks)
'-- Args          : eventName - the event key (only "CmdBtn_Click" is handled)
'                   oCtrl     - the control that raised it
'                   avArgs    - optional extra event args (Variant, unused here)
'----------------------------------------------------------
Private Sub mxUfCtrlEventsHandlerI_HandleControlEvent( _
    ByVal eventName As String, ByVal oCtrl As MSForms.control, Optional ByVal avArgs As Variant)

    On Error GoTo ErrH:

    Select Case eventName
        Case "CmdBtn_Click": RouteCmdBtnClick oCtrl
    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHReloadShpAttribs.mxUfCtrlEventsHandlerI_HandleControlEvent", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Routes a command-button Click : a row head (SlctAtt), a column head (a category),
'                   the restore button (LoadFmt)
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl - the command button that raised the event
'----------------------------------------------------------
Private Sub RouteCmdBtnClick(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim sFunction   As String

    sFunction = Me.MapIDsHandler.GetControlFunction(oCtrl.Name)

    Select Case True
        Case sFunction = Me.MapIDsHandler.SetControlFunction(peSlctAtt)
            ToggleCells oCtrl.Parent, vbNullString, Me.MapIDsHandler.GetControlNameTail(oCtrl.Name)
        Case sFunction = Me.MapIDsHandler.SetControlFunction(peLoadFmt)
            ApplyReload oCtrl
        Case Me.ParentMap.MapShapes.CategoryBitOfFunction(sFunction) <> 0
            ToggleCells oCtrl.Parent, sFunction, vbNullString
    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHReloadShpAttribs.RouteCmdBtnClick", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : (Un)ticks the cells of a row or of a column : all ticked -> untick them all ;
'                   otherwise -> tick them all
'-- Prerequisites : none
'-- Invoked       : Me>RouteCmdBtnClick
'-- Args          : oForm     - the form
'                   sFunction - the column's category function ; "" for a row
'                   sRowKey   - the row's key ; "" for a column
'----------------------------------------------------------
Private Sub ToggleCells(ByVal oForm As Object, ByVal sFunction As String, ByVal sRowKey As String)

    On Error GoTo ErrH:

Dim oCtrl       As MSForms.control
Dim cCells      As Collection
Dim bTarget     As Boolean

    Set cCells = New Collection
    For Each oCtrl In oForm.Controls
        If TypeOf oCtrl Is MSForms.Checkbox Then
            If (Len(sFunction) = 0 Or Me.MapIDsHandler.GetControlFunction(oCtrl.Name) = sFunction) _
               And (Len(sRowKey) = 0 Or Me.MapIDsHandler.GetControlNameTail(oCtrl.Name) = sRowKey) Then
                cCells.Add oCtrl
                If Not oCtrl.Value Then bTarget = True
            End If
        End If
    Next oCtrl

    Me.ParentMxUForm.EventsEnabled = False
    For Each oCtrl In cCells
        oCtrl.Value = bTarget
    Next oCtrl
    Me.ParentMxUForm.EventsEnabled = True

    Exit Sub

ErrH:
    Me.ParentMxUForm.EventsEnabled = True
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHReloadShpAttribs.ToggleCells", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : "Load formatting" action : aggregates the ticked category
'                   checkboxes into a per-section bitmask, applies the selective snapshot
'                   restore, persists the shapes-attributes table, then closes the userform.
'-- Prerequisites : ParentMap set and MapShapes.HasFormattingSnapshot True.
'-- Invoked       : Me>RouteCmdBtnClick
'-- Args          : oCtrl - the LoadFmt button (its Parent holds the checkboxes)
'----------------------------------------------------------
Private Sub ApplyReload(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim oChild          As MSForms.control
Dim dctSelection    As gpcDictionary
Dim sKey            As String
Dim lBit            As peFCT_UFRLDA_CATGRIES_OPTIONS

    If Me.ParentMap Is Nothing Then Exit Sub

    If Not Me.ParentMap.MapShapes.HasFormattingSnapshot Then
        MsgBox ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFRLDSHP_MSG_TEXT_NOSNAPSHOT"), vbExclamation
        Exit Sub
    End If

    Set dctSelection = New gpcDictionary

    For Each oChild In oCtrl.Parent.Controls
        If TypeOf oChild Is MSForms.Checkbox Then
            If oChild.Value Then
                lBit = Me.ParentMap.MapShapes.CategoryBitOfFunction(Me.MapIDsHandler.GetControlFunction(oChild.Name))
                If lBit <> 0 Then
                    sKey = Me.MapIDsHandler.GetControlNameTail(oChild.Name)
                    If dctSelection.Exists(sKey) Then
                        dctSelection(sKey) = dctSelection(sKey) Or lBit
                    Else
                        dctSelection.Add sKey, lBit
                    End If
                End If
            End If
        End If
    Next

    If dctSelection.Count > 0 Then
        Me.ParentMap.MapShapes.RestoreFormattingSnapshot dctSelection
        Me.ParentMap.MapShapes.SaveMapShapesAttributesTable
    End If

    Unload oCtrl.Parent

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHReloadShpAttribs.ApplyReload", Err.Description, Erl

End Sub
