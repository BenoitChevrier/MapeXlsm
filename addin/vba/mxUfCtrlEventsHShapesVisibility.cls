VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxUfCtrlEventsHShapesVisibility"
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
' Class name    :   mxUfCtrlEventsHShapesVisibility
' Hierarchy     :   ThisWorkbook > mxMaps > mxMap > mxUForms > mxUForm > mxUfCtrlEventsHShapesVisibility
' Purpose       :   Per-userform control-event action handler for ufShapesVisibility
' Depends on    :   mxUfCtrlEventsHandlerI, mxUForm, mxMap, mxMapIDsHandler, mxMapShapes, mxSectorShape, mxUfCtrlEventsBridge
' Implements    :   mxUfCtrlEventsHandlerI
'
'------------------------------------------------------------------------------

'--------------------------------------
' Enumerations
'--------------------------------------
' Private Type ctCtlProperties                                                          : the segments read off a control name : type, function, data-shape type, token, level
'--------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' ParentMxUForm                         mxUForm                                 Read-Write  : owning userform wrapper (set via the mxUfCtrlEventsHandlerI contract)
' ParentMap                             mxMap                                   Read-Only   : shortcut for ParentMxUForm.ParentMap
' MapIDsHandler                         mxMapIDsHandler                         Read-Only   : shortcut for ParentMxUForm.MapIDsHandler
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' === Interface entry (mxUfCtrlEventsHandlerI) ===
' Private mxUfCtrlEventsHandlerI_HandleControlEvent                                         : dispatches a control event, by eventName, to a Route* router
'
' === Routers ===
' Private RouteChkBoxClick            (ByVal oCtrl As MSForms.control)                      : routes a checkbox Click to a Dspl/Hide action
' Private RouteCmdBtnClick            (ByVal oCtrl As MSForms.control)                      : routes a command-button Click to a Dspl/Hide action
' Private RouteCLstBxBeforeDragOver   (ByVal oCtrl As MSForms.control, _
'                                      ByVal avArgs As Variant)                             : routes a listbox BeforeDragOver to a Dspl/Hide action
' Private RouteCLstBxBeforeDropOrPaste(ByVal oCtrl As MSForms.control, _
'                                      ByVal avArgs As Variant)                             : routes a listbox BeforeDropOrPaste to a Dspl/Hide action
' Private RouteCLstBxMouseMove        (ByVal oCtrl As MSForms.control, _
'                                      ByVal avArgs As Variant)                             : routes a listbox MouseMove to a Dspl/Hide action
' Private RouteCTxBoxOnExit           (ByVal ctrl As MSForms.control)                       : repaints the userform after a textbox exit
'
' === Actions (Display / Hide pairs) ===
' Private DsplShp_ChkBox              (ByRef oArgCtrl As MSForms.control)                   : ChkBox_Click : (de)selects all 'display' items, syncs paired checkboxes
' Private HideShp_ChkBox              (ByRef oArgCtrl As MSForms.control)                   : ChkBox_Click : (de)selects all 'hide' items, syncs paired checkboxes
' Private DsplShp_CmdBtn              (ByRef oArgCtrl As MSForms.control)                   : CmdBtn_Click : moves selected shapes hide->display and shows them
' Private HideShp_CmdBtn              (ByRef oArgCtrl As MSForms.control)                   : CmdBtn_Click : moves selected shapes display->hide and hides them
' Private DsplShp_BeforeDragOver      (ByVal ctrl As MSForms.control, ByVal args As Variant): CLstBx_BeforeDragOver : forwards to bridge, then shows dropped shapes
' Private HideShp_BeforeDragOver      (ByVal ctrl As MSForms.control, ByVal args As Variant): CLstBx_BeforeDragOver : forwards to bridge, then hides dropped shapes
' Private DsplShp_BeforeDropOrPaste   (ByVal ctrl As MSForms.control, ByVal args As Variant): CLstBx_BeforeDropOrPaste : forwards to bridge, then shows dropped shapes
' Private HideShp_BeforeDropOrPaste   (ByVal ctrl As MSForms.control, ByVal args As Variant): CLstBx_BeforeDropOrPaste : forwards to bridge, then hides dropped shapes
' Private DsplShp_AfterDragAndDrop    (ByVal ctrl As MSForms.control)                       : shows every shape selected in the 'display' listbox
' Private HideShp_AfterDragAndDrop    (ByVal ctrl As MSForms.control)                       : hides every shape selected in the 'hide' listbox
' Private DsplShp_MouseMove           (ByVal ctrl As MSForms.control, _
'                                      ByVal avArgs As Variant)                             : CLstBx_MouseMove : forwards to bridge
' Private HideShp_MouseMove           (ByVal ctrl As MSForms.control, _
'                                      ByVal avArgs As Variant)                             : CLstBx_MouseMove : forwards to bridge
'
' === Helpers ===
' Private SetMapShapeVisible          (ByVal sShpID As String, ByVal bVisible As Boolean)   : sets a shape's visibility (all sector parts, or a single data shape)
' Private SetControlPrefix            (ByVal eCtlType As peCTL_ALLUFS_CTLTYPES, _
'                                      Optional ByVal eFunctions As peCTL_ALLUFS_CTLFCTNS) _
'                                                                                 As String : the control-name prefix for a type/function
'--------------------------------------

Option Explicit

Implements mxUfCtrlEventsHandlerI


'----- Class properties variables
Private cpParentMxUForm                 As mxUForm

'---- Class variables
Private ctCtlPrpts As ctCtlProperties

'---- Class types
Private Type ctCtlProperties
    sCtlType                            As String
    sCtlFunction                        As String
    sDShpType                           As String
    sDShpTypeTokenID                    As String
    iDShpTypeTokenIDSerial              As Integer
    sLvl                                As String
End Type

'----- Class constants
Private Const ciCTL_UFFORMTG_CMBBOX_POSN_INDEXNOCHANGE As Integer = 0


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
'-- Purpose       : Interface contract implementation : reads the control's IDs then
'                   dispatches the event, by eventName, to the matching Route* router.
'-- Prerequisites : ParentMxUForm set.
'-- Invoked       : mxUfCtrlEventsDispatcher (control WithEvents sinks),
'                   mxUfCtrlEventsBridge (textbox pseudo-events + shared ListBox drag&drop)
'-- Args          : eventName - the event key (e.g. "CmdBtn_Click")
'                   oCtrl     - the control that raised it
'                   avArgs    - optional extra event args (Variant)
'----------------------------------------------------------
Private Sub mxUfCtrlEventsHandlerI_HandleControlEvent( _
    ByVal eventName As String, _
    ByVal oCtrl As MSForms.control, _
    Optional ByVal avArgs As Variant)

    On Error GoTo ErrH:

    With Me.MapIDsHandler
        ctCtlPrpts.sCtlType = .GetControlType(oCtrl.Name)
        ctCtlPrpts.sCtlFunction = .GetControlFunction(oCtrl.Name)
        ctCtlPrpts.sLvl = .GetLvlFromID(oCtrl.Name)
        ctCtlPrpts.sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCtrl.Name)
        ctCtlPrpts.sDShpType = .GetDataShapeTypeFromID(oCtrl.Name)
        On Error Resume Next
        ctCtlPrpts.iDShpTypeTokenIDSerial = CInt(.GetIDSerialNumber(oCtrl.Name))
        Err.Clear: On Error GoTo ErrH:
    End With

    Select Case eventName

        Case "ChkBox_Click":             RouteChkBoxClick oCtrl
        Case "CLstBx_BeforeDragOver":    RouteCLstBxBeforeDragOver oCtrl, avArgs
        Case "CLstBx_BeforeDropOrPaste": RouteCLstBxBeforeDropOrPaste oCtrl, avArgs
        Case "CLstBx_MouseMove":         RouteCLstBxMouseMove oCtrl, avArgs
        Case "CmdBtn_Click":             RouteCmdBtnClick oCtrl
        Case "CTxBox_OnExit":            RouteCTxBoxOnExit oCtrl
        
    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHShapesVisibility.mxUfCtrlEventsHandlerI_HandleControlEvent", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Methods (own)
'----------------------------------------------------------


'--------------------------
' Routers
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Routes a checkbox Click to the ufShapesVisibility Dspl/Hide action
'                   matching the control function (DsplShp / HideShp).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl - the control that raised the event
'----------------------------------------------------------
Private Sub RouteChkBoxClick(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

    Select Case ctCtlPrpts.sCtlFunction
        
        Case "DsplShp": DsplShp_ChkBox oCtrl
        Case "HideShp": HideShp_ChkBox oCtrl

    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHShapesVisibility.RouteChkBoxClick", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Routes a command-button Click to the ufShapesVisibility Dspl/Hide action
'                   matching the control function (DsplShp / HideShp).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl - the control that raised the event
'----------------------------------------------------------
Private Sub RouteCmdBtnClick(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

    Select Case ctCtlPrpts.sCtlFunction
        
        Case "DsplShp": DsplShp_CmdBtn oCtrl
        Case "HideShp": HideShp_CmdBtn oCtrl

    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHShapesVisibility.RouteCmdBtnClick", Err.Description, Erl

End Sub


'----------------------------------------------------------
'-- Purpose       : Routes a listbox BeforeDragOver to the ufShapesVisibility Dspl/Hide
'                   action matching the control function (DsplShp / HideShp).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl  - the control that raised the event
'                   avArgs - the extra event args (Variant array)
'----------------------------------------------------------
Private Sub RouteCLstBxBeforeDragOver(ByVal oCtrl As MSForms.control, ByVal avArgs As Variant)

    On Error GoTo ErrH:

    Select Case Me.MapIDsHandler.GetControlFunction(oCtrl.Name)
        Case "DsplShp": DsplShp_BeforeDragOver oCtrl, avArgs
        Case "HideShp": HideShp_BeforeDragOver oCtrl, avArgs
    End Select
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHShapesVisibility.RouteCLstBxBeforeDragOver", Err.Description, Erl

End Sub


'----------------------------------------------------------
'-- Purpose       : Routes a listbox BeforeDropOrPaste to the ufShapesVisibility Dspl/Hide
'                   action matching the control function (DsplShp / HideShp).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl  - the control that raised the event
'                   avArgs - the extra event args (Variant array)
'----------------------------------------------------------
Private Sub RouteCLstBxBeforeDropOrPaste(ByVal oCtrl As MSForms.control, ByVal avArgs As Variant)

    On Error GoTo ErrH:

    Select Case Me.MapIDsHandler.GetControlFunction(oCtrl.Name)
        Case "DsplShp": DsplShp_BeforeDropOrPaste oCtrl, avArgs
        Case "HideShp": HideShp_BeforeDropOrPaste oCtrl, avArgs
    End Select
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHShapesVisibility.RouteCLstBxBeforeDropOrPaste", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Routes a listbox MouseMove to the ufShapesVisibility Dspl/Hide
'                   action matching the control function (DsplShp / HideShp).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl  - the control that raised the event
'                   avArgs - the extra event args (Variant array)
'----------------------------------------------------------
Private Sub RouteCLstBxMouseMove(ByVal oCtrl As MSForms.control, ByVal avArgs As Variant)

    On Error GoTo ErrH:
    Select Case Me.MapIDsHandler.GetControlFunction(oCtrl.Name)
        Case "DsplShp": DsplShp_MouseMove oCtrl, avArgs
        Case "HideShp": HideShp_MouseMove oCtrl, avArgs
    End Select
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHShapesVisibility.RouteCLstBxMouseMove", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : CTxBox_OnExit action : repaints the userform to preserve the
'                   post-OnExit visual refresh.
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : ctrl - the textbox that raised the event
'----------------------------------------------------------
Private Sub RouteCTxBoxOnExit(ByVal ctrl As MSForms.control)
    Me.ParentMxUForm.UserForm.Repaint   ' preserves the post-OnExit visual refresh
End Sub



'--------------------------
' Actions : display/hide pairs
'--------------------------

'----------------------------------------------------------
'-- Purpose       : ChkBox_Click action : selects or clears every item of the 'display'
'                   listbox, then resets the paired 'hide' checkbox and the caller control.
'-- Prerequisites : ParentMxUForm.EventsEnabled.
'-- Invoked       : RouteChkBoxClick
'-- Args          : oArgCtrl - the DsplShp checkbox that raised the event
'----------------------------------------------------------
Private Sub DsplShp_ChkBox(ByRef oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim oLstBx      As MSForms.ListBox
Dim oHideChkBox As MSForms.Checkbox
Dim i           As Long

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    Set oLstBx = Me.ParentMxUForm.UserForm.Controls(Me.MapIDsHandler.SetControlNameWithGenericLevelAndSuffix(peCLstBx, peDsplShp))
    If oArgCtrl.Value = True Then
        For i = 0 To oLstBx.ListCount - 1
            oLstBx.Selected(i) = True
        Next i
    Else
        For i = 0 To oLstBx.ListCount - 1
            oLstBx.Selected(i) = False
        Next i
    End If

    Set oHideChkBox = Me.ParentMxUForm.UserForm.Controls(Me.MapIDsHandler.SetControlNameWithGenericLevelAndSuffix(peChkBox, peHideShp))
    With Me.ParentMxUForm
        oHideChkBox.Value = False
        .CallerControlParentMxUForm.EventsEnabled = False
        .CallerControl.Value = True
        .CallerControlParentMxUForm.EventsEnabled = True
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHShapesVisibility.DsplShp_ChkBox", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : ChkBox_Click action : selects or clears every item of the 'hide'
'                   listbox, then resets the paired 'display' checkbox and the caller control.
'-- Prerequisites : ParentMxUForm.EventsEnabled.
'-- Invoked       : RouteChkBoxClick
'-- Args          : oArgCtrl - the HideShp checkbox that raised the event
'----------------------------------------------------------
Private Sub HideShp_ChkBox(ByRef oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim oLstBx      As MSForms.ListBox
Dim oDsplChkBox As MSForms.Checkbox
Dim i           As Long

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    Set oLstBx = Me.ParentMxUForm.UserForm.Controls(Me.MapIDsHandler.SetControlNameWithGenericLevelAndSuffix(peCLstBx, peHideShp))
    If oArgCtrl.Value = True Then
        For i = 0 To oLstBx.ListCount - 1
            oLstBx.Selected(i) = True
        Next i
    Else
        For i = 0 To oLstBx.ListCount - 1
            oLstBx.Selected(i) = False
        Next i
    End If

    Set oDsplChkBox = Me.ParentMxUForm.UserForm.Controls(Me.MapIDsHandler.SetControlNameWithGenericLevelAndSuffix(peChkBox, peDsplShp))
    With Me.ParentMxUForm
        oDsplChkBox.Value = False
        .CallerControlParentMxUForm.EventsEnabled = False
        .CallerControl.Value = False
        .CallerControlParentMxUForm.EventsEnabled = True
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHShapesVisibility.HideShp_ChkBox", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : CmdBtn_Click action : moves the selected shapes from the 'hide' list to
'                   the 'display' list, makes them visible, and refreshes the checkboxes and
'                   the actions multipage.
'-- Prerequisites : none
'-- Invoked       : RouteCmdBtnClick
'-- Args          : oArgCtrl - the DsplShp command button that raised the event
'----------------------------------------------------------
Private Sub DsplShp_CmdBtn(ByRef oArgCtrl As MSForms.control)

    On Error GoTo ErrH:
    

Dim oListBoxFrom        As MSForms.ListBox, oListBoxTo As MSForms.ListBox
Dim oChkBoxListBoxFrom  As MSForms.Checkbox, oChkBoxListBoxTo As MSForms.Checkbox
Dim sShpID              As String, sTypeTokenID As String
Dim iListBoxItemsCount  As Long
Dim i                   As Long
   
    With Me.MapIDsHandler
    
    Set oListBoxFrom = ParentMxUForm.UserForm.Controls(.SetControlNameWithGenericLevelAndSuffix(peCLstBx, peHideShp))
    Set oListBoxTo = ParentMxUForm.UserForm.Controls(.SetControlNameWithGenericLevelAndSuffix(peCLstBx, peDsplShp))
    Set oChkBoxListBoxFrom = ParentMxUForm.UserForm.Controls(.SetControlNameWithGenericLevelAndSuffix(peChkBox, peHideShp))
    Set oChkBoxListBoxTo = ParentMxUForm.UserForm.Controls(.SetControlNameWithGenericLevelAndSuffix(peChkBox, peDsplShp))
    sTypeTokenID = .GetDataShapeTypeTokenID(Me.ParentMxUForm.CallerControl.Name)

    iListBoxItemsCount = oListBoxFrom.ListCount - 1
    
    Do While i <= iListBoxItemsCount
        If oListBoxFrom.Selected(i) = True Then
            oListBoxTo.AddItem oListBoxFrom.List(i, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO1)
            oListBoxTo.List(oListBoxTo.ListCount - 1, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2) = oListBoxFrom.List(i, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2)
            oListBoxTo.Selected(oListBoxTo.ListCount - 1) = True
            
            sShpID = .GetIDWithoutSuffix(oListBoxFrom.List(i, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2)) & sTypeTokenID
            If Not .IsType(sShpID, peSector, peShape) Then _
                sShpID = Replace(sShpID, _
                        .GetIDDefaultLayerIDFromDTypeTokenID(.GetDataShapeTypeTokenID(oListBoxFrom.List(i, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2)), _
                                                             .GetLvlFromID(oListBoxFrom.List(i, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2)) & "1"), _
                        .GetIDDefaultLayerIDFromDTypeTokenID(sTypeTokenID)) 'TOIMPROVE(feat.):sector "1" must be replaced by layer serial
            SetMapShapeVisible sShpID, True
        
            oListBoxFrom.RemoveItem i
            i = i - 1
            iListBoxItemsCount = oListBoxFrom.ListCount - 1
        End If
        i = i + 1
    Loop
    
    End With
    
    Dim bAllSelected As Boolean, bAllSelected2 As Boolean
    bAllSelected = True: bAllSelected2 = True
    For i = 0 To oListBoxTo.ListCount - 1
    bAllSelected = bAllSelected And oListBoxTo.Selected(i)
    Next
    For i = 0 To oListBoxFrom.ListCount - 1
    bAllSelected2 = bAllSelected2 And oListBoxFrom.Selected(i)
    Next
    
    With Me.ParentMxUForm
        oChkBoxListBoxFrom.Value = bAllSelected2
        oChkBoxListBoxTo.Value = bAllSelected
    If oListBoxFrom.ListCount = 0 Then
        .CallerControlParentMxUForm.EventsEnabled = False
        .CallerControl.Value = True
        .CallerControlParentMxUForm.EventsEnabled = True
    ElseIf oListBoxTo.ListCount > 0 Then
        .CallerControlParentMxUForm.EventsEnabled = False
        .CallerControl.Value = Null
        .CallerControlParentMxUForm.EventsEnabled = True
    ElseIf oListBoxTo.ListCount = 0 Then
        .CallerControlParentMxUForm.EventsEnabled = False
        .CallerControl.Value = False
        .CallerControlParentMxUForm.EventsEnabled = True
    End If

    Dim oCtrl As MSForms.control, oCtrl2 As MSForms.control
    Dim vValue As Variant
    If IsNull(.CallerControl.Value) Then vValue = True Else vValue = .CallerControl.Value
    Set oCtrl = .CallerControlParentMxUForm.UserForm.Controls(SetControlPrefix(peCMltpg, peActions) _
        & Me.MapIDsHandler.GetLvlFromID(.CallerControl.Name) _
        & Me.MapIDsHandler.GetDataShapeTypeTokenID(.CallerControl.Name)) 'csCtlLvlType)
    For i = 0 To oCtrl.Pages.Count - 1
    For Each oCtrl2 In oCtrl.Pages(i).Controls: oCtrl2.Enabled = vValue: Next
    Next
    oCtrl.Enabled = vValue
    
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHShapesVisibility.DsplShp_CmdBtn", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : CmdBtn_Click action : moves the selected shapes from the 'display' list
'                   to the 'hide' list, makes them invisible, and refreshes the checkboxes
'                   and the actions multipage.
'-- Prerequisites : none
'-- Invoked       : RouteCmdBtnClick
'-- Args          : oArgCtrl - the HideShp command button that raised the event
'----------------------------------------------------------
Private Sub HideShp_CmdBtn(ByRef oArgCtrl As MSForms.control)

    On Error GoTo ErrH:
    

Dim oListBoxFrom        As MSForms.ListBox, oListBoxTo As MSForms.ListBox
Dim oChkBoxListBoxFrom  As MSForms.Checkbox, oChkBoxListBoxTo  As MSForms.Checkbox
Dim sShpID              As String, sTypeTokenID As String
Dim iListBoxItemsCount  As Long
Dim i                   As Long
   
    With Me.MapIDsHandler
    Set oListBoxFrom = ParentMxUForm.UserForm.Controls(.SetControlNameWithGenericLevelAndSuffix(peCLstBx, peDsplShp))
    Set oListBoxTo = ParentMxUForm.UserForm.Controls(.SetControlNameWithGenericLevelAndSuffix(peCLstBx, peHideShp))
    Set oChkBoxListBoxFrom = ParentMxUForm.UserForm.Controls(.SetControlNameWithGenericLevelAndSuffix(peChkBox, peDsplShp))
    Set oChkBoxListBoxTo = ParentMxUForm.UserForm.Controls(.SetControlNameWithGenericLevelAndSuffix(peChkBox, peHideShp))
    sTypeTokenID = Me.MapIDsHandler.GetDataShapeTypeTokenID(Me.ParentMxUForm.CallerControl.Name)

    iListBoxItemsCount = oListBoxFrom.ListCount - 1
    
    Do While i <= iListBoxItemsCount
        If oListBoxFrom.Selected(i) = True Then
            oListBoxTo.AddItem oListBoxFrom.List(i, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO1)
            oListBoxTo.List(oListBoxTo.ListCount - 1, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2) = oListBoxFrom.List(i, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2)
            oListBoxTo.Selected(oListBoxTo.ListCount - 1) = True
            
            sShpID = Me.MapIDsHandler.GetIDWithoutSuffix(oListBoxFrom.List(i, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2)) & sTypeTokenID
            If Not Me.MapIDsHandler.IsType(sShpID, peSector, peShape) Then _
                sShpID = Replace(sShpID, _
                        .GetIDDefaultLayerIDFromDTypeTokenID(.GetDataShapeTypeTokenID(oListBoxFrom.List(i, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2)), _
                                                             .GetLvlFromID(oListBoxFrom.List(i, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2)) & "1"), _
                        .GetIDDefaultLayerIDFromDTypeTokenID(sTypeTokenID)) 'TOIMPROVE(feat.):sector "1" must be replaced by layer serial
            SetMapShapeVisible sShpID, False
                    
            oListBoxFrom.RemoveItem i
            i = i - 1
            iListBoxItemsCount = oListBoxFrom.ListCount - 1
        End If
        i = i + 1
    Loop
    End With
  
    Dim bAllSelected As Boolean, bAllSelected2 As Boolean
    bAllSelected = True: bAllSelected2 = True
    For i = 0 To oListBoxTo.ListCount - 1
    bAllSelected = bAllSelected And oListBoxTo.Selected(i)
    Next
    For i = 0 To oListBoxFrom.ListCount - 1
    bAllSelected2 = bAllSelected2 And oListBoxFrom.Selected(i)
    Next
    
    With Me.ParentMxUForm
        oChkBoxListBoxFrom.Value = bAllSelected2
        oChkBoxListBoxTo.Value = bAllSelected
    If oListBoxFrom.ListCount = 0 Then
        .CallerControlParentMxUForm.EventsEnabled = False
        .CallerControl.Value = False
        .CallerControlParentMxUForm.EventsEnabled = True
    ElseIf oListBoxTo.ListCount > 0 Then
        .CallerControlParentMxUForm.EventsEnabled = False
        .CallerControl.Value = Null
        .CallerControlParentMxUForm.EventsEnabled = True
    ElseIf oListBoxTo.ListCount = 0 Then
        .CallerControlParentMxUForm.EventsEnabled = False
        .CallerControl.Value = True
        .CallerControlParentMxUForm.EventsEnabled = True
    End If

    Dim oCtrl As MSForms.control, oCtrl2 As MSForms.control
    Dim vValue As Variant
    If IsNull(.CallerControl.Value) Then vValue = True Else vValue = .CallerControl.Value
    Set oCtrl = .CallerControlParentMxUForm.UserForm.Controls(SetControlPrefix(peCMltpg, peActions) _
        & Me.MapIDsHandler.GetLvlFromID(.CallerControl.Name) _
        & Me.MapIDsHandler.GetDataShapeTypeTokenID(.CallerControl.Name)) 'csCtlLvlType)
    For i = 0 To oCtrl.Pages.Count - 1
    For Each oCtrl2 In oCtrl.Pages(i).Controls: oCtrl2.Enabled = vValue: Next
    Next
    oCtrl.Enabled = vValue
  
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHShapesVisibility.HideShp_CmdBtn", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : CLstBx_BeforeDragOver action : forwards the event to the shared
'                   ListBox drag&drop handler on CtrlEventsBridge, then shows the
'                   dropped shapes.
'-- Prerequisites : none
'-- Invoked       : RouteCLstBxBeforeDragOver
'-- Args          : ctrl - the listbox that raised the event
'                   args - the event args (Variant array)
'----------------------------------------------------------
Private Sub DsplShp_BeforeDragOver(ByVal ctrl As MSForms.control, ByVal args As Variant)

    On Error GoTo ErrH:

    Me.ParentMxUForm.CtrlEventsBridge.AllLstBxes_BeforeDragOver ctrl
    DsplShp_AfterDragAndDrop ctrl

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHShapesVisibility.DsplShp_BeforeDragOver", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : CLstBx_BeforeDragOver action : forwards the event to the shared
'                   ListBox drag&drop handler on CtrlEventsBridge, then hides the
'                   dropped shapes.
'-- Prerequisites : none
'-- Invoked       : RouteCLstBxBeforeDragOver
'-- Args          : ctrl - the listbox that raised the event
'                   args - the event args (Variant array)
'----------------------------------------------------------
Private Sub HideShp_BeforeDragOver(ByVal ctrl As MSForms.control, ByVal args As Variant)

    On Error GoTo ErrH:

    Me.ParentMxUForm.CtrlEventsBridge.AllLstBxes_BeforeDragOver ctrl
    HideShp_AfterDragAndDrop ctrl

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHShapesVisibility.HideShp_BeforeDragOver", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : CLstBx_BeforeDropOrPaste action : forwards the event to the shared
'                   ListBox drag&drop handler on CtrlEventsBridge, then shows the
'                   dropped shapes.
'-- Prerequisites : none
'-- Invoked       : RouteCLstBxBeforeDropOrPaste
'-- Args          : ctrl - the listbox that raised the event
'                   args - the event args (Variant array)
'----------------------------------------------------------
Private Sub DsplShp_BeforeDropOrPaste(ByVal ctrl As MSForms.control, ByVal args As Variant)

    On Error GoTo ErrH:

    Me.ParentMxUForm.CtrlEventsBridge.AllLstBxes_BeforeDropOrPaste ctrl, args(0), args(1), args(2), args(3), args(4)
    DsplShp_AfterDragAndDrop ctrl

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHShapesVisibility.DsplShp_BeforeDropOrPaste", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : CLstBx_BeforeDropOrPaste action : forwards the event to the shared
'                   ListBox drag&drop handler on CtrlEventsBridge, then hides the
'                   dropped shapes.
'-- Prerequisites : none
'-- Invoked       : RouteCLstBxBeforeDropOrPaste
'-- Args          : ctrl - the listbox that raised the event
'                   args - the event args (Variant array)
'----------------------------------------------------------
Private Sub HideShp_BeforeDropOrPaste(ByVal ctrl As MSForms.control, ByVal args As Variant)

    On Error GoTo ErrH:

    Me.ParentMxUForm.CtrlEventsBridge.AllLstBxes_BeforeDropOrPaste ctrl, args(0), args(1), args(2), args(3), args(4)
    HideShp_AfterDragAndDrop ctrl

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHShapesVisibility.HideShp_BeforeDropOrPaste", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Makes visible every shape whose item is selected in the 'display'
'                   listbox (run right after a drag&drop into it).
'-- Prerequisites : none
'-- Invoked       : DsplShp_BeforeDragOver, DsplShp_BeforeDropOrPaste
'-- Args          : ctrl - the source control (unused - kept for signature symmetry)
'----------------------------------------------------------
Private Sub DsplShp_AfterDragAndDrop(ByVal ctrl As MSForms.control)

    On Error GoTo ErrH:

    Dim oListBoxTo          As MSForms.ListBox
    Dim sShpID              As String, sTypeTokenID As String
    Dim i                   As Long

    Set oListBoxTo = Me.ParentMxUForm.UserForm.Controls(Me.MapIDsHandler.SetControlNameWithGenericLevelAndSuffix(peCLstBx, peDsplShp))
    sTypeTokenID = Me.MapIDsHandler.GetDataShapeTypeTokenID(Me.ParentMxUForm.CallerControl.Name)

    With Me.MapIDsHandler
        Do While i < oListBoxTo.ListCount
            If oListBoxTo.Selected(i) = True Then
                sShpID = .GetIDWithoutSuffix(oListBoxTo.List(i, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2)) & sTypeTokenID
                If Not .IsType(sShpID, peSector, peShape) Then _
                    sShpID = Replace(sShpID, _
                            .GetIDDefaultLayerIDFromDTypeTokenID(.GetDataShapeTypeTokenID(oListBoxTo.List(i, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2)), _
                                                                 .GetLvlFromID(oListBoxTo.List(i, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2)) & "1"), _
                            .GetIDDefaultLayerIDFromDTypeTokenID(sTypeTokenID))   'TOIMPROVE(feat.):sector "1" must be replaced by layer serial
                SetMapShapeVisible sShpID, True
            End If
            i = i + 1
        Loop
    End With

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHShapesVisibility.DsplShp_AfterDragAndDrop", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Makes invisible every shape whose item is selected in the 'hide'
'                   listbox (run right after a drag&drop into it).
'-- Prerequisites : none
'-- Invoked       : HideShp_BeforeDragOver, HideShp_BeforeDropOrPaste
'-- Args          : ctrl - the source control (unused - kept for signature symmetry)
'----------------------------------------------------------
Private Sub HideShp_AfterDragAndDrop(ByVal ctrl As MSForms.control)

    On Error GoTo ErrH:

    Dim oListBoxTo          As MSForms.ListBox
    Dim sShpID              As String, sTypeTokenID As String
    Dim i                   As Long

    Set oListBoxTo = Me.ParentMxUForm.UserForm.Controls(Me.MapIDsHandler.SetControlNameWithGenericLevelAndSuffix(peCLstBx, peHideShp))
    sTypeTokenID = Me.MapIDsHandler.GetDataShapeTypeTokenID(Me.ParentMxUForm.CallerControl.Name)

    With Me.MapIDsHandler
        Do While i < oListBoxTo.ListCount
            If oListBoxTo.Selected(i) = True Then
                sShpID = .GetIDWithoutSuffix(oListBoxTo.List(i, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2)) & sTypeTokenID
                If Not .IsType(sShpID, peSector, peShape) Then _
                    sShpID = Replace(sShpID, _
                            .GetIDDefaultLayerIDFromDTypeTokenID(.GetDataShapeTypeTokenID(oListBoxTo.List(i, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2)), _
                                                                 .GetLvlFromID(oListBoxTo.List(i, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2)) & "1"), _
                            .GetIDDefaultLayerIDFromDTypeTokenID(sTypeTokenID))
                SetMapShapeVisible sShpID, False
            End If
            i = i + 1
        Loop
    End With

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHShapesVisibility.HideShp_AfterDragAndDrop", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : CLstBx_MouseMove action : forwards the event to the shared ListBox
'                   drag&drop handler on CtrlEventsBridge.
'-- Prerequisites : none
'-- Invoked       : RouteCLstBxMouseMove
'-- Args          : ctrl   - the listbox that raised the event
'                   avArgs - the event args (Variant array)
'----------------------------------------------------------
Private Sub DsplShp_MouseMove(ByVal ctrl As MSForms.control, ByVal avArgs As Variant)

    On Error GoTo ErrH:

    Me.ParentMxUForm.CtrlEventsBridge.AllLstBxes_MouseMove ctrl, avArgs(0), avArgs(1), avArgs(2), avArgs(3)

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHShapesVisibility.DsplShp_MouseMove", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : CLstBx_MouseMove action : forwards the event to the shared ListBox
'                   drag&drop handler on CtrlEventsBridge.
'-- Prerequisites : none
'-- Invoked       : RouteCLstBxMouseMove
'-- Args          : ctrl   - the listbox that raised the event
'                   avArgs - the event args (Variant array)
'----------------------------------------------------------
Private Sub HideShp_MouseMove(ByVal ctrl As MSForms.control, ByVal avArgs As Variant)

    On Error GoTo ErrH:

    Me.ParentMxUForm.CtrlEventsBridge.AllLstBxes_MouseMove ctrl, avArgs(0), avArgs(1), avArgs(2), avArgs(3)

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHShapesVisibility.HideShp_MouseMove", Err.Description, Erl

End Sub



'----------------------------------------------------------
' Helpers
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Sets a shape's visibility. For a sector, toggles every part sharing the
'                   SectorParentedID (not only the main shape) ; for a data shape, the single part.
'-- Prerequisites : none
'-- Invoked       : Me>DsplShp_AfterDragAndDrop, >DsplShp_CmdBtn, >HideShp_AfterDragAndDrop,
'                   >HideShp_CmdBtn
'-- Args          : sShpID   - the shape UID (a sector shape UID, or a data shape UID)
'                   bVisible - the visibility to apply
'----------------------------------------------------------
Private Sub SetMapShapeVisible(ByVal sShpID As String, ByVal bVisible As Boolean)

    On Error GoTo ErrH:

Dim mxSctShp    As mxSectorShape

    '-- Sector : toggle every part sharing the SectorParentedID, not only the main shape
    If Me.MapIDsHandler.IsType(sShpID, peSector, peShape) Then
        For Each mxSctShp In Me.ParentMap.SectorShapes
            If mxSctShp.SectorParentedID = Me.ParentMap.MapShapes(sShpID).SectorParentedID Then mxSctShp.Visible = bVisible
        Next
    '-- Data shape (single part)
    Else
        Me.ParentMap.MapShapes(sShpID).Visible = bVisible
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHShapesVisibility.SetMapShapeVisible", Err.Description, Erl

End Sub


'----------------------------------------------------------
'-- Purpose       : Builds the control-name prefix for a control type and optional function.
'-- Prerequisites : ParentMxUForm.MapIDsHandler available.
'-- Invoked       : Me>DsplShp_CmdBtn, >HideShp_CmdBtn
'-- Args          : eCtlType   - the control type
'                   eFunctions - optional control function
'-- Returns       : the control-name prefix (String)
'----------------------------------------------------------
Private Function SetControlPrefix(ByVal eCtlType As peCTL_ALLUFS_CTLTYPES, Optional ByVal eFunctions As peCTL_ALLUFS_CTLFCTNS) As String

    On Error GoTo ErrH:
    
    SetControlPrefix = Me.ParentMxUForm.MapIDsHandler.SetControlPrefix(eCtlType, eFunctions)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHShapesVisibility.SetControlPrefix", Err.Description, Erl

End Function

