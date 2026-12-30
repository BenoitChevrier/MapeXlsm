VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxUfCtrlEventsHGrpsModification"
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
' Class name    :   mxUfCtrlEventsHGrpsModification
' Hierarchy     :   ThisWorkbook > mxMaps > mxMap > mxUForms > mxUForm > mxUfCtrlEventsHGrpsModification
' Purpose       :   Per-userform control-event action handler for ufGroupsModification
' Depends on    :   mxUfCtrlEventsHandlerI, mxUForm, mxMap, mxMapIDsHandler, mxSector, mxSectorsGroup,
'                   mxUfCtrlEventsBridge, MSForms
' Implements    :   mxUfCtrlEventsHandlerI
'------------------------------------------------------------------------------

'--------------------------------------
' Enumerations
'--------------------------------------
' Private Type ctCtlProperties                                                          : the segments read off a control name : type, function, data-shape type, token, level
'--------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' ParentMxUForm                         mxUForm                             Read-Write  : owning userform wrapper (set via the mxUfCtrlEventsHandlerI contract)
' ParentMap                             mxMap                               Read-Only   : shortcut for ParentMxUForm.ParentMap
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : shortcut for ParentMxUForm.MapIDsHandler
'--------------------------------------
'
'--------------------------------------
' Methods
'--------------------------------------
' === Interface entry (mxUfCtrlEventsHandlerI) ===
' Private mxUfCtrlEventsHandlerI_HandleControlEvent  : dispatches a control event, by eventName, to a Route* router
'
' === Routers ===
' Private RouteChkBoxClick            (ByVal oCtrl As MSForms.control)                  : routes a checkbox Click to its action
' Private RouteCmdBtnClick            (ByVal oCtrl As MSForms.control)                  : routes a command-button Click to its action
' Private RouteCTxBoxOnEnter          (ByVal oCtrl As MSForms.control)                  : routes a textbox OnEnter to its action
' Private RouteCTxBoxOnExit           (ByVal oCtrl As MSForms.control)                  : routes a textbox OnExit to its action
' Private RouteCLstBxBeforeDragOver   (ByVal oCtrl As MSForms.control)                  : routes a listbox BeforeDragOver to its action
' Private RouteCLstBxBeforeDropOrPaste(ByVal oCtrl As MSForms.control, _
'                                      ByVal avArgs As Variant)                         : routes a listbox BeforeDropOrPaste to its action
' Private RouteCLstBxMouseMove        (ByVal oCtrl As MSForms.control, _
'                                      ByVal avArgs As Variant)                         : routes a listbox MouseMove to its action
'
' === Actions ===
' Private SlctGrp                     (ByRef oArgCtrl As MSForms.control)               : ChkBox_Click : selects / clears all items of a group listbox
' Private AddGrps                     (ByRef oArgCtrl As MSForms.control)               : CmdBtn_Click : expands the panel or restores the groups
' Private CnclMdf                     (ByRef oArgCtrl As MSForms.control)               : CmdBtn_Click : cancels, closes the userform
' Private GrpsMdf                     ()                                                : CmdBtn_Click : validates, closes the userform
' Private GrXtoGY                     ()                                                : CmdBtn_Click : moves selected sectors between adjacent group lists
' Private GrpLabl_OnEnter             (ByVal ctrl As MSForms.control)                   : CTxBox_OnEnter : remembers the label before edit
' Private GrpLabl_OnExit              (ByVal ctrl As MSForms.control)                   : CTxBox_OnExit : rejects duplicate group labels
' Private LstMdfy_BeforeDragOver      (ByVal ctrl As MSForms.control)                   : CLstBx_BeforeDragOver : forwards to CtrlEventsBridge
' Private LstMdfy_BeforeDropOrPaste   (ByVal oCtrl As MSForms.control, _
'                                      ByVal avArgs As Variant)                         : CLstBx_BeforeDropOrPaste : forwards to CtrlEventsBridge
' Private LstMdfy_MouseMove           (ByVal oCtrl As MSForms.control, _
'                                      ByVal avArgs As Variant)                         : CLstBx_MouseMove : forwards to CtrlEventsBridge
'
' === Helpers ===
' Private GetText                     (ByVal sText As String)                           : localized text for a string ID (MapsLocalizer wrapper)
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
    sLvl                              As String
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
'-- Purpose       : Interface contract implementation : reads the control's IDs
'                   then dispatches the event, by eventName, to the matching Route* router.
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
        Case "CLstBx_BeforeDragOver":    RouteCLstBxBeforeDragOver oCtrl
        Case "CLstBx_BeforeDropOrPaste": RouteCLstBxBeforeDropOrPaste oCtrl, avArgs
        Case "CLstBx_MouseMove":         RouteCLstBxMouseMove oCtrl, avArgs
        Case "CmdBtn_Click":             RouteCmdBtnClick oCtrl
        Case "CTxBox_OnEnter":           RouteCTxBoxOnEnter oCtrl
        Case "CTxBox_OnExit":            RouteCTxBoxOnExit oCtrl

    End Select
    
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHGrpsModification.mxUfCtrlEventsHandlerI_HandleControlEvent", Err.Description, Erl

End Sub


'--------------------------
' Routers
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Routes a checkbox Click to the ufGroupsModification action
'                   matching the control function (ctCtlPrpts.sCtlFunction).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl - the control that raised the event
'----------------------------------------------------------
Private Sub RouteChkBoxClick(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

    Select Case ctCtlPrpts.sCtlFunction

        Case "SlctGrp": SlctGrp oCtrl

    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHGrpsModification.RouteChkBoxClick", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Routes a command-button Click to the ufGroupsModification action
'                   matching the control function (ctCtlPrpts.sCtlFunction).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl - the control that raised the event
'----------------------------------------------------------
Private Sub RouteCmdBtnClick(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

    Select Case ctCtlPrpts.sCtlFunction
        Case "AddGrps": AddGrps oCtrl
        Case "CnclMdf": CnclMdf oCtrl
        Case "GrpsMdf": GrpsMdf
        Case "Gr1toG2", "Gr2toG1", "Gr2toG3", "Gr3toG2", "Gr3toG4", "Gr4toG3": GrXtoGY

    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHGrpsModification.RouteCmdBtnClick", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Routes a textbox OnEnter to the ufGroupsModification action
'                   matching the control function (ctCtlPrpts.sCtlFunction).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl - the control that raised the event
'----------------------------------------------------------
Private Sub RouteCTxBoxOnEnter(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

    Select Case ctCtlPrpts.sCtlFunction
        Case "GrpLabl":  GrpLabl_OnEnter oCtrl
    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHGrpsModification.RouteCTxBoxOnEnter", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Routes a textbox OnExit to the ufGroupsModification action
'                   matching the control function (ctCtlPrpts.sCtlFunction).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl - the control that raised the event
'----------------------------------------------------------
Private Sub RouteCTxBoxOnExit(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

    Select Case ctCtlPrpts.sCtlFunction
        Case "GrpLabl":  GrpLabl_OnExit oCtrl
    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHGrpsModification.RouteCTxBoxOnExit", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Routes a listbox BeforeDragOver to the ufGroupsModification action
'                   matching the control function (ctCtlPrpts.sCtlFunction).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl - the control that raised the event
'----------------------------------------------------------
Private Sub RouteCLstBxBeforeDragOver(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

    Select Case ctCtlPrpts.sCtlFunction
        Case "LstMdfy": LstMdfy_BeforeDragOver oCtrl
    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHGrpsModification.RouteCLstBxBeforeDragOver", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Routes a listbox BeforeDropOrPaste to the ufGroupsModification action
'                   matching the control function (ctCtlPrpts.sCtlFunction).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl  - the control that raised the event
'                   avArgs - the extra event args (Variant array)
'----------------------------------------------------------
Private Sub RouteCLstBxBeforeDropOrPaste(ByVal oCtrl As MSForms.control, ByVal avArgs As Variant)
    
    On Error GoTo ErrH:
    
    Select Case ctCtlPrpts.sCtlFunction
        Case "LstMdfy": LstMdfy_BeforeDropOrPaste oCtrl, avArgs
    End Select
    
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHGrpsModification.RouteCLstBxBeforeDropOrPaste", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Routes a listbox MouseMove to the ufGroupsModification action
'                   matching the control function (ctCtlPrpts.sCtlFunction).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl  - the control that raised the event
'                   avArgs - the extra event args (Variant array)
'----------------------------------------------------------
Private Sub RouteCLstBxMouseMove(ByVal oCtrl As MSForms.control, ByVal avArgs As Variant)

    On Error GoTo ErrH:

    Select Case ctCtlPrpts.sCtlFunction
        Case "LstMdfy": LstMdfy_MouseMove oCtrl, avArgs
    End Select
    
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHGrpsModification.RouteCLstBxMouseMove", Err.Description, Erl

End Sub


'--------------------------
' Actions
'--------------------------

'----------------------------------------------------------
'-- Purpose       : ChkBox_Click action : selects or clears every item of the
'                   group listbox depending on the checkbox state.
'-- Prerequisites : ParentMxUForm.EventsEnabled.
'-- Invoked       : Me>RouteChkBoxClick
'-- Args          : oArgCtrl - the "select group" checkbox that raised the event
'----------------------------------------------------------
Private Sub SlctGrp(ByRef oArgCtrl As MSForms.control)

    On Error GoTo ErrH:
    
Dim i As Long
    
    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub
    
    If oArgCtrl.Value = True Then
        For i = 0 To oArgCtrl.ListCount - 1
            oArgCtrl.Selected(i) = True
        Next i
    Else
        For i = 0 To oArgCtrl.ListCount - 1
            oArgCtrl.Selected(i) = False
        Next i
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHGrpsModification.SlctGrp", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : CmdBtn_Click action : toggles the wide edit panel and, on
'                   restore, rebuilds the group listboxes and labels from the map sectors.
'-- Prerequisites : none
'-- Invoked       : Me>RouteCmdBtnClick
'-- Args          : oArgCtrl - the AddGrps command button that raised the event
'----------------------------------------------------------
Private Sub AddGrps(ByRef oArgCtrl As MSForms.control)

    On Error GoTo ErrH:
    

Dim oCtrls          As Controls
Dim oCtrl           As control
Dim mxSct           As mxSector
Dim mxSctGrp        As mxSectorsGroup
Dim sLstBxPrefx     As String, sLstLblTxtBxPrefx As String
Dim iLstCount       As Integer
Dim i               As Long, j As Long
Const dblUFWidth    As Double = 310

    Set oCtrls = Me.ParentMxUForm.UserForm.Controls
    
    If oArgCtrl.Caption = "+" Then
    
        Me.ParentMxUForm.UserForm.Width = dblUFWidth * 2
        Set oCtrl = oCtrls("CmdBtn_GrpsMdf_0_grpShp_AAA")
        oCtrl.Left = oCtrl.Left + dblUFWidth / 2
        Set oCtrl = oCtrls("CmdBtn_CnclMdf_0_grpShp_AAA")
        oCtrl.Left = oCtrl.Left + dblUFWidth / 2
        Set oCtrl = oCtrls("CmdBtn_AddGrps_0_grpShp_AAA")
        oArgCtrl.Left = oArgCtrl.Left + dblUFWidth / 2
        oArgCtrl.Caption = "-"
        
    Else
    
        If MsgBox(GetText("MBX_USRWARNG_MSG_TEXT_RESTOREGROUPS"), vbOKCancel) = vbOK Then
            
            sLstBxPrefx = Me.MapIDsHandler.SetControlName(peCLstBx, peLstMdfy, peLevel0, peGroup, peShape, peGroupObjType, "0")
            sLstLblTxtBxPrefx = Me.MapIDsHandler.SetControlName(peCTxBox, peGrpLabl, peLevel0, peGroup, peShape, peGroupObjType, "0")
            
            For i = 1 To Me.ParentMap.Parent.MapsMaxGroupsCountForModifctn
               Set oCtrl = oCtrls(sLstBxPrefx & i): iLstCount = oCtrl.ListCount
               For j = iLstCount - 1 To 0 Step -1
                oCtrl.RemoveItem j
               Next
               Set oCtrl = oCtrls(sLstLblTxtBxPrefx & i)
               oCtrl.Value = vbNullString
            Next
            
            j = 1
            For Each mxSctGrp In Me.ParentMap.SectorsGroups
                'adds items to list
                i = 0
                For Each mxSct In Me.ParentMap.Sectors
                    If Me.MapIDsHandler.HasIDPrefix(mxSct.GroupedID, mxSctGrp.GroupID) Then
                        With oCtrls(sLstBxPrefx & j)
                            .AddItem mxSct.GetLabel
                            .List(i, peCTL_CLSTBX_COLINDX_UFGMOD_SECTRPARENTEDID) = mxSct.ParentedID
                            i = i + 1
                        End With
                    End If
                Next
                'Fills group label
                oCtrls(sLstLblTxtBxPrefx & j).Value = mxSctGrp.GetLabel(peFCT_UFFRMT_LBLSETG_SHORTLBL)
                'sorts the list
                If oCtrls(sLstBxPrefx & j).ListCount > 1 Then
                    With oCtrls(sLstBxPrefx & j)
                        .List = fmodArraysFunctions.SortedRowsByTextColumn(.List, 0)
                    End With
                End If
                j = j + 1
            Next
            
            Me.ParentMxUForm.UserForm.Width = dblUFWidth
            Set oCtrl = oCtrls("CmdBtn_GrpsMdf_0_grpShp_AAA")
            oCtrl.Left = oCtrl.Left - dblUFWidth / 2
            Set oCtrl = oCtrls("CmdBtn_CnclMdf_0_grpShp_AAA")
            oCtrl.Left = oCtrl.Left - dblUFWidth / 2
            Set oCtrl = oCtrls("CmdBtn_AddGrps_0_grpShp_AAA")
            oArgCtrl.Left = oArgCtrl.Left - dblUFWidth / 2
            oArgCtrl.Caption = "+"

        Else

            Exit Sub

        End If
    
    End If
    
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHGrpsModification.AddGrps", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : CmdBtn_Click action : cancels the group modification and closes
'                   the userform (keeps the caller control for post-close handling).
'-- Prerequisites : none
'-- Invoked       : Me>RouteCmdBtnClick
'-- Args          : oArgCtrl - the CnclMdf command button that raised the event
'----------------------------------------------------------
Private Sub CnclMdf(ByRef oArgCtrl As MSForms.control)

    On Error GoTo ErrH:
    

    Set Me.ParentMxUForm.CallerControl = oArgCtrl
    Set Me.ParentMxUForm.CallerControlParentMxUForm = Me.ParentMxUForm

    Unload ParentMxUForm.UserForm
    Set Me.ParentMxUForm.CallerControl = Nothing

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHGrpsModification.CnclMdf", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : CmdBtn_Click action : validates the group modification by
'                   closing the userform (the changes are applied on unload).
'-- Prerequisites : none
'-- Invoked       : Me>RouteCmdBtnClick
'-- Args          : none
'----------------------------------------------------------
Private Sub GrpsMdf()

    On Error GoTo ErrH:
    Unload ParentMxUForm.UserForm
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHGrpsModification.GrpsMdf", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : CmdBtn_Click action : moves the selected sectors from one group
'                   listbox to the adjacent one (X and Y read from the control function).
'-- Prerequisites : none
'-- Invoked       : Me>RouteCmdBtnClick
'-- Args          : none
'----------------------------------------------------------
Private Sub GrXtoGY()

    On Error GoTo ErrH:
    
    
Dim oCtrls          As Controls
Dim oLstBxFrom      As control, oLstBxTo As control
Dim sSerialListFrom As String, sSerialListTo As String
Dim iCount          As Long
Dim i               As Long


    With Me.MapIDsHandler
    .GetControlFunctionGroupSerials ctCtlPrpts.sCtlFunction, sSerialListFrom, sSerialListTo
    Set oCtrls = ParentMxUForm.UserForm.Controls
    Set oLstBxFrom = oCtrls(.SetControlName(peCLstBx, peLstMdfy, peLevel0, peGroup, peShape, peGroupObjType, sSerialListFrom))
    Set oLstBxTo = oCtrls(.SetControlName(peCLstBx, peLstMdfy, peLevel0, peGroup, peShape, peGroupObjType, sSerialListTo))
    End With

    iCount = oLstBxFrom.ListCount - 1
    Do While i <= iCount
        If oLstBxFrom.Selected(i) Then
            oLstBxTo.AddItem oLstBxFrom.List(i, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO1)
            oLstBxTo.List(oLstBxTo.ListCount - 1, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2) = oLstBxFrom.List(i, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2)
            oLstBxFrom.RemoveItem i
            i = i - 1
            iCount = oLstBxFrom.ListCount - 1
        End If
        i = i + 1
    Loop

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHGrpsModification.GrXtoGY", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : CTxBox_OnEnter action : remembers the group label before it is
'                   edited, so GrpLabl_OnExit can restore it on a duplicate.
'-- Prerequisites : none
'-- Invoked       : RouteCTxBoxOnEnter
'-- Args          : ctrl - the group-label textbox that raised the event
'----------------------------------------------------------
Private Sub GrpLabl_OnEnter(ByVal ctrl As MSForms.control)

    On Error GoTo ErrH:
    Me.ParentMxUForm.PreviousText = ctrl.Value
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHGrpsModification.GrpLabl_OnEnter", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : CTxBox_OnExit action : rejects a duplicate group label,
'                   restoring the previous text and warning the user.
'-- Prerequisites : ParentMxUForm.EventsEnabled.
'-- Invoked       : RouteCTxBoxOnExit
'-- Args          : ctrl - the group-label textbox that raised the event
'----------------------------------------------------------
Private Sub GrpLabl_OnExit(ByVal ctrl As MSForms.control)

    On Error GoTo ErrH:

    Dim oCtrl               As MSForms.control
    Dim avTxtBoxes()        As String
    Dim bAllTxtBoxesEqual   As Boolean
    Dim n                   As Long, i As Long, j As Long

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    n = 0
    For Each oCtrl In Me.ParentMxUForm.UserForm.Controls
        If TypeOf oCtrl Is MSForms.TextBox Then
            If oCtrl.Value <> vbNullString Then
                ReDim Preserve avTxtBoxes(0 To n)
                avTxtBoxes(n) = oCtrl.Name
                n = n + 1
            End If
        End If
    Next

    bAllTxtBoxesEqual = True
    If UBound(avTxtBoxes) = 0 Then 'N.B: case there is only one filled label
        bAllTxtBoxesEqual = False
    Else
        For i = LBound(avTxtBoxes) To UBound(avTxtBoxes)
            For j = LBound(avTxtBoxes) To UBound(avTxtBoxes)
                If j <> i Then
                    bAllTxtBoxesEqual = _
                      Me.ParentMxUForm.UserForm.Controls(avTxtBoxes(i)) = Me.ParentMxUForm.UserForm.Controls(avTxtBoxes(j))
                End If
            Next
        Next
    End If
    If bAllTxtBoxesEqual Then
        MsgBox ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFGRMDFY_MSG_TEXT_LABELSMUSTBEDIFFERENT")
        ctrl = Me.ParentMxUForm.PreviousText
    End If

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHGrpsModification.GrpLabl_OnExit", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : CLstBx_BeforeDragOver action : forwards the event to the shared
'                   ListBox drag&drop handler on CtrlEventsBridge.
'-- Prerequisites : none
'-- Invoked       : RouteCLstBxBeforeDragOver
'-- Args          : ctrl - the listbox that raised the event
'----------------------------------------------------------
Private Sub LstMdfy_BeforeDragOver(ByVal ctrl As MSForms.control)

    On Error GoTo ErrH:
    Me.ParentMxUForm.CtrlEventsBridge.AllLstBxes_BeforeDragOver ctrl
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHGrpsModification.LstMdfy_BeforeDragOver", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : CLstBx_BeforeDropOrPaste action : forwards the event (with its
'                   args) to the shared ListBox drag&drop handler on CtrlEventsBridge.
'-- Prerequisites : none
'-- Invoked       : RouteCLstBxBeforeDropOrPaste
'-- Args          : oCtrl  - the listbox that raised the event
'                   avArgs - the event args (Cancel, Action, Data, X, Y, ...)
'----------------------------------------------------------
Private Sub LstMdfy_BeforeDropOrPaste(ByVal oCtrl As MSForms.control, ByVal avArgs As Variant)
    
    On Error GoTo ErrH:
    Me.ParentMxUForm.CtrlEventsBridge.AllLstBxes_BeforeDropOrPaste oCtrl, avArgs(0), avArgs(1), avArgs(2), avArgs(3), avArgs(4)
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHGrpsModification.LstMdfy_BeforeDropOrPaste", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : CLstBx_MouseMove action : forwards the event (with its args) to
'                   the shared ListBox drag&drop handler on CtrlEventsBridge.
'-- Prerequisites : none
'-- Invoked       : RouteCLstBxMouseMove
'-- Args          : oCtrl  - the listbox that raised the event
'                   avArgs - the event args (Button, Shift, X, Y)
'----------------------------------------------------------
Private Sub LstMdfy_MouseMove(ByVal oCtrl As MSForms.control, ByVal avArgs As Variant)

    On Error GoTo ErrH:
    Me.ParentMxUForm.CtrlEventsBridge.AllLstBxes_MouseMove oCtrl, avArgs(0), avArgs(1), avArgs(2), avArgs(3)
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHGrpsModification.LstMdfy_MouseMove", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Helpers
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Wrapper for ThisWorkbook.Maps.MapsLocalizer.GetText function
'-- Prerequisites : None
'-- Invoked       : Me>AddGrps
'-- Args          : text ID
'-- Returns       : localized text
'----------------------------------------------------------

Private Function GetText(ByVal sText As String) As String
        
    GetText = ThisWorkbook.Maps.MapsLocalizer.GetText(sText)
      
End Function






