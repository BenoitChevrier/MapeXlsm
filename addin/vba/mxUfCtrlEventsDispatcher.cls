VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxUfCtrlEventsDispatcher"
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
' Class name    :   mxUfCtrlEventsDispatcher
' Hierarchy     :   ThisWorkbook > mxMaps > mxMap > mxUForms > mxUForm > mxUfCtrlEventsDispatcher   [classified: created locally, not owned]
' Purpose       :   Handles userforms controls events
' Depends on    :   mxMap, mxMapIDsHandler, mxUForm, mxUfCtrlEventsHandlerI, MSForms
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
' ParentMap                             mxMap                               Read-Write  : the map owning the userform
' ParentMxUForm                         mxUForm                             Read-Write  : the userform wrapper (holds the CtrlEventsHandler)
' MapIDsHandler                         mxMapIDsHandler                     Read-Write  : for parsing control names
' CurrentControl                        MSForms.control                     Read-Write  : the wrapped control ; setter wires the typed WithEvents sink
'--------------------------------------

'--------------------------------------
' Events (Controls)
'--------------------------------------
'
' Private ChkBox_Click                ()                                                    : checkbox Click
' Private ChkBox_MouseUp              (ByVal Button As Integer, _
'                                      ByVal Shift As Integer, _
'                                      ByVal X As Single, _
'                                      ByVal Y As Single)                                   : checkbox MouseUp
' Private CLstBx_BeforeDragOver       (ByVal Cancel As MSForms.ReturnBoolean, _
'                                      ByVal Data As MSForms.DataObject, _
'                                      ByVal X As Single, _
'                                      ByVal Y As Single, _
'                                      ByVal DragState As MSForms.fmDragState, _
'                                      ByVal Effect As MSForms.ReturnEffect, _
'                                      ByVal Shift As Integer)                              : listbox BeforeDragOver (Cancel / Effect ByRef)
' Private CLstBx_BeforeDropOrPaste    (ByVal Cancel As MSForms.ReturnBoolean, _
'                                      ByVal Action As MSForms.fmAction, _
'                                      ByVal Data As MSForms.DataObject, _
'                                      ByVal X As Single, _
'                                      ByVal Y As Single, _
'                                      ByVal Effect As MSForms.ReturnEffect, _
'                                      ByVal Shift As Integer)                              : listbox BeforeDropOrPaste (Cancel / Effect ByRef)
' Private CLstBx_MouseMove            (ByVal Button As Integer, _
'                                      ByVal Shift As Integer, _
'                                      ByVal X As Single, _
'                                      ByVal Y As Single)                                   : listbox MouseMove
' Private CmbBox_Change               ()                                                    : combobox Change
' Private CmdBtn_Click                ()                                                    : command-button Click
' Private CMltpg_Change               ()                                                    : multipage Change
' Private CMltpg_MouseDown            (ByVal index As Long, _
'                                      ByVal Button As Integer, _
'                                      ByVal Shift As Integer, _
'                                      ByVal X As Single, _
'                                      ByVal Y As Single)                                   : multipage MouseDown
' Private COptBt_Click                ()                                                    : option-button Click
' Private CSclBr_Change               ()                                                    : scrollbar Change
' Private CSpBtn_Change               ()                                                    : spinbutton Change
' Private CTgBtn_Click                ()                                                    : forwards toggle-button Click
' Private CTxBox_Change               ()                                                    : textbox Change
' Private CTxBox_KeyDown              (ByVal KeyCode As MSForms.ReturnInteger, _
'                                      ByVal Shift As Integer)                              : textbox KeyDown, for actions applied on Enter
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public ReleaseControls               ()                                                    :
'--------------------------------------


'TOIMPROVE(code): : implement an enum to replace the string-based eventhandler calls

'Public Enum peMouseEvent
'BeforeDragOver
'BeforeDropOrPaste
'Change
'Click
'MouseDown
'MouseUp


Option Explicit

'----- Class properties variables
Private cpParentMap                     As mxMap
Private cpParentMxUForm                 As mxUForm
Private cpIDsHandler                    As mxMapIDsHandler
Private cpCurrentControl                As MSForms.control
Private cpPreviousValue                 As Variant

'----- Class variables
Private ctCtlPrpts                      As ctCtlProperties

'----- Class variables : controls with events
Private WithEvents ChkBox               As MSForms.Checkbox
Attribute ChkBox.VB_VarHelpID = -1
Private WithEvents CLstBx               As MSForms.ListBox
Attribute CLstBx.VB_VarHelpID = -1
Private WithEvents CmbBox               As MSForms.ComboBox
Attribute CmbBox.VB_VarHelpID = -1
Private WithEvents CmdBtn               As MSForms.CommandButton
Attribute CmdBtn.VB_VarHelpID = -1
Private WithEvents CMltpg               As MSForms.MultiPage
Attribute CMltpg.VB_VarHelpID = -1
Private WithEvents COptBt               As MSForms.OptionButton
Attribute COptBt.VB_VarHelpID = -1
Private WithEvents CSclBr               As MSForms.ScrollBar
Attribute CSclBr.VB_VarHelpID = -1
Private WithEvents CSpBtn               As MSForms.SpinButton
Attribute CSpBtn.VB_VarHelpID = -1
Private WithEvents CTgBtn               As MSForms.ToggleButton
Attribute CTgBtn.VB_VarHelpID = -1
Private WithEvents CTxBox               As MSForms.TextBox
Attribute CTxBox.VB_VarHelpID = -1

'----- Class types
Private Type ctCtlProperties
    sCtlType                            As String
    sCtlFunction                        As String
    sDShpType                           As String
    sDShpTypeTokenID                    As String
    iDShpTypeTokenIDSerial              As Integer
    sLvl                                As String
End Type


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' ParentMap
''''''''''''''
Public Property Set ParentMap(ByVal mxParentMap As mxMap)
    Set cpParentMap = mxParentMap
End Property

Public Property Get ParentMap() As mxMap
    Set ParentMap = cpParentMap
End Property

''''''''''''''
' ParentMxUForm
''''''''''''''
Public Property Set ParentMxUForm(ByVal mxParentMxUForm As mxUForm)
    Set cpParentMxUForm = mxParentMxUForm
End Property

Public Property Get ParentMxUForm() As mxUForm
    Set ParentMxUForm = cpParentMxUForm
End Property

''''''''''''''
' MapIDsHandler
''''''''''''''
Public Property Set MapIDsHandler(ByVal mxMapIDsHandler As mxMapIDsHandler)
    Set cpIDsHandler = mxMapIDsHandler
End Property

Public Property Get MapIDsHandler() As mxMapIDsHandler
    Set MapIDsHandler = cpIDsHandler
End Property

''''''''''''''
' CurrentControl
''''''''''''''
Public Property Set CurrentControl(ByVal PassedControl As MSForms.control)
        
    On Error GoTo ErrH:

    Set cpCurrentControl = PassedControl
    
    With ctCtlPrpts
        .sCtlType = Me.MapIDsHandler.GetControlType(PassedControl.Name)
        .sCtlFunction = Me.MapIDsHandler.GetControlFunction(PassedControl.Name)
            .sLvl = Me.MapIDsHandler.GetLvlFromID(PassedControl.Name)
        .sDShpTypeTokenID = Me.MapIDsHandler.GetDataShapeTypeTokenID(PassedControl.Name)
        .sDShpType = Me.MapIDsHandler.GetDataShapeTypeFromID(PassedControl.Name)
        On Error Resume Next
        .iDShpTypeTokenIDSerial = CInt(Me.MapIDsHandler.GetIDSerialNumber(PassedControl.Name))
        Err.Clear: On Error GoTo ErrH:
    End With
    
    With Me.MapIDsHandler
    Select Case ctCtlPrpts.sCtlType
        Case .SetControlPrefix(peChkBox): Set ChkBox = PassedControl
        Case .SetControlPrefix(peCLstBx): Set CLstBx = PassedControl
        Case .SetControlPrefix(peCmbBox): Set CmbBox = PassedControl
        Case .SetControlPrefix(peCmdBtn): Set CmdBtn = PassedControl
        Case .SetControlPrefix(peCMltpg): Set CMltpg = PassedControl
        Case .SetControlPrefix(peCOptBt): Set COptBt = PassedControl
        Case .SetControlPrefix(peCSclBr): Set CSclBr = PassedControl
        Case .SetControlPrefix(peCSpBtn): Set CSpBtn = PassedControl
        Case .SetControlPrefix(peCTgBtn): Set CTgBtn = PassedControl
        Case .SetControlPrefix(peCTxBox): Set CTxBox = PassedControl
    End Select
    End With
        
    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsDispatcher.CurrentControl", Err.Description, Erl

End Property

Public Property Get CurrentControl() As MSForms.control
    Set CurrentControl = cpCurrentControl
End Property


'----------------------------------------------------------
' Events (Controls)
'----------------------------------------------------------
' Control WithEvents sinks : each forwards to ParentMxUForm.CtrlEventsHandler.HandleControlEvent

'----------------------------------------------------------
'-- Purpose       : Forwards the checkbox Click to the userform's
'                   CtrlEventsHandler (dispatched as "ChkBox_Click").
'-- Prerequisites : ParentMxUForm set.
'-- Invoked       : Excel MSForms ChkBox Click event (WithEvents)
'----------------------------------------------------------
Private Sub ChkBox_Click()
    
    On Error GoTo ErrH:
    Me.ParentMxUForm.CtrlEventsHandler.HandleControlEvent "ChkBox_Click", Me.CurrentControl
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsDispatcher.ChkBox_Click", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Forwards the checkbox MouseUp to the userform's
'                   CtrlEventsHandler (dispatched as "ChkBox_MouseUp").
'-- Prerequisites : ParentMxUForm set.
'-- Invoked       : Excel MSForms ChkBox MouseUp event (WithEvents)
'-- Args          : Button - mouse button
'                   Shift  - shift state
'                   X, Y   - cursor position
'----------------------------------------------------------
Private Sub ChkBox_MouseUp( _
    ByVal Button As Integer, _
    ByVal Shift As Integer, _
    ByVal x As Single, _
    ByVal y As Single)

    On Error GoTo ErrH:
    Me.ParentMxUForm.CtrlEventsHandler.HandleControlEvent "ChkBox_MouseUp", Me.CurrentControl, Array(Button, Shift, x, y)
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsDispatcher.ChkBox_MouseUp", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Forwards the listbox BeforeDragOver (Cancel / Effect ByRef) to the userform's
'                   CtrlEventsHandler (dispatched as "CLstBx_BeforeDragOver").
'-- Prerequisites : ParentMxUForm set.
'-- Invoked       : Excel MSForms CLstBx BeforeDragOver event (WithEvents)
'-- Args          : Cancel    - [in/out] accept flag
'                   Data      - drag data
'                   X, Y      - cursor position
'                   DragState - drag state
'                   Effect    - [in/out] drop effect
'                   Shift     - shift state
'----------------------------------------------------------
Private Sub CLstBx_BeforeDragOver(ByVal Cancel As MSForms.ReturnBoolean, ByVal Data As MSForms.DataObject, ByVal x As Single, ByVal y As Single, ByVal DragState As MSForms.fmDragState, ByVal Effect As MSForms.ReturnEffect, ByVal Shift As Integer)

    On Error GoTo ErrH:

    With Me.ParentMxUForm
        .ControlCancel = Cancel
        .ControlEffect = Effect
        .CtrlEventsHandler.HandleControlEvent "CLstBx_BeforeDragOver", Me.CurrentControl, Array(Data, x, y, DragState, Shift)
        Cancel = .ControlCancel
        Effect = .ControlEffect
    End With

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsDispatcher.CLstBx_BeforeDragOver", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Forwards the listbox BeforeDropOrPaste (Cancel / Effect ByRef) to the userform's
'                   CtrlEventsHandler (dispatched as "CLstBx_BeforeDropOrPaste").
'-- Prerequisites : ParentMxUForm set.
'-- Invoked       : Excel MSForms CLstBx BeforeDropOrPaste event (WithEvents)
'-- Args          : Cancel - [in/out] accept flag
'                   Action - drop / paste action
'                   Data   - drag data
'                   X, Y   - cursor position
'                   Effect - [in/out] drop effect
'                   Shift  - shift state
'----------------------------------------------------------
Private Sub CLstBx_BeforeDropOrPaste(ByVal Cancel As MSForms.ReturnBoolean, ByVal Action As MSForms.fmAction, ByVal Data As MSForms.DataObject, ByVal x As Single, ByVal y As Single, ByVal Effect As MSForms.ReturnEffect, ByVal Shift As Integer)

    On Error GoTo ErrH:

    With Me.ParentMxUForm
        .ControlCancel = Cancel
        .ControlEffect = Effect
        .CtrlEventsHandler.HandleControlEvent "CLstBx_BeforeDropOrPaste", Me.CurrentControl, Array(Action, Data, x, y, Shift)
        Cancel = .ControlCancel
        Effect = .ControlEffect
    End With

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsDispatcher.CLstBx_BeforeDropOrPaste", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Forwards the listbox MouseMove to the userform's
'                   CtrlEventsHandler (dispatched as "CLstBx_MouseMove").
'-- Prerequisites : ParentMxUForm set.
'-- Invoked       : Excel MSForms CLstBx MouseMove event (WithEvents)
'-- Args          : Button - mouse button
'                   Shift  - shift state
'                   X, Y   - cursor position
'----------------------------------------------------------
Private Sub CLstBx_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    
    On Error GoTo ErrH:
    Me.ParentMxUForm.CtrlEventsHandler.HandleControlEvent "CLstBx_MouseMove", Me.CurrentControl, Array(Button, Shift, x, y)
    Exit Sub
    
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsDispatcher.CLstBx_MouseMove", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Forwards the combobox Change to the userform's
'                   CtrlEventsHandler (dispatched as "CmbBox_Change").
'-- Prerequisites : ParentMxUForm set.
'-- Invoked       : Excel MSForms CmbBox Change event (WithEvents)
'----------------------------------------------------------
Private Sub CmbBox_Change()

    On Error GoTo ErrH:
    Me.ParentMxUForm.CtrlEventsHandler.HandleControlEvent "CmbBox_Change", Me.CurrentControl
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsDispatcher.CmbBox_Change", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Forwards the command-button Click to the userform's
'                   CtrlEventsHandler (dispatched as "CmdBtn_Click").
'-- Prerequisites : ParentMxUForm set.
'-- Invoked       : Excel MSForms CmdBtn Click event (WithEvents)
'----------------------------------------------------------
Private Sub CmdBtn_Click()

    On Error GoTo ErrH:
    Me.ParentMxUForm.CtrlEventsHandler.HandleControlEvent "CmdBtn_Click", Me.CurrentControl
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsDispatcher.CmdBtn_Click", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Forwards the multipage Change to the userform's
'                   CtrlEventsHandler (dispatched as "CMltpg_Change").
'-- Prerequisites : ParentMxUForm set.
'-- Invoked       : Excel MSForms CMltpg Change event (WithEvents)
'----------------------------------------------------------
Private Sub CMltpg_Change()

    On Error GoTo ErrH:
    Me.ParentMxUForm.CtrlEventsHandler.HandleControlEvent "CMltpg_Change", Me.CurrentControl
    Exit Sub
  
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsDispatcher.CMltpg_Change", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Forwards the multipage MouseDown to the userform's
'                   CtrlEventsHandler (dispatched as "CMltpg_MouseDown").
'-- Prerequisites : ParentMxUForm set.
'-- Invoked       : Excel MSForms CMltpg MouseDown event (WithEvents)
'-- Args          : index  - page index
'                   Button - mouse button
'                   Shift  - shift state
'                   X, Y   - cursor position
'----------------------------------------------------------
Private Sub CMltpg_MouseDown(ByVal index As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)

    On Error GoTo ErrH:
    Me.ParentMxUForm.CtrlEventsHandler.HandleControlEvent "CMltpg_MouseDown", Me.CurrentControl
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsDispatcher.CMltpg_MouseDown", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Forwards the option-button Click to the userform's
'                   CtrlEventsHandler (dispatched as "COptBt_Click").
'-- Prerequisites : ParentMxUForm set.
'-- Invoked       : Excel MSForms COptBt Click event (WithEvents)
'----------------------------------------------------------
Private Sub COptBt_Click()

    On Error GoTo ErrH:
    Me.ParentMxUForm.CtrlEventsHandler.HandleControlEvent "COptBt_Click", Me.CurrentControl
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsDispatcher.COptBt_Click", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Forwards the scrollbar Change to the userform's
'                   CtrlEventsHandler (dispatched as "CSclBr_Change").
'-- Prerequisites : ParentMxUForm set.
'-- Invoked       : Excel MSForms CSclBr Change event (WithEvents)
'----------------------------------------------------------
Private Sub CSclBr_Change() ' CSclBr_Change events

    On Error GoTo ErrH:
    Me.ParentMxUForm.CtrlEventsHandler.HandleControlEvent "CSclBr_Change", Me.CurrentControl
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsDispatcher.CSclBr_Change", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Forwards the spinbutton Change to the userform's
'                   CtrlEventsHandler (dispatched as "CSpBtn_Change").
'-- Prerequisites : ParentMxUForm set.
'-- Invoked       : Excel MSForms CSpBtn Change event (WithEvents)
'----------------------------------------------------------
Private Sub CSpBtn_Change()

    On Error GoTo ErrH:
    Me.ParentMxUForm.CtrlEventsHandler.HandleControlEvent "CSpBtn_Change", Me.CurrentControl
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsDispatcher.CSpBtn_Change", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Forwards the toggle-button Click to the userform's
'                   CtrlEventsHandler (dispatched as "CTgBtn_Click").
'-- Prerequisites : ParentMxUForm set.
'-- Invoked       : Excel MSForms CTgBtn Click event (WithEvents)
'----------------------------------------------------------
Private Sub CTgBtn_Click()

    On Error GoTo ErrH:
    Me.ParentMxUForm.CtrlEventsHandler.HandleControlEvent "CTgBtn_Click", Me.CurrentControl
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsDispatcher.CTgBtn_Click", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Forwards the textbox Change to the userform's
'                   CtrlEventsHandler (dispatched as "CTxBox_Change").
'-- Prerequisites : ParentMxUForm set.
'-- Invoked       : Excel MSForms CTxBox Change event (WithEvents)
'----------------------------------------------------------
Private Sub CTxBox_Change() 'CTxBox_Change events

    On Error GoTo ErrH:
    Me.ParentMxUForm.CtrlEventsHandler.HandleControlEvent "CTxBox_Change", Me.CurrentControl
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsDispatcher.CTxBox_Change", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Forwards the textbox KeyDown to the userform's CtrlEventsHandler
'                   (dispatched as "CTxBox_KeyDown") : lets an action apply on Enter instead
'                   of at every keystroke
'-- Prerequisites : ParentMxUForm set.
'-- Invoked       : Excel MSForms CTxBox KeyDown event (WithEvents)
'-- Args          : KeyCode - key pressed
'                   Shift   - shift state
'----------------------------------------------------------
Private Sub CTxBox_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)

    On Error GoTo ErrH:
    Me.ParentMxUForm.CtrlEventsHandler.HandleControlEvent "CTxBox_KeyDown", Me.CurrentControl, Array(KeyCode.Value, Shift)
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsDispatcher.CTxBox_KeyDown", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Unhooks the ten WithEvents sinks and drops the control reference
'-- Prerequisites : the MSForms controls must still be alive - i.e. called no later than
'                   UserForm_QueryClose. Unhooking a WithEvents field issues a COM Unadvise
'                   on the control : doing it after Unload crashes Excel
'-- Invoked       : mxUfCtrlEventsHDataChoice>DeregisterControlByKey ; mxUForm>ReleaseControls
'-- Args          : none
'-- N.B           : once this has run the dispatcher holds nothing from MSForms and can be
'                   destroyed at any later moment, Terminate included
'----------------------------------------------------------
Public Sub ReleaseControls()

    Set ChkBox = Nothing
    Set CLstBx = Nothing
    Set CmbBox = Nothing
    Set CmdBtn = Nothing
    Set CMltpg = Nothing
    Set COptBt = Nothing
    Set CSclBr = Nothing
    Set CSpBtn = Nothing
    Set CTgBtn = Nothing
    Set CTxBox = Nothing

    Set cpCurrentControl = Nothing

'---- Upward links. Nulling the sinks only breaks the downward ones ; left in place, a
'     released dispatcher still holds the map and its IDs handler - which is exactly what
'     survived every teardown (Map=1, IDsH=2). cpParentMxUForm also closes a cycle with the
'     wrapper, which owns the dispatcher collection.
'     Safe even during a system close : these are plain VBA objects, not MSForms references
    Set cpParentMap = Nothing
    Set cpIDsHandler = Nothing
    Set cpParentMxUForm = Nothing

End Sub


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
    #If mxDEBUG Then
    plCtrlDispatcherInstances = plCtrlDispatcherInstances + 1
    #End If
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plCtrlDispatcherInstances = plCtrlDispatcherInstances - 1
    #End If
End Sub

