VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxUfCtrlEventsBridge"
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
' Class name    :   mxUfCtrlEventsBridge
' Hierarchy     :   ThisWorkbook > mxMaps > mxMap > mxUForms > mxUForm > mxUfCtrlEventsBridge
' Purpose       :   Bridges events that don't follow the standard Binder->CtrlEventsHandler dispatch flow:
'                   (1) Pseudo-events (OnEnter / OnExit) raised by mxUfActiveControlWatcher:
'                       centralises the WithEvents capture and dispatches to the userform's CtrlEventsHandler.
'                   (2) Cross-userform shared Excel events on ListBoxes (*_BeforeDragOver / *_MouseMove / *_BeforeDropOrPaste):
'                       owns the shared logic, called by each CtrlEventsHandler implementation when needed.
'                   One instance per mxUForm.
'                   Lifecycle driven by the userform itself (StartWatching from UserForm_Layout, StopWatching from UserForm_Terminate).
' Depends on    :   mxUForm, mxUfActiveControlWatcher, mxUfCtrlEventsHandlerI
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' ParentMxUForm                         mxUForm                             Read-Write  : the owning mxUForm
' IsRunning                             Boolean                             Read-Only   : True while the ActiveControl watcher is running
'--------------------------------------

'--------------------------------------
' Events (Class objects)
'--------------------------------------
' Private cpCtlWatcher_OnEnter          (oCtrl As MSForms.control)                      : caught from mxUfActiveControlWatcher, delegated to ParentMxUForm.CtrlEventsHandler
' Private cpCtlWatcher_OnExit           (oCtrl As MSForms.control, Cancel As Boolean)   : idem, with Cancel ByRef
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  RunControlEventsWatcher       (ByRef uf As UserForm)                          : starts the ActiveControl watcher (from UserForm_Layout ; blocking)
' Public  EndControlEventsWatcher       ()                                              : stops the watcher (from UserForm_Terminate)
'
' Public  AllLstBxes_BeforeDragOver     (ByVal oCtrl As MSForms.control)                : shared ListBox drag-over (sets Cancel / Effect)
' Public  AllLstBxes_MouseMove          (ByVal oCtrl As MSForms.control, _
'                                        ByVal Button As Integer, _
'                                        ByVal Shift As Integer, _
'                                        ByVal X As Single, _
'                                        ByVal Y As Single)                             : starts the drag on left-click hold
' Public  AllLstBxes_BeforeDropOrPaste  (ByVal oCtrl As MSForms.control, _
'                                        ByVal Action As MSForms.fmAction, _
'                                        ByVal Data As MSForms.DataObject, _
'                                        ByVal X As Single, _
'                                        ByVal Y As Single, _
'                                        ByVal Shift As Integer)                        : handles the drop (moves items to target)
'--------------------------------------

Option Explicit

'----- Class properties variables
Private cpParentMxUForm                 As mxUForm

'----- Class variables
Private WithEvents cpCtlWatcher         As mxUfActiveControlWatcher
Attribute cpCtlWatcher.VB_VarHelpID = -1
Private cpIsRunning                     As Boolean


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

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
' IsRunning
''''''''''''''
Public Property Get IsRunning() As Boolean
    IsRunning = cpIsRunning
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Starts the ActiveControl watcher
'-- Prerequisites : ParentMxUForm set
'-- Invoked       : ufGroupsModification>UserForm_Layout ; ufShapesVisibility>UserForm_Layout
'-- Args          : the UserForm instance being watched
'-- Note          : Blocks until StopWatching is called (Do While...DoEvents loop inside mxUfActiveControlWatcher).
'                   DoEvents inside the loop keeps the userform interactive.
'----------------------------------------------------------
Public Sub RunControlEventsWatcher(ByRef uf As UserForm)

    On Error GoTo ErrH:

    If cpIsRunning Then Exit Sub

    Set cpCtlWatcher = New mxUfActiveControlWatcher
    cpIsRunning = True
    cpCtlWatcher.StartControlEventsWatching uf

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsBridge.RunControlEventsWatcher", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Stops the ActiveControl watcher.
'-- Prerequisites : Watcher previously started.
'-- Invoked       : mxUForm>ReleaseControls ; ufGroupsModification>UserForm_Terminate ;
'                   ufShapesVisibility>UserForm_Terminate
'-- Args          : none
'----------------------------------------------------------
Public Sub EndControlEventsWatcher()

    On Error GoTo ErrH:

    If Not cpIsRunning Then Exit Sub

    cpCtlWatcher.StopControlEventsWatching
    cpIsRunning = False

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsBridge.EndControlEventsWatcher", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Pseudo-events bridge (caught from mxUfActiveControlWatcher)
'----------------------------------------------------------

''''''''''''''
' cpCtlWatcher_OnEnter
''''''''''''''
'----------------------------------------------------------
'-- Purpose       : Pseudo-event caught from mxUfActiveControlWatcher : for a TextBox,
'                   delegates a CTxBox_OnEnter to ParentMxUForm.CtrlEventsHandler.
'-- Prerequisites : ParentMxUForm set.
'-- Invoked       : mxUfActiveControlWatcher OnEnter event (WithEvents)
'-- Args          : oCtrl - the control that gained focus
'----------------------------------------------------------
Private Sub cpCtlWatcher_OnEnter(oCtrl As MSForms.control)

    On Error GoTo ErrH:

    'Filter : pseudo-events are currently only meaningful for TextBoxes
    If TypeOf oCtrl Is MSForms.TextBox Then
        Me.ParentMxUForm.CtrlEventsHandler.HandleControlEvent "CTxBox_OnEnter", oCtrl
    End If

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsBridge.cpCtlWatcher_OnEnter", Err.Description, Erl

End Sub

''''''''''''''
' cpCtlWatcher_OnExit
''''''''''''''
'----------------------------------------------------------
'-- Purpose       : Pseudo-event caught from mxUfActiveControlWatcher : for a TextBox,
'                   delegates CTxBox_OnExit and propagates Cancel via ParentMxUForm.ControlCancel.
'-- Prerequisites : ParentMxUForm set.
'-- Invoked       : mxUfActiveControlWatcher OnExit event (WithEvents)
'-- Args          : oCtrl  - the control losing focus
'                   Cancel - [in/out] set True to keep focus
'----------------------------------------------------------
Private Sub cpCtlWatcher_OnExit(oCtrl As MSForms.control, Cancel As Boolean)

    On Error GoTo ErrH:

    If TypeOf oCtrl Is MSForms.TextBox Then
        Me.ParentMxUForm.ControlCancel = Cancel
        Me.ParentMxUForm.CtrlEventsHandler.HandleControlEvent "CTxBox_OnExit", oCtrl
        Cancel = Me.ParentMxUForm.ControlCancel
    End If

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsBridge.cpCtlWatcher_OnExit", Err.Description, Erl

End Sub


'----------------------------------------------------------
'--------------------------------------
' Cross-userform shared Excel events for ListBox drag&drop cases.
' Called by mxUfCtrlEventsHandlerI implementations (HFormatting2, HGroupsModification, HShapesVisibility)
' The CtrlEventsHandler still owns the userform-specific cascade (ShpOrdr_AfterDragAndDrop, DsplShp_AfterDragAndDrop, etc.).
'--------------------------------------
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Shared ListBox BeforeDragOver : accepts the move (Cancel = True,
'                   Effect = Move) via ParentMxUForm.ControlCancel/ControlEffect ; snapshots
'                   the list for the ShpOrdr case. Native params unused (signature simplified).
'-- Prerequisites : ParentMxUForm set.
'-- Invoked       : mxUfCtrlEventsHFormatting2, mxUfCtrlEventsHGrpsModification,
'                   mxUfCtrlEventsHShapesVisibility (their *_BeforeDragOver handlers)
'-- Args          : oCtrl - the source listbox
'----------------------------------------------------------
Public Sub AllLstBxes_BeforeDragOver(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

    Me.ParentMxUForm.ControlCancel = True
    Me.ParentMxUForm.ControlEffect = fmDropEffectMove

    'N.B: ListBoxFromList is only used in mxUfCtrlEventsHFormatting2.ShpOrdr_AfterDragAndDrop
    If Me.ParentMxUForm.MapIDsHandler.GetControlFunction(oCtrl.Name) = "ShpOrdr" Then Me.ParentMxUForm.ListBoxFromList = oCtrl.List

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsBridge.AllLstBxes_BeforeDragOver", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Shared ListBox MouseMove : on a left-click hold over selected
'                   items, starts the drag&drop and repositions the selection afterwards.
'-- Prerequisites : ParentMxUForm set.
'-- Invoked       : mxUfCtrlEventsHFormatting2, mxUfCtrlEventsHGrpsModification,
'                   mxUfCtrlEventsHShapesVisibility (their *_MouseMove handlers)
'-- Args          : oCtrl  - the source listbox
'                   Button - mouse button
'                   Shift  - shift state
'                   X, Y   - cursor position
'----------------------------------------------------------
Public Sub AllLstBxes_MouseMove( _
    ByVal oCtrl As MSForms.control, _
    ByVal Button As Integer, _
    ByVal Shift As Integer, _
    ByVal x As Single, _
    ByVal y As Single)

    On Error GoTo ErrH:

    Dim oListBoxTo      As Object
    Dim objData         As DataObject
    Dim v               As Variant
    Dim s               As String
    Dim lEffect         As Long
    Dim lIndexFrom      As Long
    Dim lIndexTo        As Long
    Dim i               As Long

    Const lLEFTMOUSEBUTTON As Long = 1

    With oCtrl

'-- drag&drop for multiple objects concatenated in a single string
    For i = 0 To .ListCount - 1
        If .Selected(i) = True Then
            s = IIf(s <> vbNullString, s & ThisWorkbook.PROJECTFIELDSPLITTER, s) _
                 & .List(i, 0) & ThisWorkbook.PROJECTSTRINGSPLITTER & i
        End If
    Next

    If s <> vbNullString Then

    'Left click
        If Button = lLEFTMOUSEBUTTON Then

        ' Defines source index and destination index
            Set Me.ParentMxUForm.ListBoxFrom = oCtrl
            lIndexFrom = .ListIndex
            Me.ParentMxUForm.IndexFrom = lIndexFrom

        ' Defines drag&drop content and starts it
            Set objData = New DataObject
            objData.SetText s
            lEffect = objData.StartDrag

        ' Re-read the targets populated by BeforeDropOrPaste during the drag
        ' (reading them before StartDrag would use stale values from a prior drop)
            lIndexFrom = Me.ParentMxUForm.IndexFrom
            lIndexTo = Me.ParentMxUForm.IndexTo
            Set oListBoxTo = Me.ParentMxUForm.ListBoxTo

        ' Sets up the right cursor position after drag&drop
            ' case ListBoxFrom and ListBoxTo are different
            If Not oListBoxTo Is Nothing And lIndexTo <> lIndexFrom Then
                'destination listbox
                oListBoxTo.MultiSelect = fmMultiSelectSingle
                oListBoxTo.MultiSelect = fmMultiSelectExtended
                For Each v In Split(s, ThisWorkbook.PROJECTFIELDSPLITTER)
                    For i = 0 To oListBoxTo.ListCount - 1
                        If Split(v, ThisWorkbook.PROJECTSTRINGSPLITTER)(0) = oListBoxTo.List(i, 0) Then oListBoxTo.Selected(i) = True
                    Next i
                Next
                oListBoxTo.ListIndex = lIndexTo
                'source listbox
                .MultiSelect = fmMultiSelectSingle
                .MultiSelect = fmMultiSelectExtended
                .ListIndex = lIndexFrom
                If lIndexFrom <> -1 Then .Selected(.ListIndex) = True

            ' case ListBoxFrom and ListBoxTo are identical
            ElseIf lIndexTo <> lIndexFrom Then ' avoids drag&drop of an item on itself
                .MultiSelect = fmMultiSelectSingle
                .MultiSelect = fmMultiSelectExtended
                For Each v In Split(s, ThisWorkbook.PROJECTFIELDSPLITTER)
                    For i = 0 To .ListCount - 1
                        If Split(v, ThisWorkbook.PROJECTSTRINGSPLITTER)(0) = .List(i, 0) Then .Selected(i) = True
                    Next i
                Next
                .ListIndex = lIndexTo
            End If

        End If
    End If

    End With

    Set oListBoxTo = Nothing
    Set Me.ParentMxUForm.ListBoxTo = Nothing

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsBridge.AllLstBxes_MouseMove", Err.Description, Erl

End Sub

'----------------------------------------------------------
' AllLstBxes_BeforeDropOrPaste
'----------------------------------------------------------
'-- Purpose       : Shared ListBox BeforeDropOrPaste : moves the dragged items into
'                   the target listbox at the drop index (same-list reorder or cross-list
'                   move), stamps IndexFrom/IndexTo on ParentMxUForm.
'-- Prerequisites : ParentMxUForm set ; drag started by AllLstBxes_MouseMove.
'-- Invoked       : mxUfCtrlEventsHFormatting2, mxUfCtrlEventsHGrpsModification,
'                   mxUfCtrlEventsHShapesVisibility (their *_BeforeDropOrPaste handlers)
'-- Args          : oCtrl  - the target listbox
'                   Action - drop / paste action
'                   Data   - the drag DataObject
'                   X, Y   - drop position
'                   Shift  - shift state
'----------------------------------------------------------
Public Sub AllLstBxes_BeforeDropOrPaste( _
    ByVal oCtrl As MSForms.control, _
    ByVal Action As MSForms.fmAction, _
    ByVal Data As MSForms.DataObject, _
    ByVal x As Single, _
    ByVal y As Single, _
    ByVal Shift As Integer)

    On Error GoTo ErrH:

    Dim oListBoxFrom    As Object
    Dim asTmp()         As String
    Dim sSplitter       As String
    Dim lIndexFrom      As Long
    Dim lIndexTo        As Long
    Dim i               As Long, j As Long, k As Long

    sSplitter = ThisWorkbook.PROJECTSTRINGSPLITTER

    With Me.ParentMxUForm
        Set oListBoxFrom = .ListBoxFrom
        lIndexFrom = .IndexFrom
    End With

    With oCtrl

    If oListBoxFrom.Name <> oCtrl.Name Then Set Me.ParentMxUForm.ListBoxTo = oCtrl
    lIndexTo = .TopIndex + Int(y * 0.85 / .Font.Size)
    If lIndexTo >= .ListCount Then lIndexTo = .ListCount
    If oListBoxFrom.Name = .Name And lIndexTo = lIndexFrom Then Exit Sub

    Me.ParentMxUForm.ControlCancel = True
    Me.ParentMxUForm.ControlEffect = fmDropEffectMove

    asTmp = Split(Data.GetText, ThisWorkbook.PROJECTFIELDSPLITTER)

    If oListBoxFrom.ListCount > 1 Then
        Do While j < oListBoxFrom.ListCount - 1
            If Split(asTmp(0), sSplitter)(0) = oListBoxFrom.List(j, 0) Then Exit Do
            j = j + 1
        Loop
    End If
    lIndexFrom = j

    If (UBound(asTmp)) > 0 Then
        Dim lIndexMin As Long
        Dim lIndexMax As Long
        lIndexMin = Val(Split(asTmp(LBound(asTmp)), sSplitter)(1))
        lIndexMax = lIndexMin
        For i = LBound(asTmp) To UBound(asTmp)
            If Val(Split(asTmp(i), sSplitter)(1)) < lIndexMin Then lIndexMin = Val(Split(asTmp(i), sSplitter)(1))
            If Val(Split(asTmp(i), sSplitter)(1)) > lIndexMax Then lIndexMax = Val(Split(asTmp(i), sSplitter)(1))
        Next i
        If oListBoxFrom.Name = .Name Then
            If lIndexTo < lIndexFrom And lIndexTo > lIndexMin Or _
             lIndexTo > lIndexFrom And lIndexTo < lIndexMax Then
                MsgBox ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFGRMDFY_MSG_TEXT_IMPOSSIBLEDRAGDROP"), vbExclamation
                Exit Sub
            End If
        End If
    End If

    For i = LBound(asTmp) To UBound(asTmp)
        .AddItem Split(asTmp(i), sSplitter)(0), IIf(lIndexTo = .ListCount, .ListCount, lIndexTo + i)
    Next i

    j = 0
    Dim lItemIndex As Long
    For i = LBound(asTmp) To UBound(asTmp)
        If oListBoxFrom.Name <> .Name Then
            lItemIndex = Val(Split(asTmp(i), sSplitter)(1)) - i
            For k = 1 To 9
                If Not IsNull(oListBoxFrom.List(lItemIndex, k)) Then
                .List(lIndexTo + i, k) = oListBoxFrom.List(lItemIndex, k)
                Else
                Exit For
                End If
            Next
            .Selected(lIndexTo + i) = True
            oListBoxFrom.RemoveItem lItemIndex
        Else
            If lIndexTo < lIndexFrom Then
                lItemIndex = Val(Split(asTmp(i), sSplitter)(1)) - i + IIf(UBound(asTmp) = 0, 1, UBound(asTmp) + 1)
                For k = 1 To 9
                    If Not IsNull(oListBoxFrom.List(lItemIndex, k)) Then
                    .List(lIndexTo + i, k) = oListBoxFrom.List(lItemIndex, k)
                    Else
                    Exit For
                    End If
                Next
                oListBoxFrom.RemoveItem lItemIndex
            Else
                lItemIndex = Val(Split(asTmp(i), sSplitter)(1)) - i
                For k = 1 To 9
                    If Not IsNull(oListBoxFrom.List(lItemIndex, k)) Then
                    .List(lIndexTo + i - j, k) = oListBoxFrom.List(lItemIndex, k)
                    Else
                    Exit For
                    End If
                Next
                oListBoxFrom.RemoveItem lItemIndex
                j = j + 1
            End If
        End If
    Next i

    If oListBoxFrom.Name = .Name Then
        If lIndexTo > lIndexFrom Then lIndexTo = lIndexTo - UBound(asTmp) - 1
    End If
    If lIndexTo = .ListCount Then lIndexTo = .ListCount - 1

    End With

    If lIndexFrom = oListBoxFrom.ListCount Then lIndexFrom = oListBoxFrom.ListCount - 1

    Me.ParentMxUForm.IndexFrom = lIndexFrom
    Me.ParentMxUForm.IndexTo = lIndexTo

    Set oListBoxFrom = Nothing

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsBridge.AllLstBxes_BeforeDropOrPaste", Err.Description, Erl

End Sub

