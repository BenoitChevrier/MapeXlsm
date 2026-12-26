VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxUfActiveControlWatcher"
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
' Class name    :   mxUfActiveControlWatcher
' Hierarchy     :   ThisWorkbook > mxMaps > mxMap > mxUForms > mxUForm > mxUfCtrlEventsBridge > mxUfActiveControlWatcher
' Purpose       :   watches controls events ; allows handling a whole range of controls events in mxUfCtrlEventsDispatcher
' Depends on    :   kernel32 (Win32 API)
'
'------------------------------------------------------------------------------


'--------------------------------------
' Events (Raised)
'--------------------------------------
' Public  OnEnter                       (ctrl As MSForms.control)                       : a control of the form got the focus
' Public  OnExit                        (ctrl As MSForms.control, Cancel As Boolean)    : a control of the form lost the focus (cancellable)
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  StartControlEventsWatching    (ByRef oUForm As UserForm)                      : starts the active-control watch loop (blocking)
' Public  StopControlEventsWatching     ()                                              : ends the watch loop
'--------------------------------------

Option Explicit

'---- Class variables
Private cbFormUnloaded                  As Boolean
Private cbCancel                        As Boolean
Private coPrevActiveCtl                 As MSForms.control

'---- Class events
Public Event OnEnter(ctrl As MSForms.control)
Public Event OnExit(ctrl As MSForms.control, Cancel As Boolean)

'----- External Functions
#If Mac Then
    ' Sleep is Windows-only (kernel32) : on Mac the watch loop runs DoEvents-only (see StartControlEventsWatching).
#ElseIf VBA7 Then
    Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#Else
    Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#End If

'---- Class constants
'N.B: watch loop pacing. Below the ~100 ms human perception threshold, so focus
'     tracking stays instantaneous while the thread stops burning a core.
Private Const clWATCHLOOPPAUSE          As Long = 10


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Starts the active-control watch : loops (DoEvents) tracking the
'                   active control and raising OnExit / OnEnter as focus moves (an OnExit
'                   Cancel keeps focus on the leaving control). Blocks until StopWatching.
'-- Prerequisites : an instance of the class created in the userform.
'-- Invoked       : mxUfCtrlEventsBridge>RunControlEventsWatcher
'-- Args          : oUForm - the userform to watch
'----------------------------------------------------------
Public Sub StartControlEventsWatching(ByRef oUForm As UserForm)

    On Error GoTo ErrH:

    
    cbFormUnloaded = False
    
    Set coPrevActiveCtl = oUForm.ActiveControl
    RaiseEvent OnEnter(oUForm.ActiveControl)
    
    Do While cbFormUnloaded = False
        If Not coPrevActiveCtl Is Nothing Then
            If Not coPrevActiveCtl Is oUForm.ActiveControl Then
                RaiseEvent OnExit(coPrevActiveCtl, cbCancel)
                If cbCancel Then
                    coPrevActiveCtl.SetFocus
                Else
                    RaiseEvent OnEnter(oUForm.ActiveControl)
                    oUForm.ActiveControl.SetFocus
                End If
            End If
        End If
        Set coPrevActiveCtl = oUForm.ActiveControl
        cbCancel = False
        DoEvents
#If Not Mac Then
        Sleep clWATCHLOOPPAUSE      'Windows only : keeps the loop off a full core ; skipped on Mac
#End If
    Loop
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfActiveControlWatcher.StartControlEventsWatching", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Stops the active-control watch (ends the watch loop).
'-- Prerequisites : the watch loop is running.
'-- Invoked       : mxUfCtrlEventsBridge>EndControlEventsWatcher
'----------------------------------------------------------
Public Sub StopControlEventsWatching()

    On Error GoTo ErrH:

    Set coPrevActiveCtl = Nothing
    cbFormUnloaded = True


Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfActiveControlWatcher.StopControlEventsWatching", Err.Description, Erl

End Sub
