VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ufWaitMessage 
   Caption         =   "En cours"
   ClientHeight    =   1040
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   5780
   OleObjectBlob   =   "ufWaitMessage.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "ufWaitMessage"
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
' Class name    : ufWaitMessage
' Purpose       : bare wait window : one message, no progress bar. For the long
'                 operations that have nothing to report a fraction of
'                 Driven only through mxMaps>ShowOperationMessage
'
'------------------------------------------------------------------------------

'--------------------------------------
' Events (UserForm)
'--------------------------------------
' Private UserForm_Activate             ()                                              : uf activation : records the operation sheet
' Private UserForm_Terminate            ()                                              : uf termination : forgets the operation sheet
' Private UserForm_QueryClose           (Cancel As Integer, CloseMode As Integer)       : uf closing : refuses the window's X
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  SetMessage                  (ByVal sMessage As String, _
'                                      ByVal sCaption As String)                        : writes the message and forces the paint
'--------------------------------------

Option Explicit


'----------------------------------------------------------
' Events (UserForm)
'----------------------------------------------------------

'-- The window belongs to the operation, not to the user : it marks the sheet the operation
'   runs on, which is what mxMaps>GuardOperationInProgress reads to stop the user wandering
'   off mid-operation. Same contract as ufProgressBar, and the reason both must never be
'   shown at once - whichever terminates first would clear the other's mark
Private Sub UserForm_Activate()
    Set ThisWorkbook.Maps.OperationSheet = ActiveSheet
End Sub

Private Sub UserForm_Terminate()
    Set ThisWorkbook.Maps.OperationSheet = Nothing
End Sub

'-- Blocks the window's X. Only vbFormControlMenu is refused : Unload from code carries
'   vbFormCode, and Excel shutting down carries vbAppWindows / vbAppTaskManager, which must
'   never be blocked
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then Cancel = True
End Sub


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Sets the wait window's message and caption, then repaints it
'-- Prerequisites : the form is loaded
'-- Invoked       : mxMaps>ShowOperationMessage
'-- Args          : sMessage - the text to show ; sCaption - the window caption
'----------------------------------------------------------
Public Sub SetMessage(ByVal sMessage As String, ByVal sCaption As String)

    On Error GoTo ErrH:

    fmodMessagesFunctions.SetFormTitle Me, sCaption
    Me.LabelC_WaitMsg.Caption = sMessage
    '-- Repaint, never DoEvents : the window has to redraw while VBA holds the thread, and
    '   DoEvents would hand the workbook back to the user in the middle of the operation
    Me.Repaint

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "ufWaitMessage.SetMessage", Err.Description, Erl

End Sub

