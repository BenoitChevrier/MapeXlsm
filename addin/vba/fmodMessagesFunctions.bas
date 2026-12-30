Attribute VB_Name = "fmodMessagesFunctions"
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
' Licensed under the MapeXlsm License 1.1
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Module name   :   fmodMessagesFunctions
' Purpose       :   shows a message, or the title of a form, with every letter. VBA converts both to the
'                   code page of Windows : on a French system, a Polish or Czech text loses its letters.
'                   The captions of the controls keep theirs
' Depends on    :   fmodErrorsFunctions
'
' N.B:
' The name      :   MsgBox hides VBA's function on purpose. A project's own public procedure comes before
'                   the libraries, so every MsgBox of the project lands here, unchanged at the call.
'                   VBA.MsgBox still names the original
' Private module:   without Option Private Module, MsgBox would be offered as a worksheet function
'
'------------------------------------------------------------------------------


'--------------------------------------
' Methods
'--------------------------------------
' Public  MsgBox              (ByVal sPrompt As String, _
'                              Optional ByVal eButtons As VbMsgBoxStyle = vbOKOnly, _
'                              Optional ByVal sTitle As String) As VbMsgBoxResult       : VBA's MsgBox, every letter kept
' Public  SetFormTitle        (ByVal oForm As Object, ByVal sTitle As String)           : a form's title, every letter kept
'--------------------------------------

Option Explicit
Option Private Module

'----- Module imported functions
#If Mac Then
    ' user32 and shlwapi are Windows-only : VBA's own MsgBox and the form's Caption serve on Mac
#ElseIf VBA7 Then
    Private Declare PtrSafe Function MessageBoxW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpText As LongPtr, ByVal lpCaption As LongPtr, ByVal uType As Long) As Long
    Private Declare PtrSafe Function IUnknown_GetWindow Lib "shlwapi" Alias "#172" (ByVal oObject As stdole.IUnknown, ByRef hWnd As LongPtr) As Long
    Private Declare PtrSafe Function DefWindowProcW Lib "user32" (ByVal hWnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
#Else
    Private Declare Function MessageBoxW Lib "user32" (ByVal hWnd As Long, ByVal lpText As Long, ByVal lpCaption As Long, ByVal uType As Long) As Long
    Private Declare Function IUnknown_GetWindow Lib "shlwapi" Alias "#172" (ByVal oObject As stdole.IUnknown, ByRef hWnd As Long) As Long
    Private Declare Function DefWindowProcW Lib "user32" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
#End If

'----- Module constants
Private Const clMB_TASKMODAL As Long = &H2000&       'with no owner, disables every Excel window and form until the answer
Private Const clWM_SETTEXT   As Long = &HC&


'----------------------------------------------------------
'-- Purpose       : VBA's MsgBox, with every letter of the text and of the title
'-- Prerequisites : none
'-- Invoked       : every MsgBox of the project
'-- Args          : sPrompt  - the text
'                   eButtons - the buttons, the icon and the default button, as for VBA's MsgBox
'                   sTitle   - the title ; the application's name when empty
'-- Returns       : the button pressed ; Windows and VBA share the same values
'-- N.B           : no owner window : an owner would leave the other Excel windows and the modeless forms
'                   open to a click while the message waits
'-- N.B           : no error handler : the error display itself goes through here. A box Windows refuses
'                   is shown by VBA, so that no message is lost
'----------------------------------------------------------
Public Function MsgBox(ByVal sPrompt As String, _
                       Optional ByVal eButtons As VbMsgBoxStyle = vbOKOnly, _
                       Optional ByVal sTitle As String = vbNullString) As VbMsgBoxResult

Dim lAnswer As Long

    If Len(sTitle) = 0 Then sTitle = Application.Name

#If Not Mac Then
    lAnswer = MessageBoxW(0, StrPtr(sPrompt), StrPtr(sTitle), eButtons Or clMB_TASKMODAL)
#End If
    If lAnswer = 0 Then lAnswer = VBA.MsgBox(sPrompt, eButtons, sTitle)

    MsgBox = lAnswer

End Function

'----------------------------------------------------------
'-- Purpose       : Sets the title of a form, with every letter
'-- Prerequisites : the form is loaded
'-- Invoked       : mxMapsLocalizer>LocalizeForm ; ufDataChoice>UserForm_Activate ;
'                   ufMapsInfos>RefreshSourceInfosAndTreeView ; ufProgressBar>SetUfAppearanceOnLoading ;
'                   ufWaitMessage>SetMessage
'-- Args          : oForm  - the form
'                   sTitle - the title
'-- N.B           : Caption first : it is what the form reads back, and the whole job on Mac. Windows then
'                   receives the text itself through DefWindowProcW ; SetWindowTextW would go through the
'                   form's own procedure, which converts it again
'----------------------------------------------------------
Public Sub SetFormTitle(ByVal oForm As Object, ByVal sTitle As String)

    On Error GoTo ErrH:

#If Mac Then
#ElseIf VBA7 Then
Dim hWnd As LongPtr
#Else
Dim hWnd As Long
#End If

    oForm.Caption = sTitle

#If Not Mac Then
    IUnknown_GetWindow oForm, hWnd
    If hWnd <> 0 Then DefWindowProcW hWnd, clWM_SETTEXT, 0, StrPtr(sTitle)
#End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "fmodMessagesFunctions.SetFormTitle", Err.Description, Erl

End Sub
