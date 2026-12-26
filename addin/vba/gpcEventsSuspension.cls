VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "gpcEventsSuspension"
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
' Class name    :   gpcEventsSuspension
' Hierarchy     :   None
' Purpose       :   Scope guard for Application.EnableEvents : the events are off from the instance's
'                   creation to its release, then back to the state found. Held by a local variable, it
'                   gives the state back when the procedure ends - normally, or by an error going up -
'                   so no error handler has to remember it. Nested guards each give back the state they
'                   found, the innermost first
' Depends on    :   none
'
'------------------------------------------------------------------------------


'--------------------------------------
' Events (Class)
'--------------------------------------
' Private Class_Initialize              ()                                              : notes the events state, then turns the events off
' Private Class_Terminate               ()                                              : gives the state noted back
'--------------------------------------


Option Explicit

'---- Class variables
Private cbEventsEnabledBefore           As Boolean


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Notes the events state, then turns the events off
'-- Invoked       : New gpcEventsSuspension
'----------------------------------------------------------
Private Sub Class_Initialize()
    cbEventsEnabledBefore = Application.EnableEvents
    Application.EnableEvents = False
End Sub

'----------------------------------------------------------
'-- Purpose       : Gives the events state noted back
'-- Invoked       : the release of the last reference - the end of the procedure holding it
'-- N.B           : no error handler, on purpose : it may run while an error goes up, and an On Error
'                   statement here would reset Err before the caller's handler reads it
'----------------------------------------------------------
Private Sub Class_Terminate()
    Application.EnableEvents = cbEventsEnabledBefore
End Sub
