VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapsSheetSwitchByCodeHold"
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
' Class name    :   mxMapsSheetSwitchByCodeHold
' Hierarchy     :   ThisWorkbook > mxMaps > mxMapsSheetSwitchByCodeHold
' Purpose       :   Holds up the "sheet switch by code" signal for as long as it lives, and lowers it
'                   itself when it dies : while one hold is alive, mxMaps>IsSheetSwitchByCodeHold is True,
'                   and the sheet / workbook events know that the change of active sheet or workbook
'                   is the program's own, not the user's
' Depends on    :   mxMaps
' N.B           :   taken by mxMaps>BeginSheetSwitchByCodeHold, released by its own Class_Terminate : the
'                   procedure keeps it in a local variable, which VBA releases when the procedure ends -
'                   normally, on an Exit, or on an error. No call site can forget to lower the signal,
'                   and an error cannot leave it up
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' Parent                                mxMaps                              Write-Only  : write-once ; the count this hold keeps raised
'--------------------------------------

'--------------------------------------
' Events (Class)
'--------------------------------------
' Private Class_Terminate               ()                                              : lowers the count : mxMaps>EndSheetSwitchByCodeHold
'--------------------------------------

Option Explicit

'----- Class properties variables
Private cpParent                        As mxMaps


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' Parent
''''''''''''''
'----------------------------------------------------------
'-- Purpose       : The mxMaps whose count this hold keeps raised ; set once, by
'                   mxMaps>BeginSheetSwitchByCodeHold, after the count was raised
'-- Prerequisites : none
'-- Invoked       : mxMaps>BeginSheetSwitchByCodeHold
'----------------------------------------------------------
Friend Property Set Parent(ByVal mxParentMaps As mxMaps)
    If cpParent Is Nothing Then Set cpParent = mxParentMaps
End Property


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Lowers the count this hold kept raised
'-- Prerequisites : none
'-- Invoked       : VBA, when the last reference to the hold is released
'-- N.B           : a hold with no parent lowers nothing - it never raised the count
'----------------------------------------------------------
Private Sub Class_Terminate()
    If Not cpParent Is Nothing Then cpParent.EndSheetSwitchByCodeHold
End Sub

