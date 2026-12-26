VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxUfCtrlEventsHandlerI"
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
' Class name    :   mxUfCtrlEventsHandlerI
' Hierarchy     :   ThisWorkbook > mxMaps > mxMap > mxUForms > mxUForm > mxUfCtrlEventsHandlerI   [classified: interface]
' Purpose       :   Interface implemented by per-userform action handlers
'                   Routes control events from mxUfCtrlEventsDispatcher dispatchers to the
'                   handler instance owned by the active mxUForm.
' Depends on    :   mxUForm, mxMap, mxMapIDsHandler
'
'------------------------------------------------------------------------------


' N.B :
' Handles control for ufDataChoice, ufFormatting2, ufGroupsModification, ufShapesVisibility, ufReloadShapesAttributes
' Controls in ufImportFormatting, ufMapChoice are handled directly in the form

'--------------------------------------
' Properties
'--------------------------------------
' ParentMxUForm                         mxUForm                             Read-Write  : the owning userform wrapper
' ParentMap                             mxMap                               Read-Only   : shortcut for ParentMxUForm.ParentMap
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : shortcut for ParentMxUForm.MapIDsHandler
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  HandleControlEvent            (ByVal eventName As String, _
'                                        ByVal ctrl As MSForms.control, _
'                                        Optional ByVal args As Variant)                : Generic dispatch for userform-specific events
'--------------------------------------

Option Explicit


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' ParentMxUForm
''''''''''''''
Public Property Set ParentMxUForm(ByVal mxUf As mxUForm)
End Property

Public Property Get ParentMxUForm() As mxUForm
End Property

''''''''''''''
' ParentMap
''''''''''''''
Public Property Get ParentMap() As mxMap
End Property

''''''''''''''
' MapIDsHandler
''''''''''''''
Public Property Get MapIDsHandler() As mxMapIDsHandler
End Property


'----------------------------------------------------------
' Prototypes
'----------------------------------------------------------

''''''''''''''
' HandleControlEvent
''''''''''''''
'----------------------------------------------------------
'-- Purpose       : Interface contract : single dispatch entry for a userform
'                   control event. The implementing handler maps eventName to its own
'                   action for the control.
'-- Prerequisites : ParentMxUForm set.
'-- Invoked       : mxUfCtrlEventsBridge>cpCtlWatcher_OnEnter, >cpCtlWatcher_OnExit ;
'                   mxUfCtrlEventsDispatcher (14 procedures)
'-- Args          : eventName - the event key (e.g. "CmbBox_Change")
'                   ctrl      - the control that raised it
'                   args      - optional extra event args (Variant array)
'----------------------------------------------------------
Public Sub HandleControlEvent( _
    ByVal eventName As String, _
    ByVal ctrl As MSForms.control, _
    Optional ByVal args As Variant)
End Sub

