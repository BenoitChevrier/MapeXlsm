VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxUForms"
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
' Class name    :   mxUForms
' Hierarchy     :   ThisWorkbook > mxMaps > mxMap > mxUForms
' Purpose       :   Collection of mxUForm objects (the map's open UserForms),
'                   keyed by UserFormType ; tracks the ActiveUForm.
' Depends on    :   mxMap, mxMapIDsHandler, mxUForm
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' Count                                 Long                                Read-Only   : UForms count
' NewEnum                               IUnknown                            Read-Only   : enumerator for For Each (hidden member)
' Item                                  Object                              Read-Only   : by index or InstanceUID (default member)
' Parent                                mxMap                               Read-Write  : write-once ; parent map
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
' ActiveUForm                           Object                              Read-Write  : the currently active UserForm (or Nothing)
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public AddUForm                       (ByRef mxUf As mxUForm)                         : registers a UForm (no-op if its type already present)
' Public Remove                         (ByVal vIndexOrInstanceUID As Variant)          : removes a UForm by index or UID
' Public Clear                          ()                                              : empties the collection and clears ActiveUForm
' Public DrainUFormsToRelease           ()                                              : tears down the wrappers parked by Remove
' Public Exists                         (ByVal sKey As String) As Boolean               : True if a UForm with that key is present
'--------------------------------------

Option Explicit

'----- Class instance variable
Private ciUForms                        As Collection
Private ciUFormsToRelease               As Collection   'wrappers whose form is gone : torn down at the next drain

'----- Class properties variables
Private cpParent                        As mxMap
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler
Private cpActiveUForm                   As Object 'MSForms.UserForm



'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get Count() As Long
    Count = ciUForms.Count
End Property

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
   Set NewEnum = ciUForms.[_NewEnum]
End Property

Public Property Get Item(ByVal vIndexOrInstanceUID As Variant) As mxUForm 'Object
Attribute Item.VB_UserMemId = 0
   Set Item = ciUForms.Item(vIndexOrInstanceUID)
End Property

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(ByVal mxParentMap As mxMap)
    If (cpParent Is Nothing) Or (mxParentMap Is Nothing) Then Set cpParent = mxParentMap
End Property

Public Property Get Parent() As mxMap
    Set Parent = cpParent
End Property

''''''''''''''
' ParentMap
''''''''''''''
Public Property Set ParentMap(ByVal mxParentMap As mxMap)
    Set cpParentMap = mxParentMap
    If mxParentMap Is Nothing Then
        Set MapIDsHandler = Nothing
    Else
        Set MapIDsHandler = mxParentMap.MapIDsHandler
    End If
End Property

Public Property Get ParentMap() As mxMap
    Set ParentMap = cpParentMap
End Property

''''''''''''''
' MapIDsHandler
''''''''''''''
Private Property Set MapIDsHandler(ByVal mxMapIDsHandler As mxMapIDsHandler)
    Set cpMapIDsHandler = mxMapIDsHandler
End Property

Public Property Get MapIDsHandler() As mxMapIDsHandler
    Set MapIDsHandler = cpMapIDsHandler
End Property

''''''''''''''
' ActiveUForm
''''''''''''''
Public Property Set ActiveUForm(oActiveUForm As Object)
    Set cpActiveUForm = oActiveUForm
End Property

Public Property Get ActiveUForm() As Object
    Set ActiveUForm = cpActiveUForm
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Registers a mxUForm in the collection, keyed by its
'                   UserFormType. No-op if a UForm of that type is already
'                   present (one instance per type).
'-- Prerequisites : none
'-- Invoked       : mmodCustomRibbon>RCbGroupsModification, >RCbShowUfFormatting ;
'                   mxUfCtrlEventsHFormatting2>ShpVisb_MouseUp ; ufDataChoice>UserForm_Activate ;
'                   ufReloadShapesAttributes>UserForm_Activate
'-- Args          : mxUf - the UForm to register
'----------------------------------------------------------
Public Sub AddUForm(ByRef mxUf As mxUForm)
   
    On Error GoTo ErrH:
   
    DrainUFormsToRelease 'destroys the previous instance's wrapper, here on a clean stack
    
    Dim sUFormID As String
    sUFormID = mxUf.UserFormType
   
    If Me.Exists(sUFormID) Then
        Exit Sub
    Else
        ciUForms.Add mxUf, sUFormID
    End If
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUForms.AddUForm", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Removes a UForm by index or InstanceUID. Clears
'                   ActiveUForm if it was the removed one, and detaches the
'                   child's Parent.
'-- Prerequisites : none
'-- Invoked       : ufDataChoice>UserForm_Terminate ; ufFormatting2>UserForm_Terminate ;
'                   ufGroupsModification>UserForm_Terminate ; ufImportFormatting>UserForm_Terminate
'                   ; ufReloadShapesAttributes>UserForm_Terminate ;
'                   ufShapesVisibility>UserForm_Terminate
'-- Args          : vIndexOrInstanceUID - collection index or UForm UID
'----------------------------------------------------------
Public Sub Remove(ByVal vIndexOrInstanceUID As Variant)
    
    On Error GoTo ErrH:

Dim mxUFormToPark As mxUForm

    If Not ActiveUForm Is Nothing Then
        If Me.ActiveUForm.Name = vIndexOrInstanceUID Then Set ActiveUForm = Nothing
    End If
    If Me.Exists(vIndexOrInstanceUID) Then
        Set mxUFormToPark = Item(vIndexOrInstanceUID)
        mxUFormToPark.ReleaseUForm           'map-ward links only : safe inside the form's Terminate
        ciUForms.Remove vIndexOrInstanceUID
'---- Parks the wrapper rather than letting it die here : Remove is called from
'     UserForm_Terminate, i.e. from inside the window's destruction. Its full teardown
'     happens at the next drain, on a clean VBA stack
        ciUFormsToRelease.Add mxUFormToPark
    End If
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUForms.Remove", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Empties the collection (fresh backing Collection) and
'                   clears ActiveUForm.
'-- Prerequisites : none
'-- Invoked       : mxMap>ReleaseMap
'-- Args          : none
'----------------------------------------------------------
Public Sub Clear()
 
    On Error GoTo ErrH:
     
Dim mxUf As mxUForm

    DrainUFormsToRelease

    For Each mxUf In ciUForms
        mxUf.ReleaseUForm
        mxUf.ReleaseUFormGraph          'no-op on a form still open : its flag is not set
    Next
    
    Set ciUForms = New Collection
    Set ActiveUForm = Nothing
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUForms.Clear", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Tears down the wrappers parked by Remove. Their form is unloaded and they
'                   hold neither an MSForms sink nor a map reference, so destroying them here
'                   - on a clean VBA stack, outside any window procedure - is safe
'-- Prerequisites : none
'-- Invoked       : Me>AddUForm, >Clear ; mxAppEventsManager>coAppEvent_SheetActivate
'-- Args          : none
'----------------------------------------------------------
Public Sub DrainUFormsToRelease()

    On Error GoTo ErrH:

Dim mxUf        As mxUForm
Dim ciRetained  As Collection

    Set ciRetained = New Collection

    For Each mxUf In ciUFormsToRelease
'---- Per-wrapper tolerance : one failure must neither block the others nor lose the handle.
'     A wrapper that declined (sinks not provably unhooked) or raised is kept in the graveyard :
'     dropping it would leak it and make it unreachable for any later diagnosis
        On Error Resume Next
        If Not mxUf.ReleaseUFormGraph Then ciRetained.Add mxUf
        If Err.Number <> 0 Then
            Err.Clear
            ciRetained.Add mxUf
        End If
        On Error GoTo ErrH:
    Next

    Set ciUFormsToRelease = ciRetained

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUForms.DrainUFormsToRelease", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : True if a UForm with that key is in the collection.
'-- Prerequisites : none
'-- Invoked       : Me>AddUForm, >Remove ; mmodCustomRibbon>RCbShowUfFormatting ;
'                   xdevSmokeTest>SmokeDrawMapWithRepresentation, >SmokeModifyRepresentation
'-- Args          : sKey - UForm key (UserFormType / InstanceUID)
'-- Returns       : True if present
'----------------------------------------------------------
Public Function Exists(ByVal sKey As String) As Boolean

    On Error GoTo ErrH:
    
Dim v As Object

    On Error Resume Next
    Set v = Me.Item(sKey)
    On Error GoTo ErrH:
    If Not v Is Nothing Then Exists = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUForms.Exists", Err.Description, Erl

End Function


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
    Set ciUForms = New Collection
    Set ciUFormsToRelease = New Collection
End Sub
