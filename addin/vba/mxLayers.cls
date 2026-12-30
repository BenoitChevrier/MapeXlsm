VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxLayers"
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
' Class name    : mxLayers
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxLayers
' Purpose       : Collection of the map's z-order layers (mxLayer), created in the
'                 default order and filled from the map shapes
' Depends on    : mxMap, mxLayer, mxMapShapes, mxMapIDsHandler
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' Count                                 Long                                Read-Only   : layers count
' NewEnum                               IUnknown                            Read-Only   : enumerator for For Each (hidden member)
' Item                                  mxLayer                             Read-Only   : by index or InstanceUID (default member)
' Parent                                mxMap                               Read-Write  : write-once
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  AddLayer                      (ByVal sLayerID As String) As mxLayer           : creates and registers one layer
' Public  Remove                        (ByVal vIndexOrInstanceUID As Variant)          : unparents and removes one layer
' Public  Clear                         ()                                              : unparents all and resets the collection
' Public  Exists                        (ByVal sKey As String) As Boolean               : True when the key is registered
' Public  Load                          ()                                              : rebuilds layers and distributes the shapes
' Private Init                          ()                                              : creates the default-order layers
' Public  ReAnchorLayers                ()                                              : re-anchors every layer's stored z-positions on the live sheet
'--------------------------------------

Option Explicit

'----- Class instance variable
Private ciLayers                        As Collection

'----- Class properties variables
Private cpParent                        As mxMap
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get Count() As Long
    Count = ciLayers.Count
End Property

'@Enumerator
Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
   Set NewEnum = ciLayers.[_NewEnum]
End Property

Public Property Get Item(ByVal vIndexOrInstanceUID As Variant) As mxLayer
Attribute Item.VB_UserMemId = 0

    On Error GoTo ErrH:
    Set Item = ciLayers.Item(vIndexOrInstanceUID)
    Exit Property
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLayers.Item", Err.Description, Erl

End Property

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(ByVal mxParent As mxMap)
    If (cpParent Is Nothing) Or (mxParent Is Nothing) Then Set cpParent = mxParent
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


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Creates one layer, wires it to the collection and the map, and
'                   registers it under its InstanceUID (= the layer ID)
'-- Prerequisites : Me>ParentMap is bound
'-- Invoked       : Me>Init
'-- Args          : sLayerID = the layer identifier
'-- Returns       : the new mxLayer
'----------------------------------------------------------
Public Function AddLayer(ByVal sLayerID As String) As mxLayer
   
    On Error GoTo ErrH:
   
Dim mxLayer As mxLayer

    Set mxLayer = New mxLayer
    With mxLayer
        Set .Parent = Me
        Set .ParentMap = Me.ParentMap
        .InstanceUID = sLayerID
        .LayerID = .InstanceUID
    End With
    
    ciLayers.Add mxLayer, mxLayer.InstanceUID
    Set AddLayer = mxLayer

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLayers.AddLayer", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Unparents and removes one layer from the collection
'-- Prerequisites : the layer exists (fail-loud otherwise)
'-- Invoked       : none (collection protocol, no live caller)
'-- Args          : vIndexOrInstanceUID = index or key of the layer
'----------------------------------------------------------
Public Sub Remove(ByVal vIndexOrInstanceUID As Variant)
    
    On Error GoTo ErrH:
    
    Set Item(vIndexOrInstanceUID).Parent = Nothing
    Set Item(vIndexOrInstanceUID).ParentMap = Nothing
    ciLayers.Remove vIndexOrInstanceUID
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLayers.Remove", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Unparents every layer and resets the collection
'-- Prerequisites : none
'-- Invoked       : mxMap>ReleaseMap
'-- Args          : none
'----------------------------------------------------------
Public Sub Clear()
   
    On Error GoTo ErrH:
   
Dim mxLayer As mxLayer
    
    For Each mxLayer In ciLayers
        Set mxLayer.Parent = Nothing
        Set mxLayer.ParentMap = Nothing
    Next
    Set ciLayers = New Collection
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLayers.Clear", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : True when a layer with that key is registered (tolerant lookup)
'-- Prerequisites : none
'-- Invoked       : none (collection protocol, no live caller)
'-- Args          : sKey = the layer key
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function Exists(ByVal sKey As String) As Boolean

    On Error GoTo ErrH:

Dim v As mxLayer

    On Error Resume Next
    Set v = Me.Item(sKey)
    On Error GoTo ErrH:
    If Not v Is Nothing Then Exists = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLayers.Exists", Err.Description, Erl
    
End Function

'----------------------------------------------------------
'-- Purpose       : Creates the layers in the default z-order given by the IDs handler
'-- Prerequisites : Me>MapIDsHandler is wired (through ParentMap)
'-- Invoked       : Me>Load
'-- Args          : none
'----------------------------------------------------------
Private Sub Init()

    On Error GoTo ErrH:

Dim aLayerIDList()
Dim sLayerID          As Variant

    aLayerIDList = Me.MapIDsHandler.GetIDLayerDefaultOrder
 
    For Each sLayerID In aLayerIDList
        Me.AddLayer sLayerID
    Next
 
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLayers.Init", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Rebuilds the default layers then distributes every map shape into its
'                   layer's list (ShapeUID -> z-position), each list sorted
'-- Prerequisites : Me>Parent>MapShapes is populated
'-- Invoked       : mxMap>DrawMap ; mxMaps>LoadMap
'-- Args          : none
'----------------------------------------------------------
Public Sub Load()

    On Error GoTo ErrH:

Dim mxMpShp As Variant 'mxMapShape
Dim mxLyr   As mxLayer

    Init
    '-- Lazy load
    For Each mxLyr In ciLayers
        mxLyr.Invalidate
    Next
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLayers.Load", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Re-anchors every layer's stored z-positions on the live sheet.
'                   ZOrderPosition is absolute among all shapes : any foreign creation
'                   or deletion shifts every rank above it, and the stored positions go stale in bulk
'                   (ghost z-order events ; spurious refusals while ufFormatting2 is open)
'-- Invoked       : mxMapShapes>cpMpShpsEventsWatch_Created, >cpMpShpsEventsWatch_Deleted ;
'                   ufFormatting2>UserForm_Activate
'-- Args          : none
'----------------------------------------------------------
Public Sub ReAnchorLayers()

    On Error GoTo ErrH:

Dim mxLyr As mxLayer

    For Each mxLyr In Me.ParentMap.Layers
        mxLyr.Update
    Next
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLayers.ReAnchorLayers", Err.Description, Erl

End Sub

'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
   Set ciLayers = New Collection
End Sub
