VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxLayer"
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
' Class name    : mxLayer
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxLayers > mxLayer
' Purpose       : One z-order layer of the map : holds the ordered list of its shapes
'                 (ShapeUID -> z-position) and moves them up / down the stack
' Depends on    : mxLayers, mxMap, mxMapShapes, mxMapFormatter, mxMapIDsHandler,
'                 gpcSortableList
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' Parent                                mxLayers                            Read-Write  : parent collection, write-once
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
' MapShapesList                         gpcSortableList                     Read-Only   : ShapeUID -> z-order position, lazy rebuilt when stale
' InstanceUID                           String                              Read-Write  : layer instance unique id
' LayerID                               String                              Read-Write  : layer identifier
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  ShapeUp                       (ByVal sShpUID As String, _
'                                        ByVal lSteps As Long, _
'                                        Optional ByVal bUpdate As Boolean = True) _
'                                        As Boolean                                     : moves a shape up the z-order
' Public  ShapeDown                     (ByVal sShpUID As String, _
'                                        ByVal lSteps As Long, _
'                                        Optional ByVal bUpdate As Boolean = True) _
'                                        As Boolean                                     : moves a shape down the z-order
' Public  Invalidate                    ()                                              : marks the list stale (lazy rebuild at next read)
' Public  Update                        ()                                              : rebuilds the list from the live z-order
'--------------------------------------

Option Explicit

'----- Class properties variables
Private cpParent                        As mxLayers
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler
Private cpMapShapesList                 As gpcSortableList
Private cpInstanceUID                   As String
Private cpLayerID                       As String

'----- Class variables
'N.B: Lazy-rebuild flag : Update runs a full COM pass (one ZOrderPosition read per layer shape) - it must run per read burst, never per z-order move
Private cbStale                         As Boolean


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(mxParent As mxLayers)
    If (cpParent Is Nothing) Or (mxParent Is Nothing) Then Set cpParent = mxParent
End Property

Public Property Get Parent() As mxLayers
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
' MapShapesList
''''''''''''''
'-- Lazy : a stale list (see Invalidate) is rebuilt here, at the first read - N moves between two reads cost one single rebuild
Public Property Get MapShapesList() As gpcSortableList
    If cbStale Then Update
    Set MapShapesList = cpMapShapesList
End Property

''''''''''''''
' InstanceUID
''''''''''''''
Public Property Let InstanceUID(ByVal sInstanceUID As String)
      cpInstanceUID = sInstanceUID
End Property

Public Property Get InstanceUID() As String
    InstanceUID = cpInstanceUID
End Property

''''''''''''''
' LayerID
''''''''''''''
Public Property Let LayerID(ByVal sLayerID As String)
      cpLayerID = sLayerID
End Property

Public Property Get LayerID() As String
    LayerID = cpLayerID
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Moves a shape of the layer up the z-order (no-op at the very front)
'-- Prerequisites : none (the guard reads the live position of the shape)
'-- Invoked       : mxUfCtrlEventsHFormatting2>ShapeUp, >ShpOrdr_AfterDragAndDrop
'-- Args          : sShpUID = the shape ; lSteps = forward steps ; bUpdate = mark the list stale afterwards
'                   (False when the caller batches several moves and invalidates once itself)
'-- Returns       : True when the move was done
'----------------------------------------------------------
Public Function ShapeUp( _
    ByVal sShpUID As String, _
    ByVal lSteps As Long, _
    Optional ByVal bUpdate As Boolean = True) As Boolean

    On Error GoTo ErrH:

    'Exits when the shape already sits at the front of the whole map sheet stack
    '(live read of this shape : going through MapShapesList would trigger a full lazy rebuild at every click)
    If Me.ParentMap.MapShapes(sShpUID).BuiltInShapeObj.ZOrderPosition + 1 > Me.ParentMap.MapSheet.Shapes.Count Then Exit Function
    
    Me.ParentMap.MapFormatter.BringForward sShpUID, lSteps
    
    If bUpdate Then Invalidate
    
    ShapeUp = True

    Exit Function
    
ErrH:
    fmodErrorsFunctions.fmodErrors_RaiseError Err.Number, Err.Source, "mxLayer.ShapeUp", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Moves a shape of the layer down the z-order (no-op at the very back)
'-- Prerequisites : none (the guard reads the live position of the shape)
'-- Invoked       : mxUfCtrlEventsHFormatting2>ShpDown, >ShpOrdr_AfterDragAndDrop
'-- Args          : sShpUID = the shape ; lSteps = backward steps ; bUpdate = mark the
'                   list stale afterwards (False when the caller batches several moves
'                   and invalidates once itself)
'-- Returns       : True when the move was done
'----------------------------------------------------------
Public Function ShapeDown( _
    ByVal sShpUID As String, _
    ByVal lSteps As Long, _
    Optional ByVal bUpdate As Boolean = True) As Boolean

    On Error GoTo ErrH:

    'Exits when the shape already sits at the back of the stack (live read, same reason as ShapeUp)
    If Me.ParentMap.MapShapes(sShpUID).BuiltInShapeObj.ZOrderPosition - 1 < 1 Then Exit Function
    
    Me.ParentMap.MapFormatter.SendBackward sShpUID, lSteps
    If bUpdate Then Invalidate

    ShapeDown = True
    
    Exit Function
    
ErrH:
    fmodErrorsFunctions.fmodErrors_RaiseError Err.Number, Err.Source, "mxLayer.ShapeDown", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Marks the UID->z-order list stale ; the next MapShapesList read
'                   rebuilds it (Update). N moves between two reads cost one rebuild -
'                   Update ran a full COM pass per click otherwise
'-- Prerequisites : none
'-- Invoked       : Me>ShapeDown, >ShapeUp ; mxLayers>Load ; mxMapShapes>Update ;
'                   mxUfCtrlEventsHFormatting2>ShapeUp, >ShpDown, >ShpOrdr_AfterDragAndDrop
'-- Args          : none
'----------------------------------------------------------
Public Sub Invalidate()
    cbStale = True
End Sub

'----------------------------------------------------------
'-- Purpose       : Rebuilds the layer's list from the live z-order of its shapes
'                   and clears the stale flag. Works on the private field : going
'                   through the MapShapesList property would recurse into the lazy Get
'-- Prerequisites : Me>ParentMap>MapShapes is populated
'-- Invoked       : Me>MapShapesList ; mxLayers>ReAnchorLayers ; mxMapFormatter>Order ;
'                   mxMapShapes>cpMpShpsEventsWatch_ZOrderPositionChanged
'-- Args          : none
'----------------------------------------------------------
Public Sub Update()

    On Error GoTo ErrH:

Dim mxMpShps        As mxMapShapes
Dim mxMpShp         As mxMapShape
Dim lZOrderPosition As Long

    cpMapShapesList.Clear
    
    Set mxMpShps = Me.ParentMap.MapShapes
    For Each mxMpShp In mxMpShps
        If mxMpShp.LayerID = Me.LayerID Then
            lZOrderPosition = -1
            On Error Resume Next
            lZOrderPosition = mxMpShp.BuiltInShapeObj.ZOrderPosition
            Err.Clear: On Error GoTo ErrH:
            If lZOrderPosition <> -1 Then _
                cpMapShapesList.Add mxMpShp.ShapeUID, lZOrderPosition
        End If
    Next

    cbStale = False

    Exit Sub
    
ErrH:
    fmodErrorsFunctions.fmodErrors_RaiseError Err.Number, Err.Source, "mxLayer.Update", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
    #If mxDEBUG Then
    plLayerInstances = plLayerInstances + 1
    #End If
    Set cpMapShapesList = New gpcSortableList
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plLayerInstances = plLayerInstances - 1
    #End If
End Sub

