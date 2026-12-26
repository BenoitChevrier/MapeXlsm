VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxBackgroundShape"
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
' Class name    : mxBackgroundShape
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxBackgroundShapes > mxBackgroundShape
' Purpose       : A background shape. Implements the mxMapShape interface and adds its
'                 geometry and background type
' Depends on    : mxMapShape, mxBackgroundShapes, mxMap, mxMapIDsHandler, mxMapShapeText
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties (inherited)
'--------------------------------------
' InstanceUID                           String                              Read-Write  : unique ID
' ShapeUID                              String                              Read-Write  : unique instantiated shape ID
' BuiltInShapeObj                       Shape                               Read-Write  : wraps the underlying Excel Shape
' Visible                               Boolean                             Read-Write  : wraps Excel Shape.Visible
' Placement                             XlPlacement                         Read-Write  : wraps Excel Shape.Placement
' LayerID                               String                              Read-Write  : ID of the layer the shape belongs to
' Level                                 String                              Read-Write  : shape level
' MapShapeText                          mxMapShapeText                      Read-Only   : the shape's text object
'--------------------------------------

'--------------------------------------
' Properties (own)
'--------------------------------------
' Parent                                mxBackgroundShapes                  Read-Write  : write-once ; parent collection
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
' Width                                 Double                              Read-Write  : wraps Excel Shape.Width
' Height                                Double                              Read-Write  : wraps Excel Shape.Height
' Top                                   Double                              Read-Write  : wraps Excel Shape.Top
' Left                                  Double                              Read-Write  : wraps Excel Shape.Left
' BgdType                               peOBJ_MTYPES_BGSTYPES               Read-Write  : background shape type
'--------------------------------------

'--------------------------------------
' Methods (inherited)
'--------------------------------------
' Public  DisplayText                   (ByVal bDisplay As Boolean)                     : shows or hides the shape text
' Public  DisplayFill                   (ByVal bDisplay As Boolean)                     : shows or hides the fill
' Public  SetFillColor                  (ByVal lColor As Long)                          : sets the fill color
' Public  GetFillColor                  () As Long                                      : returns the fill color
' Public  DisplayLine                   (ByVal bDisplay As Boolean)                     : shows or hides the outline
' Public  SetLineColor                  (ByVal lColor As Long)                          : sets the outline color
' Public  GetLineColor                  () As Long                                      : returns the outline color
' Public  SetFontColor                  (ByVal lColor As Long)                          : sets the font color
' Public  GetFontColor                  () As Long                                      : returns the font color
' Public  SetFontSize                   (ByVal lSize As Long)                           : sets the font size
' Public  GetFontSize                   () As Long                                      : returns the font size
' Public  GetLabelFromShapeID           () As String                                    : returns the background shape label
'--------------------------------------

'--------------------------------------
' Methods (own)
'--------------------------------------
' Public  ReloadFormatting              (ByVal eCategories As _
'                                       peFCT_UFRLDA_CATGRIES_OPTIONS)                  : re-applies requested categories on undo
'--------------------------------------


Option Explicit

Implements mxMapShape


'----- Class instance variable
Private ciMapShape                      As mxMapShape

'----- Class own properties variables
Private cpParent                        As mxBackgroundShapes
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler

Private cpWidth                         As Long
Private cpHeight                        As Long
Private cpTop                           As Long
Private cpLeft                          As Long

Private cpBgdType                       As peOBJ_MTYPES_BGSTYPES 'defined in mxMackgroundShapes


'----------------------------------------------------------
' Properties (inherited)
'----------------------------------------------------------

''''''''''''''
' InstanceUID
''''''''''''''
Private Property Let mxMapShape_InstanceUID(sInstanceUID As String)
    ciMapShape.InstanceUID = sInstanceUID
End Property

Private Property Get mxMapShape_InstanceUID() As String
    mxMapShape_InstanceUID = ciMapShape.InstanceUID
End Property

Public Property Let InstanceUID(sInstanceUID As String)
    mxMapShape_InstanceUID = sInstanceUID
End Property

Public Property Get InstanceUID() As String
    InstanceUID = mxMapShape_InstanceUID
End Property

''''''''''''''
' ShapeUID
''''''''''''''
Private Property Let mxMapShape_ShapeUID(sShapeUID As String)
    ciMapShape.ShapeUID = sShapeUID
End Property

Private Property Get mxMapShape_ShapeUID() As String
    mxMapShape_ShapeUID = ciMapShape.ShapeUID
End Property

Public Property Let ShapeUID(sShapeUID As String)
    mxMapShape_ShapeUID = sShapeUID
End Property

Public Property Get ShapeUID() As String
    ShapeUID = mxMapShape_ShapeUID
End Property

''''''''''''''
' BuiltInShapeObj
''''''''''''''
Private Property Set mxMapShape_BuiltInShapeObj(oShape As Shape)
    Set ciMapShape.BuiltInShapeObj = oShape
End Property

Private Property Get mxMapShape_BuiltInShapeObj() As Shape
    Set mxMapShape_BuiltInShapeObj = ciMapShape.BuiltInShapeObj
End Property

Public Property Set BuiltInShapeObj(oShape As Shape)
    Set mxMapShape_BuiltInShapeObj = oShape
End Property

Public Property Get BuiltInShapeObj() As Shape
    Set BuiltInShapeObj = mxMapShape_BuiltInShapeObj
End Property

''''''''''''''
' Visible
''''''''''''''
Private Property Let mxMapShape_Visible(bVisible As Boolean)
    ciMapShape.Visible = bVisible
End Property

Private Property Get mxMapShape_Visible() As Boolean
    mxMapShape_Visible = ciMapShape.Visible
End Property

Public Property Let Visible(bVisible As Boolean)
    mxMapShape_Visible = bVisible
End Property

Public Property Get Visible() As Boolean
    Visible = ciMapShape.Visible
End Property

''''''''''''''
' Placement
''''''''''''''
Private Property Let mxMapShape_Placement(exlPlacement As XlPlacement)
    ciMapShape.Placement = exlPlacement
End Property

Private Property Get mxMapShape_Placement() As XlPlacement
    mxMapShape_Placement = ciMapShape.Placement
End Property

Public Property Let Placement(exlPlacement As XlPlacement)
    mxMapShape_Placement = exlPlacement
End Property

Public Property Get Placement() As XlPlacement
    Placement = mxMapShape_Placement
End Property

''''''''''''''
' LayerID
''''''''''''''
Private Property Let mxMapShape_LayerID(sLayerID As String)
    ciMapShape.LayerID = sLayerID
End Property

Private Property Get mxMapShape_LayerID() As String
    mxMapShape_LayerID = ciMapShape.LayerID
End Property

Public Property Let LayerID(sLayerID As String)
    mxMapShape_LayerID = sLayerID
End Property

Public Property Get LayerID() As String
    LayerID = mxMapShape_LayerID
End Property

''''''''''''''
' Level
''''''''''''''
Private Property Let mxMapShape_Level(sLvl As String)
    ciMapShape.Level = sLvl
End Property

Private Property Get mxMapShape_Level() As String
    mxMapShape_Level = ciMapShape.Level
End Property

Public Property Let Level(sLvl As String)
    mxMapShape_Level = sLvl
End Property

Public Property Get Level() As String
    Level = mxMapShape_Level
End Property

''''''''''''''
' MapShapeText
''''''''''''''
Private Property Set mxMapShape_MapShapeText(ByVal mxMpShpTxt As mxMapShapeText)
    Set ciMapShape.MapShapeText = mxMpShpTxt
End Property

Private Property Get mxMapShape_MapShapeText() As mxMapShapeText
    Set mxMapShape_MapShapeText = ciMapShape.MapShapeText
End Property

Public Property Get MapShapeText() As mxMapShapeText
    Set MapShapeText = mxMapShape_MapShapeText
End Property


'----------------------------------------------------------
' Properties (own)
'----------------------------------------------------------

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(ByVal mxParent As mxBackgroundShapes)
    If (cpParent Is Nothing) Or (mxParent Is Nothing) Then Set cpParent = mxParent
End Property

Public Property Get Parent() As mxBackgroundShapes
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
' Width
''''''''''''''
Public Property Let Width(ByVal dblWidth As Double)
    cpWidth = dblWidth
    Me.BuiltInShapeObj.Width = cpWidth
End Property

Public Property Get Width() As Double
    Width = cpWidth
End Property

''''''''''''''
' Height
''''''''''''''
Public Property Let Height(ByVal dblHeight As Double)
    cpHeight = dblHeight
    Me.BuiltInShapeObj.Height = cpHeight
End Property

Public Property Get Height() As Double
    Height = cpHeight
End Property

''''''''''''''
' Top
''''''''''''''
Public Property Let top(ByVal dblTop As Double)
    cpTop = dblTop
    Me.BuiltInShapeObj.top = cpTop
End Property

Public Property Get top() As Double
    top = cpTop
End Property

''''''''''''''
' Left
''''''''''''''
Public Property Let Left(ByVal dblLeft As Double)
    cpLeft = dblLeft
    Me.BuiltInShapeObj.Left = cpLeft
End Property

Public Property Get Left() As Double
    Left = cpLeft
End Property

''''''''''''''
' BgdType
''''''''''''''
Public Property Let BgdType(ByVal eBgdType As peOBJ_MTYPES_BGSTYPES)
    cpBgdType = eBgdType
End Property

Public Property Get BgdType() As peOBJ_MTYPES_BGSTYPES
    BgdType = cpBgdType
End Property


'----------------------------------------------------------
' Methods (inherited)
'----------------------------------------------------------

'--------------------------
' Text
'--------------------------
Private Sub mxMapShape_DisplayText(ByVal bDisplay As Boolean)
    ciMapShape.DisplayText bDisplay
End Sub
Public Sub DisplayText(ByVal bDisplay As Boolean)
    mxMapShape_DisplayText bDisplay
End Sub

'--------------------------
' Fill
'--------------------------
Private Sub mxMapShape_DisplayFill(ByVal bDisplay As Boolean)
    ciMapShape.DisplayFill bDisplay
End Sub
Public Sub DisplayFill(ByVal bDisplay As Boolean)
    mxMapShape_DisplayFill bDisplay
End Sub

Private Sub mxMapShape_SetFillColor(ByVal lColor As Long)
    ciMapShape.SetFillColor lColor
End Sub
Public Sub SetFillColor(ByVal lColor As Long)
    mxMapShape_SetFillColor lColor
End Sub

Private Function mxMapShape_GetFillColor() As Long
    mxMapShape_GetFillColor = ciMapShape.GetFillColor
End Function
Public Function GetFillColor() As Long
    GetFillColor = mxMapShape_GetFillColor
End Function

'--------------------------
' Line
'--------------------------
Private Sub mxMapShape_DisplayLine(ByVal bDisplay As Boolean)
    ciMapShape.DisplayLine bDisplay
End Sub
Public Sub DisplayLine(ByVal bDisplay As Boolean)
    mxMapShape_DisplayLine bDisplay
End Sub

Private Sub mxMapShape_SetLineColor(ByVal lColor As Long)
    ciMapShape.SetLineColor lColor
End Sub
Public Sub SetLineColor(ByVal lColor As Long)
    mxMapShape_SetLineColor lColor
End Sub

Private Function mxMapShape_GetLineColor() As Long
    mxMapShape_GetLineColor = ciMapShape.GetLineColor
End Function
Public Function GetLineColor() As Long
    GetLineColor = mxMapShape_GetLineColor
End Function

'--------------------------
' Font
'--------------------------
Private Sub mxMapShape_SetFontColor(ByVal lColor As Long)
    ciMapShape.SetFontColor lColor
End Sub
Public Sub SetFontColor(ByVal lColor As Long)
    mxMapShape_SetFontColor lColor
End Sub

Private Function mxMapShape_GetFontColor() As Long
    mxMapShape_GetFontColor = ciMapShape.GetFontColor
End Function
Public Function GetFontColor() As Long
    GetFontColor = mxMapShape_GetFontColor
End Function

Private Sub mxMapShape_SetFontSize(ByVal lSize As Long)
    ciMapShape.SetFontSize lSize
End Sub
Public Sub SetFontSize(ByVal lSize As Long)
    mxMapShape_SetFontSize lSize
End Sub

Private Function mxMapShape_GetFontSize() As Long
    mxMapShape_GetFontSize = ciMapShape.GetFontSize
End Function
Public Function GetFontSize() As Long
    GetFontSize = mxMapShape_GetFontSize
End Function

'--------------------------
' Label
'--------------------------
Private Function mxMapShape_GetLabelFromShapeID() As String
    'Prototype
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the background shape label : the source label if the pseudo-sector
'                   exists, else a default "background" label plus the sector ID
'-- Prerequisites : Me>ParentMap is bound
'-- Invoked       : mxDataShapes>DrawDataShapes ; mxUfCtrlEventsHFormatting2>InitOrderListBoxes ;
'                   mxUForm>ReloadControlProperties ; ufFormatting2>InitOrderListBoxes,
'                   >InitSectorsOrderListBoxes
'-- Returns       : the resolved label
'----------------------------------------------------------
Public Function GetLabelFromShapeID() As String

Dim sSctrParentedID As String
    
    sSctrParentedID = cpMapIDsHandler.GetIDBackGroundPseudoSectorParentedIDFromShapeID(Me.ShapeUID)
    If cpParentMap.SourceBackgroundShapes.Exists(sSctrParentedID) Then
        GetLabelFromShapeID = cpParentMap.SourceBackgroundShapes(sSctrParentedID).GetLabel
    Else
        GetLabelFromShapeID = ThisWorkbook.Maps.MapsLocalizer.GetText("PJT_DATATYPE_OBJ_LBEL_BGD", Me.ParentMap.Language) & sSctrParentedID
    End If
    
End Function


''''''''''''''
' CaptureGeometry
''''''''''''''
'----------------------------------------------------------
'-- Purpose       : Caches the shape's box into the model without writing it back
'-- Prerequisites : BuiltInShapeObj is set
'-- Invoked       : mxBackgroundShapes>AddBgShape
'-- Args          : none
'-- N.B           : the private variables are filled directly : the four Property Lets write to the shape,
'                   and writing its own size and position back onto a freeform makes Excel walk its nodes
'                   for nothing
'----------------------------------------------------------
Public Sub CaptureGeometry()

    On Error GoTo ErrH:

    With Me.BuiltInShapeObj
        cpTop = .top
        cpLeft = .Left
        cpHeight = .Height
        cpWidth = .Width
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxBackgroundShape.CaptureGeometry", Err.Description, Erl

End Sub

'----------------------------------------------------------
' Methods (own)
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : On undo, re-applies the requested text-bearing categories (through the
'                   shape's text object)
'-- Prerequisites : Me>ParentMap>MapShapes>MapShapesAttributesTable holds the snapshot
'-- Invoked       : mxMapShapes>RestoreFormattingSnapshot
'-- Args          : eCategories = bitmask of peFCT_UFRLDA_CATGRIES_OPTIONS
'----------------------------------------------------------
Public Sub ReloadFormatting(ByVal eCategories As peFCT_UFRLDA_CATGRIES_OPTIONS)

    On Error GoTo ErrH:

    Me.MapShapeText.ReloadFormatting eCategories

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxBackgroundShape.ReloadFormatting", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
    #If mxDEBUG Then
    plBackgroundShapeInstances = plBackgroundShapeInstances + 1
    #End If
    Set ciMapShape = New mxMapShape
    'N.B: mxMapShapeText is initialized at mxMapShape initialization
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plBackgroundShapeInstances = plBackgroundShapeInstances - 1
    #End If
End Sub
