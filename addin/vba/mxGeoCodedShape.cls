VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxGeoCodedShape"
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
' Class name    : mxGeoCodedShape
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxGeoCodedShapes > mxGeoCodedShape
' Purpose       : A geocoded object shape. Implements the mxMapShape interface and adds its
'                 geometry and lat/long coordinates
' Depends on    : mxMapShape, mxGeoCodedShapes, mxMap, mxMapIDsHandler, mxMapShapeText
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
' Parent                                mxGeoCodedShapes                    Read-Write  : write-once ; parent collection
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
' Width                                 Double                              Read-Write  : wraps Excel Shape.Width
' Height                                Double                              Read-Write  : wraps Excel Shape.Height
' Top                                   Double                              Read-Write  : wraps Excel Shape.Top
' Left                                  Double                              Read-Write  : wraps Excel Shape.Left
' Latitude                              Double                              Read-Write  : latitude of the geocoded object
' Longitude                             Double                              Read-Write  : longitude of the geocoded object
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
' Public  GetLabelFromShapeID           () As String                                    : returns the object label (empty ; set at add time)
'--------------------------------------

'--------------------------------------
' Methods (own)
'--------------------------------------
' Public  ReloadFormatting              (ByVal eCategories As _
'                                       peFCT_UFRLDA_CATGRIES_OPTIONS)                  : re-applies requested categories on undo
' Friend  RecordGeometry                (ByVal dblTop As Double, _
'                                        ByVal dblLeft As Double, _
'                                        ByVal dblWidth As Double, _
'                                        ByVal dblHeight As Double)                     : records the drawn geometry without writing it back
'--------------------------------------

Option Explicit

Implements mxMapShape


'---- Class instance variables
Private ciMapShape                      As mxMapShape

'---- Class own properties variables
Private cpParent                        As mxGeoCodedShapes
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler
Private cpWidth                         As Double
Private cpHeight                        As Double
Private cpTop                           As Double
Private cpLeft                          As Double
Private cpLatitude                      As Double
Private cpLongitude                     As Double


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
    ciMapShape.InstanceUID = sInstanceUID
End Property

Public Property Get InstanceUID() As String
    InstanceUID = ciMapShape.InstanceUID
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
    ciMapShape.ShapeUID = sShapeUID
End Property

Public Property Get ShapeUID() As String
    ShapeUID = ciMapShape.ShapeUID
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
    Set ciMapShape.BuiltInShapeObj = oShape
End Property

Public Property Get BuiltInShapeObj() As Shape
    Set BuiltInShapeObj = ciMapShape.BuiltInShapeObj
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
    ciMapShape.Visible = bVisible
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
    ciMapShape.Placement = exlPlacement
End Property

Public Property Get Placement() As XlPlacement
    Placement = ciMapShape.Placement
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
    ciMapShape.LayerID = sLayerID
End Property

Public Property Get LayerID() As String
    LayerID = ciMapShape.LayerID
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
    ciMapShape.Level = sLvl
End Property

Public Property Get Level() As String
    Level = ciMapShape.Level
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
Public Property Set Parent(mxParent As mxGeoCodedShapes)
    If (cpParent Is Nothing) Or (mxParent Is Nothing) Then Set cpParent = mxParent
End Property

Public Property Get Parent() As mxGeoCodedShapes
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
Public Property Let Width(dblWidth As Double)
    cpWidth = dblWidth
    Me.BuiltInShapeObj.Width = cpWidth
End Property

Public Property Get Width() As Double
    Width = cpWidth
End Property

''''''''''''''
' Height
''''''''''''''
Public Property Let Height(dblHeight As Double)
    cpHeight = dblHeight
    Me.BuiltInShapeObj.Height = cpHeight
End Property

Public Property Get Height() As Double
    Height = cpHeight
End Property

''''''''''''''
' Top
''''''''''''''
Public Property Let top(dblTop As Double)
    cpTop = dblTop
    Me.BuiltInShapeObj.top = cpTop
End Property

Public Property Get top() As Double
    top = cpTop
End Property

''''''''''''''
' Left
''''''''''''''
Public Property Let Left(dblLeft As Double)
    cpLeft = dblLeft
    Me.BuiltInShapeObj.Left = cpLeft
End Property

Public Property Get Left() As Double
    Left = cpLeft
End Property

''''''''''''''
' Latitude
''''''''''''''
Public Property Let Latitude(dblLatitude As Double)
    cpLatitude = dblLatitude
End Property

Public Property Get Latitude() As Double
    Latitude = cpLatitude
End Property

''''''''''''''
' Longitude
''''''''''''''
Public Property Let Longitude(dblLongitude As Double)
    cpLongitude = dblLongitude
End Property

Public Property Get Longitude() As Double
    Longitude = cpLongitude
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
'-- Purpose       : Override : geocoded objects carry no shape-ID label (their text is set
'                   when each object is added to the collection)
'-- Prerequisites : none
'-- Invoked       : mxDataShapes>DrawDataShapes ; mxUfCtrlEventsHFormatting2>InitOrderListBoxes ;
'                   mxUForm>ReloadControlProperties ; ufFormatting2>InitOrderListBoxes,
'                   >InitSectorsOrderListBoxes
'-- Returns       : empty string
'----------------------------------------------------------
Public Function GetLabelFromShapeID() As String
    GetLabelFromShapeID = vbNullString 'N.B: GCObjects.text is initialized when adding each object to mxGCOShapes collection
End Function


'----------------------------------------------------------
' Methods (own)
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : On undo, re-applies the requested text-bearing categories (through the shape's text object)
'-- Prerequisites : Me>ParentMap>MapShapes>MapShapesAttributesTable holds the snapshot
'-- Invoked       : mxMapShapes>RestoreFormattingSnapshot
'-- Args          : eCategories = bitmask of peFCT_UFRLDA_CATGRIES_OPTIONS
'----------------------------------------------------------
Public Sub ReloadFormatting(ByVal eCategories As peFCT_UFRLDA_CATGRIES_OPTIONS)

    On Error GoTo ErrH:

    Me.MapShapeText.ReloadFormatting eCategories

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxGeoCodedShape.ReloadFormatting", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Records the geometry the shape already has, without writing it back to the shape
'-- Prerequisites : Me>BuiltInShapeObj already stands at this geometry
'-- Invoked       : mxGeoCodedShapes>DrawGCShape, >LoadGCShapes
'-- Args          : dblTop, dblLeft, dblWidth, dblHeight - the shape's geometry, in points
'-- N.B           : the Top / Left / Width / Height setters write to the shape : they are for a move
'----------------------------------------------------------
Friend Sub RecordGeometry(ByVal dblTop As Double, ByVal dblLeft As Double, _
                          ByVal dblWidth As Double, ByVal dblHeight As Double)

    cpTop = dblTop
    cpLeft = dblLeft
    cpWidth = dblWidth
    cpHeight = dblHeight

End Sub


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
    Set ciMapShape = New mxMapShape 'N.B: mxMapShapeText is initialized at mxMapShape initialization
End Sub

