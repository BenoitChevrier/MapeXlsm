VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxDataShape"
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
' Class name    : mxDataShape
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxDataShapes > mxDataShape
' Purpose       : A data shape (chart or label) drawn for a sector or group value.
'                 Implements mxMapShape and is itself the base implemented by the chart
'                 and label data shapes (mxDataShapeXChart, mxDataShapeLabel)
' Depends on    : mxMapShape, mxDataShapes, mxMapShapeText, mxMap, mxMapIDsHandler,
'                 mxDataChart, mxSectorsGroup, mxSector, mxGeoSheetTransform
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties (inherited)
'--------------------------------------
' InstanceUID                           String                              Read-Write  : unique ID
' ShapeUID                              String                              Read-Write  : unique instantiated DataShape ID
' BuiltInShapeObj                       Shape                               Read-Write  : wraps the underlying Excel Shape (default member)
' Visible                               Boolean                             Read-Write  : wraps Excel Shape.Visible
' Placement                             XlPlacement                         Read-Write  : wraps Excel Shape.Placement
' LayerID                               String                              Read-Write  : ID of the layer the shape belongs to
' Level                                 String                              Read-Write  : level the DataShape belongs to
' MapShapeText                          mxMapShapeText                      Read-Only   : the shape's text object
'--------------------------------------

'--------------------------------------
' Properties (own)
'--------------------------------------
' Parent                                mxDataShapes                        Read-Write  : write-once ; parent collection
' ParentMap                             mxMap                               Read-Write  : parent map
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : map strings handler
' DataChart                             mxDataChart                         Read-Write  : wraps the underlying Excel chart
' Width                                 Double                              Read-Write  : wraps Excel Shape.Width
' Height                                Double                              Read-Write  : wraps Excel Shape.Height
' Top                                   Double                              Read-Write  : wraps Excel Shape.Top
' Left                                  Double                              Read-Write  : wraps Excel Shape.Left
' DefaultPositionP                      String                              Read-Write  : default reference shape ID for positioning
' DefaultPositionV                      Integer                             Read-Write  : default vertical relative position
' DefaultPositionH                      Integer                             Read-Write  : default horizontal relative position
' DefaultOffsetV                        Integer                             Read-Write  : default vertical offset from the reference shape
' DefaultOffsetH                        Integer                             Read-Write  : default horizontal offset from the reference shape
' PositionP                             String                              Read-Write  : current reference shape ID for positioning
' PositionV                             Integer                             Read-Write  : current vertical position
' PositionH                             Integer                             Read-Write  : current horizontal position
' OffsetV                               Integer                             Read-Write  : current vertical offset
' OffsetH                               Integer                             Read-Write  : current horizontal offset
' SectorParentedID                          String                              Read-Write  : sector ID the DataShape relates to
' SectorSourceID                        String                              Read-Only   : map source raw sector ID
' GroupID                               String                              Read-Write  : group ID the DataShape belongs to
' DataShapeTypeTokenID                  String                              Read-Write  : DataShapeTypeToken ID
' DataShapeTypeTokenSerialID            String                              Read-Write  : DataShapeType serial ID
' IsGroupShape                          Boolean                             Read-Write  : does it represent group data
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
' Public  GetLabelFromShapeID           () As String                                    : returns the data shape's label
'--------------------------------------

'--------------------------------------
' Methods (own)
'--------------------------------------
' Public  SetNumberFormat               (iDigitsCount As Integer, _
'                                       bIsNumberFormatInPercent As Boolean)            : applies the number format via the text object
' Public  SetPosition                   (ByVal oGeoTransform As mxGeoSheetTransform)    : positions the shape relative to its reference (the sector's anchor point when centred, the bubbles' box on a circle chart)
' Public  SetDataShapeSize              (ByVal dblTargetHeight As Double, _
'                                       ByVal dblTargetWidth As Double)                 : scales the shape to a target size
' Public  ReloadFormatting              (ByVal eCategories As _
'                                       peFCT_UFRLDA_CATGRIES_OPTIONS)                  : re-applies requested categories on undo
' Private StoreProperty                 (ByVal lListIndex As peTBL_LSKEYS_MSHPATTS, _
'                                       ByVal vValue As Variant)                        : mirrors a property into the attributes table
'--------------------------------------

Option Explicit

Implements mxMapShape


'-- Class instance variables
Private ciMapShape                      As mxMapShape

'-- Class own properties variables
Private cpParent                        As mxDataShapes         ' Collection the current DataShape is part of
Private cpParentMap                     As mxMap                ' Parent Map
Private cpMapIDsHandler                 As mxMapIDsHandler      ' IDs handler

Private cpDataChart                     As mxDataChart          ' Wrapper for underlying Excel chart

Private cpWidth                         As Long                 ' Wrapper for underlying Excel Shape.Width
Private cpHeight                        As Long                 ' Wrapper for underlying Excel Shape.Height
Private cpTop                           As Long                 ' Wrapper for underlying Excel Shape.Top
Private cpLeft                          As Long                 ' Wrapper for underlying Excel Shape.Left

Private cpDefaultPositionP              As String               ' Default shape ID the instantiated DataShape is positioned in relation to
Private cpDefaultPositionV              As Integer              ' Default Vertical relative position
Private cpDefaultPositionH              As Integer              ' Default Horizontal relative Position
Private cpDefaultOffsetV                As Integer              ' Default Vertical Offset between the instantiated DataShape and the shape it is in relation with
Private cpDefaultOffsetH                As Integer              ' Default Horizontal Offset between the instantiated DataShape and the shape it is in relation with
Private cpPositionP                     As String               ' Current shape ID the instantiated DataShape is positioned in relation to
Private cpPositionV                     As Integer              ' Current V position
Private cpPositionH                     As Integer              ' Current H position
Private cpOffsetV                       As Integer              ' Current V Offset
Private cpOffsetH                       As Integer              ' Current H Offset

Private cpSectorParentedID                  As String               ' Sector ID the DataShape is related to
Private cpGroupID                       As String               ' Group ID the DataShape is a part of
Private cpDataShapeTypeTokenID          As String               ' DataShapeType
Private cpDataShapeTypeTokenSerialID    As String               ' DataShapeType serial ID

Private cpIsGroupShape                  As Boolean              ' Does the instantiated DataShape represent group data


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
Attribute BuiltInShapeObj.VB_UserMemId = 0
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
Public Property Set Parent(mxParent As mxDataShapes)
    If (cpParent Is Nothing) Or (mxParent Is Nothing) Then Set cpParent = mxParent
End Property

Public Property Get Parent() As mxDataShapes
    Set Parent = cpParent
End Property

''''''''''''''
' ParentMap
''''''''''''''
Public Property Set ParentMap(ByVal mxParentMap As mxMap)
    Set cpParentMap = mxParentMap
    If mxParentMap Is Nothing Then
        Set cpMapIDsHandler = Nothing
    Else
        Set cpMapIDsHandler = mxParentMap.MapIDsHandler
    End If
End Property

Public Property Get ParentMap() As mxMap
    Set ParentMap = cpParentMap
End Property

''''''''''''''
' MapIDsHandler
''''''''''''''
Public Property Get MapIDsHandler() As mxMapIDsHandler
    Set MapIDsHandler = cpMapIDsHandler
End Property

''''''''''''''
' DataChart
''''''''''''''
Public Property Set DataChart(ByVal mxDChrt As mxDataChart)
    Set cpDataChart = mxDChrt
End Property

Public Property Get DataChart() As mxDataChart
    Set DataChart = cpDataChart
End Property

''''''''''''''
' Width
''''''''''''''
Public Property Let Width(dblWidth As Double)
    cpWidth = dblWidth
    If Me.ParentMap.LoadingInProgress Then Exit Property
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
    If Me.ParentMap.LoadingInProgress Then Exit Property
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
    If Me.ParentMap.LoadingInProgress Then Exit Property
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
    If Me.ParentMap.LoadingInProgress Then Exit Property
    Me.BuiltInShapeObj.Left = cpLeft
End Property

Public Property Get Left() As Double
    Left = cpLeft
End Property

''''''''''''''
' DefaultPositionP
''''''''''''''
Public Property Let DefaultPositionP(sDefaultPositionP As String)
    cpDefaultPositionP = sDefaultPositionP
End Property

Public Property Get DefaultPositionP() As String
    DefaultPositionP = cpDefaultPositionP
End Property

''''''''''''''
' DefaultPositionV
''''''''''''''
Public Property Let DefaultPositionV(iDefaultPositionV As Integer)
    cpDefaultPositionV = iDefaultPositionV
End Property

Public Property Get DefaultPositionV() As Integer
    DefaultPositionV = cpDefaultPositionV
End Property

''''''''''''''
' DefaultPositionH
''''''''''''''
Public Property Let DefaultPositionH(iDefaultPositionH As Integer)
    cpDefaultPositionH = iDefaultPositionH
End Property

Public Property Get DefaultPositionH() As Integer
    DefaultPositionH = cpDefaultPositionH
End Property

''''''''''''''
' DefaultOffsetV
''''''''''''''
Public Property Let DefaultOffsetV(iDefaultOffsetV As Integer)
    cpDefaultOffsetV = iDefaultOffsetV
End Property

Public Property Get DefaultOffsetV() As Integer
    DefaultOffsetV = cpDefaultOffsetV
End Property

''''''''''''''
' DefaultOffsetH
''''''''''''''
Public Property Let DefaultOffsetH(iDefaultOffsetH As Integer)
    cpDefaultOffsetH = iDefaultOffsetH
End Property

Public Property Get DefaultOffsetH() As Integer
    DefaultOffsetH = cpDefaultOffsetH
End Property

''''''''''''''
' PositionP
''''''''''''''
Public Property Let PositionP(sPositionP As String)
    cpPositionP = sPositionP
    StoreProperty peTBL_MSHPATTS_POSITNP, sPositionP
End Property

Public Property Get PositionP() As String
    PositionP = cpPositionP
End Property

''''''''''''''
' PositionV
''''''''''''''
Public Property Let PositionV(iPositionV As Integer)
    cpPositionV = iPositionV
    StoreProperty peTBL_MSHPATTS_POSITNV, iPositionV
End Property

Public Property Get PositionV() As Integer
    PositionV = cpPositionV
End Property

''''''''''''''
' PositionH
''''''''''''''
Public Property Let PositionH(iPositionH As Integer)
    cpPositionH = iPositionH
    StoreProperty peTBL_MSHPATTS_POSITNH, iPositionH
End Property

Public Property Get PositionH() As Integer
    PositionH = cpPositionH
End Property

''''''''''''''
' OffsetV
''''''''''''''
Public Property Let OffsetV(iOffsetV As Integer)
    cpOffsetV = iOffsetV
    StoreProperty peTBL_MSHPATTS_OFFSETV, iOffsetV
End Property

Public Property Get OffsetV() As Integer
    OffsetV = cpOffsetV
End Property

''''''''''''''
' OffsetH
''''''''''''''
Public Property Let OffsetH(iOffsetH As Integer)
    cpOffsetH = iOffsetH
    StoreProperty peTBL_MSHPATTS_OFFSETH, iOffsetH
End Property

Public Property Get OffsetH() As Integer
    OffsetH = cpOffsetH
End Property

''''''''''''''
' SectorParentedID
''''''''''''''
Public Property Let SectorParentedID(sSctrParentedID As String)
    cpSectorParentedID = sSctrParentedID
End Property

Public Property Get SectorParentedID() As String
    SectorParentedID = cpSectorParentedID
End Property

''''''''''''''
' SectorSourceID
''''''''''''''
Public Property Get SectorSourceID() As String
    SectorSourceID = Me.ParentMap.MapIDsHandler.GetIDSourceIDFromParentedID(Me.SectorParentedID)
End Property

''''''''''''''
' GroupID
''''''''''''''
Public Property Let GroupID(sGroupID As String)
    cpGroupID = sGroupID
End Property

Public Property Get GroupID() As String
    GroupID = cpGroupID
End Property

''''''''''''''
' DataShapeTypeTokenID
''''''''''''''
Public Property Let DataShapeTypeTokenID(sDShpTypeTokenID As String)
    cpDataShapeTypeTokenID = sDShpTypeTokenID
End Property

Public Property Get DataShapeTypeTokenID() As String
    DataShapeTypeTokenID = cpDataShapeTypeTokenID
End Property

''''''''''''''
' DataShapeTypeSerialID
''''''''''''''
Public Property Let DataShapeTypeTokenSerialID(sDataShapeTypeTokenSerialID As String)
    cpDataShapeTypeTokenSerialID = sDataShapeTypeTokenSerialID
End Property

Public Property Get DataShapeTypeTokenSerialID() As String
    DataShapeTypeTokenSerialID = cpDataShapeTypeTokenSerialID
End Property

''''''''''''''
' IsGroupShape
''''''''''''''
Public Property Let IsGroupShape(bIsGroupShape As Boolean)
    cpIsGroupShape = bIsGroupShape
End Property

Public Property Get IsGroupShape() As Boolean
    IsGroupShape = cpIsGroupShape
End Property


'----------------------------------------------------------
' Methods (inherited)
'----------------------------------------------------------

'--------------------------
' DataShape Text
'--------------------------
Private Sub mxMapShape_DisplayText(ByVal bDisplay As Boolean)
    ciMapShape.DisplayText bDisplay
End Sub
Public Sub DisplayText(ByVal bDisplay As Boolean)
    mxMapShape_DisplayText bDisplay
End Sub

'--------------------------
' DataShape Fill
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
' DataShape Line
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
' DataShape Font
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

'----------------------------------------------------------
'-- Purpose       : Returns the data shape's label : the group label for a group shape,
'                   else the sector label
'-- Prerequisites : Me>ParentMap is bound
'-- Invoked       : mxUfCtrlEventsHFormatting2>InitOrderListBoxes ; mxUForm>ReloadControlProperties
'                   (via ParentMap>MapShapes lookup) ; via chart classes' mxDataShape_GetLabelFromShapeID
'-- Returns       : the resolved label
'----------------------------------------------------------
Private Function mxMapShape_GetLabelFromShapeID() As String
    'Prototype
End Function

'----------------------------------------------------------
'-- Purpose       : The label of the sector or of the group this data shape stands for
'-- Prerequisites : Me>ParentMap is bound
'-- Invoked       : 9 procedures in 8 modules : ufFormatting2 (2), mxDataShapeBarChart (1),
'                   mxDataShapeCircleChart (1), mxDataShapeLabel (1), mxDataShapePieChart (1),
'                   mxDataShapes (1), mxUfCtrlEventsHFormatting2 (1), mxUForm (1)
'-- Args          : none
'-- Returns       : the label
'----------------------------------------------------------
Public Function GetLabelFromShapeID() As String
Dim mxSctsGrp       As mxSectorsGroup
    Set mxSctsGrp = Me.ParentMap.SectorsGroups(Me.GroupID)
    'Groups
    If Me.MapIDsHandler.IsGroupLevel(Me.Level) Then
        GetLabelFromShapeID = mxSctsGrp.GetLabel
    'Sectors
    Else
        GetLabelFromShapeID = Me.ParentMap.Sectors(Me.SectorParentedID).GetLabel
    End If
End Function


'----------------------------------------------------------
' Methods (own)
'----------------------------------------------------------

'--------------------------
' DataShape Text
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Applies the number format to the text (delegates to the text object)
'-- Prerequisites : Me>MapShapeText is set
'-- Invoked       : mxDataShapeBarChart>SetNumberFormat ; mxDataShapeCircleChart>SetNumberFormat ;
'                   mxDataShapeLabel>SetNumberFormat ; mxDataShapePieChart>SetNumberFormat
'-- Args          : iDigitsCount = digits to show ; bIsNumberFormatInPercent = percent flag
'----------------------------------------------------------
Public Sub SetNumberFormat( _
    iDigitsCount As Integer, _
    bIsNumberFormatInPercent As Boolean)

    On Error GoTo ErrH:

    Me.MapShapeText.SetNumberFormat iDigitsCount, bIsNumberFormatInPercent
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShape.SetNumberFormat", Err.Description, Erl

End Sub


'--------------------------
' DataShape Position
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Positions the shape relative to its reference shape (PositionP), applying
'                   the vertical / horizontal alignment and offsets
'-- Prerequisites : Me>PositionP, >PositionV, >PositionH, >OffsetV, >OffsetH are set
'-- Invoked       : mxDataShapeBarChart>SetPosition ; mxDataShapeCircleChart>SetPosition ;
'                   mxDataShapeLabel>SetPosition ; mxDataShapePieChart>SetPosition
'-- Args          : oGeoTransform - the batch's SVG -> sheet transform
'                                   (mxDataShapesFormatter>SetDShapesPosition)
'-- N.B           : centred (MIDDLE / CENTER) on a sector shape, the anchor is the sector's anchor point,
'                   computed on the very path drawn (mxMapsSvgPaths>GetAnchorPoint) and brought onto the
'                   sheet (mxGeoSheetTransform>SvgToSheet) ; at the groups' level, the centre of the
'                   reference box
'-- N.B           : on a circle chart, the reference box is the box of its bubbles
'                   (mxDataChart>GetPointsBox), for every alignment : the bubbles sit low in the frame,
'                   and their height follows the values. A chart with no bubble drawn keeps its frame
'-- N.B           : the size of the shape to place is read on the sheet, not in the model : a label fits its
'                   text by itself, when its font changes for instance
'----------------------------------------------------------
Public Sub SetPosition(ByVal oGeoTransform As mxGeoSheetTransform)

    On Error GoTo ErrH:

Dim sRefShapeIDLongPrefix   As String
Dim sRefShapeLayerID        As String
Dim sRefShapeID             As String
Dim dblRefShapeTop          As Double
Dim dblRefShapeLeft         As Double
Dim dblRefShapeHeight       As Double
Dim dblRefShapeWidth        As Double
Dim dblAnchorX              As Double
Dim dblAnchorY              As Double
Dim dblCentreDX             As Double
Dim dblCentreDY             As Double
Dim dblWidth                As Double
Dim dblHeight               As Double
Dim dblSvgX                 As Double
Dim dblSvgY                 As Double
Dim dblBoxLeft              As Double
Dim dblBoxTop               As Double
Dim dblBoxRight             As Double
Dim dblBoxBottom            As Double

'---- Exits if PositionP is set to no change
    If Me.PositionP = Me.Parent.DataShapesFormatter.DEFAULTDSHAPEPOSITION Then Exit Sub 'N.B: Default position = do not change position. See mxUfCtrlEventsHFormatting2>InitPositionComboBoxes

'---- Builds reference Shape ID from UID of shape to position
    sRefShapeLayerID = Me.MapIDsHandler.GetIDDefaultLayerIDFromDTypeTokenID(Me.PositionP, Me.Level & "1") 'TOIMPROVE(feat.):sector
    sRefShapeIDLongPrefix = _
      Replace(Me.MapIDsHandler.GetIDWithoutSuffix(Me.ShapeUID), Me.LayerID, sRefShapeLayerID)
    sRefShapeID = sRefShapeIDLongPrefix & Me.PositionP

'---- Sets reference Shape Top, Left, Height and Width
    If Me.MapIDsHandler.IsGroupLevel(Me.Level) And Me.MapIDsHandler.IsType(Me.PositionP, peSector, peShape) Then
        With Me.ParentMap.SectorsGroups(Me.GroupID)
            dblRefShapeTop = .top
            dblRefShapeLeft = .Left
            dblRefShapeHeight = .Height
            dblRefShapeWidth = .Width
        End With
    Else
        With Me.ParentMap.MapSheet.Shapes(sRefShapeID)
            dblRefShapeTop = .top
            dblRefShapeLeft = .Left
            dblRefShapeHeight = .Height
            dblRefShapeWidth = .Width
        End With
    End If

'---- A circle chart as the reference : the box of its bubbles, from the frame's corner
    If Me.MapIDsHandler.IsMxChartType(Me.PositionP, peCircle) Then
        If Me.Parent(sRefShapeID).DataChart.GetPointsBox(dblBoxLeft, dblBoxTop, dblBoxRight, dblBoxBottom) Then
            dblRefShapeTop = dblRefShapeTop + dblBoxTop
            dblRefShapeLeft = dblRefShapeLeft + dblBoxLeft
            dblRefShapeHeight = dblBoxBottom - dblBoxTop
            dblRefShapeWidth = dblBoxRight - dblBoxLeft
        End If
    End If

'---- The anchor of a centred position : the reference box's centre, or the sector's anchor point when
'     the reference is the sector itself (outline or colors)
    dblAnchorX = dblRefShapeLeft + dblRefShapeWidth / 2
    dblAnchorY = dblRefShapeTop + dblRefShapeHeight / 2
    If Not Me.MapIDsHandler.IsGroupLevel(Me.Level) Then
        If Me.MapIDsHandler.IsType(Me.PositionP, peSector, peShape) _
           Or Me.MapIDsHandler.IsType(Me.PositionP, peSector, peColor) Then
            Me.ParentMap.Sectors(Me.SectorParentedID).GetSvgAnchorPoint dblSvgX, dblSvgY
            oGeoTransform.SvgToSheet dblSvgX, dblSvgY, dblAnchorX, dblAnchorY
        End If
    End If

'---- What sits on the anchor : the chart's anchor point (mxDataChart>GetAnchorOffset), the shape's centre for a label
    dblWidth = Me.BuiltInShapeObj.Width
    dblHeight = Me.BuiltInShapeObj.Height
    If Me.BuiltInShapeObj.HasChart Then
        Me.DataChart.GetAnchorOffset dblCentreDX, dblCentreDY
    Else
        dblCentreDX = dblWidth / 2
        dblCentreDY = dblHeight / 2
    End If

'---- Sets DataShape position
    With Me

        ' vertical alignment
        Select Case .PositionV
            Case peFCT_UFFRMT_POSITNSV_MIDDLE
                .top = dblAnchorY - dblCentreDY + .OffsetV
            Case peFCT_UFFRMT_POSITNSV_BOTTOM
                .top = dblRefShapeTop + dblRefShapeHeight - dblHeight + .OffsetV
            Case peFCT_UFFRMT_POSITNSV_UNDER
                .top = dblRefShapeTop + dblRefShapeHeight + .OffsetV
            Case peFCT_UFFRMT_POSITNSV_ABOVE
                .top = dblRefShapeTop - dblHeight - .OffsetV
            Case peFCT_UFFRMT_POSITNSV_TOP
                .top = dblRefShapeTop + .OffsetV
        End Select

        ' horizontal alignment
        Select Case .PositionH
            Case peFCT_UFFRMT_POSITNSH_CENTER
                .Left = dblAnchorX - dblCentreDX + .OffsetH
            Case peFCT_UFFRMT_POSITNSH_RIGHT
                .Left = dblRefShapeLeft + dblRefShapeWidth + .OffsetH
            Case peFCT_UFFRMT_POSITNSH_LEFT
                .Left = dblRefShapeLeft - dblWidth - .OffsetH
        End Select

    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShape.SetPosition", Err.Description, Erl

End Sub

'--------------------------
' DataShape Size
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Scales the shape to a target height and width
'-- Prerequisites : none
'-- Invoked       : mxDataShapeBarChart>SetDataShapeSize ; mxDataShapeCircleChart>SetDataShapeSize ;
'                   mxDataShapeLabel>SetDataShapeSize ; mxDataShapePieChart>SetDataShapeSize
'-- Args          : dblTargetHeight = target height ; dblTargetWidth = target width
'----------------------------------------------------------
Public Sub SetDataShapeSize(ByVal dblTargetHeight As Double, ByVal dblTargetWidth As Double)

    On Error GoTo ErrH:

Dim dblWidth        As Double, dblHeight As Double
Dim dblWidthCoeff   As Double, dblHeightCoeff As Double
    
    dblWidth = Me.Width
    dblHeight = Me.Height

    dblWidthCoeff = dblTargetWidth / dblWidth
    dblHeightCoeff = dblTargetHeight / dblHeight
    
    With Me.BuiltInShapeObj
    .ScaleWidth dblWidthCoeff, msoFalse, msoScaleFromTopLeft
    .ScaleHeight dblHeightCoeff, msoFalse, msoScaleFromTopLeft
    End With
    
    Me.Width = Me.BuiltInShapeObj.Width
    Me.Height = Me.BuiltInShapeObj.Height
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShape.SetDataShapeSize", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : On undo, re-applies the requested categories to the data shape : the
'                   text-bearing ones through its text object, plus position
'-- Prerequisites : Me>ParentMap>MapShapes>MapShapesAttributesTable holds the snapshot
'-- Invoked       : mxDataShapeBarChart>ReloadFormatting ; mxDataShapeCircleChart>ReloadFormatting ;
'                   mxDataShapeLabel>ReloadFormatting ; mxDataShapePieChart>ReloadFormatting ;
'                   mxMapShapes>RestoreFormattingSnapshot
'-- Args          : eCategories = bitmask of peFCT_UFRLDA_CATGRIES_OPTIONS
'----------------------------------------------------------
Public Sub ReloadFormatting(ByVal eCategories As peFCT_UFRLDA_CATGRIES_OPTIONS)

    On Error GoTo ErrH:

Dim gpcTbl          As gpcTable

    Me.MapShapeText.ReloadFormatting eCategories

    If (eCategories And peFCT_UFRLDA_CATGRIE_POSITION) <> 0 Then
        Set gpcTbl = Me.ParentMap.MapShapes.MapShapesAttributesTable
        With Me
            .PositionP = gpcTbl(peTBL_MSHPATTS_POSITNP, .InstanceUID)
            .PositionV = gpcTbl(peTBL_MSHPATTS_POSITNV, .InstanceUID)
            .PositionH = gpcTbl(peTBL_MSHPATTS_POSITNH, .InstanceUID)
            .OffsetV = gpcTbl(peTBL_MSHPATTS_OFFSETV, .InstanceUID)
            .OffsetH = gpcTbl(peTBL_MSHPATTS_OFFSETH, .InstanceUID)
        End With
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShape.ReloadFormatting", Err.Description, Erl

End Sub


'--------------------------
' Class helpers
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Mirrors a DataShape property into the MapShapes attributes table (skipped
'                   while the map is loading)
'-- Prerequisites : Me>ParentMap>MapShapes>MapShapesAttributesTable holds the target list
'-- Invoked       : Me>OffsetH, >OffsetV, >PositionH, >PositionP, >PositionV
'-- Args          : lListIndex = target list key ; vValue = value to store
'----------------------------------------------------------
Private Sub StoreProperty( _
    ByVal lListIndex As peTBL_LSKEYS_MSHPATTS, ByVal vValue As Variant)

    On Error GoTo ErrH:

    With Me.ParentMap
    If .LoadingInProgress Then Exit Sub
    .MapShapes.MapShapesAttributesTable(lListIndex, Me.InstanceUID) = vValue
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShape.StoreProperty", Err.Description, Erl
    
End Sub


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
    #If mxDEBUG Then
    plDataShapeInstances = plDataShapeInstances + 1
    #End If
    Set ciMapShape = New mxMapShape 'N.B: mxMapShapeText is initialized at mxMapShape initialization
    Set Me.DataChart = New mxDataChart
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plDataShapeInstances = plDataShapeInstances - 1
    #End If
End Sub

