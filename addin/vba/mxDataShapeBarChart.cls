VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxDataShapeBarChart"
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
' Class name    : mxDataShapeBarChart
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxDataShapes > mxDataShape > mxDataShapeBarChart
' Purpose       : A bar-chart DataShape. Implements mxDataShape and mxMapShape ; every
'                 inherited member just delegates to the shared ciDataShape / ciMapShape
'                 (see mxDataShape / mxMapShape for their documentation)
' Depends on    : mxDataShape, mxMapShape, mxMapShapeText, mxDataShapes, mxMap,
'                 mxMapIDsHandler, mxDataChart
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties (own)
'--------------------------------------
' none
'--------------------------------------

'--------------------------------------
' Methods (own)
'--------------------------------------
' Public  DisplayText                   (ByVal bDisplay As Boolean)                     : override - toggles the chart title visibility
' Public  SetDShapeGapWidth             (ByVal lCoeff As Long)                          : sets the chart series gap width
' Public  SetDShapeGapDepth             (ByVal lCoeff As Long)                          : sets the chart series gap depth
' Public  SetDShapeOverlap              (ByVal lCoeff As Long)                          : sets the chart series overlap
'--------------------------------------

Option Explicit

Implements mxDataShape
Implements mxMapShape


'----- Class instance variables
Private ciDataShape As mxDataShape


'----------------------------------------------------------
' Properties (inherited)
'----------------------------------------------------------

''''''''''''''
' InstanceUID
''''''''''''''
Public Property Let InstanceUID(sInstanceUID As String)
    ciDataShape.InstanceUID = sInstanceUID
End Property

Public Property Get InstanceUID() As String
    InstanceUID = ciDataShape.InstanceUID
End Property

Private Property Let mxDataShape_InstanceUID(sInstanceUID As String)
    Me.InstanceUID = sInstanceUID
End Property

Private Property Get mxDataShape_InstanceUID() As String
    mxDataShape_InstanceUID = Me.InstanceUID
End Property

Private Property Let mxMapShape_InstanceUID(sInstanceUID As String)
    Me.InstanceUID = sInstanceUID
End Property

Private Property Get mxMapShape_InstanceUID() As String
    mxMapShape_InstanceUID = Me.InstanceUID
End Property

''''''''''''''
' ShapeUID
''''''''''''''
Public Property Let ShapeUID(sShapeUID As String)
    ciDataShape.ShapeUID = sShapeUID
End Property

Public Property Get ShapeUID() As String
    ShapeUID = ciDataShape.ShapeUID
End Property

Private Property Let mxDataShape_ShapeUID(sShapeUID As String)
    Me.ShapeUID = sShapeUID
End Property

Private Property Get mxDataShape_ShapeUID() As String
    mxDataShape_ShapeUID = Me.ShapeUID
End Property

Private Property Let mxMapShape_ShapeUID(sShapeUID As String)
    Me.ShapeUID = sShapeUID
End Property

Private Property Get mxMapShape_ShapeUID() As String
    mxMapShape_ShapeUID = Me.ShapeUID
End Property

''''''''''''''
' BuiltInShapeObj
''''''''''''''
Public Property Set BuiltInShapeObj(oShape As Shape)
    Set ciDataShape.BuiltInShapeObj = oShape
End Property

Public Property Get BuiltInShapeObj() As Shape
    Set BuiltInShapeObj = ciDataShape.BuiltInShapeObj
End Property

Private Property Set mxDataShape_BuiltInShapeObj(oShape As Shape)
    Set Me.BuiltInShapeObj = oShape
End Property

Private Property Get mxDataShape_BuiltInShapeObj() As Shape
    Set mxDataShape_BuiltInShapeObj = Me.BuiltInShapeObj
End Property

Private Property Set mxMapShape_BuiltInShapeObj(oShape As Shape)
    Set Me.BuiltInShapeObj = oShape
End Property

Private Property Get mxMapShape_BuiltInShapeObj() As Shape
    Set mxMapShape_BuiltInShapeObj = Me.BuiltInShapeObj
End Property

''''''''''''''
' Visible
''''''''''''''
Public Property Let Visible(bVisible As Boolean)
    ciDataShape.Visible = bVisible
End Property

Public Property Get Visible() As Boolean
    Visible = ciDataShape.Visible
End Property

Private Property Let mxDataShape_Visible(bVisible As Boolean)
    Me.Visible = bVisible
End Property

Private Property Get mxDataShape_Visible() As Boolean
    mxDataShape_Visible = Me.Visible
End Property

Private Property Let mxMapShape_Visible(bVisible As Boolean)
    Me.Visible = bVisible
End Property

Private Property Get mxMapShape_Visible() As Boolean
    mxMapShape_Visible = Me.Visible
End Property

''''''''''''''
' Placement
''''''''''''''
Public Property Let Placement(exlPlacement As XlPlacement)
    ciDataShape.Placement = exlPlacement
End Property

Public Property Get Placement() As XlPlacement
    Placement = ciDataShape.Placement
End Property

Private Property Let mxDataShape_Placement(exlPlacement As XlPlacement)
    Me.Placement = exlPlacement
End Property

Private Property Get mxDataShape_Placement() As XlPlacement
    mxDataShape_Placement = Me.Placement
End Property

Private Property Let mxMapShape_Placement(exlPlacement As XlPlacement)
    Me.Placement = exlPlacement
End Property

Private Property Get mxMapShape_Placement() As XlPlacement
    mxMapShape_Placement = Me.Placement
End Property

''''''''''''''
' LayerID
''''''''''''''
Public Property Let LayerID(sLayerID As String)
    ciDataShape.LayerID = sLayerID
End Property

Public Property Get LayerID() As String
    LayerID = ciDataShape.LayerID
End Property

Private Property Let mxDataShape_LayerID(sLayerID As String)
    Me.LayerID = sLayerID
End Property

Private Property Get mxDataShape_LayerID() As String
    mxDataShape_LayerID = Me.LayerID
End Property

Private Property Let mxMapShape_LayerID(sLayerID As String)
    Me.LayerID = sLayerID
End Property

Private Property Get mxMapShape_LayerID() As String
    mxMapShape_LayerID = Me.LayerID
End Property

''''''''''''''
' Level
''''''''''''''
Public Property Let Level(sLvl As String)
    ciDataShape.Level = sLvl
End Property

Public Property Get Level() As String
    Level = ciDataShape.Level
End Property

Private Property Let mxDataShape_Level(sLvl As String)
    Me.Level = sLvl
End Property

Private Property Get mxDataShape_Level() As String
    mxDataShape_Level = Me.Level
End Property

Private Property Let mxMapShape_Level(sLvl As String)
    Me.Level = sLvl
End Property

Private Property Get mxMapShape_Level() As String
    mxMapShape_Level = Me.Level
End Property

''''''''''''''
' MapShapeText
''''''''''''''
Public Property Get MapShapeText() As mxMapShapeText
    Set MapShapeText = ciDataShape.MapShapeText
End Property

Private Property Get mxDataShape_MapShapeText() As mxMapShapeText
    Set mxDataShape_MapShapeText = Me.MapShapeText
End Property

Private Property Set mxMapShape_MapShapeText(ByVal mxMpShpTxt As mxMapShapeText)
    Dim mxMpShp As mxMapShape
    Set mxMpShp = ciDataShape
    Set mxMpShp.MapShapeText = mxMpShpTxt
End Property

Private Property Get mxMapShape_MapShapeText() As mxMapShapeText
    Set mxMapShape_MapShapeText = Me.MapShapeText
End Property


'----------------------------------------------------------
' Properties (inherited)
'----------------------------------------------------------

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(oParent As mxDataShapes)
    If (ciDataShape.Parent Is Nothing) Or (oParent Is Nothing) Then Set ciDataShape.Parent = oParent
End Property

Public Property Get Parent() As mxDataShapes
    Set Parent = ciDataShape.Parent
End Property

Private Property Set mxDataShape_Parent(oParent As mxDataShapes)
    Set Me.Parent = oParent
End Property

Private Property Get mxDataShape_Parent() As mxDataShapes
    Set mxDataShape_Parent = Me.Parent
End Property

''''''''''''''
' ParentMap
''''''''''''''
Public Property Set ParentMap(ByVal mxParentMap As mxMap)
    Set ciDataShape.ParentMap = mxParentMap
End Property

Public Property Get ParentMap() As mxMap
    Set ParentMap = ciDataShape.ParentMap
End Property

Private Property Set mxDataShape_ParentMap(ByVal mxParentMap As mxMap)
    Set Me.ParentMap = mxParentMap
End Property

Private Property Get mxDataShape_ParentMap() As mxMap
    Set mxDataShape_ParentMap = Me.ParentMap
End Property

''''''''''''''
' MapIDsHandler
''''''''''''''
Public Property Get MapIDsHandler() As mxMapIDsHandler
    Set MapIDsHandler = ciDataShape.MapIDsHandler
End Property

Private Property Get mxDataShape_MapIDsHandler() As mxMapIDsHandler
    Set mxDataShape_MapIDsHandler = Me.MapIDsHandler
End Property

''''''''''''''
' DataChart
''''''''''''''
Public Property Set DataChart(NewDataChart As mxDataChart)
    Set ciDataShape.DataChart = NewDataChart
End Property

Public Property Get DataChart() As mxDataChart
    Set DataChart = ciDataShape.DataChart
End Property

Private Property Set mxDataShape_DataChart(ByVal NewDataChart As mxDataChart)
    Set Me.DataChart = NewDataChart
End Property

Private Property Get mxDataShape_DataChart() As mxDataChart
    Set mxDataShape_DataChart = Me.DataChart
End Property

''''''''''''''
' Width
''''''''''''''
Public Property Let Width(dblWidth As Double)
    ciDataShape.Width = dblWidth
End Property

Public Property Get Width() As Double
    Width = ciDataShape.Width
End Property

Private Property Let mxDataShape_Width(dblWidth As Double)
    Me.Width = dblWidth
End Property

Private Property Get mxDataShape_Width() As Double
    mxDataShape_Width = Me.Width
End Property

''''''''''''''
' Height
''''''''''''''
Public Property Let Height(dblHeight As Double)
    ciDataShape.Height = dblHeight
End Property

Public Property Get Height() As Double
    Height = ciDataShape.Height
End Property

Private Property Let mxDataShape_Height(dblHeight As Double)
    Me.Height = dblHeight
End Property

Private Property Get mxDataShape_Height() As Double
    mxDataShape_Height = Me.Height
End Property

''''''''''''''
' Top
''''''''''''''
Public Property Let top(dblTop As Double)
    ciDataShape.top = dblTop
End Property

Public Property Get top() As Double
    top = ciDataShape.top
End Property

Private Property Let mxDataShape_Top(dblTop As Double)
    Me.top = dblTop
End Property

Private Property Get mxDataShape_Top() As Double
    mxDataShape_Top = Me.top
End Property

''''''''''''''
' Left
''''''''''''''
Public Property Let Left(dblLeft As Double)
    ciDataShape.Left = dblLeft
End Property

Public Property Get Left() As Double
    Left = ciDataShape.Left
End Property

Private Property Let mxDataShape_Left(dblLeft As Double)
    Me.Left = dblLeft
End Property

Private Property Get mxDataShape_Left() As Double
    mxDataShape_Left = Me.Left
End Property

''''''''''''''
' DefaultPositionP
''''''''''''''
Public Property Let DefaultPositionP(sDefaultPositionP As String)
    ciDataShape.DefaultPositionP = sDefaultPositionP
End Property

Public Property Get DefaultPositionP() As String
    DefaultPositionP = ciDataShape.DefaultPositionP
End Property

Private Property Let mxDataShape_DefaultPositionP(sDefaultPositionP As String)
    Me.DefaultPositionP = sDefaultPositionP
End Property

Private Property Get mxDataShape_DefaultPositionP() As String
    mxDataShape_DefaultPositionP = Me.DefaultPositionP
End Property

''''''''''''''
' DefaultPositionV
''''''''''''''
Public Property Let DefaultPositionV(iDefaultPositionV As Integer)
    ciDataShape.DefaultPositionV = iDefaultPositionV
End Property

Public Property Get DefaultPositionV() As Integer
    DefaultPositionV = ciDataShape.DefaultPositionV
End Property

Private Property Let mxDataShape_DefaultPositionV(iDefaultPositionV As Integer)
    Me.DefaultPositionV = iDefaultPositionV
End Property

Private Property Get mxDataShape_DefaultPositionV() As Integer
    mxDataShape_DefaultPositionV = Me.DefaultPositionV
End Property

''''''''''''''
' DefaultPositionH
''''''''''''''
Public Property Let DefaultPositionH(iDefaultPositionH As Integer)
    ciDataShape.DefaultPositionH = iDefaultPositionH
End Property

Public Property Get DefaultPositionH() As Integer
    DefaultPositionH = ciDataShape.DefaultPositionH
End Property

Private Property Let mxDataShape_DefaultPositionH(iDefaultPositionH As Integer)
    Me.DefaultPositionH = iDefaultPositionH
End Property

Private Property Get mxDataShape_DefaultPositionH() As Integer
    mxDataShape_DefaultPositionH = Me.DefaultPositionH
End Property

''''''''''''''
' DefaultOffsetV
''''''''''''''
Public Property Let DefaultOffsetV(iDefaultOffsetV As Integer)
    ciDataShape.DefaultOffsetV = iDefaultOffsetV
End Property

Public Property Get DefaultOffsetV() As Integer
    DefaultOffsetV = ciDataShape.DefaultOffsetV
End Property

Private Property Let mxDataShape_DefaultOffsetV(iDefaultOffsetV As Integer)
    Me.DefaultOffsetV = iDefaultOffsetV
End Property

Private Property Get mxDataShape_DefaultOffsetV() As Integer
    mxDataShape_DefaultOffsetV = Me.DefaultOffsetV
End Property

''''''''''''''
' DefaultOffsetH
''''''''''''''
Public Property Let DefaultOffsetH(iDefaultOffsetH As Integer)
    ciDataShape.DefaultOffsetH = iDefaultOffsetH
End Property

Public Property Get DefaultOffsetH() As Integer
    DefaultOffsetH = ciDataShape.DefaultOffsetH
End Property

Private Property Let mxDataShape_DefaultOffsetH(iDefaultOffsetH As Integer)
    Me.DefaultOffsetH = iDefaultOffsetH
End Property

Private Property Get mxDataShape_DefaultOffsetH() As Integer
    mxDataShape_DefaultOffsetH = Me.DefaultOffsetH
End Property

''''''''''''''
' PositionP
''''''''''''''
Public Property Let PositionP(sPositionP As String)
    ciDataShape.PositionP = sPositionP
End Property

Public Property Get PositionP() As String
    PositionP = ciDataShape.PositionP
End Property

Private Property Let mxDataShape_PositionP(sPositionP As String)
    Me.PositionP = sPositionP
End Property

Private Property Get mxDataShape_PositionP() As String
    mxDataShape_PositionP = Me.PositionP
End Property

''''''''''''''
' PositionV
''''''''''''''
Public Property Let PositionV(iPositionV As Integer)
    ciDataShape.PositionV = iPositionV
End Property

Public Property Get PositionV() As Integer
    PositionV = ciDataShape.PositionV
End Property

Private Property Let mxDataShape_PositionV(iPositionV As Integer)
    Me.PositionV = iPositionV
End Property

Private Property Get mxDataShape_PositionV() As Integer
    mxDataShape_PositionV = Me.PositionV
End Property

''''''''''''''
' PositionH
''''''''''''''
Public Property Let PositionH(iPositionH As Integer)
    ciDataShape.PositionH = iPositionH
End Property

Public Property Get PositionH() As Integer
    PositionH = ciDataShape.PositionH
End Property

Private Property Let mxDataShape_PositionH(iPositionH As Integer)
    Me.PositionH = iPositionH
End Property

Private Property Get mxDataShape_PositionH() As Integer
    mxDataShape_PositionH = Me.PositionH
End Property

''''''''''''''
' OffsetV
''''''''''''''
Public Property Let OffsetV(iOffsetV As Integer)
    ciDataShape.OffsetV = iOffsetV
End Property

Public Property Get OffsetV() As Integer
    OffsetV = ciDataShape.OffsetV
End Property

Private Property Let mxDataShape_OffsetV(iOffsetV As Integer)
    Me.OffsetV = iOffsetV
End Property

Private Property Get mxDataShape_OffsetV() As Integer
    mxDataShape_OffsetV = Me.OffsetV
End Property

''''''''''''''
' OffsetH
''''''''''''''
Public Property Let OffsetH(iOffsetH As Integer)
    ciDataShape.OffsetH = iOffsetH
End Property

Public Property Get OffsetH() As Integer
    OffsetH = ciDataShape.OffsetH
End Property

Private Property Let mxDataShape_OffsetH(iOffsetH As Integer)
    Me.OffsetH = iOffsetH
End Property

Private Property Get mxDataShape_OffsetH() As Integer
    mxDataShape_OffsetH = Me.OffsetH
End Property

''''''''''''''
' SectorParentedID
''''''''''''''
Public Property Let SectorParentedID(sSctrParentedID As String)
    ciDataShape.SectorParentedID = sSctrParentedID
End Property

Public Property Get SectorParentedID() As String
    SectorParentedID = ciDataShape.SectorParentedID
End Property

Private Property Let mxDataShape_SectorParentedID(sSctrParentedID As String)
    Me.SectorParentedID = sSctrParentedID
End Property

Private Property Get mxDataShape_SectorParentedID() As String
    mxDataShape_SectorParentedID = Me.SectorParentedID
End Property

''''''''''''''
' SectorSourceID
''''''''''''''
Public Property Get SectorSourceID() As String
    SectorSourceID = ciDataShape.SectorSourceID
End Property

Private Property Get mxDataShape_SectorSourceID() As String
    mxDataShape_SectorSourceID = Me.SectorSourceID
End Property

''''''''''''''
' GroupID
''''''''''''''
Public Property Let GroupID(sGroupID As String)
    ciDataShape.GroupID = sGroupID
End Property

Public Property Get GroupID() As String
    GroupID = ciDataShape.GroupID
End Property

Private Property Let mxDataShape_GroupID(sGroupID As String)
    Me.GroupID = sGroupID
End Property

Private Property Get mxDataShape_GroupID() As String
    mxDataShape_GroupID = Me.GroupID
End Property

''''''''''''''
' DataShapeTypeTokenID
''''''''''''''
Public Property Let DataShapeTypeTokenID(sDShpTypeTokenID As String)
    ciDataShape.DataShapeTypeTokenID = sDShpTypeTokenID
End Property

Public Property Get DataShapeTypeTokenID() As String
    DataShapeTypeTokenID = ciDataShape.DataShapeTypeTokenID
End Property

Private Property Let mxDataShape_DataShapeTypeTokenID(sDShpTypeTokenID As String)
    Me.DataShapeTypeTokenID = sDShpTypeTokenID
End Property

Private Property Get mxDataShape_DataShapeTypeTokenID() As String
    mxDataShape_DataShapeTypeTokenID = Me.DataShapeTypeTokenID
End Property

''''''''''''''
' DataShapeTypeTokenSerialID
''''''''''''''
Public Property Let DataShapeTypeTokenSerialID(sDataShapeTypeTokenSerialID As String)
    ciDataShape.DataShapeTypeTokenSerialID = sDataShapeTypeTokenSerialID
End Property

Public Property Get DataShapeTypeTokenSerialID() As String
    DataShapeTypeTokenSerialID = ciDataShape.DataShapeTypeTokenSerialID
End Property

Private Property Let mxDataShape_DataShapeTypeTokenSerialID(sDataShapeTypeTokenSerialID As String)
    Me.DataShapeTypeTokenSerialID = sDataShapeTypeTokenSerialID
End Property

Private Property Get mxDataShape_DataShapeTypeTokenSerialID() As String
    mxDataShape_DataShapeTypeTokenSerialID = Me.DataShapeTypeTokenSerialID
End Property

''''''''''''''
' IsGroupShape
''''''''''''''
Public Property Let IsGroupShape(bIsGroupShape As Boolean)
    ciDataShape.IsGroupShape = bIsGroupShape
End Property

Public Property Get IsGroupShape() As Boolean
    IsGroupShape = ciDataShape.IsGroupShape
End Property

Private Property Let mxDataShape_IsGroupShape(bIsGroupShape As Boolean)
    Me.IsGroupShape = bIsGroupShape
End Property

Private Property Get mxDataShape_IsGroupShape() As Boolean
    mxDataShape_IsGroupShape = Me.IsGroupShape
End Property



'----------------------------------------------------------
' Properties (own)
'----------------------------------------------------------

' Nothing

'----------------------------------------------------------
' Methods (inherited)
'----------------------------------------------------------

Private Sub mxMapShape_DisplayText(ByVal bDisplay As Boolean)
    'Prototype
End Sub
Private Sub mxDataShape_DisplayText(ByVal bDisplay As Boolean)
    'Prototype
End Sub

'----------------------------------------------------------
'-- Purpose       : Override : a bar chart shows / hides its text through its chart title
'-- Prerequisites : Me>DataChart is set
'-- Invoked       : mxMapFormatter>DisplayMapShapesText
'-- Args          : bDisplay = show the title
'----------------------------------------------------------
Public Sub DisplayText(ByVal bDisplay As Boolean)
    On Error GoTo ErrH:
    Me.DataChart.SetChartTitleVisible bDisplay
    Exit Sub
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapeBarChart.DisplayText", Err.Description, Erl
End Sub

Public Sub DisplayFill(ByVal bDisplay As Boolean)
    ciDataShape.DisplayFill bDisplay
End Sub
Private Sub mxDataShape_DisplayFill(ByVal bDisplay As Boolean)
    Me.DisplayFill bDisplay
End Sub
Private Sub mxMapShape_DisplayFill(ByVal bDisplay As Boolean)
    Me.DisplayFill bDisplay
End Sub

Public Sub SetFillColor(ByVal lColor As Long)
    ciDataShape.SetFillColor lColor
End Sub
Private Sub mxDataShape_SetFillColor(ByVal lColor As Long)
    Me.SetFillColor lColor
End Sub
Private Sub mxMapShape_SetFillColor(ByVal lColor As Long)
    Me.SetFillColor lColor
End Sub

Public Function GetFillColor() As Long
    GetFillColor = ciDataShape.GetFillColor
End Function
Private Function mxDataShape_GetFillColor() As Long
    mxDataShape_GetFillColor = Me.GetFillColor
End Function
Private Function mxMapShape_GetFillColor() As Long
    mxMapShape_GetFillColor = Me.GetFillColor
End Function

Public Sub DisplayLine(ByVal bDisplay As Boolean)
    ciDataShape.DisplayLine bDisplay
End Sub
Private Sub mxDataShape_DisplayLine(ByVal bDisplay As Boolean)
    Me.DisplayLine bDisplay
End Sub
Private Sub mxMapShape_DisplayLine(ByVal bDisplay As Boolean)
    Me.DisplayLine bDisplay
End Sub

Public Sub SetLineColor(ByVal lColor As Long)
    ciDataShape.SetLineColor lColor
End Sub
Private Sub mxDataShape_SetLineColor(ByVal lColor As Long)
    Me.SetLineColor lColor
End Sub
Private Sub mxMapShape_SetLineColor(ByVal lColor As Long)
    Me.SetLineColor lColor
End Sub

Public Function GetLineColor() As Long
    GetLineColor = ciDataShape.GetLineColor
End Function
Private Function mxDataShape_GetLineColor() As Long
    mxDataShape_GetLineColor = Me.GetLineColor
End Function
Private Function mxMapShape_GetLineColor() As Long
    mxMapShape_GetLineColor = Me.GetLineColor
End Function

Public Sub SetFontColor(ByVal lColor As Long)
    ciDataShape.SetFontColor lColor
End Sub
Private Sub mxDataShape_SetFontColor(ByVal lColor As Long)
    Me.SetFontColor lColor
End Sub
Private Sub mxMapShape_SetFontColor(ByVal lColor As Long)
    Me.SetFontColor lColor
End Sub

Public Function GetFontColor() As Long
    GetFontColor = ciDataShape.GetFontColor
End Function
Private Function mxDataShape_GetFontColor() As Long
    mxDataShape_GetFontColor = Me.GetFontColor
End Function
Private Function mxMapShape_GetFontColor() As Long
    mxMapShape_GetFontColor = Me.GetFontColor
End Function

Public Sub SetFontSize(ByVal lFontSize As Long)
    ciDataShape.SetFontSize lFontSize
End Sub
Private Sub mxDataShape_SetFontSize(ByVal lFontSize As Long)
    Me.SetFontSize lFontSize
End Sub
Private Sub mxMapShape_SetFontSize(ByVal lFontSize As Long)
    Me.SetFontSize lFontSize
End Sub

Public Function GetFontSize() As Long
    GetFontSize = ciDataShape.GetFontSize
End Function
Private Function mxDataShape_GetFontSize() As Long
    mxDataShape_GetFontSize = Me.GetFontSize
End Function
Private Function mxMapShape_GetFontSize() As Long
    mxMapShape_GetFontSize = Me.GetFontSize
End Function

Public Function GetLabelFromShapeID() As String
    GetLabelFromShapeID = ciDataShape.GetLabelFromShapeID
End Function
Private Function mxDataShape_GetLabelFromShapeID() As String
    mxDataShape_GetLabelFromShapeID = Me.GetLabelFromShapeID
End Function
Private Function mxMapShape_GetLabelFromShapeID() As String
    mxMapShape_GetLabelFromShapeID = Me.GetLabelFromShapeID
End Function


'----------------------------------------------------------
' Methods (inherited)
'----------------------------------------------------------

Public Sub SetNumberFormat(iDigitsCount As Integer, bIsNumberFormatInPercent As Boolean)
    ciDataShape.SetNumberFormat iDigitsCount, bIsNumberFormatInPercent
End Sub
Private Sub mxDataShape_SetNumberFormat(iDigitsCount As Integer, bIsNumberFormatInPercent As Boolean)
    Me.SetNumberFormat iDigitsCount, bIsNumberFormatInPercent
End Sub

Public Sub SetDataShapeSize(ByVal dblTargetHeight As Double, ByVal dblTargetWidth As Double)
    ciDataShape.SetDataShapeSize dblTargetHeight, dblTargetWidth
End Sub
Private Sub mxDataShape_SetDataShapeSize(ByVal dblTargetHeight As Double, ByVal dblTargetWidth As Double)
    Me.SetDataShapeSize dblTargetHeight, dblTargetWidth
End Sub

Public Sub SetPosition(ByVal oGeoTransform As mxGeoSheetTransform)
    ciDataShape.SetPosition oGeoTransform
End Sub
Private Sub mxDataShape_SetPosition(ByVal oGeoTransform As mxGeoSheetTransform)
    Me.SetPosition oGeoTransform
End Sub

Public Sub ReloadFormatting(ByVal eCategories As peFCT_UFRLDA_CATGRIES_OPTIONS)
    ciDataShape.ReloadFormatting eCategories
End Sub
Private Sub mxDataShape_ReloadFormatting(ByVal eCategories As peFCT_UFRLDA_CATGRIES_OPTIONS)
    Me.ReloadFormatting eCategories
End Sub


'----------------------------------------------------------
' Methods (own)
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Sets the gap width between the chart's series
'-- Prerequisites : Me>DataChart is set
'-- Invoked       : mxDataShapesFormatter>SetDChartSeriesGapWidth
'-- Args          : lCoeff = gap width coefficient
'----------------------------------------------------------
Public Sub SetDShapeGapWidth(ByVal lCoeff As Long)

    On Error GoTo ErrH:

    Me.DataChart.SetSeriesGapWidth lCoeff

    Exit Sub
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapeBarChart.SetDShapeGapWidth", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Sets the gap depth between the chart's series
'-- Prerequisites : Me>DataChart is set
'-- Invoked       : mxDataShapesFormatter>SetDChartSeriesGapDepth
'-- Args          : lCoeff = gap depth coefficient
'----------------------------------------------------------
Public Sub SetDShapeGapDepth(ByVal lCoeff As Long)

    On Error GoTo ErrH:

    Me.DataChart.SetSeriesGapDepth lCoeff

    Exit Sub
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapeBarChart.SetDShapeGapDepth", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Sets the overlap between the chart's series
'-- Prerequisites : Me>DataChart is set
'-- Invoked       : mxDataShapesFormatter>SetDChartSeriesOverlap
'-- Args          : lCoeff = overlap coefficient
'----------------------------------------------------------
Public Sub SetDShapeOverlap(ByVal lCoeff As Long)

    On Error GoTo ErrH:

    Me.DataChart.SetSeriesOverlap lCoeff

    Exit Sub
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapeBarChart.SetDShapeOverlap", Err.Description, Erl
End Sub



'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
   Set ciDataShape = New mxDataShape
End Sub


