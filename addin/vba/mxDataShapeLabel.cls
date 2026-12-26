VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxDataShapeLabel"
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
' Class name    : mxDataShapeLabel
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxDataShapes > mxDataShape > mxDataShapeLabel
' Purpose       : A standalone label DataShape (sector / group label or standalone value).
'                 Implements mxDataShape and mxMapShape ; every inherited member delegates
'                 to the single composed ciDataShape (see mxDataShape for their docs)
' Depends on    : mxDataShape, mxMapShape, mxMapShapeText, mxDataShapes, mxMap,
'                 mxSectorsGroup, mxSector
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties (own)
'--------------------------------------
' AutonomousLabelSize                   Integer                             Read-Write  : autonomous label size ; also writes the shape Title (-1 = auto)
' LabelType                             peOBJ_MTYPES_LBLTYPES               Read-Write  : sector label or standalone value label
'--------------------------------------

'--------------------------------------
' Methods (own)
'--------------------------------------
' Public  SetSectorLabelText            (Optional ByVal eSctLblSetting As peFCT_UFFRMT_LBLSETGS = _
'                                         peFCT_UFFRMT_LBLSETG_LONGLBL)                 : writes the sector / group label into the text
' Public  RefreshText                   (ByVal oGeoTransform As mxGeoSheetTransform)    : writes the text again from the model, refits the label and puts it back on its anchor
' Public  FormatTextWrapping            ()                                              : sizes and wraps the label per its type
' Public  SetLabelDefaultFormatting     ()                                              : gives a new label a thin outline and a half-transparent fill
'--------------------------------------

Option Explicit

Implements mxDataShape
Implements mxMapShape


'----- Class instance variables
Private ciDataShape                     As mxDataShape

'----- Class properties variables
Private cpLabelType                     As peOBJ_MTYPES_LBLTYPES
Private cpAutonomousLabelSize           As Integer

'----- Class constants
Private Const cdblDEFAULT_LINE_WEIGHT       As Double = 0.5     'a new label's outline, as thin as a bubble's (mxDataChart cdblBUBBLE_LINE_WEIGHT)
Private Const csglDEFAULT_FILL_TRANSPARENCY As Single = 0.5     'a new label's fill : the map shows through
    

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

''''''''''''''
' AutonomousLabelSize
''''''''''''''
Public Property Let AutonomousLabelSize(ByVal iAutonomousLabelSize As Integer)
    cpAutonomousLabelSize = iAutonomousLabelSize
    If Me.ParentMap.LoadingInProgress Then Exit Property
    Me.BuiltInShapeObj.Title = CStr(iAutonomousLabelSize)
End Property

Public Property Get AutonomousLabelSize() As Integer
    AutonomousLabelSize = cpAutonomousLabelSize
End Property

''''''''''''''
' LabelType
''''''''''''''
Public Property Let LabelType(ByVal eType As peOBJ_MTYPES_LBLTYPES)
    cpLabelType = eType
End Property

Public Property Get LabelType() As peOBJ_MTYPES_LBLTYPES
    LabelType = cpLabelType
End Property


'----------------------------------------------------------
' Methods (inherited)
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Shows or hides the label's text
'-- Prerequisites : none
'-- Invoked       : Me>mxDataShape_DisplayText, >mxMapShape_DisplayText ;
'                   mxMapFormatter>DisplayMapShapesText
'-- Args          : bDisplay - True shows the text
'-- N.B           : relays to the embedded mxDataShape
'----------------------------------------------------------
Public Sub DisplayText(ByVal bDisplay As Boolean)
    On Error GoTo ErrH:
    ciDataShape.DisplayText bDisplay
    Exit Sub
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapeLabel.DisplayText", Err.Description, Erl
End Sub
Private Sub mxDataShape_DisplayText(ByVal bDisplay As Boolean)
    Me.DisplayText bDisplay
End Sub
Private Sub mxMapShape_DisplayText(ByVal bDisplay As Boolean)
    Me.DisplayText bDisplay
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
'-- Purpose       : Writes the sector (or group) label into the text, then wraps it. Fails
'                   loud if this label is not a sector-label type
'-- Prerequisites : Me>LabelType is peOBJ_MTYPES_LBLTYPE_SECTOR
'-- Invoked       : mxUfCtrlEventsHFormatting2>LongLbl, >ShrtLbl
'-- Args          : eSctLblSetting = short or long label (default long)
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Writes the label of the sector or group into the label shape, in the chosen
'                   form, then shows it
'-- Prerequisites : a sector label - raises peERR_ERRHDL_CODENBR_NOSECTORLABEL otherwise
'-- Invoked       : mxUfCtrlEventsHFormatting2>LongLbl, >ShrtLbl
'-- Args          : eSctLblSetting - the label form, the long label by default
'----------------------------------------------------------
Public Sub SetSectorLabelText( _
    Optional ByVal eSctLblSetting As peFCT_UFFRMT_LBLSETGS = peFCT_UFFRMT_LBLSETG_LONGLBL)

    On Error GoTo ErrH:

    If Me.LabelType <> peOBJ_MTYPES_LBLTYPE_SECTOR Then Err.Raise peERR_ERRHDL_CODENBR_NOSECTORLABEL, Err.Source, "Not the correct type"

    With Me.MapShapeText
        If Me.IsGroupShape Then 'Groups
            .Text = Me.Parent.Parent.SectorsGroups.Item(Me.GroupID).GetLabel(eSctLblSetting)
        Else
            .Text = Me.Parent.Parent.Sectors.Item(Me.SectorParentedID).GetLabel(eSctLblSetting)
        End If
        .DisplayText True
        FormatTextWrapping
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapeLabel.SetSectorLabelText", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Writes the label's text again from the model - Map>Data for a standalone label, the
'                   sector or group name for a sector label - then fits the shape to it and puts it back
'                   on its anchor
'-- Prerequisites : Map>Data is up to date ; the shapes events watch is suspended by the caller (R1)
'-- Invoked       : mxMap>ApplyDataToMap ; mxSectorsGroups>RecalculateGroupValuesOfType
'-- Args          : oGeoTransform - the map's sheet transform, for the anchor
'-- N.B           : mxMapShapeText>InitText sets the text of the model only : DisplayText writes it on the
'                   shape. A text the user hid stays hidden (TextVisible)
'-- N.B           : a refit grows the shape from its corner : the label goes back on its anchor after it
'----------------------------------------------------------
Public Sub RefreshText(ByVal oGeoTransform As mxGeoSheetTransform)

    On Error GoTo ErrH:

    With Me.MapShapeText
        .InitText
        .DisplayText .TextVisible
    End With
    FormatTextWrapping
    Me.SetPosition oGeoTransform

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapeLabel.RefreshText", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sizes and wraps the label per its type (standalone / sector), applying
'                   margins, autosize and any autonomous width scaling
'-- Prerequisites : Me>BuiltInShapeObj and Me>LabelType are set
'-- Invoked       : Me>RefreshText, >SetSectorLabelText ; mxDataShapes>AddDataShape ; mxMap>RelabelMap ;
'                   mxMapFormatter>DisplayMapShapesText ;
'                   mxMapShapeText>InitTextAndFormatting, >ReloadFormatting, >ReloadTextAndFormatting ;
'                   mxUfCtrlEventsHFormatting2>LbAWdth, >LbMWdth, >LbMWdth_CspBtn
'-- Args          : none
'----------------------------------------------------------
Public Sub FormatTextWrapping()

    On Error GoTo ErrH:

    Dim oShape                  As Shape
    Dim dblMarginSize           As Double

    Set oShape = Me.BuiltInShapeObj
    dblMarginSize = Me.Parent.DataShapesFormatter.DEFAULTMARGINSIZE

    With oShape.TextFrame2

        .VerticalAnchor = msoAnchorMiddle
        .HorizontalAnchor = msoAnchorCenter
        .WordWrap = msoFalse
        .MarginLeft = dblMarginSize
        .MarginRight = dblMarginSize

        Select Case Me.LabelType

            Case peOBJ_MTYPES_LBLTYPE_STANDALONE
                .MarginBottom = 0
                .MarginTop = 0

            Case peOBJ_MTYPES_LBLTYPE_SECTOR
                .MarginBottom = dblMarginSize
                .MarginTop = dblMarginSize

            Case Else
                Err.Raise peERR_ERRHDL_CODENBR_NOSECTORLABEL, Err.Source, "Not the correct type"

        End Select

'---- Width : fitted to the text, then scaled by the manual setting n : (n + 1) / 2, n = 1 keeps it
        .AutoSize = msoAutoSizeShapeToFitText
        If Me.AutonomousLabelSize <> -1 Then
            oShape.ScaleWidth (Me.AutonomousLabelSize + 1) / 2, msoFalse, msoScaleFromTopLeft
            .AutoSize = msoAutoSizeNone
        End If

    End With
    
    Me.Height = oShape.Height
    Me.Width = oShape.Width

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapeLabel.FormatTextWrapping", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Gives a new label its default frame : a thin outline and a half-transparent fill.
'                   Excel draws an autoshape in the theme's style : a thick outline, an opaque fill
'-- Prerequisites : Me>BuiltInShapeObj is set (mxDataShapes>AddDataShape)
'-- Invoked       : mxDataShapes>DrawDataShapes
'-- Args          : none
'-- N.B           : at creation only. The shape keeps both settings and the workbook saves them :
'                   no attributes table column, as for the transparency the color dialog sets
'                   (mxDataShapesFormatter>SetDShapesFillColor)
'----------------------------------------------------------
Public Sub SetLabelDefaultFormatting()

    On Error GoTo ErrH:

    With Me.BuiltInShapeObj
        .Line.Weight = cdblDEFAULT_LINE_WEIGHT
        .Fill.Transparency = csglDEFAULT_FILL_TRANSPARENCY
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapeLabel.SetLabelDefaultFormatting", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
   Set ciDataShape = New mxDataShape
End Sub


