VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxLegendShape"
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
' Class name    :   mxLegendShape
' Hierarchy     :   ThisWorkbook > mxMaps > mxMap > mxLegendShapes > mxLegendShape
' Purpose       :   Handles a single legend, rendered as an Excel msoGroup Shape
'                   composed of a title textbox + N pairs of (color swatch + label textbox) bound to one representation of the map
'                   (colors scale, chart series, proportional symbol or categorical).
' Depends on    :   mxLegendShapes, mxMap, mxMapIDsHandler, mxMapShape, mxMapShapeText, mxDataShapeType
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties (inherited)
'--------------------------------------
' InstanceUID, ShapeUID, BuiltInShapeObj, Visible, Placement, LayerID, Level, MapShapeText
'--------------------------------------

'--------------------------------------
' Properties (own)
'--------------------------------------
' Parent                                mxLegendShapes                      Read-Write  : the owning mxLegendShapes collection
' ParentMap                             mxMap                               Read-Write  : the map the legend belongs to (its Set also wires MapIDsHandler)
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : the parent map's ID handler (Set is private)
' Width                                 Double                              Read-Write  : width as drawn, in points ; the layout widens the frame on the sheet only
' Height                                Double                              Read-Write  : height of the item, in points
' top                                   Double                              Read-Write  : top of the item, in points
' Left                                  Double                              Read-Write  : left of the item, in points
' LegendType                            peOBJ_MTYPES_LGDTYPES               Read-Write  : discriminator
' SourceLevel                           String                              Read-Write  : source level
' SourceDataShapeType                   mxDataShapeType                     Read-Write  : object reference to the DataShapeType the legend describes
' SourceKey                             String                              Read-Only   : "<SourceDshpTypeUID>|<SourceLevel>[|<token>]" : the source-to-legend key
' OrderInZone                           Integer                             Read-Write  : rank of the item in its legend zone
' Orientation                           peOBJ_LGDSHP_ORIENTNS               Read-Write  : propagated by Layout
' FontSize                              Long                                Read-Write  : base font size (before shrink)
' FontCoef                              Double                              Read-Write  : the layout's shrink of the base size ; 0 = unknown (a legend read back), 1 after a build
' DigitsCount                           Integer                             Read-Write  : digits for numeric bounds ; -1 = computed from the bounds
' IsNumberFormatInPercent               Boolean                             Read-Write  : True when the legend values are rendered as percentages
' TitleOverride                         String                              Read-Write  : user-set custom title (empty = default)
' GroupText                             peOBJ_LGDSHP_GRPTEXTS               Read-Write  : what a group-level legend writes on its lines (default : both)
' SourceToken                           String                              Read-Write  : data shape type token the item reads
'--------------------------------------

'--------------------------------------
' Methods (own)
'--------------------------------------
' Public  BuildLegendOnSheet            (ByVal sTitle As String, _
'                                        ByRef asLabels() As String, _
'                                        Optional ByVal eMsoSwatch As MsoAutoShapeType = 0, _
'                                        Optional ByVal alSwatchColors As Variant, _
'                                        Optional ByVal dblSwatchScale As Double = 1, _
'                                        Optional ByVal oSampleShape As Shape, _
'                                        Optional ByVal bClassBar As Boolean = False, _
'                                        Optional ByVal lPivotAfter As Long = -1, _
'                                        Optional ByVal sPivotNote As String = "", _
'                                        Optional ByVal eSizeKey As peOBJ_LGDSHP_SIZEKEYS, _
'                                        Optional ByVal adValues As Variant, _
'                                        Optional ByVal lColor As Long = 0, _
'                                        Optional ByVal dblUnit As Double = 0, _
'                                        Optional ByVal dblBase As Double = 0, _
'                                        Optional ByVal dblBarWidth As Double = 0, _
'                                        Optional ByVal msoKeyFillVis As MsoTriState = msoTrue, _
'                                        Optional ByVal msoKeyLineVis As MsoTriState = msoTrue, _
'                                        Optional ByVal lKeyLineClr As Long = vbBlack, _
'                                        Optional ByVal dblKeyLineW As Double = 0.5, _
'                                        Optional ByVal avKeyColors As Variant, _
'                                        Optional ByVal avKeyLabels As Variant, _
'                                        Optional ByVal eKeySwatch As MsoAutoShapeType = msoShapeRectangle _
'                                        Optional ByVal vSwatchTransparencies As Variant)
'                                                                                       : builds the legend GroupShape : class bar, swatches, or a size key drawn to the map's scale
' Private DrawClassBar                  (sTitle, asLabels(), alSwatchColors, _
'                                        lPivotAfter, sPivotNote) As String()           : a colors scale as one bar of contiguous blocks, labels under (or beside)
' Private DrawBarText                   (ByVal sText As String, ByVal dblFont As Double, _
'                                        ByVal sName As String) As Shape                : one autosized text of a class bar (label or pivot note)
' Private EnsureBarState                ()                                              : knows whether the legend is a class bar
' Private EffectiveFontSize             () As Double                                    : the base size times the layout's shrink (Me>FontCoef)
' Private DrawLegendSwatch              (ByVal eMsoSwatch As MsoAutoShapeType, _
'                                        ByVal lColor As Long, _
'                                        ByVal dblX As Double, _
'                                        ByVal dblY As Double, _
'                                        ByVal dblWidth As Double, _
'                                        ByVal dblHeight As Double, _
'                                        ByVal sName As String, _
'                                        ByVal msoLineVis As MsoTriState, _
'                                        ByVal lLineColor As Long, _
'                                        ByVal dblLineWeight As Double, _
'                                        Optional ByVal sglFillTransparency As Single = 0) _
'                                                                              As Shape : one native autoshape color swatch
' Private DrawBubbleSizeKey             (ByVal adValues As Variant, ByRef asLabels() As String, _
'                                        ByVal lColor As Long, ByVal dblUnit As Double, _
'                                        ByVal msoFillVis As MsoTriState, _
'                                        ByVal msoLineVis As MsoTriState, _
'                                        ByVal lLineClr As Long, ByVal dblLineW As Double, _
'                                        ByVal dblX0 As Double, ByVal dblY0 As Double) _
'                                          As String()                                  : nested circles to the map's scale, values on leaders
' Private DrawBarSizeKey                (ByVal adValues As Variant, ByRef asLabels() As String, _
'                                        ByVal lColor As Long, ByVal dblUnit As Double, _
'                                        ByVal dblBase As Double, ByVal dblBarWidth As Double, _
'                                        ByVal msoFillVis As MsoTriState, _
'                                        ByVal msoLineVis As MsoTriState, _
'                                        ByVal lLineClr As Long, ByVal dblLineW As Double, _
'                                        ByVal dblX0 As Double, ByVal dblY0 As Double) _
'                                          As String()                                  : bars to the map's scale, values above
' Private DrawKeyText                   (ByVal sText As String, ByVal dblX As Double, _
'                                        ByVal dblY As Double, ByVal sName As String) _
'                                          As Shape                                     : one tight, autosized label of a legend item
' Private DrawLeader                    (ByVal dblX1 As Double, ByVal dblY1 As Double, _
'                                        ByVal dblX2 As Double, ByVal dblY2 As Double, _
'                                        ByVal sName As String) As Shape                : a horizontal or vertical hairline, a piece of a leader
' Private GetShapesBounds               (ByRef asNames() As String, ByRef dblLeft As Double, _
'                                        ByRef dblTop As Double, ByRef dblRight As Double, _
'                                        ByRef dblBottom As Double)                     : the box around named sheet shapes
' Private DrawLegendTitle               (ByVal sTitle As String, _
'                                        ByVal dblWidth As Double) As Shape             : bold title textbox, centred over the block width
' Private AppendColorKey               (ByRef asChildNames() As String, _
'                                        ByVal avKeyColors As Variant, _
'                                        ByVal avKeyLabels As Variant, _
'                                        ByVal eKeySwatch As MsoAutoShapeType)          : the color key of a unified legend, by its size key
' Private FrameAndGroupLegend           (ByRef asChildNames() As String)                : frames + flat-groups the children, caches geometry
' Public  SetFrameWidth                 (ByVal dblW As Double)                          : resizes the frame to a target width, recentres content
'--------------------------------------

Option Explicit

Implements mxMapShape


'---- Class instance variable
Private ciMapShape                      As mxMapShape

'---- Class properties variables
Private cpParent                        As mxLegendShapes
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler

Private cpWidth                         As Long
Private cpHeight                        As Long
Private cpTop                           As Long
Private cpLeft                          As Long

Private cpLegendType                    As peOBJ_MTYPES_LGDTYPES
Private cpSourceLevel                   As String
Private cpSourceDataShapeType           As mxDataShapeType
Private cpOrderInZone                   As Integer
Private cpOrientation                   As peOBJ_LGDSHP_ORIENTNS
Private cpFontSize                      As Long
Private cpDigitsCount                   As Integer
Private cpIsNumberFormatInPercent       As Boolean
Private cpTitleOverride                 As String
Private cpGroupText                     As peOBJ_LGDSHP_GRPTEXTS
Private cpSourceToken                   As String

Private cbBarStateKnown                 As Boolean          'class bar state (Me>DrawClassBar) : not persisted, rebuilt by Me>EnsureBarState for a legend read back
Private cpIsClassBar                    As Boolean

Private cpFontCoef                      As Double           'the layout's shrink (mxLegendShapes>Layout) : not persisted ; 0 = unknown, a legend read back

'---- Class constants
Private Const cdblSWATCH_TO_FONT_COEF   As Double = 1.2
Private Const cdblLINE_SPACING_COEF     As Double = 1.3
Private Const cdblCHAR_WIDTH_COEF       As Double = 0.55    ' rough char width / font size
Private Const cdblGUTTER                As Double = 3       ' points between swatch and label
Private Const cdblTITLE_GAP             As Double = 8       ' vertical gap between title and first swatch row
Private Const cdblFRAME_PAD             As Double = 4

Private Const clSWATCH_LINE_DFLT_CLR    As Long = vbBlack   ' swatch outline when there is no sample
Private Const cdblSWATCH_LINE_DFLT_W    As Double = 0.5

Private Const csSFX_TITLE               As String = "_ttl"  ' title textbox
Private Const csSFX_SWATCH              As String = "_swh_" ' swatch (+ item index)
Private Const csSFX_LABEL               As String = "_lbl_" ' label (+ item index)
Private Const csSFX_FRAME               As String = "_bgd"  ' background frame
Private Const csSFX_NOTE                As String = "_nte"  ' class bar : the pivot note
Private Const csSFX_OUTLINE             As String = "_otl"  ' class bar : the outline around the blocks
Private Const csSFX_PIVOT               As String = "_pvt"  ' class bar : the pivot marker
Private Const csSFX_KEYSWATCH           As String = "_kys_" ' chart legend : a color key swatch (+ item index)
Private Const csSFX_KEYLABEL            As String = "_kyl_" ' chart legend : a color key label (+ item index)
Private Const csSFX_LEADER              As String = "_ldr_" ' size key : a leader from a circle to its value (+ item index)

'---- Size key (Me>DrawBubbleSizeKey, >DrawBarSizeKey)
Private Const cdblLEADER_LEN            As Double = 10      ' bubbles : how far the values sit right of the largest circle
Private Const cdblLEADER_W              As Double = 0.5     ' bubbles : the leaders' thickness...
Private Const clLEADER_CLR              As Long = 7895160   ' ...and color, RGB(120, 120, 120)
Private Const cdblKEY_BAR_MIN_W         As Double = 6       ' bars : the narrowest bar drawn, whatever the map's

'---- Class bar (Me>DrawClassBar)
Private Const cdblBAR_LABEL_PAD         As Double = 4       ' horizontal : room on each side of the widest label, in a block
Private Const cdblBAR_HEIGHT_COEF       As Double = 1.6     ' horizontal : block height / font size
Private Const cdblBAR_VBLOCK_COEF       As Double = 2.4     ' vertical : block width / font size
Private Const cdblBAR_GAP               As Double = 1       ' the white rule between two blocks
Private Const cdblBAR_PIVOT_W           As Double = 1.5     ' thickness of the pivot marker...
Private Const cdblBAR_PIVOT_OVERHANG    As Double = 3       ' ...and how far it sticks out of the bar
Private Const cdblBAR_NOTE_GAP          As Double = 12      ' horizontal : least room between the title and the pivot note
Private Const cdblBAR_FONT_FLOOR      As Double = 6         ' the labels never shrink below this size
Private Const clBAR_OUTLINE_CLR       As Long = 12500670    ' RGB(190, 190, 190)
Private Const clBAR_PIVOT_CLR         As Long = 3947580     ' RGB(60, 60, 60)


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
Public Property Set Parent(mxNewParent As mxLegendShapes)
    If (cpParent Is Nothing) Or (mxNewParent Is Nothing) Then Set cpParent = mxNewParent
End Property

Public Property Get Parent() As mxLegendShapes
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
' LegendType
''''''''''''''
Public Property Let LegendType(ByVal eLgndType As peOBJ_MTYPES_LGDTYPES)
    cpLegendType = eLgndType
End Property

Public Property Get LegendType() As peOBJ_MTYPES_LGDTYPES
    LegendType = cpLegendType
End Property

''''''''''''''
' SourceLevel
''''''''''''''
Public Property Let SourceLevel(ByVal sLvl As String)
    cpSourceLevel = sLvl
End Property

Public Property Get SourceLevel() As String
    SourceLevel = cpSourceLevel
End Property

''''''''''''''
' SourceDataShapeType
''''''''''''''
Public Property Set SourceDataShapeType(ByVal mxSrcDshpType As mxDataShapeType)
    Set cpSourceDataShapeType = mxSrcDshpType
End Property

Public Property Get SourceDataShapeType() As mxDataShapeType
    Set SourceDataShapeType = cpSourceDataShapeType
End Property

''''''''''''''
' SourceKey
''''''''''''''
Public Property Get SourceKey() As String
    If Me.SourceDataShapeType Is Nothing Then Exit Property
    SourceKey = Me.SourceDataShapeType.InstanceUID & ThisWorkbook.PROJECTFIELDSPLITTER & Me.SourceLevel
    If Len(cpSourceToken) > 0 Then SourceKey = SourceKey & ThisWorkbook.PROJECTFIELDSPLITTER & cpSourceToken
End Property

''''''''''''''
' OrderInZone
''''''''''''''
Public Property Let OrderInZone(ByVal iOrder As Integer)
    cpOrderInZone = iOrder
End Property

Public Property Get OrderInZone() As Integer
    OrderInZone = cpOrderInZone
End Property

''''''''''''''
' Orientation
''''''''''''''
Public Property Let Orientation(ByVal eOrient As peOBJ_LGDSHP_ORIENTNS)
    cpOrientation = eOrient
End Property

Public Property Get Orientation() As peOBJ_LGDSHP_ORIENTNS
    Orientation = cpOrientation
End Property

''''''''''''''
' FontSize
''''''''''''''
Public Property Let FontSize(ByVal lSize As Long)
    cpFontSize = lSize
End Property

Public Property Get FontSize() As Long
    FontSize = cpFontSize
End Property
''''''''''''''
' FontCoef
''''''''''''''
Public Property Let FontCoef(ByVal dblCoef As Double)
    If dblCoef <= 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxLegendShape.FontCoef(Let)", "A font coefficient is positive : " & dblCoef
    cpFontCoef = dblCoef
End Property

Public Property Get FontCoef() As Double
    FontCoef = cpFontCoef
End Property

''''''''''''''
' DigitsCount
''''''''''''''
Public Property Let DigitsCount(ByVal iCount As Integer)
    cpDigitsCount = iCount
End Property

Public Property Get DigitsCount() As Integer
    DigitsCount = cpDigitsCount
End Property

''''''''''''''
' IsNumberFormatInPercent
''''''''''''''
Public Property Let IsNumberFormatInPercent(ByVal bPercent As Boolean)
    cpIsNumberFormatInPercent = bPercent
End Property

Public Property Get IsNumberFormatInPercent() As Boolean
    IsNumberFormatInPercent = cpIsNumberFormatInPercent
End Property

''''''''''''''
' TitleOverride
''''''''''''''
Public Property Let TitleOverride(ByVal sTitle As String)
    cpTitleOverride = sTitle
End Property

Public Property Get TitleOverride() As String
    TitleOverride = cpTitleOverride
End Property

''''''''''''''
' GroupText
''''''''''''''
Public Property Let GroupText(ByVal eText As peOBJ_LGDSHP_GRPTEXTS)
    cpGroupText = eText
End Property

Public Property Get GroupText() As peOBJ_LGDSHP_GRPTEXTS
    GroupText = cpGroupText
End Property

''''''''''''''
' SourceToken
''''''''''''''
Public Property Let SourceToken(ByVal sToken As String)
    cpSourceToken = sToken
End Property

Public Property Get SourceToken() As String
    SourceToken = cpSourceToken
End Property



'----------------------------------------------------------
' Methods (inherited)
'----------------------------------------------------------

'--------------------------
' Text
'--------------------------
Private Sub mxMapShape_DisplayText(ByVal bDisplay As Boolean)
' N.B: Legend texts visibility is governed by the GroupShape visibility, not by an inner toggle.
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
    mxMapShape_GetLabelFromShapeID = Me.TitleOverride
End Function
Public Function GetLabelFromShapeID() As String
    GetLabelFromShapeID = mxMapShape_GetLabelFromShapeID
End Function


'----------------------------------------------------------
' Methods (own)
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Builds the legend as a native Excel msoGroup on the active
'                   sheet from render primitives. Three content modes : a class bar (colors
'                   scale of a sector level), autoshape swatches (colors scale, composition,
'                   categorical), or a size key drawn to the map's scale (graduated : bubbles or
'                   bars), with the color key of a unified legend ; then frames and flat-groups them.
'-- Prerequisites : Me.Orientation / Me.FontSize / Me.InstanceUID are set.
'                   For a size key, its scale is read on the map (mxLegendShapes>ReadSizeKeyGeometry)
'-- Invoked       : mxLegendShapes>DrawLegend
'-- Args          : sTitle          - legend title ("" = no title)
'                   asLabels        - item labels
'                   eMsoSwatch      - autoshape type for swatches (autoshape mode)
'                   alSwatchColors  - per-item swatch colors (autoshape mode)
'                   dblSwatchScale  - swatch size multiplier
'                   oSampleShape    - a drawn shape whose outline the swatches copy (autoshape mode)
'                   bClassBar       - draws a colors scale as a bar (Me>DrawClassBar)
'                   lPivotAfter     - class bar : the 0-based block after which the pivot sits, -1 for none
'                   sPivotNote      - class bar : the note naming the pivot, beside the title
'                   eSizeKey        - size key mode : bubbles or bars ; none (default) = the other modes
'                   adValues        - size key : the sample values, largest first (asLabels : theirs)
'                   lColor          - size key : the symbols' fill
'                   dblUnit         - size key : bubbles, points of diameter per square root of value ;
'                                     bars, points of height per unit of value
'                   dblBase         - size key, bars : the value a bar starts from (the axis minimum)
'                   dblBarWidth     - size key, bars : a bar's thickness on the map
'                   msoKeyFillVis, msoKeyLineVis, lKeyLineClr, dblKeyLineW
'                                   - size key : fill and outline of the map's symbols
'                   avKeyColors     - size key : the color key of a unified legend, one per data
'                                     (Me>AppendColorKey) ; missing = no color key
'                   avKeyLabels     - size key : its labels, aligned
'                   eKeySwatch      - size key : its swatch shape
'                   vSwatchTransparencies
'                                   - swatches : fill transparencies aligned on alSwatchColors ; missing = opaque
'----------------------------------------------------------
Public Sub BuildLegendOnSheet( _
    ByVal sTitle As String, _
    ByRef asLabels() As String, _
    Optional ByVal eMsoSwatch As MsoAutoShapeType = 0, _
    Optional ByVal alSwatchColors As Variant, _
    Optional ByVal dblSwatchScale As Double = 1, _
    Optional ByVal oSampleShape As Shape, _
    Optional ByVal bClassBar As Boolean = False, _
    Optional ByVal lPivotAfter As Long = -1, _
    Optional ByVal sPivotNote As String = "", _
    Optional ByVal eSizeKey As peOBJ_LGDSHP_SIZEKEYS = peOBJ_LGDSHP_SIZEKEY_NONE, _
    Optional ByVal adValues As Variant, _
    Optional ByVal lColor As Long = 0, _
    Optional ByVal dblUnit As Double = 0, _
    Optional ByVal dblBase As Double = 0, _
    Optional ByVal dblBarWidth As Double = 0, _
    Optional ByVal msoKeyFillVis As MsoTriState = msoTrue, _
    Optional ByVal msoKeyLineVis As MsoTriState = msoTrue, _
    Optional ByVal lKeyLineClr As Long = vbBlack, _
    Optional ByVal dblKeyLineW As Double = 0.5, _
    Optional ByVal avKeyColors As Variant, _
    Optional ByVal avKeyLabels As Variant, _
    Optional ByVal eKeySwatch As MsoAutoShapeType = msoShapeRectangle, _
    Optional ByVal vSwatchTransparencies As Variant)
    
    On Error GoTo ErrH:

Dim oShape              As Shape
Dim oSw                 As Shape, oLb As Shape
Dim asChildNames()      As String
Dim msoSmpLineVis       As MsoTriState
Dim dblKeyL             As Double, dblKeyT As Double, dblKeyR As Double, dblKeyB As Double
Dim dblSwatchSize       As Double
Dim dblLineSpacing      As Double
Dim dblCharWidth        As Double
Dim dblMaxLabelW        As Double
Dim dblTitleH           As Double
Dim dblY0               As Double
Dim dblSwX              As Double, dblSwY As Double
Dim dblLbX              As Double, dblLbY As Double
Dim dblColW             As Double, dblColLeft As Double
Dim dblSwW              As Double, dblSwH As Double
Dim dblSmpLineW         As Double
Dim dblBlockWidth       As Double
Dim dblCursorX          As Double, dblColActualW As Double
Dim iChildIdx           As Long
Dim iCount              As Long
Dim lSmpLineClr         As Long
Dim i                   As Long
Dim sglSwTransparency   As Single

    '-- a rebuild says what it is : no inference needed (Me>EnsureBarState) ; drawn now, its size is known
    cbBarStateKnown = True
    cpIsClassBar = bClassBar
    If cpFontCoef <= 0 Then cpFontCoef = 1

    If bClassBar Then

    '================= class bar (colors scale of a sector level) =================
        asChildNames = DrawClassBar(sTitle, asLabels, alSwatchColors, lPivotAfter, sPivotNote)

    ElseIf eSizeKey = peOBJ_LGDSHP_SIZEKEY_NONE Then

    '================= autoshape content (colors scale / composition / categorical) =================
        iCount = UBound(alSwatchColors) - LBound(alSwatchColors) + 1
        If iCount <= 0 Then Exit Sub

        dblSwatchSize = EffectiveFontSize * cdblSWATCH_TO_FONT_COEF
        dblLineSpacing = EffectiveFontSize * cdblLINE_SPACING_COEF
        dblCharWidth = EffectiveFontSize * cdblCHAR_WIDTH_COEF
        '-- one line spacing per title line : a group legend titles the data, then the calculation
        dblTitleH = IIf(Len(sTitle) = 0, 0, dblLineSpacing * (UBound(Split(sTitle, vbLf)) + 1))


        dblMaxLabelW = 0
        For i = 0 To iCount - 1
            If Len(asLabels(LBound(asLabels) + i)) * dblCharWidth > dblMaxLabelW Then _
                dblMaxLabelW = Len(asLabels(LBound(asLabels) + i)) * dblCharWidth
        Next

        ReDim asChildNames(0 To IIf(Len(sTitle) = 0, 0, 1) + iCount * 2 - 1)
        iChildIdx = 0

        '-- title
        If Len(sTitle) > 0 Then
            If Me.Orientation = peOBJ_LGDSHP_ORIENTN_VERTICAL Then
                dblBlockWidth = dblSwatchSize + cdblGUTTER + dblMaxLabelW
            Else
                dblBlockWidth = iCount * (IIf(dblSwatchSize > dblMaxLabelW, dblSwatchSize, dblMaxLabelW) + cdblGUTTER)
            End If
            asChildNames(iChildIdx) = DrawLegendTitle(sTitle, dblBlockWidth).Name
            iChildIdx = iChildIdx + 1
        End If

        '-- Swatch outline : follows the sample, read once for the whole scale. A sector carries
        '   a hairline border by construction (InitSectorShapeFormatting) and the level may have
        '   changed its color or hidden it : the swatch says what the shape really looks like
        msoSmpLineVis = msoTrue
        lSmpLineClr = clSWATCH_LINE_DFLT_CLR
        dblSmpLineW = cdblSWATCH_LINE_DFLT_W
        If Not oSampleShape Is Nothing Then
            With oSampleShape.Line
                msoSmpLineVis = .Visible
                If msoSmpLineVis = msoTrue Then
                    lSmpLineClr = .ForeColor.RGB
                    dblSmpLineW = .Weight
                End If
            End With
        End If

        '-- swatch + label pairs
        dblY0 = dblTitleH + IIf(Len(sTitle) > 0, cdblTITLE_GAP, 0)
        For i = 0 To iCount - 1
            If Me.Orientation = peOBJ_LGDSHP_ORIENTN_VERTICAL Then
                dblSwX = 0
                dblSwY = dblY0 + dblLineSpacing * i
                dblLbX = dblSwatchSize + cdblGUTTER
                dblLbY = dblSwY
            Else
                dblColW = IIf(dblSwatchSize > dblMaxLabelW, dblSwatchSize, dblMaxLabelW)
                dblColLeft = i * (dblColW + cdblGUTTER)
                dblSwX = dblColLeft + (dblColW - dblSwatchSize) / 2
                dblSwY = dblY0
                dblLbX = dblColLeft
                dblLbY = dblSwY + dblSwatchSize + cdblGUTTER
            End If

            dblSwW = dblSwatchSize * dblSwatchScale
            dblSwH = dblSwatchSize * dblSwatchScale

            sglSwTransparency = 0
            If IsArray(vSwatchTransparencies) Then _
                sglSwTransparency = vSwatchTransparencies(LBound(vSwatchTransparencies) + i)
            Set oShape = DrawLegendSwatch(eMsoSwatch, _
                alSwatchColors(LBound(alSwatchColors) + i), _
                dblSwX + (dblSwatchSize - dblSwW) / 2, _
                dblSwY + (dblSwatchSize - dblSwH) / 2, _
                dblSwW, dblSwH, _
                Me.InstanceUID & csSFX_SWATCH & i, _
                msoSmpLineVis, lSmpLineClr, dblSmpLineW, sglSwTransparency)
            asChildNames(iChildIdx) = oShape.Name
            iChildIdx = iChildIdx + 1

            '-- the label : a tight text (Me>DrawKeyText), centred on its swatch (vertical) or under it
            Set oShape = DrawKeyText(asLabels(LBound(asLabels) + i), dblLbX, dblLbY, Me.InstanceUID & csSFX_LABEL & i)
            If Me.Orientation = peOBJ_LGDSHP_ORIENTN_VERTICAL Then
                oShape.top = dblSwY + (dblSwatchSize - oShape.Height) / 2
            Else
                oShape.Left = dblColLeft + (dblColW - oShape.Width) / 2
            End If
            asChildNames(iChildIdx) = oShape.Name
            iChildIdx = iChildIdx + 1
        Next

        '-- horizontal reflow to actual widths
        If Me.Orientation <> peOBJ_LGDSHP_ORIENTN_VERTICAL Then
            dblCursorX = 0
            For i = 0 To iCount - 1
                Set oSw = Me.ParentMap.MapSheet.Shapes(Me.InstanceUID & csSFX_SWATCH & i)
                Set oLb = Me.ParentMap.MapSheet.Shapes(Me.InstanceUID & csSFX_LABEL & i)
                dblColActualW = IIf(oSw.Width > oLb.Width, oSw.Width, oLb.Width)
                oSw.Left = dblCursorX + (dblColActualW - oSw.Width) / 2
                oLb.Left = dblCursorX + (dblColActualW - oLb.Width) / 2
                dblCursorX = dblCursorX + dblColActualW + cdblGUTTER
            Next
            If Len(sTitle) > 0 Then
                With Me.ParentMap.MapSheet.Shapes(Me.InstanceUID & csSFX_TITLE)
                    .Left = (dblCursorX - cdblGUTTER - .Width) / 2
                End With
            End If
        End If

    Else

    '================= size KEY (graduated : bubbles or bars, drawn to the map's scale) =================
        dblTitleH = IIf(Len(sTitle) = 0, 0, EffectiveFontSize * cdblLINE_SPACING_COEF * (UBound(Split(sTitle, vbLf)) + 1))
        dblY0 = dblTitleH + IIf(Len(sTitle) > 0, cdblTITLE_GAP, 0)

        If eSizeKey = peOBJ_LGDSHP_SIZEKEY_BUBBLES Then
            asChildNames = DrawBubbleSizeKey(adValues, asLabels, lColor, dblUnit, _
                                             msoKeyFillVis, msoKeyLineVis, lKeyLineClr, dblKeyLineW, 0, dblY0)
        Else
            asChildNames = DrawBarSizeKey(adValues, asLabels, lColor, dblUnit, dblBase, dblBarWidth, _
                                          msoKeyFillVis, msoKeyLineVis, lKeyLineClr, dblKeyLineW, 0, dblY0)
        End If

        '-- a unified legend : its color key, apart from the size key (Me>AppendColorKey)
        If IsArray(avKeyColors) Then AppendColorKey asChildNames, avKeyColors, avKeyLabels, eKeySwatch

        '-- the title, over the whole block
        If Len(sTitle) > 0 Then
            GetShapesBounds asChildNames, dblKeyL, dblKeyT, dblKeyR, dblKeyB
            ReDim Preserve asChildNames(LBound(asChildNames) To UBound(asChildNames) + 1)
            asChildNames(UBound(asChildNames)) = DrawLegendTitle(sTitle, dblKeyR).Name
        End If
    End If

    '---- shared : background frame + flat group + cache geometry
    FrameAndGroupLegend asChildNames

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShape.BuildLegendOnSheet", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Appends the color key of a unified legend : one swatch and one label per data,
'                   under the size key (vertical) or beside it (horizontal), aligned on it
'-- Prerequisites : the size key is drawn and named in asChildNames
'-- Invoked       : Me>BuildLegendOnSheet
'-- Args          : asChildNames - [in/out] the size key's shape names ; grown by two per key
'                   avKeyColors  - one color per data
'                   avKeyLabels  - one label per data, aligned
'                   eKeySwatch   - the swatch shape : a dot for bubbles, a square for bars
'-- N.B           : two keys apart, one for the sizes and one for the colors, as in cartographic
'                   practice : one symbol of the largest size per data would mix both
'----------------------------------------------------------
Private Sub AppendColorKey( _
    ByRef asChildNames() As String, _
    ByVal avKeyColors As Variant, _
    ByVal avKeyLabels As Variant, _
    ByVal eKeySwatch As MsoAutoShapeType)

    On Error GoTo ErrH:

Dim oShape          As Shape
Dim dblSwatchSize   As Double
Dim dblLineSpacing  As Double
Dim dblL            As Double, dblT As Double, dblR As Double, dblB As Double
Dim dblX0           As Double, dblY0 As Double, dblRowY As Double
Dim lKeys           As Long
Dim lChild          As Long
Dim i               As Long

    lKeys = UBound(avKeyColors) - LBound(avKeyColors) + 1
    If lKeys <= 0 Then Exit Sub

    dblSwatchSize = EffectiveFontSize * cdblSWATCH_TO_FONT_COEF
    dblLineSpacing = EffectiveFontSize * cdblLINE_SPACING_COEF
    GetShapesBounds asChildNames, dblL, dblT, dblR, dblB
    If Me.Orientation = peOBJ_LGDSHP_ORIENTN_VERTICAL Then
        dblX0 = dblL
        dblY0 = dblB + cdblTITLE_GAP
    Else
        dblX0 = dblR + cdblTITLE_GAP
        dblY0 = dblT
    End If

    lChild = UBound(asChildNames) + 1
    ReDim Preserve asChildNames(LBound(asChildNames) To UBound(asChildNames) + 2 * lKeys)
    For i = 0 To lKeys - 1
        dblRowY = dblY0 + dblLineSpacing * i
        Set oShape = DrawLegendSwatch(eKeySwatch, avKeyColors(LBound(avKeyColors) + i), _
            dblX0, dblRowY, dblSwatchSize, dblSwatchSize, _
            Me.InstanceUID & csSFX_KEYSWATCH & i, msoTrue, clSWATCH_LINE_DFLT_CLR, cdblSWATCH_LINE_DFLT_W)
        asChildNames(lChild) = oShape.Name
        lChild = lChild + 1

        Set oShape = DrawKeyText(avKeyLabels(LBound(avKeyLabels) + i), dblX0 + dblSwatchSize + cdblGUTTER, 0, _
                                 Me.InstanceUID & csSFX_KEYLABEL & i)
        oShape.top = dblRowY + (dblSwatchSize - oShape.Height) / 2
        asChildNames(lChild) = oShape.Name
        lChild = lChild + 1
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShape.AppendColorKey", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Draws the size key of a bubble legend : nested circles, bottoms aligned, to the
'                   map's own scale ; each value at the right of its circle, on a leader from its top
'-- Prerequisites : dblUnit > 0 (mxLegendShapes>ReadSizeKeyGeometry) ; adValues largest first
'-- Invoked       : Me>BuildLegendOnSheet
'-- Args          : adValues     - the sample values, largest first
'                   asLabels     - their labels, aligned
'                   lColor       - the circles' fill
'                   dblUnit      - points of diameter per square root of value : the map's scale
'                   msoFillVis, msoLineVis, lLineClr, dblLineW - fill and outline of the map's bubbles
'                   dblX0, dblY0 - top-left of the key
'-- Returns       : the names of the shapes drawn
'-- N.B           : nested circles of one color are told apart by their outline : the map's when its
'                   bubbles have one, a hairline otherwise. A value too close to the one above is pushed
'                   down by a line of text, and its leader elbows down to it from the circle top
'----------------------------------------------------------
Private Function DrawBubbleSizeKey( _
    ByVal adValues As Variant, _
    ByRef asLabels() As String, _
    ByVal lColor As Long, _
    ByVal dblUnit As Double, _
    ByVal msoFillVis As MsoTriState, _
    ByVal msoLineVis As MsoTriState, _
    ByVal lLineClr As Long, _
    ByVal dblLineW As Double, _
    ByVal dblX0 As Double, _
    ByVal dblY0 As Double) As String()

    On Error GoTo ErrH:

Dim asNames()   As String
Dim adDiam()    As Double
Dim oShape      As Shape
Dim dblBottom   As Double, dblCX As Double, dblTop As Double
Dim dblLblX     As Double, dblLblY As Double, dblNextY As Double
Dim dblElbowX   As Double, dblMidY As Double
Dim n           As Long, i As Long, k As Long

    n = UBound(adValues) - LBound(adValues) + 1
    ReDim adDiam(0 To n - 1)
    For i = 0 To n - 1
        If adValues(LBound(adValues) + i) > 0 Then adDiam(i) = dblUnit * Sqr(adValues(LBound(adValues) + i))
    Next
    If adDiam(0) <= 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxLegendShape.DrawBubbleSizeKey", _
                  "No positive sample to draw in legend " & Me.InstanceUID

    If msoLineVis <> msoTrue Then
        msoLineVis = msoTrue
        lLineClr = clSWATCH_LINE_DFLT_CLR
        dblLineW = cdblSWATCH_LINE_DFLT_W
    End If

    dblBottom = dblY0 + adDiam(0)
    dblCX = dblX0 + adDiam(0) / 2
    dblLblX = dblX0 + adDiam(0) + cdblLEADER_LEN
    ReDim asNames(0 To 5 * n - 1)                   'a circle, a value and up to three leader pieces each

'---- The circles, the largest first : each smaller one over the larger
    For i = 0 To n - 1
        Set oShape = DrawLegendSwatch(msoShapeOval, lColor, dblCX - adDiam(i) / 2, dblBottom - adDiam(i), _
                                      adDiam(i), adDiam(i), Me.InstanceUID & csSFX_SWATCH & i, _
                                      msoLineVis, lLineClr, dblLineW)
        If msoFillVis = msoFalse Then oShape.Fill.Visible = msoFalse
        asNames(k) = oShape.Name
        k = k + 1
    Next

'---- The values, each on a leader from the top of its circle : straight when the value sits level
'     with the top, elbowed down to it when the value above leaves no room
    dblElbowX = dblX0 + adDiam(0) + cdblLEADER_LEN / 2
    dblNextY = -1E+30
    For i = 0 To n - 1
        dblTop = dblBottom - adDiam(i)
        Set oShape = DrawKeyText(asLabels(LBound(asLabels) + i), dblLblX, 0, Me.InstanceUID & csSFX_LABEL & i)
        dblLblY = dblTop - oShape.Height / 2
        If dblLblY < dblNextY Then dblLblY = dblNextY
        oShape.top = dblLblY
        dblNextY = dblLblY + oShape.Height
        dblMidY = dblLblY + oShape.Height / 2
        asNames(k) = oShape.Name
        k = k + 1

        If Abs(dblMidY - dblTop) < cdblLEADER_W Then
            asNames(k) = DrawLeader(dblCX, dblTop, dblLblX - cdblGUTTER, dblTop, Me.InstanceUID & csSFX_LEADER & i).Name
            k = k + 1
        Else
            asNames(k) = DrawLeader(dblCX, dblTop, dblElbowX, dblTop, Me.InstanceUID & csSFX_LEADER & i & "a").Name
            asNames(k + 1) = DrawLeader(dblElbowX, dblTop, dblElbowX, dblMidY, Me.InstanceUID & csSFX_LEADER & i & "b").Name
            asNames(k + 2) = DrawLeader(dblElbowX, dblMidY, dblLblX - cdblGUTTER, dblMidY, Me.InstanceUID & csSFX_LEADER & i & "c").Name
            k = k + 3
        End If
    Next
    ReDim Preserve asNames(0 To k - 1)

    DrawBubbleSizeKey = asNames

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShape.DrawBubbleSizeKey", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Draws the size key of a bar legend : bars bottom-aligned, to the map's own scale,
'                   each value written above its bar
'-- Prerequisites : dblUnit > 0 (mxLegendShapes>ReadSizeKeyGeometry) ; adValues largest first
'-- Invoked       : Me>BuildLegendOnSheet
'-- Args          : adValues     - the sample values, largest first
'                   asLabels     - their labels, aligned
'                   lColor       - the bars' fill
'                   dblUnit      - points of height per unit of value : the map's scale
'                   dblBase      - the value a bar starts from (the map's axis minimum)
'                   dblBarWidth  - a bar's thickness on the map ; cdblKEY_BAR_MIN_W at least
'                   msoFillVis, msoLineVis, lLineClr, dblLineW - fill and outline of the map's bars
'                   dblX0, dblY0 - top-left of the key
'-- Returns       : the names of the shapes drawn
'-- N.B           : the values are drawn first and measured : a column is as wide as its bar or its
'                   value, whichever is wider, so that no two values overlap
'----------------------------------------------------------
Private Function DrawBarSizeKey( _
    ByVal adValues As Variant, _
    ByRef asLabels() As String, _
    ByVal lColor As Long, _
    ByVal dblUnit As Double, _
    ByVal dblBase As Double, _
    ByVal dblBarWidth As Double, _
    ByVal msoFillVis As MsoTriState, _
    ByVal msoLineVis As MsoTriState, _
    ByVal lLineClr As Long, _
    ByVal dblLineW As Double, _
    ByVal dblX0 As Double, _
    ByVal dblY0 As Double) As String()

    On Error GoTo ErrH:

Dim asNames()   As String
Dim aoLabels()  As Shape
Dim adHeight()  As Double
Dim oShape      As Shape
Dim dblColW     As Double, dblLblH As Double, dblMaxH As Double
Dim dblBottom   As Double, dblColLeft As Double
Dim n           As Long, i As Long, k As Long

    n = UBound(adValues) - LBound(adValues) + 1
    If dblBarWidth < cdblKEY_BAR_MIN_W Then dblBarWidth = cdblKEY_BAR_MIN_W
    ReDim adHeight(0 To n - 1)
    ReDim aoLabels(0 To n - 1)
    ReDim asNames(0 To 2 * n - 1)

'---- The values first : their sizes set the columns
    dblColW = dblBarWidth
    For i = 0 To n - 1
        adHeight(i) = dblUnit * (adValues(LBound(adValues) + i) - dblBase)
        If adHeight(i) < 0 Then adHeight(i) = 0
        If adHeight(i) > dblMaxH Then dblMaxH = adHeight(i)
        Set aoLabels(i) = DrawKeyText(asLabels(LBound(asLabels) + i), dblX0, dblY0, Me.InstanceUID & csSFX_LABEL & i)
        If aoLabels(i).Width > dblColW Then dblColW = aoLabels(i).Width
        If aoLabels(i).Height > dblLblH Then dblLblH = aoLabels(i).Height
    Next
    dblColW = dblColW + 2 * cdblGUTTER
    dblBottom = dblY0 + dblLblH + dblMaxH

'---- The bars, each value above its bar
    For i = 0 To n - 1
        dblColLeft = dblX0 + dblColW * i
        Set oShape = DrawLegendSwatch(msoShapeRectangle, lColor, dblColLeft + (dblColW - dblBarWidth) / 2, _
                                      dblBottom - adHeight(i), dblBarWidth, adHeight(i), _
                                      Me.InstanceUID & csSFX_SWATCH & i, msoLineVis, lLineClr, dblLineW)
        If msoFillVis = msoFalse Then oShape.Fill.Visible = msoFalse
        asNames(k) = oShape.Name
        k = k + 1

        With aoLabels(i)
            .Left = dblColLeft + (dblColW - .Width) / 2
            .top = dblBottom - adHeight(i) - .Height
            asNames(k) = .Name
        End With
        k = k + 1
    Next

    DrawBarSizeKey = asNames

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShape.DrawBarSizeKey", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Draws one autosized, unframed, tight label of a legend item at a point, in the
'                   legend's effective font size (Me>EffectiveFontSize)
'-- Prerequisites : none
'-- Invoked       : Me>AppendColorKey, >BuildLegendOnSheet, >DrawBarSizeKey, >DrawBubbleSizeKey
'-- Args          : sText      - the text
'                   dblX, dblY - its top-left
'                   sName      - the shape name
'-- Returns       : the drawn text : the caller places it on what it measures
'-- N.B           : no inner margins, unlike the default text box : the box is the text, so centring the
'                   box on a swatch centres the text
'----------------------------------------------------------
Private Function DrawKeyText( _
    ByVal sText As String, _
    ByVal dblX As Double, _
    ByVal dblY As Double, _
    ByVal sName As String) As Shape

    On Error GoTo ErrH:

Dim oShape As Shape

    Set oShape = Me.ParentMap.MapShapesDrawer.DrawMapShape(peOBJ_DRAWER_SHPTYPE_TEXTBOX, _
        msoTextOrientationHorizontal, dblX, dblY, EffectiveFontSize * cdblLINE_SPACING_COEF, EffectiveFontSize * cdblLINE_SPACING_COEF)
    With oShape
        .Name = sName
        .TextFrame2.MarginLeft = 0
        .TextFrame2.MarginRight = 0
        .TextFrame2.MarginTop = 0
        .TextFrame2.MarginBottom = 0
        .TextFrame2.AutoSize = msoAutoSizeShapeToFitText
        .TextFrame2.WordWrap = msoFalse
        With .TextFrame2.TextRange
            .Text = sText
            .Font.Size = EffectiveFontSize
        End With
        .Line.Visible = msoFalse
        .Fill.Visible = msoFalse
    End With
    Set DrawKeyText = oShape

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShape.DrawKeyText", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Draws a piece of a leader : a horizontal or vertical hairline between two points
'-- Prerequisites : the two points share their Y (horizontal) or their X (vertical)
'-- Invoked       : Me>DrawBubbleSizeKey
'-- Args          : dblX1, dblY1 - one end
'                   dblX2, dblY2 - the other end
'                   sName        - the shape name
'-- Returns       : the drawn piece
'-- N.B           : a thin filled rectangle, as the class bar's pivot marker : the shapes drawer has no
'                   line kind, and a legend is made of autoshapes only
'----------------------------------------------------------
Private Function DrawLeader( _
    ByVal dblX1 As Double, _
    ByVal dblY1 As Double, _
    ByVal dblX2 As Double, _
    ByVal dblY2 As Double, _
    ByVal sName As String) As Shape

    On Error GoTo ErrH:

Dim oShape As Shape

    If dblY1 = dblY2 Then
        Set oShape = Me.ParentMap.MapShapesDrawer.DrawMapShape(peOBJ_DRAWER_SHPTYPE_AUTOSHAPE, msoShapeRectangle, _
                         IIf(dblX1 < dblX2, dblX1, dblX2), dblY1 - cdblLEADER_W / 2, Abs(dblX2 - dblX1), cdblLEADER_W)
    ElseIf dblX1 = dblX2 Then
        Set oShape = Me.ParentMap.MapShapesDrawer.DrawMapShape(peOBJ_DRAWER_SHPTYPE_AUTOSHAPE, msoShapeRectangle, _
                         dblX1 - cdblLEADER_W / 2, IIf(dblY1 < dblY2, dblY1, dblY2), cdblLEADER_W, Abs(dblY2 - dblY1))
    Else
        Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxLegendShape.DrawLeader", _
                  "A leader piece is horizontal or vertical : " & sName
    End If
    With oShape
        .Name = sName
        .Fill.ForeColor.RGB = clLEADER_CLR
        .Line.Visible = msoFalse
    End With
    Set DrawLeader = oShape

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShape.DrawLeader", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The box around named shapes of the map sheet
'-- Prerequisites : asNames names existing sheet shapes
'-- Invoked       : Me>AppendColorKey, >BuildLegendOnSheet, >FrameAndGroupLegend
'-- Args          : asNames  - the shape names
'                   dblLeft, dblTop, dblRight, dblBottom - [out] the box
'----------------------------------------------------------
Private Sub GetShapesBounds( _
    ByRef asNames() As String, _
    ByRef dblLeft As Double, _
    ByRef dblTop As Double, _
    ByRef dblRight As Double, _
    ByRef dblBottom As Double)

    On Error GoTo ErrH:

Dim oShape  As Shape
Dim i       As Long

    dblLeft = 1E+30: dblTop = 1E+30: dblRight = -1E+30: dblBottom = -1E+30
    For i = LBound(asNames) To UBound(asNames)
        Set oShape = Me.ParentMap.MapSheet.Shapes(asNames(i))
        If oShape.Left < dblLeft Then dblLeft = oShape.Left
        If oShape.top < dblTop Then dblTop = oShape.top
        If oShape.Left + oShape.Width > dblRight Then dblRight = oShape.Left + oShape.Width
        If oShape.top + oShape.Height > dblBottom Then dblBottom = oShape.top + oShape.Height
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShape.GetShapesBounds", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Draws a colors scale as one bar of contiguous blocks, one per class, each label
'                   centred under its block (horizontal) or beside it (vertical) ; the title left, and
'                   the pivot of fixed intervals as a marker on the bar and a note by the title
'-- Prerequisites : Me>Orientation is set ; the legend zone is laid out (mxLegendShapes>GetLegendZoneRectangle)
'-- Invoked       : Me>BuildLegendOnSheet
'-- Args          : sTitle         - the title, empty for none
'                   asLabels       - one label per class
'                   alSwatchColors - one color per class
'                   lPivotAfter    - the 0-based block after which the pivot sits, -1 for none
'                   sPivotNote     - the pivot note, empty for none
'-- Returns       : the names of the shapes drawn, for Me>FrameAndGroupLegend
'-- N.B           : the blocks are sized on what the labels measure once drawn, never on an estimate.
'                   Horizontal : when the bar is wider than its zone, the labels shrink
'                   (cdblBAR_FONT_FLOOR at least), on top of the layout's shrink (Me>EffectiveFontSize)
'----------------------------------------------------------
Private Function DrawClassBar( _
    ByVal sTitle As String, _
    ByRef asLabels() As String, _
    ByVal alSwatchColors As Variant, _
    ByVal lPivotAfter As Long, _
    ByVal sPivotNote As String) As String()

    On Error GoTo ErrH:

Dim aoLabels()      As Shape
Dim asNames()       As String
Dim oTitle          As Shape, oNote As Shape, oShape As Shape
Dim dblFont         As Double
Dim dblBarCoef      As Double                   'horizontal : the labels shrunk so that the bar fits its zone
Dim dblMaxW         As Double, dblMaxH As Double
Dim dblBlockW       As Double, dblBlockH As Double
Dim dblBarW         As Double, dblBarH As Double
Dim dblY0           As Double, dblX As Double, dblY As Double
Dim dblZoneTop      As Double, dblZoneLeft As Double
Dim dblZoneWidth    As Double, dblZoneHeight As Double
Dim dblAvailable    As Double, dblTitleRight As Double
Dim bVertical       As Boolean
Dim lCount          As Long, lName As Long
Dim i               As Long

    lCount = UBound(alSwatchColors) - LBound(alSwatchColors) + 1
    bVertical = (Me.Orientation = peOBJ_LGDSHP_ORIENTN_VERTICAL)
    dblFont = EffectiveFontSize
    ReDim aoLabels(0 To lCount - 1)
    ReDim asNames(0 To 2 * lCount + 3)          'title, note, outline, pivot, then a block and a label per class

'---- The labels first : they size the blocks
    For i = 0 To lCount - 1
        Set aoLabels(i) = DrawBarText(asLabels(LBound(asLabels) + i), dblFont, Me.InstanceUID & csSFX_LABEL & i)
        If aoLabels(i).Width > dblMaxW Then dblMaxW = aoLabels(i).Width
        If aoLabels(i).Height > dblMaxH Then dblMaxH = aoLabels(i).Height
    Next i

'---- Horizontal : the bar fits its zone - the labels shrink until it does, down to the floor
    If Not bVertical Then
        Me.Parent.GetLegendZoneRectangle dblZoneTop, dblZoneLeft, dblZoneWidth, dblZoneHeight
        dblAvailable = dblZoneWidth - 2 * cdblFRAME_PAD - lCount * 2 * cdblBAR_LABEL_PAD
        If dblAvailable > 0 And lCount * dblMaxW > dblAvailable Then
            dblBarCoef = dblAvailable / (lCount * dblMaxW)
            If EffectiveFontSize * dblBarCoef < cdblBAR_FONT_FLOOR Then dblBarCoef = cdblBAR_FONT_FLOOR / EffectiveFontSize
            dblFont = EffectiveFontSize * dblBarCoef
            dblMaxW = 0: dblMaxH = 0
            For i = 0 To lCount - 1
                aoLabels(i).TextFrame2.TextRange.Font.Size = dblFont
                If aoLabels(i).Width > dblMaxW Then dblMaxW = aoLabels(i).Width
                If aoLabels(i).Height > dblMaxH Then dblMaxH = aoLabels(i).Height
            Next i
        End If
    End If

'---- Title, left ; the pivot note beside it (horizontal) or under it (vertical)
    If Len(sTitle) > 0 Then
        Set oTitle = DrawLegendTitle(sTitle, 0)
        With oTitle
            .TextFrame2.TextRange.Font.Size = dblFont
            .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignLeft
            .Left = 0
            .top = 0
        End With
        asNames(lName) = oTitle.Name: lName = lName + 1
        dblY0 = oTitle.Height
        dblTitleRight = oTitle.Width
    End If
    If Len(sPivotNote) > 0 Then
        Set oNote = DrawBarText(sPivotNote, dblFont, Me.InstanceUID & csSFX_NOTE)
        asNames(lName) = oNote.Name: lName = lName + 1
        If bVertical Then
            oNote.Left = 0
            oNote.top = dblY0
            dblY0 = dblY0 + oNote.Height
        Else
            oNote.top = 0
        End If
    End If
    If dblY0 > 0 Then dblY0 = dblY0 + cdblTITLE_GAP

'---- The blocks : contiguous, a thin rule between two - the frame shows through it
    If bVertical Then
        dblBlockW = dblFont * cdblBAR_VBLOCK_COEF
        dblBlockH = dblMaxH
        dblBarW = dblBlockW
        dblBarH = lCount * dblBlockH
    Else
        dblBlockW = dblMaxW + 2 * cdblBAR_LABEL_PAD
        dblBlockH = dblFont * cdblBAR_HEIGHT_COEF
        dblBarW = lCount * dblBlockW
        dblBarH = dblBlockH
    End If

    For i = 0 To lCount - 1
        If bVertical Then
            dblX = 0
            dblY = dblY0 + i * dblBlockH
            Set oShape = DrawLegendSwatch(msoShapeRectangle, alSwatchColors(LBound(alSwatchColors) + i), _
                dblX, dblY + cdblBAR_GAP / 2, dblBlockW, dblBlockH - cdblBAR_GAP, _
                Me.InstanceUID & csSFX_SWATCH & i, msoFalse, 0, 0)
            aoLabels(i).Left = dblBlockW + 2 * cdblGUTTER
            aoLabels(i).top = dblY + (dblBlockH - aoLabels(i).Height) / 2
        Else
            dblX = i * dblBlockW
            dblY = dblY0
            Set oShape = DrawLegendSwatch(msoShapeRectangle, alSwatchColors(LBound(alSwatchColors) + i), _
                dblX + cdblBAR_GAP / 2, dblY, dblBlockW - cdblBAR_GAP, dblBlockH, _
                Me.InstanceUID & csSFX_SWATCH & i, msoFalse, 0, 0)
            aoLabels(i).Left = dblX + (dblBlockW - aoLabels(i).Width) / 2
            aoLabels(i).top = dblY + dblBlockH + cdblGUTTER
        End If
        asNames(lName) = oShape.Name: lName = lName + 1
        asNames(lName) = aoLabels(i).Name: lName = lName + 1
    Next i

'---- An outline, so that the lightest class still reads on a white page
    Set oShape = Me.ParentMap.MapShapesDrawer.DrawMapShape( _
                    peOBJ_DRAWER_SHPTYPE_AUTOSHAPE, msoShapeRectangle, 0, dblY0, dblBarW, dblBarH)
    With oShape
        .Fill.Visible = msoFalse
        .Line.ForeColor.RGB = clBAR_OUTLINE_CLR
        .Line.Weight = cdblSWATCH_LINE_DFLT_W
        .Name = Me.InstanceUID & csSFX_OUTLINE
    End With
    asNames(lName) = oShape.Name: lName = lName + 1

'---- The pivot : a dark rule across the bar, where the two sides meet
    If lPivotAfter >= 0 And lPivotAfter < lCount - 1 Then
        If bVertical Then
            Set oShape = Me.ParentMap.MapShapesDrawer.DrawMapShape(peOBJ_DRAWER_SHPTYPE_AUTOSHAPE, msoShapeRectangle, _
                -cdblBAR_PIVOT_OVERHANG, dblY0 + (lPivotAfter + 1) * dblBlockH - cdblBAR_PIVOT_W / 2, _
                dblBarW + 2 * cdblBAR_PIVOT_OVERHANG, cdblBAR_PIVOT_W)
        Else
            Set oShape = Me.ParentMap.MapShapesDrawer.DrawMapShape(peOBJ_DRAWER_SHPTYPE_AUTOSHAPE, msoShapeRectangle, _
                (lPivotAfter + 1) * dblBlockW - cdblBAR_PIVOT_W / 2, dblY0 - cdblBAR_PIVOT_OVERHANG, _
                cdblBAR_PIVOT_W, dblBarH + 2 * cdblBAR_PIVOT_OVERHANG)
        End If
        With oShape
            .Fill.ForeColor.RGB = clBAR_PIVOT_CLR
            .Line.Visible = msoFalse
            .Name = Me.InstanceUID & csSFX_PIVOT
        End With
        asNames(lName) = oShape.Name: lName = lName + 1
    End If

'---- Horizontal : the note ends where the bar ends, never over the title
    If Not oNote Is Nothing And Not bVertical Then
        If dblBarW > dblTitleRight + cdblBAR_NOTE_GAP + oNote.Width Then
            oNote.Left = dblBarW - oNote.Width
        Else
            oNote.Left = dblTitleRight + cdblBAR_NOTE_GAP
        End If
    End If

    ReDim Preserve asNames(0 To lName - 1)
    DrawClassBar = asNames

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShape.DrawClassBar", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Draws one autosized, frameless text of a class bar - a label or the pivot note
'-- Prerequisites : none
'-- Invoked       : Me>DrawClassBar
'-- Args          : sText   - the text
'                   dblFont - its size
'                   sName   - the shape name
'-- Returns       : the drawn text shape, at the sheet origin : the caller places it
'----------------------------------------------------------
Private Function DrawBarText(ByVal sText As String, ByVal dblFont As Double, ByVal sName As String) As Shape

    On Error GoTo ErrH:

Dim oShape As Shape

    Set oShape = Me.ParentMap.MapShapesDrawer.DrawMapShape(peOBJ_DRAWER_SHPTYPE_TEXTBOX, _
        msoTextOrientationHorizontal, 0, 0, dblFont * 4, dblFont * cdblLINE_SPACING_COEF)
    With oShape
        .Name = sName
        .TextFrame2.AutoSize = msoAutoSizeShapeToFitText
        .TextFrame2.WordWrap = msoFalse
        With .TextFrame2.TextRange
            .Text = sText
            .Font.Size = dblFont
        End With
        .Line.Visible = msoFalse
        .Fill.Visible = msoFalse
    End With
    Set DrawBarText = oShape

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShape.DrawBarText", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Knows whether the legend is a class bar - set by a rebuild, or read back from the
'                   drawn shapes
'-- Prerequisites : none
'-- Invoked       : Me>SetFrameWidth
'-- N.B           : a legend read back from the sheet is not rebuilt (mxLegendShapes>Layout skips while
'                   loading) : the bar is recognised by its outline
'----------------------------------------------------------
Private Sub EnsureBarState()

    On Error GoTo ErrH:

Dim oChild          As Shape

    If cbBarStateKnown Then Exit Sub
    cbBarStateKnown = True
    cpIsClassBar = False

    If Me.BuiltInShapeObj Is Nothing Then Exit Sub
    If Me.BuiltInShapeObj.Type <> msoGroup Then Exit Sub

    For Each oChild In Me.BuiltInShapeObj.GroupItems
        If oChild.Name = Me.InstanceUID & csSFX_OUTLINE Then
            cpIsClassBar = True
            Exit For
        End If
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShape.EnsureBarState", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The size a legend's texts are drawn at : the base size times the layout's shrink
'-- Prerequisites : none
'-- Invoked       : Me>AppendColorKey, >BuildLegendOnSheet, >DrawClassBar, >DrawKeyText, >DrawLegendTitle
'-- Returns       : the size, in points ; the base size while the shrink is unknown (0)
'-- N.B           : the layout redraws the legend at this size rather than shrinking its texts, so the
'                   geometry - swatches, circles, bars, leaders - follows the text
'----------------------------------------------------------
Private Function EffectiveFontSize() As Double

    If cpFontCoef > 0 Then
        EffectiveFontSize = Me.FontSize * cpFontCoef
    Else
        EffectiveFontSize = Me.FontSize
    End If

End Function

'----------------------------------------------------------
'-- Purpose       : Renders one legend swatch as a native Excel autoshape, fill and outline as
'                   the caller resolved them
'-- Prerequisites : the outline comes from the sample, read once by the caller : reading it here
'                   would cost one COM read per class of the scale
'-- Invoked       : Me>AppendColorKey, >BuildLegendOnSheet, >DrawBarSizeKey, >DrawBubbleSizeKey,
'                   >DrawClassBar
'-- Args          : eMsoSwatch          - MsoAutoShapeType (rect/oval/cube/pie/donut/...)
'                   lColor              - fill color (RGB Long)
'                   dblX, dblY          - top-left of the bounding box
'                   dblWidth, dblHeight - box dims (already scaled by the caller)
'                   sName               - shape name
'                   msoLineVis          - outline visibility of the sample
'                   lLineColor          - outline color of the sample
'                   dblLineWeight       - outline weight of the sample
'                   sglFillTransparency - fill transparency (0 = opaque, the default) : the one of
'                                         the shape the swatch stands for (a label's, for example)
'-- Returns       : the created Shape
'----------------------------------------------------------
Private Function DrawLegendSwatch( _
    ByVal eMsoSwatch As MsoAutoShapeType, _
    ByVal lColor As Long, _
    ByVal dblX As Double, ByVal dblY As Double, _
    ByVal dblWidth As Double, ByVal dblHeight As Double, _
    ByVal sName As String, _
    ByVal msoLineVis As MsoTriState, _
    ByVal lLineColor As Long, _
    ByVal dblLineWeight As Double, _
    Optional ByVal sglFillTransparency As Single = 0) As Shape

    On Error GoTo ErrH:

Dim oShape As Shape

    Set oShape = Me.ParentMap.MapShapesDrawer.DrawMapShape( _
                        peOBJ_DRAWER_SHPTYPE_AUTOSHAPE, eMsoSwatch, dblX, dblY, dblWidth, dblHeight)
    oShape.Fill.ForeColor.RGB = lColor
    If sglFillTransparency <> 0 Then oShape.Fill.Transparency = sglFillTransparency
    oShape.Line.Visible = msoLineVis
    If msoLineVis = msoTrue Then
        oShape.Line.ForeColor.RGB = lLineColor
        oShape.Line.Weight = dblLineWeight
    End If
    oShape.Name = sName
    Set DrawLegendSwatch = oShape

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShape.DrawLegendSwatch", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Draws the rounded background frame around all children,
'                   flat-groups them into the legend GroupShape (named Me>InstanceUID) and caches its geometry.
'-- Prerequisites : asChildNames lists existing sheet shapes ; Me>InstanceUID set
'-- Invoked       : Me>BuildLegendOnSheet
'-- Args          : asChildNames - [in/out] child shape names ; grown by one (the frame)
'----------------------------------------------------------
Private Sub FrameAndGroupLegend(ByRef asChildNames() As String)

    On Error GoTo ErrH:

Dim oBg     As Shape
Dim oGroup  As Shape
Dim dblMinL As Double, dblMinT As Double, dblMaxR As Double, dblMaxB As Double

    GetShapesBounds asChildNames, dblMinL, dblMinT, dblMaxR, dblMaxB

    Set oBg = Me.ParentMap.MapShapesDrawer.DrawMapShape( _
                peOBJ_DRAWER_SHPTYPE_AUTOSHAPE, msoShapeRoundedRectangle, _
                dblMinL - cdblFRAME_PAD, dblMinT - cdblFRAME_PAD, _
                (dblMaxR - dblMinL) + 2 * cdblFRAME_PAD, (dblMaxB - dblMinT) + 2 * cdblFRAME_PAD)
    oBg.Fill.ForeColor.RGB = RGB(250, 250, 250)
    oBg.Line.ForeColor.RGB = RGB(210, 210, 210)
    oBg.Name = Me.InstanceUID & csSFX_FRAME
    oBg.ZOrder msoSendToBack

    ReDim Preserve asChildNames(LBound(asChildNames) To UBound(asChildNames) + 1)
    asChildNames(UBound(asChildNames)) = oBg.Name
    Set oGroup = Me.ParentMap.MapSheet.Shapes.Range(asChildNames).Group
    oGroup.Name = Me.InstanceUID
    oGroup.Placement = xlFreeFloating
    Set Me.BuiltInShapeObj = oGroup

    cpWidth = oGroup.Width
    cpHeight = oGroup.Height
    cpTop = oGroup.top
    cpLeft = oGroup.Left

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShape.FrameAndGroupLegend", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Draws the bold legend title textbox, centred over dblWidth
'-- Invoked       : Me>BuildLegendOnSheet, >DrawClassBar
'-- Args          : sTitle   - title text
'                   dblWidth - width to centre the title over
'-- Returns       : the drawn title shape
'----------------------------------------------------------
Private Function DrawLegendTitle(ByVal sTitle As String, ByVal dblWidth As Double) As Shape

    On Error GoTo ErrH:

Dim oTitleTb As Shape

    Set oTitleTb = Me.ParentMap.MapShapesDrawer.DrawMapShape(peOBJ_DRAWER_SHPTYPE_TEXTBOX, _
        msoTextOrientationHorizontal, 0, 0, dblWidth, EffectiveFontSize * cdblLINE_SPACING_COEF)
    With oTitleTb
        .Name = Me.InstanceUID & csSFX_TITLE
        .TextFrame2.AutoSize = msoAutoSizeShapeToFitText
        .TextFrame2.WordWrap = msoFalse
        With .TextFrame2.TextRange
            .Text = sTitle
            .Font.Size = EffectiveFontSize
            .Font.Bold = msoTrue
            .ParagraphFormat.Alignment = msoAlignCenter
        End With
        .Line.Visible = msoFalse
        .Fill.Visible = msoFalse
        .Left = (dblWidth - .Width) / 2
    End With
    Set DrawLegendTitle = oTitleTb

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShape.DrawLegendTitle", Err.Description, Erl
End Function

'----------------------------------------------------------
'-- Purpose       : Resizes the frame rectangle ('*_bg' child) to a target width, keeping the block content centered inside it
'-- Prerequisites : Me.BuiltInShapeObj is a valid msoGroup holding a '*_bg' child
'-- Invoked       : mxLegendShapes>Layout
'-- Args          : dblW - target frame width (points)
'----------------------------------------------------------
Public Sub SetFrameWidth(ByVal dblW As Double)

    On Error GoTo ErrH:

Dim oBg         As Shape
Dim oItem       As Shape
Dim asNames()   As String
Dim dblMinL     As Double, dblMaxR As Double
Dim dblContentC As Double
Dim i           As Long

    If Me.BuiltInShapeObj Is Nothing Then Exit Sub
    If Me.BuiltInShapeObj.Type <> msoGroup Then Exit Sub
    EnsureBarState

'---- Captures child names, then ungroups (top-level geometry is reliable, group items are not)
    ReDim asNames(0 To Me.BuiltInShapeObj.GroupItems.Count - 1)
    i = 0
    For Each oItem In Me.BuiltInShapeObj.GroupItems
        asNames(i) = oItem.Name
        i = i + 1
    Next
    Me.BuiltInShapeObj.Left = dblW
    Me.BuiltInShapeObj.Ungroup

'---- Measures the content bounding box on swatches + labels only.
'     The title is excluded : it was centered on an estimated width, so it can stick out
'     and skew (dblMinL/dblMaxR) -> the frame would follow that skew. A class bar's title is
'     placed, not estimated : it counts, the frame must hold it
    dblMinL = 1E+30: dblMaxR = -1E+30
    For i = 0 To UBound(asNames)
        If Not Me.MapIDsHandler.HasIDSuffix(asNames(i), csSFX_FRAME) _
          And (cpIsClassBar Or Not Me.MapIDsHandler.HasIDSuffix(asNames(i), csSFX_TITLE)) Then
            With Me.ParentMap.MapSheet.Shapes(asNames(i))
                If .Left < dblMinL Then dblMinL = .Left
                If .Left + .Width > dblMaxR Then dblMaxR = .Left + .Width
            End With
        End If
    Next
    dblContentC = (dblMinL + dblMaxR) / 2

'---- Recenters the title on the true content center (it was placed on the estimated width) ;
'     a class bar's stays left, over its first block
    If Not cpIsClassBar Then
        On Error Resume Next
        With Me.ParentMap.MapSheet.Shapes(Me.InstanceUID & csSFX_TITLE)
            .Left = dblContentC - .Width / 2
        End With
        On Error GoTo ErrH:
    End If

'---- Resizes the frame to the target width, centered on the content (absolute, no drift)
    Set oBg = Me.ParentMap.MapSheet.Shapes(Me.InstanceUID & csSFX_FRAME)
    oBg.Width = dblW
    oBg.Left = dblContentC - dblW / 2

'---- Regroups into the legend shape
    Set Me.BuiltInShapeObj = Me.ParentMap.MapSheet.Shapes.Range(asNames).Group
    Me.BuiltInShapeObj.Name = Me.InstanceUID
    Me.BuiltInShapeObj.Placement = xlFreeFloating

'---- Refreshes cached geometry ; Width stays the drawn width, the frame is widened on the sheet only
    cpLeft = Me.BuiltInShapeObj.Left

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShape.SetFrameWidth", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()

    #If mxDEBUG Then
    plLegendShapeInstances = plLegendShapeInstances + 1
    #End If

    Set ciMapShape = New mxMapShape 'N.B: mxMapShapeText is initialized at mxMapShape initialization

    '-- Defaults
    cpLegendType = peOBJ_MTYPES_LGDTYPE_CLASSBOUNDS
    cpOrientation = peOBJ_LGDSHP_ORIENTN_VERTICAL
    cpFontSize = 10
    cpDigitsCount = -1
    cpIsNumberFormatInPercent = False
    cpGroupText = peOBJ_LGDSHP_GRPTEXT_BOTH

End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plLegendShapeInstances = plLegendShapeInstances - 1
    #End If
End Sub


