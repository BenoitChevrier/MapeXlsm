VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxLegendShapes"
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
'*********************************************************************************

'------------------------------------------------------------------------------
'
' Class name    :   mxLegendShapes
' Hierarchy     :   ThisWorkbook > mxMaps > mxMap > mxLegendShapes
' Purpose       :   Collection of mxLegendShape objects.
'                   Builds, persists, positions and shrinks legends bound to the map's representations
' Depends on    :   mxLegendShape, mxMap, mxMapIDsHandler, mxSectorShapes,
'                   mxDataShapeTypes, gpcTable, fmodErrorsFunctions
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Public  Enum peOBJ_LGDSHP_ORIENTNS                                                    : legend orientation (vertical / horizontal), propagated by Layout
' Public  Enum peOBJ_LGDSHP_ZNPOSTNS                                                    : legend zone position (left / right / top / bottom) per map
' Public  Enum peOBJ_LGDSHP_GRPTEXTS                                                    : what a group-level legend writes on its lines : values, groups or both
' Public  Enum peOBJ_LGDSHP_SIZEKEYS                                                    : the size key a graduated legend draws : none, bubbles or bars
'--------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' Count                                 Long                                Read-Only   : legend items count
' NewEnum                               IUnknown                            Read-Only   : enumerator for For Each (hidden member)
' Item                                  mxLegendShape                       Read-Only   : by index or InstanceUID (default member)
' Parent                                mxMap                               Read-Write  : write-once ; parent map
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' === Lifecycle ===
' Public  UpdateAllLegendTypes          ()                                              : syncs every legend type (add + refresh + delete)
' Public  UpdateOneLegendType           (ByVal eLgdType As peOBJ_MTYPES_LGDTYPES)       : syncs one legend type
' Public  AddLegendShape                (ByVal eType As peOBJ_MTYPES_LGDTYPES, _
'                                        ByVal eExlType As peIDS_MAPOBJ_EXLTYPES, _
'                                        ByVal sSourceLevel As String, _
'                                        ByVal mxSrcDshpType As mxDataShapeType, _
'                                        Optional ByVal sToken As String = "")          : builds, registers and draws one legend item
' Private DrawLegend                    (ByVal mxLgndShp As mxLegendShape)              : computes inputs then draws one legend
' Private RedrawLegend                  (ByVal mxLgndShp As mxLegendShape)              : re-renders one existing item in place
' Public  RefreshItem                   (ByVal sUID As String)                          : re-renders one item after one of its own properties changed (title override), re-layouts, saves
' Public  RefreshItemsOfType            (ByVal sTypeUID As String)                      : re-renders every item bound to a DataShapeType after something the items read changed
' Public  IsUnifiedLegend               (ByVal sTypeUID As String) As Boolean           : True when the type runs one graduated legend for the whole chart
' Public  SetGraduatedScope             (ByVal sTypeUID As String, _
'                                        ByVal bUnified As Boolean)                     : switches a type between per-data and unified graduated legends
' Public  DeleteAllLegendShapes         ()                                              : removes every item (collection and sheet)
' Public  DeleteOrphanItems             ()                                              : removes every item whose source type or series token is gone
' Private Delete                        (ByVal sUID As String)                          : removes one item (collection and sheet)
' Public  Clear                         ()                                              : empties the collection
' Private ReleaseLegendShape            (ByVal mxLgndShp As mxLegendShape)              : breaks one item's reference cycles
'
' === Persistence ===
' Public  SaveTableLegends              ()                                              : persists the legends to the backup block
' Public  LoadTableLegends              ()                                              : rebuilds the legends from the backup at load
'
' === Layout ===
' Public  OnZonePositionChanged         ()                                              : re-layouts and saves after a zone-position change
' Public  SetItemVisible                (ByVal mxLgndShp As mxLegendShape, _
'                                        ByVal bVisible As Boolean)                     : shows or hides an item ; shown again, it goes last among the shown ones
' Public  MoveAmongVisible              (ByVal mxLgndShp As mxLegendShape, _
'                                        ByVal iSteps As Long)                          : moves a shown item among the shown ones, hidden ones ignored
' Public  VisibleRank                   (ByVal mxLgndShp As mxLegendShape) As Long      : rank among the shown items, 1 at the top ; 0 when hidden
' Public  VisibleCount                  () As Long                                      : number of shown items
' Private Layout                        ()                                              : positions items, propagates orientation, shrinks fonts
' Private UpdateItemsForLegendType      (ByVal eLgdType As peOBJ_MTYPES_LGDTYPES)       : computes then reconciles items of a type
' Private ComputeItemsForLegendType     (ByVal eLgdType As peOBJ_MTYPES_LGDTYPES) _
'                                                                         As Collection : expected items for a type
' Private ReconcileLegendItems          (ByVal eLgdType As peOBJ_MTYPES_LGDTYPES, _
'                                        ByVal cExpected As Collection)                 : adds / deletes to match the expected set
'
' === Private helpers / Rendering inputs (per LegendType) ===
' Private ComputeClassBoundsInputs      (ByVal mxLgndShp As mxLegendShape, _
'                                        ByRef alColors() As Long, _
'                                        ByRef asLabels() As String, _
'                                        ByRef sTitle As String, _
'                                        ByRef bClassBar As Boolean, _
'                                        ByRef lPivotAfter As Long, _
'                                        ByRef sPivotNote As String)                    : fills colors-scale legend inputs (method-aware), bar or squares
' Private ComputeCompositionInputs      (ByVal mxDShpType As mxDataShapeType, _
'                                        ByVal mxRefDShape As Variant, _
'                                        ByRef alColors() As Long, _
'                                        ByRef asLabels() As String, _
'                                        ByRef sTitle As String)                        : fills chart-composition legend inputs
' Private ComputeGraduatedInputs        (ByVal mxDShpType As mxDataShapeType, _
'                                        ByVal mxRefDShape As Variant, _
'                                        ByVal sToken As String, _
'                                        ByRef adValues() As Double, _
'                                        ByRef asLabels() As String, _
'                                        ByRef lColor As Long, _
'                                        ByRef sTitle As String)                        : fills graduated-symbol legend inputs
' Private ComputeGraduatedUnifiedInputs (ByVal mxDShpType As mxDataShapeType, _
'                                        ByVal mxRefDShape As Variant, _
'                                        ByRef adValues() As Double, _
'                                        ByRef asLabels() As String, _
'                                        ByRef lColor As Long, _
'                                        ByRef alKeyColors() As Long, _
'                                        ByRef asKeyLabels() As String, _
'                                        ByRef sTitle As String)                        : fills the unified graduated legend inputs : size key + color key
' Private NiceSamples                   (ByVal dblMax As Double) As Double()            : three round samples for a size key, under the max
' Private SampleDigits                  (ByRef adValues() As Double) As Integer         : the decimals the smallest sample needs
' Private ReadSizeKeyGeometry           (ByVal mxRefDShape As Variant, ByVal sToken As String, _
'                                        ByRef eSizeKey As peOBJ_LGDSHP_SIZEKEYS, _
'                                        ByRef dblUnit As Double, ByRef dblBase As Double, _
'                                        ByRef dblBarWidth As Double, _
'                                        ByRef msoFillVis As MsoTriState, _
'                                        ByRef msoLineVis As MsoTriState, _
'                                        ByRef lLineClr As Long, _
'                                        ByRef dblLineW As Double)                      : what a size key needs, read on the map's chart
' Private BubbleScaleOf                 (ByVal oSer As Series) As Double                : a drawn bubble's diameter per square root of value
' Private Column3DUnit                  (ByVal mxRefDShape As Variant) As Double        : a 3D column chart's height per unit of value, from two drawn bars
' Private ScanColumns3D                 (ByVal oCht As Chart, ByRef bHasFirst As Boolean, _
'                                        ByRef dblFirstValue As Double, _
'                                        ByRef dblFirstHeight As Double, _
'                                        ByRef dblUnit As Double) As Boolean            : scans a chart's 3D bars for that slope
' Private ComputeCategoricalInputs      (ByVal mxDShpType As mxDataShapeType, _
'                                        ByVal mxRefDShape As Object, _
'                                        ByVal sLevel As String, _
'                                        ByRef alColors() As Long, _
'                                        ByRef asglTransparencies() As Single, _
'                                        ByRef asLabels() As String, _
'                                        ByRef sTitle As String)                        : fills categorical legend inputs : one swatch per data (standalone) or the level (sector)
' Private ComputeGeocodedInputs         (ByRef alColors() As Long, _
'                                        ByRef asLabels() As String, _
'                                        ByRef sTitle As String)                        : fills geocoded legend inputs
' Private ComputeGroupInputs            (ByVal iSctrsLayerNbr As Integer, _
'                                        ByRef alColors() As Long, _
'                                        ByRef asLabels() As String, _
'                                        ByRef sTitle As String)                        : fills the groups-key legend inputs (qualitative group level)
' Private AppendGroupsToClassLabels     (ByVal iSctrsLayerNbr As Integer, _
'                                        ByRef alColors() As Long, _
'                                        ByRef asLabels() As String)                    : names each class's groups (classified group level)
' Private ListGroupsByClass             (ByVal iSctrsLayerNbr As Integer, _
'                                        ByRef alColors() As Long, _
'                                        ByRef asLabels() As String)                    : one line per group, in its class color (classified group level)
' Private GroupCalcCaption              (ByVal sTokenID As String) As String            : how a token's group values are computed : the mode, the level it reads, the weight
' Private GroupLegendTitle              (ByVal iSctrsLayerNbr As Integer) As String     : the title of a group-level legend : the data, then how groups are computed
' Private LevelTitle                    (ByVal sLvl As String) As String                : the title of a level, "Level n" when the map knows none
'
' === Private helpers / Collection bookkeeping ===
' Public  GetLegendZoneRectangle        (ByRef dblTop As Double, _
'                                        ByRef dblLeft As Double, _
'                                        ByRef dblWidth As Double, _
'                                        ByRef dblHeight As Double)                     : computes the legend zone rectangle
' Private SortVisibleItemsByOrder       (ByRef avSorted() As mxLegendShape, _
'                                        ByRef lVisibleCount As Long)                   : sorts visible items by their order
' Private CompactOrders                 ()                                              : renumbers OrderInZone as 1..Count, order preserved
' Private OrientationForZonePosition    (ByVal ePos As peOBJ_LGDSHP_ZNPOSTNS) _
'                                                              As peOBJ_LGDSHP_ORIENTNS : orientation implied by a zone position
'
' === Private helpers / Formatting / detection ===
' Private AutomaticDigits               (ByVal iSctrsLayerNbr As Integer, _
'                                        ByVal sLvl As String, _
'                                        ByVal bPercent As Boolean) As Integer          : the decimals the bounds of a colors scale need
' Private FormatClassBoundLabel         (ByVal sLvl As String, _
'                                        ByVal iSctrsLayerNbr As Integer, _
'                                        ByVal iBandIdx As Integer, _
'                                        ByVal iColorsCount As Integer, _
'                                        ByVal eDiscretizationType As peFCT_UFFRMT_DSCRETZN_OPTIONS, _
'                                        ByVal iDigits As Integer, _
'                                        ByVal bPercent As Boolean, _
'                                        ByVal bMarkPivot As Boolean) As String         : formats one band label : bounds, and the rule for sigma bands
' Private FormatBoundLabel              (ByVal iSctrsLayerNbr As Integer, _
'                                        ByVal sLvl As String, _
'                                        ByVal iBoundNumber As Integer, _
'                                        ByVal eDiscretizationType As peFCT_UFFRMT_DSCRETZN_OPTIONS, _
'                                        ByVal iDigits As Integer, _
'                                        ByVal bPercent As Boolean, _
'                                        ByVal bMarkPivot As Boolean) As String         : formats one bound, flags the pivot of fixed intervals when asked
' Private SigmaLabel                    (ByVal dblOffset As Double) As String           : the mean label at 0, else a signed multiple of sigma
' Private FormatBound                   (ByVal dblValue As Double, _
'                                        ByVal iDigits As Integer, _
'                                        ByVal bPercent As Boolean) As String           : formats a numeric bound
' Private FindRepresentativeDShape      (ByVal mxDShpType As mxDataShapeType, _
'                                        Optional ByVal sLvl As String = vbNullString, _
'                                        Optional ByVal sTokenID As String = vbNullString) _
'                                                                            As Variant : a drawn data shape of the type, at that level and of that data if asked (or Nothing)
' Private GetDrawnLevels                (ByVal mxDShpType As mxDataShapeType) _
'                                                                      As gpcDictionary : the levels where the type has drawn instances
' Private SampleSectorShape             (ByVal mxLgndShp As mxLegendShape) As Shape     : a sector shape of the item's level and layer
' Private EnumerateColoredLevelLayers   () As Collection                                : the level|layer composites from SettingsForColoring
' Private LegendTypeFromBuiltInShapeType(ByVal v As Variant) As peOBJ_MTYPES_LGDTYPES   : maps a built-in shape type to a legend type
' Private LegendTypeToMapExlType        (ByVal eLgdType As peOBJ_MTYPES_LGDTYPES) _
'                                                              As peIDS_MAPOBJ_EXLTYPES : maps a legend type to a map exl type
'
' === Private helpers / Rebuild / serial ===
' Private GetNextSerial                 (ByVal eType As peOBJ_MTYPES_LGDTYPES) _
'                                                                            As Integer : next free serial for a type
' Public  FindBySource                  (ByVal sTypeUID As String, _
'                                        ByVal sToken As String, _
'                                        ByVal sLevel As String) As Collection          : the items a control addresses (level / token / chart scope)
' Public  LegendTypeOfDataShapeType     (ByVal sTypeUID As String) _
'                                                              As peOBJ_MTYPES_LGDTYPES : the legend type a DataShapeType is represented by
' Private GetText                       (ByVal sStringID As String, _
'                                       Optional ByVal sLang As String = "") As String  : wrapper over MapsLocalizer.GetText
'
'--------------------------------------


Option Explicit

'----- Class instance variable
Private ciLegendShapes                  As Collection

'----- Class properties variables
Private cpParent                        As mxMap
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler

'----- Class variables
Private cbOverflowWarned                As Boolean
Private coBackupTable                   As gpcTable    'the backup table read at load, rewritten at every save (gpcTable>ToSheet clears its former block)

'----- Class constants
Private Const cdblZONE_GUTTER           As Double = 14          ' points between successive legend items in the zone
Private Const cdblFONTSIZE_FLOOR        As Double = 6           ' minimum readable font size for shrink
Private Const ciDEFAULT_FONTSIZE        As Long = 10
Private Const ciDIGITS_AUTOMATIC        As Integer = -1         ' digits computed from the bounds, until the user sets a count
Private Const ciDIGITS_MAX              As Integer = 6
Private Const cdblMAP_TO_ZONE_MARGIN    As Double = 12
Private Const csGEOCODED_MARKER         As String = "GEOCODED"  ' sentinel : geocoded legend has no SourceDataShapeType


'----------------------------------------------------------
' Public enumerations
'----------------------------------------------------------

Public Enum peOBJ_LGDSHP_ORIENTNS
    peOBJ_LGDSHP_ORIENTN_VERTICAL = 1
    peOBJ_LGDSHP_ORIENTN_HORIZONTAL
End Enum

Public Enum peOBJ_LGDSHP_ZNPOSTNS
    peOBJ_LGDSHP_ZNPOSTN_LEFT = 1
    peOBJ_LGDSHP_ZNPOSTN_RIGHT
    peOBJ_LGDSHP_ZNPOSTN_TOP
    peOBJ_LGDSHP_ZNPOSTN_BOTTOM
End Enum

'-- What a classified group-level legend writes on its lines (a qualitative one lists its groups anyway)
Public Enum peOBJ_LGDSHP_GRPTEXTS
    peOBJ_LGDSHP_GRPTEXT_BOTH = 1       'each class's bounds, then the groups it holds - the default
    peOBJ_LGDSHP_GRPTEXT_VALUES         'the class bounds alone, as a sector level shows them
    peOBJ_LGDSHP_GRPTEXT_NAMES          'one line per group, in its class color
End Enum

'-- The size key of a graduated legend, drawn to the map's scale (mxLegendShape>BuildLegendOnSheet)
Public Enum peOBJ_LGDSHP_SIZEKEYS
    peOBJ_LGDSHP_SIZEKEY_NONE = 0       'no size key : the other legend modes
    peOBJ_LGDSHP_SIZEKEY_BUBBLES        'nested circles
    peOBJ_LGDSHP_SIZEKEY_BARS           'bars side by side
End Enum


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get Count() As Long
    Count = ciLegendShapes.Count
End Property

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
   Set NewEnum = ciLegendShapes.[_NewEnum]
End Property

Public Property Get Item(ByVal vIndexOrInstanceUID As Variant) As mxLegendShape
Attribute Item.VB_UserMemId = 0
   Set Item = ciLegendShapes.Item(vIndexOrInstanceUID)
End Property

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(mxParent As mxMap)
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


'--------------------------
' Lifecycle
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Synchronises every legend type with the map (add missing,
'                   refresh existing, delete orphans), re-layouts, then persists.
'-- Invoked       : mxDataShapes>ModifyDataShapes, >ModifyDataShapesChartType ;
'                   mxMap>InitDShpTypesDataDShapes, >RelabelMap, >UpdateDTypesAndDShapes ;
'                   mxMap>ApplyDataToMap
'----------------------------------------------------------
Public Sub UpdateAllLegendTypes()

    On Error GoTo ErrH:

    Dim i As Long
    For i = peOBJ_MTYPES_LGDTYPE_CLASSBOUNDS To peOBJ_MTYPES_LGDTYPE_GEOCODED
        UpdateItemsForLegendType i
    Next i
    Layout
    SaveTableLegends

    mmodCustomRibbon.InvalidateLegendControls
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.UpdateAllLegendTypes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Synchronises a single legend type (add / refresh / delete),
'                   re-layouts, then persists.
'-- Invoked       : Me>SetGraduatedScope ; mxDataChart>RescaleChartsPlotArea ;
'                   mxDataShapesFormatter>SetDShapesSize ; mxGeoCodedShapes>DeleteAllObjects,
'                   >DrawAllGCShapes ; mxMapColoring>ApplyColoring, >UnColorSectorShapes ;
'                   mxUfCtrlEventsHFormatting2>FillVis
'-- Args          : eLgdType - legend type to synchronise
'----------------------------------------------------------
Public Sub UpdateOneLegendType(ByVal eLgdType As peOBJ_MTYPES_LGDTYPES)

    On Error GoTo ErrH:

    UpdateItemsForLegendType eLgdType
    Layout
    SaveTableLegends
    
    mmodCustomRibbon.InvalidateLegendControls
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.UpdateOneLegendType", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Unified build entry. Instantiates a new mxLegendShape, sets
'                   identifiers + source props + default formatting, registers
'                   it, and renders it via the in-place pipeline.
'-- Prerequisites : ParentMap.MapLayout.LegendZonePosition is set.
'                   For non-colors-scale types, the referenced DataShapeType exists and has at least one drawn instance.
'-- Invoked       : Me>ReconcileLegendItems, >SetGraduatedScope
'-- Args          : eType         - legend type
'                   eExlType      - EXLTYPES suffix (peColor/peChart/peShape/peLabel)
'                   sSourceLevel  - level identifier of the source
'                   mxSrcDshpType - source DataShapeType
'                   sToken        - optional source token (series)
'----------------------------------------------------------
Public Sub AddLegendShape( _
    ByVal eType As peOBJ_MTYPES_LGDTYPES, _
    ByVal eExlType As peIDS_MAPOBJ_EXLTYPES, _
    ByVal sSourceLevel As String, _
    ByVal mxSrcDshpType As mxDataShapeType, _
    Optional ByVal sToken As String = "")
    
    On Error GoTo ErrH:

Dim mxLgndShp   As mxLegendShape
Dim sUID        As String

    sUID = Me.MapIDsHandler.MakeLegendShapeID(eExlType, GetNextSerial(eType))

'---- Instantiate + set model properties
    Set mxLgndShp = New mxLegendShape
    With mxLgndShp
        Set .Parent = Me
        Set .ParentMap = Me.ParentMap
        Set .MapShapeText.Parent = mxLgndShp
        Set .MapShapeText.ParentMap = Me.ParentMap
        .InstanceUID = sUID
        .ShapeUID = sUID
        .LayerID = Me.MapIDsHandler.GetIDLayerID(sUID)
        .Level = Me.MapIDsHandler.GetLvlFromID(sUID)
        .LegendType = eType
        .SourceLevel = sSourceLevel
        Set .SourceDataShapeType = mxSrcDshpType
        .SourceToken = sToken
        .OrderInZone = Me.Count + 1
        .Orientation = OrientationForZonePosition(.ParentMap.MapLayout.LegendZonePosition)
        .FontSize = ciDEFAULT_FONTSIZE
        .DigitsCount = ciDIGITS_AUTOMATIC
        .IsNumberFormatInPercent = False
    End With

'---- Register in collection before rendering so 'DrawLegend' can find the item if needed
    ciLegendShapes.Add mxLgndShp, mxLgndShp.InstanceUID

'---- Render via the unified pipeline (dispatch on LegendType)
    DrawLegend mxLgndShp

'---- Shape-touching defaults (now that BuiltInShapeObj exists)
    mxLgndShp.Visible = True
    mxLgndShp.Placement = xlFreeFloating

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.AddLegendShape", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Computes the render inputs for an existing mxLegendShape
'                   (dispatched on Me.LegendType, reading Me.Source* properties),
'                   then calls BuildLegendOnSheet on the same instance.
'-- Prerequisites : mxLgndShp has its LegendType + Source* properties set.
'                   For ChartSeries/Proportional/Categorical, the referenced
'                   DataShapeType must still exist in ParentMap.DataShapeTypes
'                   and have at least one drawn mxDataShape instance.
'-- Invoked       : Me>AddLegendShape, >Layout, >RedrawLegend
'-- Args          : mxLgndShp - the legend to (re)render
'-- N.B           : a graduated legend is a size key drawn to the map's scale, read on its chart
'                   (Me>ReadSizeKeyGeometry) ; a composition legend is a list of swatches, in the order of
'                   the parts
'----------------------------------------------------------
Private Sub DrawLegend(ByVal mxLgndShp As mxLegendShape)

    On Error GoTo ErrH:

Dim oSampleShape            As Shape
Dim mxDShpType              As mxDataShapeType
Dim alColors()              As Long
Dim asLabels()              As String
Dim alKeyColors()           As Long     ' unified graduated : the color key, one per data...
Dim asKeyLabels()           As String   ' ...and its labels
Dim adValues()              As Double   ' graduated : descending sample values
Dim asglTransparencies()    As Single   ' categorical : the swatches' fill transparencies
Dim vSwatchTransparencies   As Variant  ' ...handed to the render ; Empty = opaque swatches
Dim mxRefDShape             As Variant  'mxDataShape
Dim sTitle                  As String
Dim eMsoSwatch              As MsoAutoShapeType
Dim eKeySwatch              As MsoAutoShapeType  ' unified graduated : a dot for bubbles, a square for bars
Dim msoKeyFillVis           As MsoTriState
Dim msoKeyLineVis           As MsoTriState
Dim sPivotNote              As String   ' class bar : the note naming the pivot
Dim lPivotAfter             As Long     ' class bar : the block after which the pivot sits
Dim lColor                  As Long     ' graduated : the symbols' fill
Dim lKeyLineClr             As Long
Dim dblUnit                 As Double   ' graduated : the map's scale (Me>ReadSizeKeyGeometry)
Dim dblBase                 As Double
Dim dblBarWidth             As Double
Dim dblKeyLineW             As Double
Dim dblSwatchScale          As Double
Dim bColorKey              As Boolean
Dim bClassBar               As Boolean  ' colors scale of a sector level : one bar of blocks
Dim eSizeKey                As peOBJ_LGDSHP_SIZEKEYS

    dblSwatchScale = 1
    lPivotAfter = -1

'---- Computes inputs & picks swatch according to LegendType
    Select Case mxLgndShp.LegendType

        Case peOBJ_MTYPES_LGDTYPE_GEOCODED

            ComputeGeocodedInputs alColors, asLabels, sTitle
            eMsoSwatch = msoShapeOval
            Set oSampleShape = Me.ParentMap.GeocodedShapes.Item(1).BuiltInShapeObj

        Case peOBJ_MTYPES_LGDTYPE_CLASSBOUNDS

            ComputeClassBoundsInputs mxLgndShp, alColors, asLabels, sTitle, bClassBar, lPivotAfter, sPivotNote
            eMsoSwatch = msoShapeRectangle
            Set oSampleShape = SampleSectorShape(mxLgndShp)

        Case peOBJ_MTYPES_LGDTYPE_GRADUATED, peOBJ_MTYPES_LGDTYPE_COMPOSITION, _
             peOBJ_MTYPES_LGDTYPE_SERIESKEY, peOBJ_MTYPES_LGDTYPE_DISTRIBUTION, peOBJ_MTYPES_LGDTYPE_CATEGORICAL

        '-- Looks up the source DataShapeType and a representative drawn instance
            Set mxDShpType = Me.ParentMap.DataShapeTypes(mxLgndShp.SourceDataShapeType.InstanceUID)
            '-- a categorical item describes one level : its vignette must inherit that level's styling
            If mxLgndShp.LegendType = peOBJ_MTYPES_LGDTYPE_CATEGORICAL Then
                Set mxRefDShape = FindRepresentativeDShape(mxDShpType, mxLgndShp.SourceLevel)
            Else
                Set mxRefDShape = FindRepresentativeDShape(mxDShpType)
            End If

            Select Case mxLgndShp.LegendType

                Case peOBJ_MTYPES_LGDTYPE_GRADUATED
                    ReadSizeKeyGeometry mxRefDShape, mxLgndShp.SourceToken, eSizeKey, dblUnit, dblBase, dblBarWidth, _
                                        msoKeyFillVis, msoKeyLineVis, lKeyLineClr, dblKeyLineW
                    If Len(mxLgndShp.SourceToken) = 0 Then
                        ComputeGraduatedUnifiedInputs mxDShpType, mxRefDShape, adValues, asLabels, lColor, _
                                                      alKeyColors, asKeyLabels, sTitle
                        bColorKey = True
                        If eSizeKey = peOBJ_LGDSHP_SIZEKEY_BUBBLES Then
                            eKeySwatch = msoShapeOval
                        Else
                            eKeySwatch = msoShapeRectangle
                        End If
                    Else
                        ComputeGraduatedInputs mxDShpType, mxRefDShape, mxLgndShp.SourceToken, _
                                               adValues, asLabels, lColor, sTitle
                    End If

                Case peOBJ_MTYPES_LGDTYPE_COMPOSITION
                    '-- a list of round swatches, in the order of the parts
                    ComputeCompositionInputs mxDShpType, mxRefDShape, alColors, asLabels, sTitle
                    eMsoSwatch = msoShapeOval

                Case peOBJ_MTYPES_LGDTYPE_SERIESKEY
                    'TOIMPROVE(feat.)(line/radar) : ComputeSeriesKeyInputs + a drawn line/radar key ===

                Case peOBJ_MTYPES_LGDTYPE_DISTRIBUTION
                    'TOIMPROVE(feat.)(box & whisker) : ComputeDistributionInputs + bespoke box swatch ===

                Case peOBJ_MTYPES_LGDTYPE_CATEGORICAL
                    ComputeCategoricalInputs mxDShpType, mxRefDShape, mxLgndShp.SourceLevel, alColors, asglTransparencies, asLabels, sTitle
                    vSwatchTransparencies = asglTransparencies
                    eMsoSwatch = mxRefDShape.BuiltInShapeObj.AutoShapeType   '-- inherit the real label shape (callout)
                    Set oSampleShape = mxRefDShape.BuiltInShapeObj           '-- and its outline
                    dblSwatchScale = 1

            End Select

    End Select

'---- Apply user's title override if set
    If Len(mxLgndShp.TitleOverride) > 0 Then sTitle = mxLgndShp.TitleOverride

'---- Render
    If eSizeKey <> peOBJ_LGDSHP_SIZEKEY_NONE And bColorKey Then
        mxLgndShp.BuildLegendOnSheet sTitle, asLabels, eSizeKey:=eSizeKey, adValues:=adValues, lColor:=lColor, _
                                     dblUnit:=dblUnit, dblBase:=dblBase, dblBarWidth:=dblBarWidth, _
                                     msoKeyFillVis:=msoKeyFillVis, msoKeyLineVis:=msoKeyLineVis, _
                                     lKeyLineClr:=lKeyLineClr, dblKeyLineW:=dblKeyLineW, _
                                     avKeyColors:=alKeyColors, avKeyLabels:=asKeyLabels, eKeySwatch:=eKeySwatch
    ElseIf eSizeKey <> peOBJ_LGDSHP_SIZEKEY_NONE Then
        mxLgndShp.BuildLegendOnSheet sTitle, asLabels, eSizeKey:=eSizeKey, adValues:=adValues, lColor:=lColor, _
                                     dblUnit:=dblUnit, dblBase:=dblBase, dblBarWidth:=dblBarWidth, _
                                     msoKeyFillVis:=msoKeyFillVis, msoKeyLineVis:=msoKeyLineVis, _
                                     lKeyLineClr:=lKeyLineClr, dblKeyLineW:=dblKeyLineW
    Else
        mxLgndShp.BuildLegendOnSheet sTitle, asLabels, eMsoSwatch:=eMsoSwatch, _
                                     alSwatchColors:=alColors, dblSwatchScale:=dblSwatchScale, _
                                     oSampleShape:=oSampleShape, _
                                     bClassBar:=bClassBar, lPivotAfter:=lPivotAfter, sPivotNote:=sPivotNote, _
                                     vSwatchTransparencies:=vSwatchTransparencies
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.DrawLegend", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Re-renders one existing item in place : drops its GroupShape, draws it again
'                   from the model, restores its visibility (a re-render is born visible)
'-- Prerequisites : mxLgndShp is registered and has a live GroupShape
'-- Invoked       : Me>Layout, >ReconcileLegendItems, >RefreshItem, >RefreshItemsOfType
'-- Args          : mxLgndShp - the item to re-render
'----------------------------------------------------------
Private Sub RedrawLegend(ByVal mxLgndShp As mxLegendShape)

    On Error GoTo ErrH:

Dim bWasVisible As Boolean

    bWasVisible = mxLgndShp.Visible
    Me.ParentMap.MapFormatter.DeleteShape mxLgndShp.InstanceUID
    Set mxLgndShp.BuiltInShapeObj = Nothing
    DrawLegend mxLgndShp
    mxLgndShp.Visible = bWasVisible

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.RedrawLegend", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Re-renders one item after one of its own properties changed (title override ;
'                   later digits, percent, font size), re-layouts and persists. Cheaper than
'                   UpdateOneLegendType, which reconciles the whole type
'-- Prerequisites : sUID is a registered item (fail-loud otherwise)
'-- Invoked       : mxUfCtrlEventsHFormatting2>LgdTitl, >PushLegendNumberFormat
'-- Args          : sUID - InstanceUID of the item
'----------------------------------------------------------
Public Sub RefreshItem(ByVal sUID As String)

    On Error GoTo ErrH:

    RedrawLegend ciLegendShapes(sUID)
    Me.ParentMap.MapShapes.Update
    Layout
    SaveTableLegends

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.RefreshItem", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Re-renders every item bound to a DataShapeType after something the items read
'                   changed on the map (series color, labels format, chart size or scale, group
'                   values), then re-layouts and persists. The legend follows the map, it never
'                   recomputes : redrawing is the refresh
'-- Prerequisites : none - nothing to do when no item is bound to the type
'-- Invoked       : mxUfCtrlEventsHFormatting2>RefreshLegendsOfControl
'-- Args          : sTypeUID - the DataShapeType InstanceUID
'----------------------------------------------------------
Public Sub RefreshItemsOfType(ByVal sTypeUID As String)

    On Error GoTo ErrH:

Dim mxLeg   As mxLegendShape
Dim bFound  As Boolean

    For Each mxLeg In ciLegendShapes
        If Not mxLeg.SourceDataShapeType Is Nothing Then
            If mxLeg.SourceDataShapeType.InstanceUID = sTypeUID Then
                RedrawLegend mxLeg
                bFound = True
            End If
        End If
    Next
    If Not bFound Then Exit Sub

    Me.ParentMap.MapShapes.Update
    Layout
    SaveTableLegends

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.RefreshItemsOfType", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : True when the type runs one graduated legend for the whole chart : the mode
'                   is carried by the item itself (a GRADUATED item without token)
'-- Prerequisites : none
'-- Invoked       : Me>ComputeItemsForLegendType, >SetGraduatedScope ;
'                   mxUfCtrlEventsHFormatting2>SyncLegendControls
'-- Args          : sTypeUID - the DataShapeType InstanceUID
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function IsUnifiedLegend(ByVal sTypeUID As String) As Boolean

    On Error GoTo ErrH:

Dim mxLeg As mxLegendShape

    For Each mxLeg In ciLegendShapes
        If mxLeg.LegendType = peOBJ_MTYPES_LGDTYPE_GRADUATED Then
            If Not mxLeg.SourceDataShapeType Is Nothing Then
                If mxLeg.SourceDataShapeType.InstanceUID = sTypeUID And Len(mxLeg.SourceToken) = 0 Then
                    IsUnifiedLegend = True
                    Exit Function
                End If
            End If
        End If
    Next

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.IsUnifiedLegend", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Switches a graduated type between one legend per data and one legend for the
'                   whole chart : drops the type's graduated items whatever their scope, then
'                   creates the other scope. No-op when the type already runs the asked scope
'-- Prerequisites : sTypeUID exists in ParentMap.DataShapeTypes
'-- Invoked       : mxUfCtrlEventsHFormatting2>LgdUniq
'-- Args          : sTypeUID - the DataShapeType InstanceUID
'                   bUnified - True for one legend for the whole chart
'----------------------------------------------------------
Public Sub SetGraduatedScope(ByVal sTypeUID As String, ByVal bUnified As Boolean)

    On Error GoTo ErrH:

Dim mxDShpType  As mxDataShapeType
Dim mxRefDShape As Variant           'mxDataShape
Dim i           As Long
Dim eType       As peOBJ_MTYPES_LGDTYPES

    eType = peOBJ_MTYPES_LGDTYPE_GRADUATED

    If IsUnifiedLegend(sTypeUID) = bUnified Then Exit Sub

'---- Drops the type's graduated items, whatever their scope (backwards : Delete shrinks the collection)
    For i = Me.Count To 1 Step -1
        With Me.Item(i)
            If .LegendType = eType Then
                If Not .SourceDataShapeType Is Nothing Then
                    If .SourceDataShapeType.InstanceUID = sTypeUID Then Delete .InstanceUID
                End If
            End If
        End With
    Next

'---- Creates the other scope
    If bUnified Then
        Set mxDShpType = Me.ParentMap.DataShapeTypes(sTypeUID)
        Set mxRefDShape = FindRepresentativeDShape(mxDShpType)
        If mxRefDShape Is Nothing Then Exit Sub      'nothing drawn : no legend in either scope
        AddLegendShape eType, LegendTypeToMapExlType(eType), mxRefDShape.Level, mxDShpType, ""
        Me.ParentMap.MapShapes.Update
        Layout
        SaveTableLegends
        mmodCustomRibbon.InvalidateLegendControls
    Else
        UpdateOneLegendType eType                    'the per-data items come back through the reconcile
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.SetGraduatedScope", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Deletes every legend shape, on the sheet and in the collection
'-- Prerequisites : none
'-- Invoked       : mxMap>RollbackDShpTypesDataDShapes
'-- Args          : none
'-- N.B           : iterates backwards - Delete removes the item from ciLegendShapes as it goes
'----------------------------------------------------------
Public Sub DeleteAllLegendShapes()

    On Error GoTo ErrH:

Dim i As Long

    For i = Me.Count To 1 Step -1
        Delete Me.Item(i).InstanceUID
    Next i

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.DeleteAllLegendShapes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Deletes, on the sheet and in the collection, every legend whose source the map no
'                   longer has : a type gone from Map>DataShapeTypes, or a series token gone from its type
'-- Prerequisites : Map>DataShapeTypes is the set of the new data choice
'-- Invoked       : mxDataShapes>ModifyDataShapes
'-- Args          : none
'-- N.B           : nothing is redrawn : Me>UpdateAllLegendTypes recreates the legends of the new types
'                   and saves the table. Until then an orphan makes every Me>Layout raise, as
'                   Me>DrawLegend reads its source type first
'-- N.B           : the UIDs are read first, then deleted, as Me>Delete changes the collection being
'                   walked. A geocoded legend has no source type, and is never an orphan here
'----------------------------------------------------------
Public Sub DeleteOrphanItems()

    On Error GoTo ErrH:

Dim mxLgndShp   As mxLegendShape
Dim cOrphans    As Collection
Dim vUID        As Variant
Dim sTypeUID    As String
Dim sToken      As String

    Set cOrphans = New Collection

    With Me.ParentMap.DataShapeTypes
        For Each mxLgndShp In ciLegendShapes
            If Not mxLgndShp.SourceDataShapeType Is Nothing Then
                sTypeUID = mxLgndShp.SourceDataShapeType.InstanceUID
                sToken = mxLgndShp.SourceToken
                If Not .Exists(sTypeUID) Then
                    cOrphans.Add mxLgndShp.InstanceUID
                ElseIf Len(sToken) > 0 Then
                    If Not .DataShapeTypeTokenTypeIDs.Exists(sToken) Then
                        cOrphans.Add mxLgndShp.InstanceUID
                    ElseIf .DataShapeTypeTokenTypeIDs(sToken) <> sTypeUID Then
                        cOrphans.Add mxLgndShp.InstanceUID
                    End If
                End If
            End If
        Next mxLgndShp
    End With

    If cOrphans.Count = 0 Then Exit Sub

    For Each vUID In cOrphans
        Delete CStr(vUID)
    Next vUID
    CompactOrders

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.DeleteOrphanItems", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Removes one legend item from the collection and from the sheet.
'-- Invoked       : Me>DeleteAllLegendShapes, >DeleteOrphanItems, >ReconcileLegendItems, >SetGraduatedScope
'-- Args          : sUID - InstanceUID of the legend item to remove
'----------------------------------------------------------
Private Sub Delete(ByVal sUID As String)

    On Error GoTo ErrH:

Dim mxLgndShp As mxLegendShape

    'Deletes shape from map
    Me.ParentMap.MapFormatter.DeleteShape sUID
    'Breaks the item's cycles before dropping it : remove alone leaves the shape <-> text
    'island alive, and it holds ParentMap - one orphan would pin the whole map
    On Error Resume Next
    Set mxLgndShp = ciLegendShapes(sUID)
    On Error GoTo ErrH:
    ReleaseLegendShape mxLgndShp                'no-op when the UID is unknown
    'Removes LegendShape from collection
    On Error Resume Next
    ciLegendShapes.Remove sUID
    On Error GoTo ErrH:

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.Delete", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Empties the collection. The instance stays usable
'-- Prerequisites : none
'-- Invoked       : mxMap>ReleaseMap
'-- Args          : none
'----------------------------------------------------------
Public Sub Clear()

    On Error GoTo ErrH:

Dim mxLgdShp As mxLegendShape

    For Each mxLgdShp In ciLegendShapes
        ReleaseLegendShape mxLgdShp
    Next
    Set ciLegendShapes = New Collection

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.Clear", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Breaks every reference cycle held by one legend item, so that dropping
'                   it from the collection actually destroys it
'-- Prerequisites : none - a Nothing argument is a no-op
'-- Invoked       : Me>Clear, >Delete
'-- Args          : mxLgndShp - the legend item to release
'-- N.B           : Single point of truth for the per-item teardown
'----------------------------------------------------------
Private Sub ReleaseLegendShape(ByVal mxLgndShp As mxLegendShape)

    On Error GoTo ErrH:

    If mxLgndShp Is Nothing Then Exit Sub

    If Not mxLgndShp.MapShapeText Is Nothing Then
        Set mxLgndShp.MapShapeText.Parent = Nothing         'shape <-> text cycle
        Set mxLgndShp.MapShapeText.ParentMap = Nothing
    End If
    Set mxLgndShp.Parent = Nothing
    Set mxLgndShp.ParentMap = Nothing

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.ReleaseLegendShape", Err.Description, Erl

End Sub

'--------------------------
' Persistence
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Persists the legends (source keys, visibility, order,
'                   formatting, title overrides) to the map's backup block.
'-- Invoked       : Me>OnZonePositionChanged, >RefreshItem, >RefreshItemsOfType, >SetGraduatedScope,
'                   >UpdateAllLegendTypes, >UpdateOneLegendType
'----------------------------------------------------------
Public Sub SaveTableLegends()

    On Error GoTo ErrH:

Dim gpcTbl      As gpcTable
Dim mxLgndShp   As mxLegendShape
Dim avLists()   As Variant
Dim i           As Long

    If Me.ParentMap.LoadingInProgress Then Exit Sub
    '-- N.B: no exit on Count = 0 : a map left without legends must clear its former block, or it is
    '   read back at the next load ; mxMapBackupSheet>SaveTableLegends clears an empty table

    '-- List names, order must match ceRNG_BACKUP_COL_LEGENDS_* order (see ceRNG_BACKUP_COL in mxMapBackupSheet)
    avLists = Array("SourceToken", "SourceLevel", "SourceDshpTypeUID", _
                    "Visible", "OrderInZone", _
                    "FontSize", "DigitsCount", "IsNumberFormatInPercent", _
                    "TitleOverride", "GroupText")

    '-- The table read at load is the one rewritten : it knows the block it read, which gpcTable>ToSheet
    '   clears before writing. With a new table, the rows of a longer former block would stay on the sheet and
    '   be read back at the next load
    If coBackupTable Is Nothing Then Set coBackupTable = New gpcTable Else coBackupTable.Clear
    Set gpcTbl = coBackupTable
    With gpcTbl
        For i = LBound(avLists) To UBound(avLists): .AddNewList avLists(i): Next

        For Each mxLgndShp In ciLegendShapes
            .AddToList "SourceToken", mxLgndShp.InstanceUID, mxLgndShp.SourceToken
            .AddToList "SourceLevel", mxLgndShp.InstanceUID, mxLgndShp.SourceLevel
            If mxLgndShp.LegendType = peOBJ_MTYPES_LGDTYPE_GEOCODED Then
                .AddToList "SourceDshpTypeUID", mxLgndShp.InstanceUID, csGEOCODED_MARKER
            Else
                .AddToList "SourceDshpTypeUID", mxLgndShp.InstanceUID, mxLgndShp.SourceDataShapeType.InstanceUID
            End If
            .AddToList "Visible", mxLgndShp.InstanceUID, mxLgndShp.Visible
            .AddToList "OrderInZone", mxLgndShp.InstanceUID, mxLgndShp.OrderInZone
            .AddToList "FontSize", mxLgndShp.InstanceUID, mxLgndShp.FontSize
            .AddToList "DigitsCount", mxLgndShp.InstanceUID, mxLgndShp.DigitsCount
            .AddToList "IsNumberFormatInPercent", mxLgndShp.InstanceUID, mxLgndShp.IsNumberFormatInPercent
            .AddToList "TitleOverride", mxLgndShp.InstanceUID, mxLgndShp.TitleOverride
            .AddToList "GroupText", mxLgndShp.InstanceUID, mxLgndShp.GroupText
        Next
    End With

    Me.ParentMap.MapBackupSheet.SaveTableLegends gpcTbl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.SaveTableLegends", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Rebuilds the mxLegendShape collection at load time, one item per row of the backup
'                   block. The shape is found on the map sheet by its name (= InstanceUID) ; a row without
'                   a shape is skipped. A source type that no longer exists raises
'-- Prerequisites : Me.ParentMap.MapSheet hosts the persisted LGND_* shapes ; the block exists on the
'                   backup sheet
'-- Invoked       : mxMaps>LoadMap
'----------------------------------------------------------
Public Sub LoadTableLegends()

    On Error GoTo ErrH:

Dim gpcTbl          As gpcTable
Dim mxLgndShp       As mxLegendShape
Dim oShape          As Shape
Dim vRowKey         As Variant
Dim sUID            As String
Dim sLoadedSrcUID   As String

    Set gpcTbl = Me.ParentMap.MapBackupSheet.LoadTableLegends
    Set coBackupTable = gpcTbl          'kept : the next save rewrites this very table, and so clears its block
    If gpcTbl Is Nothing Then Exit Sub
    If gpcTbl.RowsHeaders.Count = 0 Then Exit Sub

    For Each vRowKey In gpcTbl.RowsHeaders
        sUID = CStr(vRowKey)

    '-- Finds built-in legend shape
        Set oShape = Nothing
        On Error Resume Next
        Set oShape = Me.ParentMap.MapSheet.Shapes(sUID)
        On Error GoTo ErrH:
        If oShape Is Nothing Then GoTo NextRow 'orphan metadata without Shape

    '-- Creates the legend shape instance and wires shape and metadata
        Set mxLgndShp = New mxLegendShape
        
        With mxLgndShp
            Set .Parent = Me
            Set .ParentMap = Me.ParentMap
            Set .MapShapeText.Parent = mxLgndShp
            Set .MapShapeText.ParentMap = Me.ParentMap
            Set .BuiltInShapeObj = oShape
            .InstanceUID = sUID
            .ShapeUID = sUID
            .LayerID = Me.MapIDsHandler.GetIDLayerID(sUID)
            .Level = Me.MapIDsHandler.GetLvlFromID(sUID)

        '- Geometry cached from the wrapped shape
            .Width = oShape.Width
            .Height = oShape.Height
            .top = oShape.top
            .Left = oShape.Left

        '- Metadata from persisted values
            .SourceToken = gpcTbl("SourceToken", sUID)
            .SourceLevel = gpcTbl("SourceLevel", sUID)
            ' SourceDataShapeType and LegendType
            sLoadedSrcUID = CStr(gpcTbl("SourceDshpTypeUID", sUID))
            If sLoadedSrcUID = csGEOCODED_MARKER Then
                .LegendType = peOBJ_MTYPES_LGDTYPE_GEOCODED     '-- geocoded : no SourceDataShapeType
            ElseIf Len(sLoadedSrcUID) > 0 Then
                Set .SourceDataShapeType = Me.ParentMap.DataShapeTypes(sLoadedSrcUID)
                .LegendType = LegendTypeFromBuiltInShapeType(.SourceDataShapeType.BuiltInShapeType)
            End If
            .Visible = (oShape.Visible = msoTrue)
            .OrderInZone = gpcTbl("OrderInZone", sUID)
            .FontSize = gpcTbl("FontSize", sUID)
            .DigitsCount = gpcTbl("DigitsCount", sUID)
            .IsNumberFormatInPercent = gpcTbl("IsNumberFormatInPercent", sUID)
            .TitleOverride = gpcTbl("TitleOverride", sUID)
            .GroupText = gpcTbl("GroupText", sUID)
            .Placement = xlFreeFloating
        End With

        ciLegendShapes.Add mxLgndShp, sUID

NextRow:
        Set mxLgndShp = Nothing
        Set oShape = Nothing
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.LoadTableLegends", Err.Description, Erl

End Sub


'--------------------------
' Layout
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Re-layouts the legends and persists after the legend zone
'                   position changed.
'-- Invoked       : mmodCustomRibbon>RCbMapLayoutPaperSize, >RCbMapLayoutLegendRelayout,
'                   >RCbMapLayoutOrientation ; mxMapLayout>LegendZonePosition ;
'                   mxUfCtrlEventsHFormatting2>LgdOrdr, >LgdRlyt, >LgndVis
'----------------------------------------------------------
Public Sub OnZonePositionChanged()
    
    On Error GoTo ErrH:
        
    Layout
    SaveTableLegends
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.OnZonePositionChanged", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Shows or hides a legend item. An item shown again goes last among the shown ones,
'                   whatever its former rank
'-- Prerequisites : mxLgndShp is registered
'-- Invoked       : mxUfCtrlEventsHFormatting2>LgndVis, >ShpVisb_Click
'-- Args          : mxLgndShp - the item
'                   bVisible  - its new visibility
'-- N.B           : no re-layout here : a caller changes several items, then calls
'                   OnZonePositionChanged once. Never used at reload, where the backup's order stands
'----------------------------------------------------------
Public Sub SetItemVisible(ByVal mxLgndShp As mxLegendShape, ByVal bVisible As Boolean)

    On Error GoTo ErrH:

Dim mxOther     As mxLegendShape
Dim iLast       As Integer

    If bVisible And Not mxLgndShp.Visible Then
        For Each mxOther In ciLegendShapes
            If mxOther.OrderInZone > iLast Then iLast = mxOther.OrderInZone
        Next
        mxLgndShp.OrderInZone = iLast + 1
        CompactOrders
    End If
    mxLgndShp.Visible = bVisible

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.SetItemVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Moves a shown item among the shown ones : it trades its rank with each shown item it
'                   passes, upwards (iSteps < 0) or downwards (iSteps > 0) ; the hidden items are ignored
'-- Prerequisites : mxLgndShp is registered and shown
'-- Invoked       : mxUfCtrlEventsHFormatting2>LgdOrdr
'-- Args          : mxLgndShp - the item
'                   iSteps    - the move, in shown slots (a spin click : -1 or +1)
'-- N.B           : no re-layout here (see SetItemVisible). A move past the first or the last shown
'                   slot stops there
'----------------------------------------------------------
Public Sub MoveAmongVisible(ByVal mxLgndShp As mxLegendShape, ByVal iSteps As Long)

    On Error GoTo ErrH:

Dim avSorted()      As mxLegendShape
Dim mxTmp           As mxLegendShape
Dim lVisibleCount   As Long
Dim lFrom           As Long, lTo As Long
Dim iOrder          As Integer
Dim i               As Long

    SortVisibleItemsByOrder avSorted, lVisibleCount
    lFrom = -1
    For i = 0 To lVisibleCount - 1
        If avSorted(i) Is mxLgndShp Then lFrom = i: Exit For
    Next
    If lFrom = -1 Then _
        Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxLegendShapes.MoveAmongVisible", _
                  "Legend item not shown : " & mxLgndShp.InstanceUID

    lTo = lFrom + iSteps
    If lTo < 0 Then lTo = 0
    If lTo > lVisibleCount - 1 Then lTo = lVisibleCount - 1

    Do While lFrom <> lTo
        i = lFrom + Sgn(lTo - lFrom)
        iOrder = avSorted(i).OrderInZone
        avSorted(i).OrderInZone = avSorted(lFrom).OrderInZone
        avSorted(lFrom).OrderInZone = iOrder
        Set mxTmp = avSorted(i): Set avSorted(i) = avSorted(lFrom): Set avSorted(lFrom) = mxTmp
        lFrom = i
    Loop

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.MoveAmongVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The rank of an item among the shown ones, 1 at the top of the zone
'-- Prerequisites : none
'-- Invoked       : mxUfCtrlEventsHFormatting2>LgdOrdr, >SyncLegendControls
'-- Args          : mxLgndShp - the item
'-- Returns       : the rank ; 0 when the item is hidden
'----------------------------------------------------------
Public Function VisibleRank(ByVal mxLgndShp As mxLegendShape) As Long

    On Error GoTo ErrH:

Dim avSorted()      As mxLegendShape
Dim lVisibleCount   As Long
Dim i               As Long

    SortVisibleItemsByOrder avSorted, lVisibleCount
    For i = 0 To lVisibleCount - 1
        If avSorted(i) Is mxLgndShp Then VisibleRank = i + 1: Exit Function
    Next

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.VisibleRank", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The number of shown items
'-- Prerequisites : none
'-- Invoked       : mxUfCtrlEventsHFormatting2>LgdOrdr, >SetLegendOrderSpinMax, >SyncLegendControls
'-- Args          : none
'-- Returns       : the count
'----------------------------------------------------------
Public Function VisibleCount() As Long

    On Error GoTo ErrH:

Dim mxLgndShp As mxLegendShape

    For Each mxLgndShp In ciLegendShapes
        If mxLgndShp.Visible Then VisibleCount = VisibleCount + 1
    Next

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.VisibleCount", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Positions every visible item in the configured zone,
'                   propagates orientation, applies uniform font shrink if
'                   the natural stack overflows : the items are redrawn at the shrunk size
'                   (mxLegendShape>FontCoef), so that their symbols and labels stay together
'-- Invoked       : Me>OnZonePositionChanged, >RefreshItem, >RefreshItemsOfType, >SetGraduatedScope,
'                   >UpdateAllLegendTypes, >UpdateOneLegendType
'-- N.B           : every path that creates, deletes or redraws a legend shape ends here : on each exit,
'                   even when no legend is left, the shapes watch registry is brought up to date
'                   (mxMapShapesEventsWatch>ResyncLegendShapes). Its next tick would otherwise take the
'                   code's deletions for the user's
'----------------------------------------------------------
Private Sub Layout()

    On Error GoTo ErrH:

Dim avSorted()      As mxLegendShape
Dim mxLgndShp       As mxLegendShape
Dim dblZoneTop      As Double, dblZoneLeft As Double
Dim dblZoneWidth    As Double, dblZoneHeight As Double
Dim dblMapTop       As Double, dblMapLeft As Double
Dim dblMapBottom    As Double, dblMapRight As Double
Dim dblTotalNat     As Double
Dim dblMaxNatW      As Double
Dim dblCoef         As Double
Dim dblMinFontBase  As Double
Dim eOrient         As peOBJ_LGDSHP_ORIENTNS
Dim bIsVertical     As Boolean
Dim lVisibleCount   As Long
Dim i               As Long


    If Me.ParentMap.LoadingInProgress Then Exit Sub     'the load ends with a full StartWatching
    If Me.Count = 0 Then
        Me.ParentMap.MapShapes.MapShapesEventsWatch.ResyncLegendShapes   'the last legends may just have gone
        Exit Sub
    End If
    
    Application.ScreenUpdating = False
    Me.ParentMap.MapShapes.MapShapesEventsWatch.SuspendWatching


    GetLegendZoneRectangle dblZoneTop, dblZoneLeft, dblZoneWidth, dblZoneHeight
    eOrient = OrientationForZonePosition(Me.ParentMap.MapLayout.LegendZonePosition)
    bIsVertical = (eOrient = peOBJ_LGDSHP_ORIENTN_VERTICAL)

    SortVisibleItemsByOrder avSorted, lVisibleCount
    If lVisibleCount = 0 Then
        Me.ParentMap.MapShapes.MapShapesEventsWatch.ResyncLegendShapes
        Me.ParentMap.MapShapes.MapShapesEventsWatch.ResumeWatching
        Application.ScreenUpdating = True
        Exit Sub
    End If

'---- Pass 1 : propagates orientation, re-renders any item whose orientation flipped
    For i = 0 To lVisibleCount - 1
        Set mxLgndShp = avSorted(i)
        If mxLgndShp.Orientation <> eOrient Then
            mxLgndShp.Orientation = eOrient
            '---- Remove the old GroupShape (keep the collection entry)
            Me.ParentMap.MapFormatter.DeleteShape mxLgndShp.InstanceUID
            Set mxLgndShp.BuiltInShapeObj = Nothing
            '---- Re-render via the unified pipeline (handles all LegendTypes)
            DrawLegend mxLgndShp
        End If
    Next
    
'---- Pass 2 : measures natural total and widest block ; resets font to base ; finds smallest base
    dblTotalNat = 0
    dblMaxNatW = 0
    dblMinFontBase = 1000000000#
    For i = 0 To lVisibleCount - 1
        Set mxLgndShp = avSorted(i)
        '-- drawn at the base size ; a legend read back from the sheet has an unknown one (0)
        If mxLgndShp.FontCoef <> 1 Then
            mxLgndShp.FontCoef = 1
            RedrawLegend mxLgndShp
        End If
        If bIsVertical Then
            dblTotalNat = dblTotalNat + mxLgndShp.Height + cdblZONE_GUTTER
        Else
            dblTotalNat = dblTotalNat + mxLgndShp.Width + cdblZONE_GUTTER
        End If
        If mxLgndShp.Width > dblMaxNatW Then dblMaxNatW = mxLgndShp.Width
        If mxLgndShp.FontSize < dblMinFontBase Then dblMinFontBase = mxLgndShp.FontSize
    Next

'---- Pass 2b : a side zone is never narrower than its widest block. A map filling the page width leaves
'     no room, and GetLegendZoneRectangle then returns a negative width : the zone is widened, its
'     map-facing edge kept, and the user's choice is not rewritten. Sheet columns are unlimited sideways,
'     and SetPrintArea measures the drawn shapes, not this rectangle. No such room exists above the map :
'     Pass 5 redirects the top zone
    If bIsVertical And dblMaxNatW > dblZoneWidth Then
        Me.ParentMap.GetDrawnBounds dblMapTop, dblMapLeft, dblMapBottom, dblMapRight
        If Me.ParentMap.MapLayout.LegendZonePosition = peOBJ_LGDSHP_ZNPOSTN_LEFT Then _
            dblZoneLeft = dblMapLeft - cdblMAP_TO_ZONE_MARGIN - dblMaxNatW
        dblZoneWidth = dblMaxNatW
    End If


'---- Pass 3 : uniform font shrink, vertical only (horizontal wraps to rows in Pass 5)
    dblCoef = 1
    If bIsVertical And dblTotalNat > dblZoneHeight And dblZoneHeight > 0 Then
        dblCoef = dblZoneHeight / dblTotalNat
        If dblMinFontBase * dblCoef < cdblFONTSIZE_FLOOR Then
            dblCoef = cdblFONTSIZE_FLOOR / dblMinFontBase
        End If
    End If

'---- Pass 4 : redraws every legend at the shrunk size, so that the symbols follow the texts (none when
'     coef = 1 : Pass 2 drew the base size)
    If dblCoef <> 1 Then
        For i = 0 To lVisibleCount - 1
            avSorted(i).FontCoef = dblCoef
            RedrawLegend avSorted(i)
        Next
    End If
    
'---- Pass 5 : packs legends blocks into up to 2 columns (balanced by height), uniform width per column
    Dim lCols       As Long, lCol As Long, c As Long
    Dim adColH()    As Double, adColX() As Double, adColW() As Double
    Dim alBlkCol()  As Long, adBlkY() As Double
    Dim dblSumW     As Double, dblRun As Double
    Dim dblUsedH    As Double, dblYOff As Double
    Dim ePos        As peOBJ_LGDSHP_ZNPOSTNS

    ePos = Me.ParentMap.MapLayout.LegendZonePosition

'---- 5a : chooses column count ; assign each block to the shortest column, track per-column width
    lCols = 2
    If lVisibleCount < 2 Then lCols = 1
    Do
        ReDim adColH(0 To lCols - 1)
        ReDim adColW(0 To lCols - 1)
        ReDim alBlkCol(0 To lVisibleCount - 1)
        For i = 0 To lVisibleCount - 1
            lCol = 0
            For c = 1 To lCols - 1
                If adColH(c) < adColH(lCol) Then lCol = c
            Next
            alBlkCol(i) = lCol
            adColH(lCol) = adColH(lCol) + avSorted(i).Height + cdblZONE_GUTTER
            If avSorted(i).Width > adColW(lCol) Then adColW(lCol) = avSorted(i).Width
        Next
        dblSumW = 0
        For i = 0 To lCols - 1: dblSumW = dblSumW + adColW(i): Next
        dblSumW = dblSumW + (lCols - 1) * cdblZONE_GUTTER
        If lCols = 1 Or dblSumW <= dblZoneWidth Then Exit Do
        lCols = 1  '-- 2 columns don't fit the zone width -> fall back to 1
    Loop

'---- 5b : applies uniform width per column
    For i = 0 To lVisibleCount - 1
        avSorted(i).SetFrameWidth adColW(alBlkCol(i))
    Next

'---- 5c : column X positions (from the map-facing edge)
    ReDim adColX(0 To lCols - 1)
    dblRun = 0
    For lCol = 0 To lCols - 1
        If ePos = peOBJ_LGDSHP_ZNPOSTN_LEFT Then
            adColX(lCol) = dblZoneLeft + dblZoneWidth - dblRun - adColW(lCol)
        Else
            adColX(lCol) = dblZoneLeft + dblRun
        End If
        dblRun = dblRun + adColW(lCol) + cdblZONE_GUTTER
    Next

'---- 5d : Y within each column + vertical anchor (the top zone bottom-aligns against the map)
    ReDim adColH(0 To lCols - 1)
    ReDim adBlkY(0 To lVisibleCount - 1)
    For i = 0 To lVisibleCount - 1
        lCol = alBlkCol(i)
        adBlkY(i) = adColH(lCol)
        adColH(lCol) = adColH(lCol) + avSorted(i).Height + cdblZONE_GUTTER
    Next
    dblUsedH = 0
    For lCol = 0 To lCols - 1
        If adColH(lCol) - cdblZONE_GUTTER > dblUsedH Then dblUsedH = adColH(lCol) - cdblZONE_GUTTER
    Next
    If ePos = peOBJ_LGDSHP_ZNPOSTN_TOP Then
        dblYOff = dblZoneTop + dblZoneHeight - dblUsedH
    Else
        dblYOff = dblZoneTop
    End If

'---- if top zone can't fit the blocks without biting the map -> fall back below it
    If ePos = peOBJ_LGDSHP_ZNPOSTN_TOP And dblUsedH > dblZoneHeight Then
        Me.ParentMap.GetDrawnBounds dblMapTop, dblMapLeft, dblMapBottom, dblMapRight
        dblYOff = dblMapBottom + cdblMAP_TO_ZONE_MARGIN                   '-- top-align just below the map
        If Not cbOverflowWarned Then
            cbOverflowWarned = True
            '-- the redirection becomes the new state : zone -> bottom + refresh the ribbon dropdown
            Me.ParentMap.MapLayout.SetLegendZonePositionNoRelayout peOBJ_LGDSHP_ZNPOSTN_BOTTOM
            mmodCustomRibbon.InvalidateLegendControls
            MsgBox GetText("MBX_USRWARNG_MSG_TEXT_LEGENDBLOCKSOVERFLOW"), _
                   vbExclamation, GetText("MBX_USRWARNG_MSG_TITL_LEGENDS")
        End If
'---- if legend fits (or a non-top zone is chosen) : re-arm the warning
    Else
        cbOverflowWarned = False
    End If
    
    For i = 0 To lVisibleCount - 1
        Set mxLgndShp = avSorted(i)
        mxLgndShp.Left = adColX(alBlkCol(i))
        mxLgndShp.top = dblYOff + adBlkY(i)
    Next
    
'---- The watch registry follows the legend shapes created, deleted or redrawn (header N.B)
    Me.ParentMap.MapShapes.MapShapesEventsWatch.ResyncLegendShapes
    Me.ParentMap.MapShapes.MapShapesEventsWatch.ResumeWatching

    Application.ScreenUpdating = True

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    Me.ParentMap.MapShapes.MapShapesEventsWatch.ResyncLegendShapes
    Me.ParentMap.MapShapes.MapShapesEventsWatch.ResumeWatching
    Application.ScreenUpdating = True
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxLegendShapes.Layout", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Computes the expected items for a legend type, then reconciles
'                   the existing legends against them.
'-- Invoked       : Me>UpdateAllLegendTypes, >UpdateOneLegendType
'-- Args          : eLgdType - legend type to update
'----------------------------------------------------------
Private Sub UpdateItemsForLegendType(ByVal eLgdType As peOBJ_MTYPES_LGDTYPES)
    On Error GoTo ErrH:
    ReconcileLegendItems eLgdType, ComputeItemsForLegendType(eLgdType)
    Exit Sub
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.UpdateItemsForLegendType", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Enumerates the legend items that should exist for a treatment.
'                   sKey is in SourceKey format so ReconcileLegendItems can match
'                   existing items.
'-- Invoked       : Me>UpdateItemsForLegendType
'-- Args          : eLgdType - legend type to enumerate
'-- Returns       : Collection of Array(sKey, sLvl, mxDshpType, sToken)
'----------------------------------------------------------
Private Function ComputeItemsForLegendType(ByVal eLgdType As peOBJ_MTYPES_LGDTYPES) As Collection

    On Error GoTo ErrH:

Dim cItems          As Collection
Dim mxDShpType      As mxDataShapeType
Dim mxTkn           As mxDataShapeTypeToken
Dim mxRefDShape     As Variant           'mxDataShape
Dim mxSrcType       As mxDataShapeType
Dim dctGroupLayers  As gpcDictionary
Dim vKey            As Variant
Dim sLvl            As String
Dim iLyr            As Integer

    Set cItems = New Collection

    Select Case eLgdType

        Case peOBJ_MTYPES_LGDTYPE_CLASSBOUNDS
            '-- one item per (layer, level) whose fill is shown and whose regime is data. A level
            '   in group regime has no item of its own : its legend is the groups key, one item per
            '   layer on the group level "0", born as soon as one such level is displayed
            Set dctGroupLayers = New gpcDictionary
            For Each vKey In EnumerateColoredLevelLayers
                sLvl = Split(CStr(vKey), ThisWorkbook.PROJECTFIELDSPLITTER)(0)
                iLyr = CInt(Split(CStr(vKey), ThisWorkbook.PROJECTFIELDSPLITTER)(1))
                If Me.MapIDsHandler.IsGroupLevel(sLvl) Then
                    'nothing : level 0 has no shape, its item comes from the levels painted by group
                ElseIf Me.ParentMap.MapColoring.GetColorRegime(iLyr, sLvl) = peFCT_UFFRMT_COLORREGIME_GROUP Then
                    dctGroupLayers(CStr(iLyr)) = True
                Else
                    Set mxSrcType = Me.ParentMap.DataShapeTypes.GetSectorColorDShapeType(iLyr)
                    If Not mxSrcType Is Nothing Then _
                        cItems.Add Array(mxSrcType.InstanceUID & ThisWorkbook.PROJECTFIELDSPLITTER & sLvl, sLvl, mxSrcType, "")
                End If
            Next
            sLvl = Me.MapIDsHandler.SetIDLevelID(peLevel0)
            For Each vKey In dctGroupLayers.Keys
                Set mxSrcType = Me.ParentMap.DataShapeTypes.GetSectorColorDShapeType(CInt(vKey))
                If Not mxSrcType Is Nothing Then _
                    cItems.Add Array(mxSrcType.InstanceUID & ThisWorkbook.PROJECTFIELDSPLITTER & sLvl, sLvl, mxSrcType, "")
            Next
            
        Case peOBJ_MTYPES_LGDTYPE_GRADUATED
            '-- one item per (type, used token) : per-series value scale
            For Each mxDShpType In Me.ParentMap.DataShapeTypes
                If mxDShpType.IsDrawable Then
                    If LegendTypeFromBuiltInShapeType(mxDShpType.BuiltInShapeType) = eLgdType Then
                        Set mxRefDShape = FindRepresentativeDShape(mxDShpType)
                        If Not mxRefDShape Is Nothing Then
                            If IsUnifiedLegend(mxDShpType.InstanceUID) Then
                                '-- unified scope : one item for the whole chart, no token (the item itself is the mode)
                                cItems.Add Array(mxDShpType.InstanceUID & ThisWorkbook.PROJECTFIELDSPLITTER & mxRefDShape.Level, _
                                                 mxRefDShape.Level, mxDShpType, "")
                            Else
                                For Each mxTkn In mxDShpType.Tokens
                                    If mxTkn.IsUsedForCalculations Then _
                                        cItems.Add Array(mxDShpType.InstanceUID & ThisWorkbook.PROJECTFIELDSPLITTER & mxRefDShape.Level & ThisWorkbook.PROJECTFIELDSPLITTER & mxTkn.TokenID, _
                                                         mxRefDShape.Level, mxDShpType, mxTkn.TokenID)
                                Next
                            End If
                        End If
                    End If
                End If
            Next

        Case peOBJ_MTYPES_LGDTYPE_COMPOSITION, peOBJ_MTYPES_LGDTYPE_SERIESKEY, _
             peOBJ_MTYPES_LGDTYPE_DISTRIBUTION
            '-- one item per type
            For Each mxDShpType In Me.ParentMap.DataShapeTypes
                If mxDShpType.IsDrawable Then
                    If LegendTypeFromBuiltInShapeType(mxDShpType.BuiltInShapeType) = eLgdType Then
                        Set mxRefDShape = FindRepresentativeDShape(mxDShpType)
                        If Not mxRefDShape Is Nothing Then _
                            cItems.Add Array(mxDShpType.InstanceUID & ThisWorkbook.PROJECTFIELDSPLITTER & mxRefDShape.Level, _
                                             mxRefDShape.Level, mxDShpType, "")
                    End If
                End If
            Next
        
        
        Case peOBJ_MTYPES_LGDTYPE_CATEGORICAL
            '-- one item per (type, level) : label styling is per level (fill, line, font, length), and a
            '   single vignette would misrepresent the levels that differ
            For Each mxDShpType In Me.ParentMap.DataShapeTypes
                If mxDShpType.IsDrawable Then
                    If LegendTypeFromBuiltInShapeType(mxDShpType.BuiltInShapeType) = eLgdType Then
                        For Each vKey In GetDrawnLevels(mxDShpType).Keys
                            cItems.Add Array(mxDShpType.InstanceUID & ThisWorkbook.PROJECTFIELDSPLITTER & CStr(vKey), CStr(vKey), mxDShpType, "")
                        Next
                    End If
                End If
            Next
            
        Case peOBJ_MTYPES_LGDTYPE_GEOCODED
            '-- homogeneous layer -> a single legend entry, only if points are drawn
            If Not Me.ParentMap.GeocodedShapes Is Nothing Then
                If Me.ParentMap.GeocodedShapes.AreGeocodedShapesDrawn Then _
                    cItems.Add Array(csGEOCODED_MARKER, "", Nothing, "")
            End If
            
    End Select

    Set ComputeItemsForLegendType = cItems

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.ComputeItemsForLegendType", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Reconciles the existing legends of a treatment with the
'                   expected items : refresh matches (by SourceKey), create
'                   missing, delete orphans.
'-- Prerequisites : SourceKey is unique per (treatment, source).
'-- Invoked       : Me>UpdateItemsForLegendType
'-- Args          : eLgdType  - legend type being reconciled
'                   cExpected - Collection of Array(sKey, sLvl, mxDshpType, sToken)
'----------------------------------------------------------
Private Sub ReconcileLegendItems(ByVal eLgdType As peOBJ_MTYPES_LGDTYPES, ByVal cExpected As Collection)

    On Error GoTo ErrH:

Dim cExistingByKey  As Collection
Dim cToDelete       As Collection
Dim mxLgndShp       As mxLegendShape
Dim eExlType        As peIDS_MAPOBJ_EXLTYPES
Dim vItem           As Variant
Dim vUID            As Variant

    eExlType = LegendTypeToMapExlType(eLgdType)
    
    Me.ParentMap.MapShapes.MapShapesEventsWatch.SuspendWatching

'---- 1/ Index existing legends of this treatment by SourceKey (a duplicate key is left to be reaped as orphan)
    Set cExistingByKey = New Collection
    For Each mxLgndShp In ciLegendShapes
        If mxLgndShp.LegendType = eLgdType Then
            If eLgdType = peOBJ_MTYPES_LGDTYPE_GEOCODED Then
                cExistingByKey.Add mxLgndShp, csGEOCODED_MARKER
            ElseIf Not mxLgndShp.SourceDataShapeType Is Nothing Then
                cExistingByKey.Add mxLgndShp, mxLgndShp.SourceKey
            End If
        End If
    Next
    
'---- 2/ Snapshot all UIDs of this treatment (orphans by default)
    Set cToDelete = New Collection
    For Each mxLgndShp In ciLegendShapes
        If mxLgndShp.LegendType = eLgdType Then _
            cToDelete.Add mxLgndShp.InstanceUID, mxLgndShp.InstanceUID
    Next

'---- 3/ Refresh matches / create missing
    For Each vItem In cExpected          ' vItem = Array(sKey, sLvl, mxDshpType, sToken)
        Set mxLgndShp = Nothing
        On Error Resume Next
        Set mxLgndShp = cExistingByKey(CStr(vItem(0)))
        On Error GoTo ErrH:

        If mxLgndShp Is Nothing Then
            AddLegendShape eLgdType, eExlType, CStr(vItem(1)), vItem(2), CStr(vItem(3))
        Else
            RedrawLegend mxLgndShp
            On Error Resume Next
            cToDelete.Remove mxLgndShp.InstanceUID
            On Error GoTo ErrH:
        End If
    Next

'---- 4/ Delete orphans
    For Each vUID In cToDelete
        Delete CStr(vUID)
    Next

'---- 5/ Keeps MapShapes collection up to date
    Me.ParentMap.MapShapes.Update

'---- 6/ Orders stay contiguous : Delete leaves gaps, and the spin range the UI offers is 1..Count
    CompactOrders

    Me.ParentMap.MapShapes.MapShapesEventsWatch.ResumeWatching

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    Me.ParentMap.MapShapes.MapShapesEventsWatch.ResumeWatching
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxLegendShapes.ReconcileLegendItems", sErrDesc, lErrLine

End Sub


'----------------------------------------------------------
' Private helpers
'----------------------------------------------------------

'--------------------------
' Rendering inputs (per LegendType)
'--------------------------


'----------------------------------------------------------
'-- Purpose       : Computes colors, labels and default title for a colors-scale legend, in the
'                   words of the classification method that produced the classes : category
'                   values, sigma rules, bounds - and in the number format of the values it
'                   describes. A qualitative group level goes to ComputeGroupInputs ; a classified
'                   one shows its classes, the groups they hold, or both, as the item asks (GroupText)
'-- Invoked       : Me>DrawLegend
'-- Args          : mxLgndShp   - the legend item (source level and type, number format)
'                   alColors    - [out] band colors
'                   asLabels    - [out] band labels
'                   sTitle      - [out] legend title
'                   bClassBar   - [out] True : a sector level, drawn as a bar ; False : the group level's squares
'                   lPivotAfter - [out] fixed intervals on a bar : the 0-based block after which the pivot sits ; -1
'                   sPivotNote  - [out] fixed intervals on a bar : "Reference threshold : <pivot>" ; empty
'----------------------------------------------------------
Private Sub ComputeClassBoundsInputs( _
    ByVal mxLgndShp As mxLegendShape, _
    ByRef alColors() As Long, _
    ByRef asLabels() As String, _
    ByRef sTitle As String, _
    ByRef bClassBar As Boolean, _
    ByRef lPivotAfter As Long, _
    ByRef sPivotNote As String)

    On Error GoTo ErrH:

Dim mxSource        As mxDataShapeType
Dim sLvl            As String
Dim iColorsCount    As Integer
Dim iSctrsLayerNbr  As Integer
Dim eDiscretizationType         As peFCT_UFFRMT_DSCRETZN_OPTIONS
Dim sCategory       As String
Dim iDigits         As Integer
Dim i               As Long

    Set mxSource = mxLgndShp.SourceDataShapeType
    sLvl = mxLgndShp.SourceLevel
    If mxSource Is Nothing Then Exit Sub

    iSctrsLayerNbr = Me.MapIDsHandler.GetIDSerialNumber(mxSource.InstanceUID)

'---- A sector level's scale is drawn as a bar, its pivot as a marker ; the group level keeps its squares,
'     its labels carrying the groups' names
    bClassBar = Not Me.MapIDsHandler.IsGroupLevel(sLvl)
    lPivotAfter = -1
    sPivotNote = vbNullString

'---- A qualitative group level has no scale, its groups are categories : one swatch per group.
'     A classified one goes on : its classes, then the groups each holds (Me>AppendGroupsToClassLabels)
    If Me.MapIDsHandler.IsGroupLevel(sLvl) _
       And Me.ParentMap.MapColoring.GetPaletteType(iSctrsLayerNbr, sLvl) = peFCT_UFFRMT_CPALETTE_QUALITATIVE Then
        ComputeGroupInputs iSctrsLayerNbr, alColors, asLabels, sTitle
        Exit Sub
    End If

    iDigits = mxLgndShp.DigitsCount
    If iDigits = ciDIGITS_AUTOMATIC Then _
        iDigits = AutomaticDigits(iSctrsLayerNbr, sLvl, mxLgndShp.IsNumberFormatInPercent)

    With Me.ParentMap.MapColoring
        iColorsCount = .GetColorsCount(iSctrsLayerNbr, sLvl)
        eDiscretizationType = .GetDataDiscretizationType(iSctrsLayerNbr, sLvl)
        ReDim alColors(0 To iColorsCount - 1)
        ReDim asLabels(0 To iColorsCount - 1)
        For i = 0 To iColorsCount - 1
            alColors(i) = .GetSectorColor(iSctrsLayerNbr, sLvl, i + 1)
            If eDiscretizationType = peFCT_UFFRMT_DSCRETZN_CATEGORIES Then
                '-- a class is a value : no bound to show. A numeric one takes the legend's number
                '   format, as a bound does ; a text one is shown as is
                sCategory = .GetCategoryValue(iSctrsLayerNbr, sLvl, CInt(i + 1))
                If IsNumeric(sCategory) Then
                    asLabels(i) = FormatBound(CDbl(sCategory), iDigits, mxLgndShp.IsNumberFormatInPercent)
                Else
                    asLabels(i) = sCategory
                End If
            Else
                asLabels(i) = FormatClassBoundLabel(sLvl, iSctrsLayerNbr, CInt(i), iColorsCount, eDiscretizationType, _
                                                      iDigits, mxLgndShp.IsNumberFormatInPercent, _
                                                      Not bClassBar)
            End If
        Next

        '-- fixed intervals : the bar marks the pivot between the two sides, and names it once
        If bClassBar And eDiscretizationType = peFCT_UFFRMT_DSCRETZN_FIXEDINTERVALS Then
            lPivotAfter = .GetIntervalsPerSide(iSctrsLayerNbr, sLvl) - 1
            sPivotNote = Replace(GetText("PJT_COLORING_OBJ_LBEL_PIVOTNOTE", Me.ParentMap.Language), "{1}", _
                                 FormatBound(.GetPivot(iSctrsLayerNbr, sLvl), iDigits, mxLgndShp.IsNumberFormatInPercent))
        End If
    End With

'---- The group level : its lines carry the class bounds, the groups, or both, and the legend is titled as
'     the groups'
    If Me.MapIDsHandler.IsGroupLevel(sLvl) Then
        Select Case mxLgndShp.GroupText
            Case peOBJ_LGDSHP_GRPTEXT_BOTH:   AppendGroupsToClassLabels iSctrsLayerNbr, alColors, asLabels
            Case peOBJ_LGDSHP_GRPTEXT_NAMES:  ListGroupsByClass iSctrsLayerNbr, alColors, asLabels
            Case peOBJ_LGDSHP_GRPTEXT_VALUES: 'the class bounds alone : nothing to add
            Case Else
                Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxLegendShapes.ComputeClassBoundsInputs", _
                          "Unknown group legend text : " & mxLgndShp.GroupText
        End Select
        sTitle = GroupLegendTitle(iSctrsLayerNbr)
        Exit Sub
    End If

    sTitle = LevelTitle(sLvl)
    If Me.ParentMap.SectorsLayersCount > 1 Then _
        sTitle = sTitle & " - " & GetText("PJT_LAYERIDS_OBJ_LBEL_LAYER", Me.ParentMap.Language) & " " & iSctrsLayerNbr

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.ComputeClassBoundsInputs", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Composition legend inputs (pie/doughnut), token-driven. One item
'                   per used token of the representative DataShape ; color read from
'                   its pie slice. Pie = 1 series / N points, points in used-token
'                   order (mxDataChart).
'-- Invoked       : Me>DrawLegend
'-- Args          : mxDshpType  - source data shape type
'                   mxRefDShape - a representative drawn data shape
'                   alColors    - [out] slice colors
'                   asLabels    - [out] token labels
'                   sTitle      - [out] legend title
'----------------------------------------------------------
Private Sub ComputeCompositionInputs( _
    ByVal mxDShpType As mxDataShapeType, _
    ByVal mxRefDShape As Variant, _
    ByRef alColors() As Long, _
    ByRef asLabels() As String, _
    ByRef sTitle As String)

    On Error GoTo ErrH:

Dim mxSeries    As mxDataSeries
Dim mxTkn       As mxDataShapeTypeToken
Dim n           As Long
Dim iUsed       As Integer

    '-- the composition chart has a single series ; grab it
    Set mxSeries = Nothing
    For Each mxSeries In mxRefDShape.DataChart.DataSeriesCollection
        Exit For
    Next
    If mxSeries Is Nothing Then Exit Sub

    '-- count used tokens
    n = 0
    For Each mxTkn In mxDShpType.Tokens
        If mxTkn.IsUsedForCalculations Then n = n + 1
    Next
    If n = 0 Then Exit Sub

    ReDim alColors(0 To n - 1)
    ReDim asLabels(0 To n - 1)

    '-- one item per used token : label from the token, color from its slice (point order = token order)
    iUsed = 0
    For Each mxTkn In mxDShpType.Tokens
        If mxTkn.IsUsedForCalculations Then
            asLabels(iUsed) = mxTkn.DataLabel
            alColors(iUsed) = mxSeries.MxPoints(iUsed + 1).FillColor
            iUsed = iUsed + 1
        End If
    Next

    sTitle = Me.MapIDsHandler.GetLabelFromSuffix(mxDShpType.DType, Me.ParentMap.Language)

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.ComputeCompositionInputs", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Fills the render inputs for a graduated-symbol legend : descending sample values
'                   and labels, and the series color. The samples are round values under this
'                   series' max (Me>NiceSamples), written with the decimals they need
'                   (Me>SampleDigits) and the series' percent sign
'-- Invoked       : Me>DrawLegend
'-- Args          : mxDshpType  - source data shape type
'                   mxRefDShape - a representative drawn data shape
'                   sToken      - token (series) whose value scale is legended
'                   adValues    - [out] descending sample values
'                   asLabels    - [out] sample labels
'                   lColor      - [out] single fill color
'                   sTitle      - [out] legend title
'----------------------------------------------------------
Private Sub ComputeGraduatedInputs( _
    ByVal mxDShpType As mxDataShapeType, _
    ByVal mxRefDShape As Variant, _
    ByVal sToken As String, _
    ByRef adValues() As Double, _
    ByRef asLabels() As String, _
    ByRef lColor As Long, _
    ByRef sTitle As String)

    On Error GoTo ErrH:

Dim mxSeries        As mxDataSeries
Dim mxTkn           As mxDataShapeTypeToken
Dim mxLbl           As mxDataSeriesLabel
Dim sSeriesName     As String
Dim bLgdPercent     As Boolean
Dim iDigits         As Integer
Dim i               As Long

'---- Descending samples : round values under this series' max (Me>NiceSamples)
    adValues = NiceSamples(Me.ParentMap.Data.MaxValueInList(sToken))
    iDigits = SampleDigits(adValues)

'---- This series' percent sign, inherited from its data labels (none if the series has no label) ;
'     and its color (match its map color)
    For Each mxSeries In mxRefDShape.DataChart.DataSeriesCollection
        If Me.MapIDsHandler.GetDataShapeTypeTokenID(mxSeries.BuiltInObject.Name) = sToken Then
            sSeriesName = mxSeries.BuiltInObject.Name
            lColor = mxSeries.MxPoints(1).FillColor
            Exit For
        End If
    Next
    If Len(sSeriesName) > 0 Then
        If Not mxRefDShape.DataChart.DataSeriesLabels Is Nothing Then
            For Each mxLbl In mxRefDShape.DataChart.DataSeriesLabels
                If Left$(mxLbl.InstanceUID, Len(sSeriesName)) = sSeriesName Then
                    bLgdPercent = mxLbl.NumberFormatInPercent
                    Exit For
                End If
            Next
        End If
    End If
    ReDim asLabels(LBound(adValues) To UBound(adValues))
    For i = LBound(adValues) To UBound(adValues)
        asLabels(i) = FormatBound(adValues(i), iDigits, bLgdPercent)
    Next

'---- title = series label
    Set mxTkn = mxDShpType.Tokens(sToken)
    sTitle = mxTkn.DataLabel

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.ComputeGraduatedInputs", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Inputs of the unified graduated legend : one legend for the whole chart type, made
'                   of two keys apart - the size key, three neutral samples of the type-wide scale
'                   (round values under the type's max, Me>NiceSamples), and the color key, one
'                   swatch per data in its series color. Everything is read from the model and the
'                   representative chart
'-- Prerequisites : the type has a drawn instance and at least one used token
'-- Invoked       : Me>DrawLegend
'-- Args          : mxDshpType  - source data shape type
'                   mxRefDShape - a representative drawn data shape
'                   adValues    - [out] the three sample values, largest first
'                   asLabels    - [out] their labels
'                   lColor      - [out] the samples' neutral fill
'                   alKeyColors - [out] one series color per used token
'                   asKeyLabels - [out] one data label per used token
'                   sTitle      - [out] legend title (the type label)
'----------------------------------------------------------
Private Sub ComputeGraduatedUnifiedInputs( _
    ByVal mxDShpType As mxDataShapeType, _
    ByVal mxRefDShape As Variant, _
    ByRef adValues() As Double, _
    ByRef asLabels() As String, _
    ByRef lColor As Long, _
    ByRef alKeyColors() As Long, _
    ByRef asKeyLabels() As String, _
    ByRef sTitle As String)

    On Error GoTo ErrH:

Dim mxSeries        As mxDataSeries
Dim mxTkn           As mxDataShapeTypeToken
Dim iDigits         As Integer
Dim iKeys           As Long
Dim i               As Long
Const lNEUTRAL      As Long = 12566463          'RGB(191, 191, 191) : the scale carries no data color

'---- The size key : three round samples under the type-wide max, the axis every series shares on the map
    mxDShpType.CalcMaxValueForType
    adValues = NiceSamples(mxDShpType.TokenMaxValue)
    iDigits = SampleDigits(adValues)
    ReDim asLabels(LBound(adValues) To UBound(adValues))
    For i = LBound(adValues) To UBound(adValues)
        asLabels(i) = FormatBound(adValues(i), iDigits, False)
    Next
    lColor = lNEUTRAL

'---- The color key : one swatch per used token, in its series color, labelled by the data
    For Each mxTkn In mxDShpType.Tokens
        If mxTkn.IsUsedForCalculations Then iKeys = iKeys + 1
    Next
    ReDim alKeyColors(0 To iKeys - 1)
    ReDim asKeyLabels(0 To iKeys - 1)
    i = 0
    For Each mxTkn In mxDShpType.Tokens
        If mxTkn.IsUsedForCalculations Then
            asKeyLabels(i) = mxTkn.DataLabel
            For Each mxSeries In mxRefDShape.DataChart.DataSeriesCollection
                If Me.MapIDsHandler.GetDataShapeTypeTokenID(mxSeries.BuiltInObject.Name) = mxTkn.TokenID Then
                    alKeyColors(i) = mxSeries.MxPoints(1).FillColor
                    Exit For
                End If
            Next
            i = i + 1
        End If
    Next

    sTitle = Me.MapIDsHandler.GetLabelFromSuffix(mxDShpType.DType, Me.ParentMap.Language)

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.ComputeGraduatedUnifiedInputs", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Three round sample values for a size key, largest first : the largest one-digit value
'                   at or under the max, then the round values at or under its half and its tenth
'-- Prerequisites : none
'-- Invoked       : Me>ComputeGraduatedInputs, >ComputeGraduatedUnifiedInputs
'-- Args          : dblMax - the largest value the symbols show
'-- Returns       : a 0-based array of three values, largest first ; zeros when dblMax is not positive
'-- N.B           : never above the max, so no legend symbol is larger than any on the map. One-digit
'                   values, not 1-2-5 steps : these would draw 500 for a max of 800
'----------------------------------------------------------
Private Function NiceSamples(ByVal dblMax As Double) As Double()

    On Error GoTo ErrH:

Dim adSamples() As Double

    ReDim adSamples(0 To 2)
    With Me.ParentMap.Parent.MapsNumbersUtils
        adSamples(0) = .NiceFloor(dblMax)
        adSamples(1) = .NiceFloor(adSamples(0) / 2)
        adSamples(2) = .NiceFloor(adSamples(0) / 10)
    End With
    NiceSamples = adSamples

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.NiceSamples", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The decimals the smallest of round samples needs : none from 1 up, one for 0.5,
'                   two for 0.05...
'-- Prerequisites : none
'-- Invoked       : Me>ComputeGraduatedInputs, >ComputeGraduatedUnifiedInputs
'-- Args          : adValues - the samples, largest first
'-- Returns       : the decimals count
'----------------------------------------------------------
Private Function SampleDigits(ByRef adValues() As Double) As Integer

    On Error GoTo ErrH:

Dim dblSmallest As Double

    dblSmallest = adValues(UBound(adValues))
    If dblSmallest > 0 And dblSmallest < 1 Then SampleDigits = -Int(Log(dblSmallest) / Log(10#) + 0.000000001)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.SampleDigits", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The decimals the bounds of a colors scale need : the fewest that keep each bound within a
'                   tenth of the smallest gap between two of them, and write as 0 no bound that is not 0
'-- Prerequisites : the classes of the level are computed
'-- Invoked       : Me>ComputeClassBoundsInputs
'-- Args          : iSctrsLayerNbr - the sectors layer
'                   sLvl           - the level
'                   bPercent       - True : the bounds are shown as percentages
'-- Returns       : the decimals count, ciDIGITS_MAX at most ; 0 when no class is a number
'-- N.B           : numeric categories are read as bounds are ; a text one is ignored
'-- N.B           : a bound under a millionth of the gap counts as 0 : a leftover of the calculation
'----------------------------------------------------------
Private Function AutomaticDigits( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String, _
    ByVal bPercent As Boolean) As Integer

    On Error GoTo ErrH:

Dim adValues()  As Double
Dim sCategory   As String
Dim dblGap      As Double
Dim dblDistance As Double
Dim dblRounded  As Double
Dim bFits       As Boolean
Dim iDigits     As Integer
Dim lCount      As Long
Dim lColors     As Long
Dim i           As Long
Dim j           As Long

'---- The numbers the legend writes
    With Me.ParentMap.MapColoring
        lColors = .GetColorsCount(iSctrsLayerNbr, sLvl)
        ReDim adValues(1 To lColors)
        If .GetDataDiscretizationType(iSctrsLayerNbr, sLvl) = peFCT_UFFRMT_DSCRETZN_CATEGORIES Then
            For i = 1 To lColors
                sCategory = .GetCategoryValue(iSctrsLayerNbr, sLvl, CInt(i))
                If IsNumeric(sCategory) Then
                    lCount = lCount + 1
                    adValues(lCount) = CDbl(sCategory)
                End If
            Next i
        Else
            For i = 1 To lColors - 1
                lCount = lCount + 1
                adValues(lCount) = .GetClassBound(iSctrsLayerNbr, sLvl, CInt(i))
            Next i
        End If
    End With
    If lCount = 0 Then Exit Function

    If bPercent Then
        For i = 1 To lCount
            adValues(i) = adValues(i) * 100
        Next i
    End If

'---- The smallest gap between two different numbers ; a number alone is measured against itself
    For i = 1 To lCount - 1
        For j = i + 1 To lCount
            dblDistance = Abs(adValues(i) - adValues(j))
            If dblDistance > 0 And (dblGap = 0 Or dblDistance < dblGap) Then dblGap = dblDistance
        Next j
    Next i
    If dblGap = 0 Then dblGap = Abs(adValues(1))
    If dblGap = 0 Then Exit Function

'---- The first count every number accepts
    For iDigits = 0 To ciDIGITS_MAX
        bFits = True
        For i = 1 To lCount
            dblRounded = Application.WorksheetFunction.Round(adValues(i), iDigits)
            If Abs(dblRounded - adValues(i)) > dblGap / 10 Then bFits = False
            If dblRounded = 0 And Abs(adValues(i)) > dblGap / 1000000 Then bFits = False
        Next i
        If bFits Then Exit For
    Next iDigits
    If iDigits > ciDIGITS_MAX Then iDigits = ciDIGITS_MAX
    AutomaticDigits = iDigits

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.AutomaticDigits", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Reads, on the representative chart of the map, what a size key needs to be drawn to
'                   the map's own scale : the type of symbol, the scale, a bar's thickness, and the fill
'                   and outline of the series the legend describes
'-- Prerequisites : mxRefDShape is a drawn bubble or bar chart
'-- Invoked       : Me>DrawLegend
'-- Args          : mxRefDShape - a representative drawn data shape
'                   sToken      - the series the legend describes ; empty = the chart's first series
'                   eSizeKey    - [out] bubbles or bars
'                   dblUnit     - [out] bubbles : points of diameter per square root of value ;
'                                 bars : points of height per unit of value
'                   dblBase     - [out] bars : the value axis minimum, where a bar starts
'                   dblBarWidth - [out] bars : a bar's thickness on the map
'                   msoFillVis, msoLineVis, lLineClr, dblLineW - [out] the series' fill and outline
'-- N.B           : a bubble's diameter is Point.Width (Excel 2013 and later), and its Y is the square
'                   root of its value (mxDataChart) : Width / Y is the map's scale. A horizontal bar chart
'                   reads its scale across and its thickness down ; a 3D column chart, on two drawn bars
'                   (Me>Column3DUnit). What Excel draws automatically reads back undefined
'                   (msoTriStateMixed, a weight <= 0) : the key then keeps its default
'----------------------------------------------------------
Private Sub ReadSizeKeyGeometry( _
    ByVal mxRefDShape As Variant, _
    ByVal sToken As String, _
    ByRef eSizeKey As peOBJ_LGDSHP_SIZEKEYS, _
    ByRef dblUnit As Double, _
    ByRef dblBase As Double, _
    ByRef dblBarWidth As Double, _
    ByRef msoFillVis As MsoTriState, _
    ByRef msoLineVis As MsoTriState, _
    ByRef lLineClr As Long, _
    ByRef dblLineW As Double)

    On Error GoTo ErrH:

Dim oCht        As Chart
Dim oSer        As Series
Dim oSrs        As Series
Dim mxSeries    As mxDataSeries
Dim dblRange    As Double
Dim bHorizontal As Boolean

    Set oCht = mxRefDShape.DataChart.Chart

'---- The series the legend describes ; the chart's first one for a unified legend
    If Len(sToken) > 0 Then
        For Each mxSeries In mxRefDShape.DataChart.DataSeriesCollection
            If Me.MapIDsHandler.GetDataShapeTypeTokenID(mxSeries.BuiltInObject.Name) = sToken Then
                Set oSer = mxSeries.BuiltInObject
                Exit For
            End If
        Next
    End If
    If oSer Is Nothing Then Set oSer = oCht.SeriesCollection(1)

    Select Case oCht.ChartType

        Case xlBubble, xlBubble3DEffect
            eSizeKey = peOBJ_LGDSHP_SIZEKEY_BUBBLES
            '-- the scale : this series' bubble, else any drawn bubble of the chart
            dblUnit = BubbleScaleOf(oSer)
            If dblUnit = 0 Then
                For Each oSrs In oCht.SeriesCollection
                    dblUnit = BubbleScaleOf(oSrs)
                    If dblUnit > 0 Then Exit For
                Next
            End If
            If dblUnit = 0 Then _
                Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxLegendShapes.ReadSizeKeyGeometry", _
                          "No drawn bubble to measure on " & oCht.Parent.Name

        Case Else
            eSizeKey = peOBJ_LGDSHP_SIZEKEY_BARS
            Select Case oCht.ChartType
                Case xlBarClustered, xlBarStacked, xlBarStacked100, xl3DBarClustered, xl3DBarStacked, xl3DBarStacked100
                    bHorizontal = True
            End Select
            With oCht.Axes(xlValue)
                dblBase = .MinimumScale
                dblRange = .MaximumScale - .MinimumScale
            End With
            If dblRange <= 0 Then _
                Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxLegendShapes.ReadSizeKeyGeometry", _
                          "Empty value axis on " & oCht.Parent.Name
            If bHorizontal Then
                dblUnit = oCht.PlotArea.InsideWidth / dblRange
                dblBarWidth = oSer.Points(1).Height
            Else
                '-- a 3D column's height is not the plot's share : the plot holds the perspective (Me>Column3DUnit)
                If oCht.ChartType = xl3DColumnClustered Then
                    dblUnit = Column3DUnit(mxRefDShape)
                Else
                    dblUnit = oCht.PlotArea.InsideHeight / dblRange
                End If
                dblBarWidth = oSer.Points(1).Width
            End If
    End Select

'---- Fill and outline of the series, an undefined value replaced by the key's default
    With oSer.Points(1).Format
        msoFillVis = .Fill.Visible
        msoLineVis = .Line.Visible
        lLineClr = .Line.ForeColor.RGB
        dblLineW = .Line.Weight
    End With
    If msoFillVis = msoTriStateMixed Then msoFillVis = msoTrue
    If msoLineVis = msoTriStateMixed Then msoLineVis = msoFalse
    If dblLineW <= 0 Then dblLineW = 0.5

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.ReadSizeKeyGeometry", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The diameter per square root of value of a series' drawn bubbles : the first
'                   point with a positive Y and a width, Point.Width / Y
'-- Prerequisites : oSer is a bubble series whose Y is the square root of its size (mxDataChart)
'-- Invoked       : Me>ReadSizeKeyGeometry
'-- Args          : oSer - the series
'-- Returns       : the scale ; 0 when no point of the series can be measured
'----------------------------------------------------------
Private Function BubbleScaleOf(ByVal oSer As Series) As Double

    On Error GoTo ErrH:

Dim avY     As Variant
Dim dblW    As Double
Dim i       As Long

    avY = oSer.Values
    For i = LBound(avY) To UBound(avY)
        If IsNumeric(avY(i)) Then
            If avY(i) > 0 Then
                dblW = oSer.Points(i - LBound(avY) + 1).Width
                If dblW > 0 Then
                    BubbleScaleOf = dblW / avY(i)
                    Exit Function
                End If
            End If
        End If
    Next

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.BubbleScaleOf", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : A 3D column chart's scale : points of bar height per unit of value, from two drawn bars
'                   of different values - the reference chart's first, then those of the other charts of
'                   its type and level
'-- Prerequisites : mxRefDShape is a drawn 3D column chart
'-- Invoked       : Me>ReadSizeKeyGeometry
'-- Args          : mxRefDShape - a representative drawn data shape
'-- Returns       : the scale ; raises if no two bars of different values can be measured
'-- N.B           : a 3D column's Point.Height is a + b x value, a being the top face : the slope b, read
'                   on two bars, is the scale of the front face, which the key draws. The plot's height
'                   over the axis range would overstate b by about 30 %, as the plot holds the perspective
'                   too
'----------------------------------------------------------
Private Function Column3DUnit(ByVal mxRefDShape As Variant) As Double

    On Error GoTo ErrH:

Dim mxDShp          As Variant 'mxDataShape
Dim bHasFirst       As Boolean
Dim dblFirstValue   As Double
Dim dblFirstHeight  As Double

'---- The reference chart's bars
    If ScanColumns3D(mxRefDShape.DataChart.Chart, bHasFirst, dblFirstValue, dblFirstHeight, Column3DUnit) Then _
        Exit Function

'---- The other charts of its type and level
    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(mxRefDShape.Level, mxRefDShape.DataShapeTypeTokenID)
        If Not mxDShp Is mxRefDShape Then
            If ScanColumns3D(mxDShp.DataChart.Chart, bHasFirst, dblFirstValue, dblFirstHeight, Column3DUnit) Then _
                Exit Function
        End If
    Next

    Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxLegendShapes.Column3DUnit", _
              "No two 3D bars of different values to measure the scale on " & mxRefDShape.DataChart.Chart.Parent.Name

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.Column3DUnit", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Scans the bars of a 3D column chart for the scale : the first bar measured is kept, the
'                   first next one of a different value gives the slope
'-- Prerequisites : oCht is a drawn 3D column chart, one point per series
'-- Invoked       : Me>Column3DUnit
'-- Args          : oCht           - the chart
'                   bHasFirst      - [in/out] a first bar is kept
'                   dblFirstValue  - [in/out] its value
'                   dblFirstHeight - [in/out] its Point.Height
'                   dblUnit        - [out] the slope, when found
'-- Returns       : True when the slope is found
'-- N.B           : a #N/A or an empty value draws no bar to measure, and is skipped
'----------------------------------------------------------
Private Function ScanColumns3D( _
    ByVal oCht As Chart, _
    ByRef bHasFirst As Boolean, _
    ByRef dblFirstValue As Double, _
    ByRef dblFirstHeight As Double, _
    ByRef dblUnit As Double) As Boolean

    On Error GoTo ErrH:

Dim oSrs        As Series
Dim vValues     As Variant
Dim vValue      As Variant
Dim dblHeight   As Double

    For Each oSrs In oCht.SeriesCollection
        vValues = oSrs.Values
        vValue = vValues(LBound(vValues))
        If Not IsError(vValue) And Not IsEmpty(vValue) Then
            If IsNumeric(vValue) Then
                dblHeight = oSrs.Points(1).Height
                If Not bHasFirst Then
                    bHasFirst = True
                    dblFirstValue = vValue
                    dblFirstHeight = dblHeight
                ElseIf CDbl(vValue) <> dblFirstValue Then
                    dblUnit = (dblHeight - dblFirstHeight) / (CDbl(vValue) - dblFirstValue)
                    ScanColumns3D = True
                    Exit Function
                End If
            End If
        End If
    Next

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.ScanColumns3D", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Inputs of a Categorical (label) legend, for one level of one label type :
'                   > standalone labels : one swatch per data the type shows, named by the data,
'                     in the fill of a label of that data at that level - labels are styled per
'                     level and per data (mxDataShapesFormatter>SetDShapesFillColor) ;
'                   > sector labels : one swatch, named by the level - they show no data.
'                   The title names the family ; for standalone labels drawn at several levels,
'                   it names the level too, else two boxes would read the same
'-- Prerequisites : mxRefDShape is a label drawn at sLevel (DrawLegend asks for it)
'-- Invoked       : Me>DrawLegend
'-- Args          : mxDshpType         - source data shape type
'                   mxRefDShape        - a representative drawn label of that level
'                   sLevel             - the level the item describes
'                   alColors           - [out] swatch fills
'                   asglTransparencies - [out] their transparencies, aligned on alColors
'                   asLabels           - [out] swatch labels : the data, or the level
'                   sTitle             - [out] legend title : the label family, "(level)" if several,
'                                        and how groups are computed at the group level
'-- N.B           : a data with no label drawn at that level gets no swatch ; mxRefDShape's own data has
'                   one, so at least one swatch is made. MapLevels is read through Exists
'                   (Me>LevelTitle) : a missing key would be created
'-- N.B           : at the group level, a second line of the title says how the values are computed
'                   (Me>GroupCalcCaption). The type's first calculated token speaks for all, as GrpCalc
'                   sets them together ; without one, there is no such line
'----------------------------------------------------------
Private Sub ComputeCategoricalInputs( _
    ByVal mxDShpType As mxDataShapeType, _
    ByVal mxRefDShape As Object, _
    ByVal sLevel As String, _
    ByRef alColors() As Long, _
    ByRef asglTransparencies() As Single, _
    ByRef asLabels() As String, _
    ByRef sTitle As String)

    On Error GoTo ErrH:

Dim mxTkn           As mxDataShapeTypeToken
Dim mxTknDShape     As Variant 'mxDataShape
Dim n               As Long

    sTitle = Me.MapIDsHandler.GetLabelFromSuffix(mxDShpType.DType, Me.ParentMap.Language)

    Select Case mxRefDShape.LabelType

        Case peOBJ_MTYPES_LBLTYPE_STANDALONE
            '-- one swatch per data with a label drawn at this level
            ReDim alColors(0 To mxDShpType.Tokens.Count - 1)
            ReDim asglTransparencies(0 To mxDShpType.Tokens.Count - 1)
            ReDim asLabels(0 To mxDShpType.Tokens.Count - 1)
            n = 0
            For Each mxTkn In mxDShpType.Tokens
                Set mxTknDShape = FindRepresentativeDShape(mxDShpType, sLevel, mxTkn.TokenID)
                If Not mxTknDShape Is Nothing Then
                    alColors(n) = mxTknDShape.BuiltInShapeObj.Fill.ForeColor.RGB
                    asglTransparencies(n) = mxTknDShape.BuiltInShapeObj.Fill.Transparency
                    asLabels(n) = mxTkn.DataLabel
                    n = n + 1
                End If
            Next
            ReDim Preserve alColors(0 To n - 1)
            ReDim Preserve asglTransparencies(0 To n - 1)
            ReDim Preserve asLabels(0 To n - 1)
            '-- the level in the title only when the type is drawn at several levels
            If GetDrawnLevels(mxDShpType).Count > 1 Then sTitle = sTitle & " (" & LevelTitle(sLevel) & ")"
            '-- the group level says how its values are computed
            If Me.MapIDsHandler.IsGroupLevel(sLevel) Then
                For Each mxTkn In mxDShpType.Tokens
                    If mxTkn.IsUsedForCalculations Then
                        sTitle = sTitle & vbLf & GroupCalcCaption(mxTkn.TokenID)
                        Exit For
                    End If
                Next
            End If

        Case peOBJ_MTYPES_LBLTYPE_SECTOR
            '-- one swatch, named by the level
            ReDim alColors(0 To 0)
            ReDim asglTransparencies(0 To 0)
            ReDim asLabels(0 To 0)
            alColors(0) = mxRefDShape.BuiltInShapeObj.Fill.ForeColor.RGB
            asglTransparencies(0) = mxRefDShape.BuiltInShapeObj.Fill.Transparency
            asLabels(0) = LevelTitle(sLevel)

        Case Else
            Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxLegendShapes.ComputeCategoricalInputs", _
                      "Unknown label type for " & mxRefDShape.InstanceUID & " : " & mxRefDShape.LabelType

    End Select

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.ComputeCategoricalInputs", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Single-swatch inputs for a geocoded legend. Homogeneous layer
'                   -> 1 oval swatch, fill inherited from a representative drawn
'                   geocoded shape (matches the map by construction).
'-- Prerequisites : at least one geocoded shape is drawn (guaranteed by the
'                   ComputeItems GEOCODED branch : the item exists only when
'                   AreGeocodedShapesDrawn is True).
'-- Invoked       : Me>DrawLegend
'-- Args          : alColors - [out] swatch color
'                   asLabels - [out] item label
'                   sTitle   - [out] legend title
'----------------------------------------------------------
Private Sub ComputeGeocodedInputs( _
    ByRef alColors() As Long, _
    ByRef asLabels() As String, _
    ByRef sTitle As String)

    On Error GoTo ErrH:

    sTitle = GetText("PJT_DATATYPE_OBJ_LBEL_GCD", Me.ParentMap.Language)

    ReDim alColors(0 To 0)
    ReDim asLabels(0 To 0)
    asLabels(0) = ""                 '-- single unlabelled swatch under the title
    alColors(0) = Me.ParentMap.GeocodedShapes.Item(1).BuiltInShapeObj.Fill.ForeColor.RGB

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.ComputeGeocodedInputs", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Inputs of the groups-key legend under a qualitative palette : one swatch per
'                   group of the map, in the color the group carries on the layer, labelled by the
'                   group. The out-of-group bucket is a group like the others here, with its neutral fill ;
'                   an empty group has no swatch
'-- Prerequisites : the map has groups (the item exists only when a level is painted by group)
'-- Invoked       : Me>ComputeClassBoundsInputs
'-- Args          : iSctrsLayerNbr - sectors layer
'                   alColors       - [out] group colors
'                   asLabels       - [out] group labels
'                   sTitle         - [out] legend title : the group level label
'----------------------------------------------------------
Private Sub ComputeGroupInputs( _
    ByVal iSctrsLayerNbr As Integer, _
    ByRef alColors() As Long, _
    ByRef asLabels() As String, _
    ByRef sTitle As String)

    On Error GoTo ErrH:

Dim mxSctGrp    As mxSectorsGroup
Dim lGroups     As Long
Dim i           As Long

    For Each mxSctGrp In Me.ParentMap.SectorsGroups
        If mxSctGrp.HasMembers Then lGroups = lGroups + 1
    Next
    If lGroups = 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxLegendShapes.ComputeGroupInputs", _
                  "No group of the map holds a sector"
    ReDim alColors(0 To lGroups - 1)
    ReDim asLabels(0 To lGroups - 1)

    For Each mxSctGrp In Me.ParentMap.SectorsGroups
        If mxSctGrp.HasMembers Then
            alColors(i) = Me.ParentMap.MapColoring.GetGroupColor(iSctrsLayerNbr, mxSctGrp.GroupID)
            asLabels(i) = mxSctGrp.GetLabel()
            i = i + 1
        End If
    Next

    sTitle = GroupLegendTitle(iSctrsLayerNbr)

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.ComputeGroupInputs", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Names, after each class label of the group level, the groups that class holds ;
'                   the groups in no class get one more line, in the color they were painted
'-- Prerequisites : the class labels and colors are computed (Me>ComputeClassBoundsInputs)
'-- Invoked       : Me>ComputeClassBoundsInputs
'-- Args          : iSctrsLayerNbr - sectors layer
'                   alColors       - [in/out] class colors, 0-based ; one more for the groups in no class
'                   asLabels       - [in/out] class labels, 0-based ; the groups appended
'-- N.B           : a group's class comes from mxMapColoring>GetGroupClassIndex, the lookup that painted
'                   it ; an empty group has none, and is not named. The separator is an em dash, the same
'                   in every map language (a colon takes a space before it in French only)
'----------------------------------------------------------
Private Sub AppendGroupsToClassLabels( _
    ByVal iSctrsLayerNbr As Integer, _
    ByRef alColors() As Long, _
    ByRef asLabels() As String)

    On Error GoTo ErrH:

Dim mxSctGrp        As mxSectorsGroup
Dim asGroups()      As String
Dim sNoClass        As String
Dim lNoClassColor   As Long
Dim iClass          As Integer
Dim i               As Long

    ReDim asGroups(LBound(asLabels) To UBound(asLabels))

'---- Each group joins its class ; the groups in no class (no value, a category beyond the table)
'     are gathered apart
    For Each mxSctGrp In Me.ParentMap.SectorsGroups
        If mxSctGrp.HasMembers Then
            iClass = Me.ParentMap.MapColoring.GetGroupClassIndex(iSctrsLayerNbr, mxSctGrp)
            If iClass > 0 Then
                i = LBound(asGroups) + iClass - 1
                If Len(asGroups(i)) > 0 Then asGroups(i) = asGroups(i) & ", "
                asGroups(i) = asGroups(i) & mxSctGrp.GetLabel()
            Else
                If Len(sNoClass) > 0 Then
                    sNoClass = sNoClass & ", "
                Else
                    lNoClassColor = Me.ParentMap.MapColoring.GetGroupColor(iSctrsLayerNbr, mxSctGrp.GroupID)
                End If
                sNoClass = sNoClass & mxSctGrp.GetLabel()
            End If
        End If
    Next

    For i = LBound(asLabels) To UBound(asLabels)
        If Len(asGroups(i)) > 0 Then asLabels(i) = asLabels(i) & " " & ChrW(8212) & " " & asGroups(i)
    Next

'---- One more line for the groups in no class : named only, there is no bound to show
    If Len(sNoClass) > 0 Then
        i = UBound(asLabels) + 1
        ReDim Preserve alColors(LBound(alColors) To i)
        ReDim Preserve asLabels(LBound(asLabels) To i)
        alColors(i) = lNoClassColor
        asLabels(i) = sNoClass
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.AppendGroupsToClassLabels", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Replaces the class lines of a classified group level by one line per group, in the
'                   color of the class it is painted in, the classes in their order ; the groups in no
'                   class follow, each in the color it was painted
'-- Prerequisites : the class colors are computed (Me>ComputeClassBoundsInputs)
'-- Invoked       : Me>ComputeClassBoundsInputs
'-- Args          : iSctrsLayerNbr - sectors layer
'                   alColors       - [in/out] in : the class colors, 0-based ; out : one per group
'                   asLabels       - [out] the group labels, 0-based
'-- N.B           : the twin of Me>AppendGroupsToClassLabels, on the same class lookup
'                   (mxMapColoring>GetGroupClassIndex). An empty group has no line : its class is -1,
'                   which no pass matches
'----------------------------------------------------------
Private Sub ListGroupsByClass( _
    ByVal iSctrsLayerNbr As Integer, _
    ByRef alColors() As Long, _
    ByRef asLabels() As String)

    On Error GoTo ErrH:

Dim mxSctGrp        As mxSectorsGroup
Dim alClassColors() As Long
Dim aiClass()       As Integer
Dim lGroups         As Long
Dim iClasses        As Integer
Dim iClass          As Integer
Dim iPass           As Integer
Dim i               As Long, n As Long

    For Each mxSctGrp In Me.ParentMap.SectorsGroups
        If mxSctGrp.HasMembers Then lGroups = lGroups + 1
    Next
    If lGroups = 0 Then Exit Sub
    alClassColors = alColors
    iClasses = UBound(alClassColors) - LBound(alClassColors) + 1

'---- Each group's class, the lookup that painted it ; out of the table = no class (0) ; empty = -1
    ReDim aiClass(1 To Me.ParentMap.SectorsGroups.Count)
    For Each mxSctGrp In Me.ParentMap.SectorsGroups
        i = i + 1
        If mxSctGrp.HasMembers Then
            aiClass(i) = Me.ParentMap.MapColoring.GetGroupClassIndex(iSctrsLayerNbr, mxSctGrp)
            If aiClass(i) < 1 Or aiClass(i) > iClasses Then aiClass(i) = 0
        Else
            aiClass(i) = -1
        End If
    Next

'---- One line per group : the classes in their order, then the groups in no class
    ReDim alColors(0 To lGroups - 1)
    ReDim asLabels(0 To lGroups - 1)
    For iPass = 1 To iClasses + 1
        If iPass > iClasses Then iClass = 0 Else iClass = iPass
        i = 0
        For Each mxSctGrp In Me.ParentMap.SectorsGroups
            i = i + 1
            If aiClass(i) = iClass Then
                If iClass > 0 Then
                    alColors(n) = alClassColors(LBound(alClassColors) + iClass - 1)
                Else
                    alColors(n) = Me.ParentMap.MapColoring.GetGroupColor(iSctrsLayerNbr, mxSctGrp.GroupID)
                End If
                asLabels(n) = mxSctGrp.GetLabel()
                n = n + 1
            End If
        Next
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.ListGroupsByClass", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : How a token's group values are computed, on one line : the mode, then the level whose
'                   sectors are aggregated - "Average by group (Countries)"
'-- Prerequisites : the token has group calc settings (mxSectorsGroups>SyncCalcSettings)
'-- Invoked       : Me>ComputeCategoricalInputs, >GroupLegendTitle
'-- Args          : sTokenID - the token
'-- Returns       : the line, in the map language
'-- N.B           : a weighted average adds the data it weighs by, under its data header - "Weighted
'                   average by group (Countries, by Population)". An unknown calc mode is a corrupted
'                   setting, and raises
'----------------------------------------------------------
Private Function GroupCalcCaption(ByVal sTokenID As String) As String

    On Error GoTo ErrH:

Dim sKey        As String
Dim sLevel      As String

    With Me.ParentMap.SectorsGroups
        Select Case CLng(.GetCalcMode(sTokenID))
            Case peFCT_UFFRMT_GRPCALCN_SUM:             sKey = "PJT_SECTGRPS_OBJ_LBEL_GROUPSSUM"
            Case peFCT_UFFRMT_GRPCALCN_AVERAGE:         sKey = "PJT_SECTGRPS_OBJ_LBEL_GROUPSAVERAGE"
            Case peFCT_UFFRMT_GRPCALCN_MEDIAN:          sKey = "PJT_SECTGRPS_OBJ_LBEL_GROUPSMEDIAN"
            Case peFCT_UFFRMT_GRPCALCN_MINIMUM:         sKey = "PJT_SECTGRPS_OBJ_LBEL_GROUPSMINIMUM"
            Case peFCT_UFFRMT_GRPCALCN_MAXIMUM:         sKey = "PJT_SECTGRPS_OBJ_LBEL_GROUPSMAXIMUM"
            Case peFCT_UFFRMT_GRPCALCN_COUNT:           sKey = "PJT_SECTGRPS_OBJ_LBEL_GROUPSCOUNT"
            Case peFCT_UFFRMT_GRPCALCN_WEIGHTEDAVERAGE: sKey = "PJT_SECTGRPS_OBJ_LBEL_GROUPSWEIGHTEDAVERAGE"
            Case Else
                Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxLegendShapes.GroupCalcCaption", _
                          "Unknown group calc mode for " & sTokenID & " : " & .GetCalcMode(sTokenID)
        End Select
        sLevel = LevelTitle(.GetCalcLevel(sTokenID))
        If CLng(.GetCalcMode(sTokenID)) = peFCT_UFFRMT_GRPCALCN_WEIGHTEDAVERAGE Then
            sLevel = sLevel & ", " & GetText("PJT_SECTGRPS_OBJ_LBEL_WEIGHTEDBY", Me.ParentMap.Language) & " " & _
                     Me.ParentMap.DataShapeTypes.GetTokenFromTokenID(.GetCalcWeightToken(sTokenID)).DataLabel
        End If
    End With

    GroupCalcCaption = GetText(sKey, Me.ParentMap.Language) & " (" & sLevel & ")"

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.GroupCalcCaption", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The title of a group-level legend, on two lines : the data the groups are
'                   colored by, then how a group's value is computed - "Average by group (Countries)"
'-- Prerequisites : the layer has a sector color type ; its token has group calc settings
'-- Invoked       : Me>ComputeClassBoundsInputs, >ComputeGroupInputs
'-- Args          : iSctrsLayerNbr - sectors layer
'-- Returns       : the title, in the map language
'-- N.B           : line 2 is Me>GroupCalcCaption's, with the layer when the map has several.
'                   The data label of line 1 is its data header, as the weight's of line 2
'----------------------------------------------------------
Private Function GroupLegendTitle(ByVal iSctrsLayerNbr As Integer) As String

    On Error GoTo ErrH:

Dim sTokenID    As String
Dim sDataLabel  As String
Dim sCalc       As String

    sTokenID = Me.MapIDsHandler.SetSuffix(peSector, peColor, peDataObjType, _
                                          Me.MapIDsHandler.MakeTwoDigitsSerial(iSctrsLayerNbr))
    sDataLabel = Me.ParentMap.DataShapeTypes.GetSectorColorDShapeType(iSctrsLayerNbr).Tokens.Item(sTokenID).DataLabel

'---- Line 2 : the calculation, with the layer when the map has several
    sCalc = GroupCalcCaption(sTokenID)
    If Me.ParentMap.SectorsLayersCount > 1 Then _
        sCalc = sCalc & " - " & GetText("PJT_LAYERIDS_OBJ_LBEL_LAYER", Me.ParentMap.Language) & " " & iSctrsLayerNbr

'---- Line 1 : the data, when it has a label
    If Len(sDataLabel) > 0 Then
        GroupLegendTitle = sDataLabel & vbLf & sCalc
    Else
        GroupLegendTitle = sCalc
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.GroupLegendTitle", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The title of a level : the map's (mxMap>MapLevels, see mxMapSourceSheet>GetLevelTitle),
'                   "Level n" only when the map knows none for that level
'-- Prerequisites : none
'-- Invoked       : Me>ComputeCategoricalInputs, >ComputeClassBoundsInputs, >GroupCalcCaption
'-- Args          : sLvl - level key
'-- Returns       : the title, in the map language
'----------------------------------------------------------
Private Function LevelTitle(ByVal sLvl As String) As String

    On Error GoTo ErrH:

    If Me.ParentMap.MapLevels.Exists(sLvl) Then
        LevelTitle = Me.ParentMap.MapLevels(sLvl)
    Else
        LevelTitle = GetText("PJT_LAYERIDS_OBJ_LBEL_LEVEL", Me.ParentMap.Language) & " " & sLvl
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.LevelTitle", Err.Description, Erl

End Function


'--------------------------
' Collection bookkeeping
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Computes the legend zone rectangle from the map frame, the
'                   page bounds and the configured zone position.
'-- Invoked       : Me>Layout ; mxLegendShape>DrawClassBar
'-- Args          : dblTop    - [out] zone top, in points
'                   dblLeft   - [out] zone left, in points
'                   dblWidth  - [out] zone width, in points
'                   dblHeight - [out] zone height, in points
'----------------------------------------------------------
Public Sub GetLegendZoneRectangle( _
    ByRef dblTop As Double, _
    ByRef dblLeft As Double, _
    ByRef dblWidth As Double, _
    ByRef dblHeight As Double)

    On Error GoTo ErrH:

Dim oFrame              As Shape
Dim dblMapTop           As Double, dblMapLeft As Double
Dim dblMapBottom        As Double, dblMapRight As Double
Dim dblPageTop          As Double, dblPageLeft As Double
Dim dblPageBottom       As Double, dblPageRight As Double
Dim dblPaperWidth       As Double, dblPaperHeight As Double
Dim dblMargin           As Double

    '---- 1) Map bounds : the back frame when there is one, the union box of the map objects otherwise
    Me.ParentMap.GetDrawnBounds dblMapTop, dblMapLeft, dblMapBottom, dblMapRight

    '---- 2) page bounds via MapsPaperFormats (fallback A4 if unsupported)
    With Me.ParentMap.MapLayout
        Me.ParentMap.Parent.MapsPaperFormats.GetDimensionsPt _
                CLng(.PaperSize), CLng(.Orientation), dblPaperWidth, dblPaperHeight
    End With

    dblMargin = Application.CentimetersToPoints(1)
    dblPageLeft = dblMargin + Me.ParentMap.MapSheet.Columns(1).Width
    dblPageTop = dblMargin + Me.ParentMap.MapSheet.Rows(1).Height
    dblPageRight = dblPageLeft + dblPaperWidth - dblMargin * 2
    dblPageBottom = dblPageTop + dblPaperHeight - dblMargin * 2

    '---- 3) By zone position
    Select Case Me.ParentMap.MapLayout.LegendZonePosition
        Case peOBJ_LGDSHP_ZNPOSTN_RIGHT
            dblLeft = dblMapRight + cdblMAP_TO_ZONE_MARGIN
            dblTop = dblMapTop
            dblWidth = dblPageRight - dblLeft
            dblHeight = dblMapBottom - dblMapTop
        Case peOBJ_LGDSHP_ZNPOSTN_LEFT
            dblLeft = dblPageLeft
            dblTop = dblMapTop
            dblWidth = dblMapLeft - cdblMAP_TO_ZONE_MARGIN - dblPageLeft
            dblHeight = dblMapBottom - dblMapTop
        Case peOBJ_LGDSHP_ZNPOSTN_BOTTOM
            dblLeft = dblMapLeft
            dblTop = dblMapBottom + cdblMAP_TO_ZONE_MARGIN
            dblWidth = dblMapRight - dblMapLeft
            dblHeight = dblPageBottom - dblTop
        Case peOBJ_LGDSHP_ZNPOSTN_TOP
            dblLeft = dblMapLeft
            dblTop = dblPageTop
            dblWidth = dblMapRight - dblMapLeft
            dblHeight = dblMapTop - cdblMAP_TO_ZONE_MARGIN - dblPageTop
    End Select

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.GetLegendZoneRectangle", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sorts visible legend items by OrderInZone into a fresh array.
'-- Invoked       : Me>Layout, >MoveAmongVisible, >VisibleRank
'-- Args          : avSorted      - [out] visible items sorted by OrderInZone
'                   lVisibleCount - [out] number of visible items
'----------------------------------------------------------
Private Sub SortVisibleItemsByOrder( _
    ByRef avSorted() As mxLegendShape, _
    ByRef lVisibleCount As Long)

    On Error GoTo ErrH:

Dim mxLgndShp   As mxLegendShape
Dim i           As Long, j As Long

'---- Counts visibles
    lVisibleCount = 0
    For Each mxLgndShp In ciLegendShapes
        If mxLgndShp.Visible Then lVisibleCount = lVisibleCount + 1
    Next

    If lVisibleCount = 0 Then Exit Sub

'---- Fills array
    ReDim avSorted(0 To lVisibleCount - 1)
    i = 0
    For Each mxLgndShp In ciLegendShapes
        If mxLgndShp.Visible Then
            Set avSorted(i) = mxLgndShp
            i = i + 1
        End If
    Next

'---- Sorts insertion by OrderInZone
    Dim mxTmp As mxLegendShape
    For i = 1 To lVisibleCount - 1
        Set mxTmp = avSorted(i)
        j = i - 1
        Do While j >= 0
            If avSorted(j).OrderInZone <= mxTmp.OrderInZone Then Exit Do
            Set avSorted(j + 1) = avSorted(j)
            j = j - 1
        Loop
        Set avSorted(j + 1) = mxTmp
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.SortVisibleItemsByOrder", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Renumbers OrderInZone as 1..Count, order preserved. Delete removes an item
'                   without closing the gap it leaves ; an item shown again is put after all the others
'-- Invoked       : Me>DeleteOrphanItems, >ReconcileLegendItems, >SetItemVisible
'----------------------------------------------------------
Private Sub CompactOrders()

    On Error GoTo ErrH:

Dim avSorted()  As mxLegendShape
Dim mxLgndShp   As mxLegendShape
Dim mxTmp       As mxLegendShape
Dim i           As Long, j As Long

    If Me.Count = 0 Then Exit Sub

    ReDim avSorted(0 To Me.Count - 1)
    i = 0
    For Each mxLgndShp In ciLegendShapes
        Set avSorted(i) = mxLgndShp
        i = i + 1
    Next

    For i = 1 To UBound(avSorted)
        Set mxTmp = avSorted(i)
        j = i - 1
        Do While j >= 0
            If avSorted(j).OrderInZone <= mxTmp.OrderInZone Then Exit Do
            Set avSorted(j + 1) = avSorted(j)
            j = j - 1
        Loop
        Set avSorted(j + 1) = mxTmp
    Next

    For i = 0 To UBound(avSorted)
        If avSorted(i).OrderInZone <> i + 1 Then avSorted(i).OrderInZone = i + 1
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.CompactOrders", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Returns the orientation derived from a zone position.
'-- Invoked       : Me>AddLegendShape, >Layout
'-- Args          : ePos - legend zone position
'-- Returns       : the orientation (vertical / horizontal) implied by ePos
'----------------------------------------------------------
Private Function OrientationForZonePosition(ByVal ePos As peOBJ_LGDSHP_ZNPOSTNS) As peOBJ_LGDSHP_ORIENTNS

    Select Case ePos
        Case peOBJ_LGDSHP_ZNPOSTN_LEFT, peOBJ_LGDSHP_ZNPOSTN_RIGHT
            OrientationForZonePosition = peOBJ_LGDSHP_ORIENTN_VERTICAL
        Case peOBJ_LGDSHP_ZNPOSTN_TOP, peOBJ_LGDSHP_ZNPOSTN_BOTTOM
            OrientationForZonePosition = peOBJ_LGDSHP_ORIENTN_HORIZONTAL
    End Select

End Function


'--------------------------
' Formatting / detection
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Formats one class label. Every method shows its bounds, in the number format
'                   of the values ; the standard deviation says its rule first ("-1s to mean"),
'                   the bounds following in brackets ; fixed intervals flag their pivot bound
'-- Invoked       : Me>ComputeClassBoundsInputs
'-- Args          : sLvl           - level
'                   iSctrsLayerNbr - sectors layer
'                   iBandIdx       - band index (0-based)
'                   iColorsCount   - number of bands
'                   eDiscretizationType        - the classification method behind the bands
'                   iDigits        - decimal digits of the values
'                   bPercent       - values shown as percentages
'                   bMarkPivot     - flags the pivot bound "(pivot)" : the squares only, a bar draws a marker
'-- Returns       : the formatted band label
'-- N.B           : sigma bounds : the i-th bound is mean + (i - N/2) sigma (DiscretizeByStandardDeviation),
'                   so band k runs from offset k - N/2 to offset k + 1 - N/2
'----------------------------------------------------------
Private Function FormatClassBoundLabel( _
    ByVal sLvl As String, _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal iBandIdx As Integer, _
    ByVal iColorsCount As Integer, _
    ByVal eDiscretizationType As peFCT_UFFRMT_DSCRETZN_OPTIONS, _
    ByVal iDigits As Integer, _
    ByVal bPercent As Boolean, _
    ByVal bMarkPivot As Boolean) As String

    On Error GoTo ErrH:

Dim sLow    As String, sHigh As String
Dim sBounds As String, sRule As String
Dim sTo     As String

'---- The bounds, in the format of the values they cut, joined by "to" in the map language
    If iBandIdx > 0 Then _
        sLow = FormatBoundLabel(iSctrsLayerNbr, sLvl, iBandIdx, eDiscretizationType, iDigits, bPercent, bMarkPivot)
    If iBandIdx < iColorsCount - 1 Then _
        sHigh = FormatBoundLabel(iSctrsLayerNbr, sLvl, iBandIdx + 1, eDiscretizationType, iDigits, bPercent, bMarkPivot)
    sTo = " " & GetText("PJT_COLORING_OBJ_LBEL_RANGETO", Me.ParentMap.Language) & " "

    Select Case True
        Case iBandIdx = 0:                  sBounds = "< " & sHigh
        Case iBandIdx = iColorsCount - 1:   sBounds = ChrW(8805) & " " & sLow
        Case Else:                          sBounds = sLow & sTo & sHigh
    End Select

'---- Standard deviation : the rule reads first, the bounds explain it
    If eDiscretizationType = peFCT_UFFRMT_DSCRETZN_STDDEVIATION Then
        Select Case True
            Case iBandIdx = 0:                  sRule = "< " & SigmaLabel(1 - iColorsCount / 2)
            Case iBandIdx = iColorsCount - 1:   sRule = ChrW(8805) & " " & SigmaLabel(iColorsCount - 1 - iColorsCount / 2)
            Case Else:                          sRule = SigmaLabel(iBandIdx - iColorsCount / 2) & sTo & _
                                                        SigmaLabel(iBandIdx + 1 - iColorsCount / 2)
        End Select
        FormatClassBoundLabel = sRule & " (" & sBounds & ")"
    Else
        FormatClassBoundLabel = sBounds
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.FormatClassBoundLabel", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Formats one stored bound in the values' number format. Fixed intervals :
'                   the bound where the two sides meet is the pivot, and says so - which is what
'                   gives a diverging scale its readable centre
'-- Invoked       : Me>FormatClassBoundLabel
'-- Args          : iSctrsLayerNbr - sectors layer
'                   sLvl           - level
'                   iBoundNumber      - bound index (1-based, as GetClassBound)
'                   eDiscretizationType        - the classification method
'                   iDigits        - decimal digits
'                   bPercent       - values shown as percentages
'                   bMarkPivot     - flags the pivot "(pivot)" : the squares only, a bar draws a marker
'-- Returns       : the formatted bound
'----------------------------------------------------------
Private Function FormatBoundLabel( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String, _
    ByVal iBoundNumber As Integer, _
    ByVal eDiscretizationType As peFCT_UFFRMT_DSCRETZN_OPTIONS, _
    ByVal iDigits As Integer, _
    ByVal bPercent As Boolean, _
    ByVal bMarkPivot As Boolean) As String

    On Error GoTo ErrH:

    With Me.ParentMap.MapColoring
        FormatBoundLabel = FormatBound(.GetClassBound(iSctrsLayerNbr, sLvl, iBoundNumber), iDigits, bPercent)
        If bMarkPivot And eDiscretizationType = peFCT_UFFRMT_DSCRETZN_FIXEDINTERVALS Then
            If iBoundNumber = .GetIntervalsPerSide(iSctrsLayerNbr, sLvl) Then _
                FormatBoundLabel = FormatBoundLabel & " (" & GetText("PJT_COLORING_OBJ_LBEL_PIVOT", Me.ParentMap.Language) & ")"
        End If
    End With

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.FormatBoundLabel", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Words a sigma offset : the localized mean label at 0, else its signed
'                   multiple of sigma ("-1s", "+0,5s"), in the map language number format
'-- Invoked       : Me>FormatClassBoundLabel
'-- Args          : dblOffset - the offset from the mean, in sigmas
'-- Returns       : the label
'----------------------------------------------------------
Private Function SigmaLabel(ByVal dblOffset As Double) As String

    On Error GoTo ErrH:

    If dblOffset = 0 Then
        SigmaLabel = GetText("PJT_COLORING_OBJ_LBEL_MEAN", Me.ParentMap.Language)
    Else
        SigmaLabel = IIf(dblOffset < 0, ChrW(8722), "+") & _
                     FormatBound(Abs(dblOffset), IIf(dblOffset = Int(dblOffset), 0, 1), False) & ChrW(963)
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.SigmaLabel", Err.Description, Erl

End Function
'----------------------------------------------------------
'-- Purpose       : Formats a numeric bound according to digits / percent flags.
'-- Invoked       : Me>ComputeClassBoundsInputs, >ComputeGraduatedInputs, >ComputeGraduatedUnifiedInputs,
'                   >FormatBoundLabel, >SigmaLabel
'-- Args          : dblValue - value to format
'                   iDigits  - decimal digits
'                   bPercent - append a percent sign
'-- Returns       : the formatted numeric string
'----------------------------------------------------------
Private Function FormatBound( _
    ByVal dblValue As Double, _
    ByVal iDigits As Integer, _
    ByVal bPercent As Boolean) As String
    
    On Error GoTo ErrH:

    FormatBound = Me.ParentMap.Parent.MapsNumbersUtils.FormatValue( _
                      dblValue, iDigits, bPercent, Me.ParentMap.Language)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.FormatBound", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Returns the first visible mxDataShape that is an instance of the given
'                   DataShapeType - the first instance when none is visible (matched on the
'                   container token). Used as the rendering reference for chart-based legends
'                   (which need actual series colors and labels from a drawn chart).
'-- Prerequisites : at least one mxDataShape of mxDshpType has been drawn.
'-- Invoked       : Me>ComputeCategoricalInputs, >ComputeItemsForLegendType, >DrawLegend,
'                   >SetGraduatedScope
'-- Args          : mxDshpType - the data shape type to find an instance of
'                   sLvl       - optional : restrict to that level. Mandatory for a
'                                level-scoped legend (CATEGORICAL), where the styling of the
'                                instance is what the vignette shows
'                   sTokenID   - optional : restrict to the instances of that data. A label
'                                carries its data token (one label per data), a chart its
'                                container token : only the labels ask for it
'-- Returns       : Nothing if the type has no container token (= not a chart
'                   type) or if no instance is drawn yet, at that level and of that data when
'                   they are asked - caller handles Nothing.
'----------------------------------------------------------
Private Function FindRepresentativeDShape( _
    ByVal mxDShpType As mxDataShapeType, _
    Optional ByVal sLvl As String = vbNullString, _
    Optional ByVal sTokenID As String = vbNullString) As Variant 'mxDataShape

    On Error GoTo ErrH:

Dim mxDShape            As Variant 'mxDataShape
Dim mxFallback          As Variant 'mxDataShape

    Set FindRepresentativeDShape = Nothing
    Set mxFallback = Nothing

    For Each mxDShape In Me.ParentMap.DataShapes
        If Me.ParentMap.DataShapeTypes.DataShapeTypeTokenTypeIDs(mxDShape.DataShapeTypeTokenID) = mxDShpType.InstanceUID Then
            If (Len(sLvl) = 0 Or mxDShape.Level = sLvl) _
              And (Len(sTokenID) = 0 Or mxDShape.DataShapeTypeTokenID = sTokenID) Then
                '-- a visible instance first : the legend shows what the map shows, and the charts of a hidden
                '   level keep their colors when another level's are recolored
                If Not mxDShape.BuiltInShapeObj Is Nothing Then
                    If mxDShape.BuiltInShapeObj.Visible = msoTrue Then
                        Set FindRepresentativeDShape = mxDShape
                        Exit Function
                    End If
                End If
                If mxFallback Is Nothing Then Set mxFallback = mxDShape
            End If
        End If
    Next

'---- none visible (a legend drawn before its charts are shown) : the first instance
    Set FindRepresentativeDShape = mxFallback
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.FindRepresentativeDShape", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The levels where a data shape type has drawn instances
'-- Prerequisites : none
'-- Invoked       : Me>ComputeCategoricalInputs, >ComputeItemsForLegendType
'-- Args          : mxDShpType - the data shape type
'-- Returns       : a gpcDictionary keyed by level (items unused) ; empty when nothing is drawn
'-- N.B           : an instance belongs to the type by its token's type, as Me>FindRepresentativeDShape
'                   reads it, never by its family : two label types of one map share the family, and each
'                   one legends its own levels only
'----------------------------------------------------------
Private Function GetDrawnLevels(ByVal mxDShpType As mxDataShapeType) As gpcDictionary

    On Error GoTo ErrH:

Dim dctLevels   As gpcDictionary
Dim mxDShape    As Variant 'mxDataShape

    Set dctLevels = New gpcDictionary
    For Each mxDShape In Me.ParentMap.DataShapes
        If Me.ParentMap.DataShapeTypes.DataShapeTypeTokenTypeIDs(mxDShape.DataShapeTypeTokenID) = mxDShpType.InstanceUID Then
            If Not dctLevels.Exists(mxDShape.Level) Then dctLevels(mxDShape.Level) = True
        End If
    Next

    Set GetDrawnLevels = dctLevels

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.GetDrawnLevels", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : A sector shape of the item's level and layer : the sample whose outline a color scale swatch imitates
'-- Prerequisites : none - tolerant by contract : nothing when the level carries no sector shape (group level), the caller then falls back to its default outline
'-- Invoked       : Me>DrawLegend
'-- Args          : mxLgndShp - the legend item
'-- Returns       : an Excel Shape, or Nothing
'----------------------------------------------------------
Private Function SampleSectorShape(ByVal mxLgndShp As mxLegendShape) As Shape

    On Error GoTo ErrH:

Dim mxSctShp As Variant
Dim sSctSufx As String
Dim iLayer   As Integer

    If Me.MapIDsHandler.IsGroupLevel(mxLgndShp.SourceLevel) Then Exit Function

    iLayer = CInt(Me.MapIDsHandler.GetIDSerialNumber(mxLgndShp.SourceDataShapeType.InstanceUID))
    sSctSufx = Me.MapIDsHandler.SetSuffix(peSector, peShape, peSectorObjType, _
                                          Me.MapIDsHandler.MakeTwoDigitsSerial(iLayer))

    '-- tolerant probe : ByLevelAndTypeTokenID is fail-loud on an unindexed token, and a missing
    '   sample is not a failure here - it only costs the swatch its inherited outline
    On Error Resume Next
    For Each mxSctShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(mxLgndShp.SourceLevel, sSctSufx)
        Set SampleSectorShape = mxSctShp.BuiltInShapeObj
        Exit For
    Next
    Err.Clear: On Error GoTo ErrH:

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.SampleSectorShape", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Enumerates the (level, sectors layer) pairs whose fill is shown on the map,
'                   the ones a colors-scale legend describes. Marker : SettingsForColoring _FillVisible,
'                   the flag FillVis maintains (every drawn level is colored at drawing : hiding
'                   a fill is the only way out of the legend)
'-- Invoked       : Me>ComputeItemsForLegendType
'-- Returns       : Collection of "sLevel|iLayer" composite strings
'----------------------------------------------------------
Private Function EnumerateColoredLevelLayers() As Collection

    On Error GoTo ErrH:

Dim cResult     As Collection
Dim vLevel      As Variant
Dim iLayer      As Integer
Dim sComposite  As String

    Set cResult = New Collection

    With Me.ParentMap
        For Each vLevel In .MapColoring.SettingsForColoring.ListsKeys
            For iLayer = 1 To .SectorsLayersCount
                If .MapColoring.GetFillVisible(iLayer, CStr(vLevel)) Then
                    sComposite = CStr(vLevel) & ThisWorkbook.PROJECTFIELDSPLITTER & iLayer
                    cResult.Add sComposite, sComposite
                End If
            Next
        Next
    End With

    Set EnumerateColoredLevelLayers = cResult

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.EnumerateColoredLevelLayers", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Returns the peOBJ_MTYPES_LGDTYPES that would be produced for a
'                   given BuiltInShapeType. Used to filter the DataShapeTypes iteration.
'-- Prerequisites : none
'-- Invoked       : Me>ComputeItemsForLegendType, >LegendTypeOfDataShapeType, >LoadTableLegends
'-- Args          : v - a BuiltInShapeType value
'-- Returns       : peOBJ_MTYPES_LGDTYPES, or 0 if the type is unsupported
'----------------------------------------------------------
Private Function LegendTypeFromBuiltInShapeType(ByVal v As Variant) As peOBJ_MTYPES_LGDTYPES

    On Error GoTo ErrH:

Dim lPseudoSctColor As Long
Dim lPseudoLabel    As Long

    With Me.ParentMap.Parent.MapsChartTypes

    lPseudoSctColor = .BuiltInShapeTypeForSectorsColor
    lPseudoLabel = .DefaultBuiltinTypeForDShapeLabel

    '-- Pseudo-types first (not Excel chart types), then delegate real chart type identifying to the registry
    Select Case CLng(v)
        Case lPseudoSctColor
            LegendTypeFromBuiltInShapeType = peOBJ_MTYPES_LGDTYPE_CLASSBOUNDS
        Case lPseudoLabel
            LegendTypeFromBuiltInShapeType = peOBJ_MTYPES_LGDTYPE_CATEGORICAL
        Case Else
            LegendTypeFromBuiltInShapeType = .GetLegendType(CLng(v))
    End Select

    End With

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.LegendTypeFromBuiltInShapeType", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Excel object family (peIDS_MAPOBJ_EXLTYPES) implied by a legend type.
'-- Invoked       : Me>GetNextSerial, >ReconcileLegendItems, >SetGraduatedScope
'-- Args          : eLgdType - legend type
'-- Returns       : peLabel / peShape / peChart ; peNone if unsupported here
'----------------------------------------------------------
Private Function LegendTypeToMapExlType( _
    ByVal eLgdType As peOBJ_MTYPES_LGDTYPES) As peIDS_MAPOBJ_EXLTYPES
    
    On Error GoTo ErrH:
    
    Select Case eLgdType
        Case peOBJ_MTYPES_LGDTYPE_CLASSBOUNDS
            LegendTypeToMapExlType = peColor
        Case peOBJ_MTYPES_LGDTYPE_CATEGORICAL
            LegendTypeToMapExlType = peLabel
        Case peOBJ_MTYPES_LGDTYPE_GEOCODED
            LegendTypeToMapExlType = peShape
        Case peOBJ_MTYPES_LGDTYPE_GRADUATED, peOBJ_MTYPES_LGDTYPE_COMPOSITION, _
             peOBJ_MTYPES_LGDTYPE_SERIESKEY, peOBJ_MTYPES_LGDTYPE_DISTRIBUTION
            LegendTypeToMapExlType = peChart
        Case Else
            LegendTypeToMapExlType = peNone
    End Select
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.LegendTypeToMapExlType", Err.Description, Erl

End Function

'--------------------------
' Rebuild / serial
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Returns the next available serial for a new InstanceUID,
'                   scoped to a LegendType's ExlType. max+1 (not count+1) is
'                   robust to serial gaps left by deletions ; clamped to 99.
'-- Invoked       : Me>AddLegendShape
'-- Args          : eType - legend type the serial is scoped to
'-- Returns       : the next free serial (1..99)
'----------------------------------------------------------
Private Function GetNextSerial(ByVal eType As peOBJ_MTYPES_LGDTYPES) As Integer

Dim mxLgndShp   As mxLegendShape
Dim eExlType    As peIDS_MAPOBJ_EXLTYPES
Dim iSerial     As Integer
Dim iMax        As Integer

    '-- The serial is unique per ExlType, not per legend type : several types share one
    '   (GRADUATED/COMPOSITION/SERIESKEY/DISTRIBUTION -> peChart), and two legends would get the same
    '   InstanceUID
    eExlType = LegendTypeToMapExlType(eType)

    iMax = 0
    For Each mxLgndShp In ciLegendShapes
        If LegendTypeToMapExlType(mxLgndShp.LegendType) = eExlType Then
            iSerial = CInt(Me.MapIDsHandler.GetIDSerialNumber(mxLgndShp.InstanceUID))
            If iSerial > iMax Then iMax = iSerial
        End If
    Next

    GetNextSerial = iMax + 1
    If GetNextSerial > 99 Then GetNextSerial = 99

End Function

'----------------------------------------------------------
'-- Purpose       : Returns the legend items a ufFormatting2 control addresses, from the source
'                   the control stands for. A colors-scale item answers to its level, a per-data item
'                   to its token, a chart-scoped item (composition, categorical, unified graduated)
'                   to any control of its type.
'-- Prerequisites : none - an empty Collection when nothing matches, the caller decides
'-- Invoked       : mxUfCtrlEventsHFormatting2>LgdOrdr, >LgdTitl, >LgndVis, >PushLegendNumberFormat,
'                   >SyncLegendControls
'-- Args          : sTypeUID - the source DataShapeType InstanceUID (_sctClr_T01, _barCht_T02...)
'                   sToken   - the token the control carries (data _D0n or container _C0n)
'                   sLevel   - the level the control carries
'-- Returns       : Collection of mxLegendShape, keyed by InstanceUID
'----------------------------------------------------------
Public Function FindBySource( _
    ByVal sTypeUID As String, _
    ByVal sToken As String, _
    ByVal sLevel As String) As Collection

    On Error GoTo ErrH:

Dim cFound  As Collection
Dim mxLeg   As mxLegendShape

    Set cFound = New Collection
    For Each mxLeg In ciLegendShapes
        If Not mxLeg.SourceDataShapeType Is Nothing Then
            If mxLeg.SourceDataShapeType.InstanceUID = sTypeUID Then
                Select Case True
                    Case mxLeg.LegendType = peOBJ_MTYPES_LGDTYPE_CLASSBOUNDS
                        If mxLeg.SourceLevel = sLevel Then cFound.Add mxLeg, mxLeg.InstanceUID
                    Case mxLeg.LegendType = peOBJ_MTYPES_LGDTYPE_CATEGORICAL     'level-scoped : one item per level
                        If mxLeg.SourceLevel = sLevel Then cFound.Add mxLeg, mxLeg.InstanceUID
                    Case Len(mxLeg.SourceToken) > 0                             'one item per data
                        If mxLeg.SourceToken = sToken Then cFound.Add mxLeg, mxLeg.InstanceUID
                    Case Else                                                   'one item for the whole chart
                        cFound.Add mxLeg, mxLeg.InstanceUID
                End Select
            End If
        End If
    Next
    Set FindBySource = cFound

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.FindBySource", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The legend type a DataShapeType is represented by - public face of
'                   LegendTypeFromBuiltInShapeType (pseudo-types first, then the chart-types registry)
'-- Prerequisites : sTypeUID exists in ParentMap.DataShapeTypes (fail-loud otherwise)
'-- Invoked       : mxUfCtrlEventsHFormatting2>RefreshLegendsOfControl, >SyncLegendControls
'-- Args          : sTypeUID - the DataShapeType InstanceUID
'-- Returns       : peOBJ_MTYPES_LGDTYPES, 0 when the type has no legend representation
'----------------------------------------------------------
Public Function LegendTypeOfDataShapeType(ByVal sTypeUID As String) As peOBJ_MTYPES_LGDTYPES

    On Error GoTo ErrH:

    LegendTypeOfDataShapeType = LegendTypeFromBuiltInShapeType(Me.ParentMap.DataShapeTypes(sTypeUID).BuiltInShapeType)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.LegendTypeOfDataShapeType", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Wrapper for ThisWorkbook.Maps.MapsLocalizer.GetText function
'-- Prerequisites : none
'-- Invoked       : Me>ComputeClassBoundsInputs, >ComputeGeocodedInputs, >FormatBoundLabel,
'                   >FormatClassBoundLabel, >GroupCalcCaption, >GroupLegendTitle, >Layout, >LevelTitle, >SigmaLabel
'-- Args          : sStringID = string key ; sLang = optional language override
'-- Returns       : localized text
'----------------------------------------------------------
Private Function GetText(ByVal sStringID As String, Optional ByVal sLang As String = "") As String

    On Error GoTo ErrH:
    
    GetText = Me.ParentMap.Parent.MapsLocalizer.GetText(sStringID, sLang)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxLegendShapes.GetText", Err.Description, Erl

End Function


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
    #If mxDEBUG Then
    plLegendShapesInstances = plLegendShapesInstances + 1
    #End If
    Set ciLegendShapes = New Collection
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plLegendShapesInstances = plLegendShapesInstances - 1
    #End If
End Sub
