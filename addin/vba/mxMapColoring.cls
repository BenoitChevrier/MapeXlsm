VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapColoring"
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
' Class name    : mxMapColoring
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxMapColoring
' Purpose       : Owns the coloring policy of a map, level by level and sector layer by sector layer :
'                 which classification method fills the thresholds, what those thresholds are, which palette
'                 family turns them into colors, and every parameter of both.
'                 Applies the result to the sectorshape objects
'                 Two independent axes on purpose :
'                   - Discretization : value -> class
'                                     (quantiles, equal intervals, fixed intervals around a pivot, standard deviation, manual)
'                   - Palette        : class -> color (sequential, diverging, categorial)
'                 The state lives in the SettingsForColoring gpcTable, persisted as a whole by mxMapBackupSheet
' Depends on    : mxMap, mxSectorShapes, mxMapIDsHandler, gpcTable, gpcSortableList, gpcDictionary
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Public  Enum peFCT_UFFRMT_COLORREGIMES                                                : where a level takes its colors : its own data, or the groups
' Public  Enum peFCT_UFFRMT_DSCRETZN_OPTIONS                                            : the classification methods : quantiles, equal or fixed intervals, standard deviation, categories
' Public  Enum peFCT_UFFRMT_CPALETTE_OPTIONS                                            : the palette families : sequential, diverging, qualitative
'--------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' Parent                                mxMap                               Read-Write  : write-once
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
' SettingsForColoring                   gpcTable                            Read-Write  : per-level colors / thresholds / parameters
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
'
'=== SettingsForColoring persistance ===
' Public  InitSettingsForColoring       ()                                              : seeds the SettingsForColoring table
' Public  SaveSettingsForColoring       ()                                              : persists SettingsForColoring to the backup
' Public  LoadSettingsForColoring       ()                                              : restores SettingsForColoring from the backup
' Public  RestoreSettingsForColoring    (ByVal gpcSnapshot As gpcTable)                 : puts back the coloring settings of a snapshot
'
' === Values discretization ===
' Public  ApplyDiscretization           (ByVal iSctrsLayerNbr As Integer, _
'                                        ByVal sLvl As String)                          : recomputes thresholds with the level's own method
' Public  DiscretizeByQuantiles         (ByVal iSctrsLayerNbr As Integer, _
'                                        ByVal sLvl As String)                          : equal-count thresholds
' Public  DiscretizeByEqualIntervals    (ByVal iSctrsLayerNbr As Integer, _
'                                        ByVal sLvl As String)                          : equal-width thresholds over the range
' Public  DiscretizeByFixedIntervals    (ByVal iSctrsLayerNbr As Integer, _
'                                        ByVal sLvl As String)                          : fixed-width bands around a pivot
' Public  SeedFixedIntervals            (ByVal iSctrsLayerNbr As Integer, _
'                                        ByVal sLvl As String)                          : round pivot and size derived from the level's values
' Public  DiscretizeByStandardDeviation (ByVal iSctrsLayerNbr As Integer, _
'                                        ByVal sLvl As String)                          : bands one standard deviation wide around the mean
' Public  DiscretizeByCategories        (ByVal iSctrsLayerNbr As Integer, _
                                         ByVal sLevel As String)                        : builds the CATEGORY table of a level
' Private GetLevelDataValues            (ByVal iSctrsLayerNbr As Integer, _
'                                        ByVal sLvl As String) As Variant               : the level's values (Empty if none numeric)
' Public  CountClassifiedGroups         (ByVal iSctrsLayerNbr As Integer) As Integer    : groups carrying a value = the group level's classes cap
'
' === Colors calculations ===
' Public  LevelColorsCalculation                (ByVal iSctrsLayerNbr As Integer, _
'                                        ByVal sLvl As String) As Variant()             : the level's color scale, palette family applied
' Private CalculateColorsForSequentialPalette _
'                                       (iCount, dblHue, dblHue2, iContrast, _
'                                        dblChroma) As Variant()                        : OKLCH ramp, light to dark, the hue gliding from one to the other
' Private CalculateColorsForDivergingPalette _
'                                       (iCount, dblHue, dblHue2, iContrast, _
'                                        dblChroma) As Variant()                        : two OKLCH arms meeting on a light neutral centre
' Private CalculateColorsForQualitativePalette _
'                                       (iCount, dblHue, dblL, dblL2, dblChromaShare, _
'                                        bAlternate) As Variant()                       : iCount hues spread evenly around the OKLCH circle
' Private DarkestLightness              (ByVal iContrast As Integer) As Double          : the OKLCH lightness of a ramp's darkest class
'
' === Color schemes ===
' Public  SchemesOfFamily               (ByVal ePalette) As Variant                     : the scheme IDs of a family, its default first, Custom last
' Public  CustomSchemeID                (Property Get) As String                        : the ID of the Custom scheme
' Public  GetSchemeParameters           (iLyr, sLvl, ByRef lHue, lHue2, iContrast)      : the hues and contrast the level's scheme paints with
' Public  AdoptSchemeAsCustom           (ByVal iSctrsLayerNbr, ByVal sLvl)              : turns the level's preset into Custom, from its own values
' Private ReadSchemeParameters          (iLyr, sLvl, sScheme, ByRef ...)                : every parameter of a scheme, preset or Custom
' Private PresetParameters              (sScheme, ByRef ...) As Boolean                 : the parameters of one preset
' Private IsSchemeOfFamily              (sScheme, ePalette) As Boolean                  : True when a scheme belongs to a family
'
' === Map coloring procedures ===
' Public  ColorAllSectors                (Optional ByVal bDiscretize As Boolean = True)  : colors sectors on map drawing, or repaints them
' Public  ApplyColoring                 (ByVal iSctrsLayerNbr As Integer, _
'                                        ByVal sLvl As String)                          : colors a level then updates legend and saves
' Private ColorSectorsAsGroups          (ByVal iSctrsLayerNbr As Integer)               : colors sectors as groups
' Public  ColorSectorsAsSectors         (ByVal iSctrsLayerNbr As Integer, _
'                                        ByVal sLvl As String, _
'                                        Optional bCalculate As Boolean = True)         : fills sector shapes from SettingsForColoring
' Public  UnColorSectorShapes           (ByVal iSctrsLayerNbr As Integer, _
'                                        ByVal sLvl As String)                          : clears the fill of a level's sector shapes
' Private ColorBandIndexOfValue         (ByVal iSctrsLayerNbr As Integer, _
'                                        ByVal sLvl As String, _
'                                        ByVal vValue As Variant) As Integer            :
' Public  GetGroupClassIndex            (ByVal iSctrsLayerNbr As Integer, _
'                                        ByVal mxSctGrp As mxSectorsGroup) As Integer   : the class a group falls into (0 = none)

' Public  UncolorRemovedLayers          ()                                              : gives back the default fill to the layers whose colors were removed
'
'=== Parameters, all addressed by (sector layer, level) ===
' Public  SetFillVisible / GetFillVisible                                               : is fill visible ?
' Public  SetColorsCount / GetColorsCount                                               : number of classes
' Public  SetColorRegime / GetColorRegime                                               : color by sectors / by groups
' Public  SetDataDiscretizationType / GetDataDiscretizationType                         : which producer fills the thresholds
' Public  SetCategoryValue / GetCategoryValue                                           : category values
' Public  SetClassBound / GetClassBound                                                 : one threshold
' Public  SetPivot / GetPivot                                                           : fixed intervals, pivot
' Public  SetIntervalSize / GetIntervalSize                                             : fixed intervals, band width
' Public  SetIntervalsPerSide / GetIntervalsPerSide                                     : fixed intervals, bands per side
' Public  SetPaletteType / GetPaletteType                                               : palette family
' Public  SetScheme / GetScheme                                                         : color scheme, preset or Custom
' Public  SetReversed / GetReversed                                                     : colors in reverse order
' Public  SetHue / GetHue                                                               : first hue, OKLCH degrees (Custom)
' Public  SetHue2 / GetHue2                                                             : second hue, OKLCH degrees (Custom)
' Public  SetLuminance / GetLuminance                                                   : contrast, 1..20 (Custom)
' Public  SetSectorColor / GetSectorColor                                               : one class color
' Public  SetGroupColor / GetGroupColor                                                 : one group color
' Public  SetDefaultColor / GetDefaultColor                                             : the no-data color
'
' === Computation helpers ===
' Private Percentile                    (ByVal Arg1, ByVal Arg2) As Double              : worksheet Percentile wrapper
' Private Average                       (ByVal Arg1) As Double                          : worksheet Average wrapper
' Private StdDeviation                  (ByVal Arg1) As Double                          : worksheet StDevP wrapper
' Private RoundStep                     (ByVal dblRaw As Double) As Double              : the round step (1, 2, 2.5, 5 x 10^n) at or above a value
'
'--------------------------------------


Option Explicit

'----- Class properties variables
Private cpParent                        As mxMap
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler
Private cpSettingsForColoring           As gpcTable

'----- Class constants
'- SettingsForColoring row keys, each one prefixed by the sector layer number when composed.
Private Const csKEY_BANDBOUND           As String = "_BandBound"
Private Const csKEY_COLOR               As String = "_Color"
Private Const csKEY_DEFAULTCOLOR        As String = "_DefaultColor"
Private Const csKEY_COLORSCOUNT         As String = "_ColorsCount"
Private Const csKEY_HUE                 As String = "_Hue"
Private Const csKEY_HUE2                As String = "_Hue2"
Private Const csKEY_LUMINANCE           As String = "_Luminance"
Private Const csKEY_DSCRETZNTYPE        As String = "_DiscretizationType"
Private Const csKEY_PALETTETYPE         As String = "_PaletteType"
Private Const csKEY_PIVOT               As String = "_Pivot"
Private Const csKEY_INTERVALSIZE        As String = "_IntervalSize"
Private Const csKEY_INTERVALSPERSIDE    As String = "_IntervalsPerSide"
Private Const csKEY_FILLVISIBLE         As String = "_FillVisible"
Private Const csKEY_GROUPCOLOR          As String = "_GroupColor"
Private Const csKEY_COLORREGIME         As String = "_ColorRegime"
Private Const csKEY_CATVALUE            As String = "_CatValue"
Private Const csKEY_SCHEME              As String = "_Scheme"
Private Const csKEY_REVERSED            As String = "_Reversed"

Private Const csCATEGORY_TEXTGUARD      As String = "'"     'keeps a text category text in the backup cell (Me>SetCategoryValue)

'- Above this constant, an unordered palette stops being readable : neighbouring hues merge. Values
'  beyond the cap fall into the default color rather than being silently colored wrong
Private Const ciMAX_CATEGORIES          As Integer = 12

'- OKLCH ramps, tuned on screen. The lightest class stays off-white and keeps 45 % of the peak chroma : a
'  near-white light end reads as grey and dull at 12 classes
Private Const cdblPI                    As Double = 3.14159265358979
Private Const cdblOK_TOP_SEQUENTIAL     As Double = 0.93    'lightness of a sequential ramp's lightest class
Private Const cdblOK_TOP_DIVERGING      As Double = 0.94    'lightness of a diverging ramp's centre
Private Const cdblOK_DARK_CONTRAST0     As Double = 0.95    'darkest lightness at contrast 0 (no ramp)...
Private Const cdblOK_DARK_CONTRASTMAX   As Double = 0.25    '...and at the maximum contrast : deep, never black
Private Const ciCONTRAST_MAX            As Integer = 20
Private Const cdblOK_CHROMA_BOOST       As Double = 1.15    'sequential : peak chroma, times the scheme's
Private Const cdblOK_CHROMA_FLOOR       As Double = 0.45    'sequential : share of the peak chroma kept at the light end
Private Const cdblOK_DIV_CHROMA_BOOST   As Double = 1.1     'diverging : chroma at the ends, times the scheme's
Private Const cdblOK_DIV_CHROMA_CURVE   As Double = 0.6     'diverging : < 1 brings the color back fast when leaving the centre
Private Const cdblOK_CUSTOM_CHROMA      As Double = 0.15    'Custom ramps
Private Const cdblOK_QUAL_L             As Double = 0.72    'Custom qualitative : lightness...
Private Const cdblOK_QUAL_CHROMASHARE   As Double = 0.85    '...and share of each hue's highest chroma (mxMapsDisplayUtils>MaxChroma)
'- Schemes : presets are stored by ID ; the first of each family's list is its default
Private Const csSCHEME_CUSTOM           As String = "CUSTOM"
'- Neutral fill for the out-of-group sectors : off-white, light enough not to read as a
'  category of its own, distinct enough from white not to read as a hole. = RGB(240, 240, 237)
Private Const clCOLOR_NOGROUP           As Long = 15593712
'- Custom defaults, OKLCH degrees : blue, and orange as the second hue - the default diverging pair
Private Const ciDEFAULT_HUE             As Integer = 255
Private Const ciDEFAULT_HUE2            As Integer = 50
Private Const ciDEFAULT_CONTRAST        As Integer = 12

Private Const ciDFAULT_INTERVALSPERSIDE As Integer = 2
Private Const ciDIGITSCOUNT             As Integer = 4


'----------------------------------------------------------
' Public enumerations
'----------------------------------------------------------

'-- Which source fills a level's sector colors. A third axis, orthogonal to the two others :
'   classification and palette keep describing how data is colored, and stay computed and
'   persisted while the group regime is on - so switching back shows the current settings,
'   not the ones frozen at the switch. Data is 0 on purpose : that is what an absent backup
'   key means, i.e. every map saved before this field keeps the historical behaviour
Public Enum peFCT_UFFRMT_COLORREGIMES
    peFCT_UFFRMT_COLORREGIME_DATA = 0
    peFCT_UFFRMT_COLORREGIME_GROUP = 1
End Enum


'-- Classification method : which producer filled the thresholds. Quantiles is 0 on purpose,
'   because that is what an absent backup key means - i.e. every map saved before the field
'   existed keeps the historical behaviour
Public Enum peFCT_UFFRMT_DSCRETZN_OPTIONS
    peFCT_UFFRMT_DSCRETZN_QUANTILES = 0
    peFCT_UFFRMT_DSCRETZN_MANUAL
    peFCT_UFFRMT_DSCRETZN_EQUALINTERVALS
    peFCT_UFFRMT_DSCRETZN_FIXEDINTERVALS
    peFCT_UFFRMT_DSCRETZN_STDDEVIATION
    peFCT_UFFRMT_DSCRETZN_CATEGORIES
End Enum

'-- Color palette family. An axis of its own : it does not depend on which producer filled the
'   thresholds. Ordered classes take sequential or diverging ; categories will need a
'   qualitative one, which belongs to the group-coloring work
Public Enum peFCT_UFFRMT_CPALETTE_OPTIONS
    peFCT_UFFRMT_CPALETTE_SEQUENTIAL = 0
    peFCT_UFFRMT_CPALETTE_DIVERGING = 1
    peFCT_UFFRMT_CPALETTE_QUALITATIVE = 2
End Enum


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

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

'''''''''''''''''''
' SettingsForColoring
'''''''''''''''''''
Public Property Set SettingsForColoring(ByVal gpcTbl As gpcTable)
    Set cpSettingsForColoring = gpcTbl
End Property

Public Property Get SettingsForColoring() As gpcTable
    Set SettingsForColoring = cpSettingsForColoring
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------


'--------------------------
' SettingsForColoring persistance
'--------------------------

'------------------------------------------------
'-- Purpose       : Initializes SettingsForColoring Table
'-- Prerequisites : Me.Parent.MapLevels and Me.Parent.SectorsLayersCount must initialized
'-- Invoked       : mxMap>DrawMap ; mxMaps>LoadMap
'-- Args          : None
'------------------------------------------------
Public Sub InitSettingsForColoring()

    On Error GoTo ErrH:

Dim dct              As gpcDictionary
Dim mxSctGrp         As mxSectorsGroup
Dim sKey             As String
Dim avColorsValues()
Dim sListID          As String
Dim i                As Long, j As Long, k As Long

    '-- the same table is emptied, never replaced : it knows the backup block it was read from or written to,
    '   which gpcTable>ToSheet clears at the next save
    If cpSettingsForColoring Is Nothing Then Set cpSettingsForColoring = New gpcTable Else cpSettingsForColoring.Clear
    Set dct = Me.Parent.MapLevels 'N.B: necessary to avoid dct.Keys to throw an error as MapLevels is defined as object
    
    For i = 0 To dct.Count - 1
        sListID = dct.Keys(i)
        With cpSettingsForColoring
            .AddNewList sListID
            For j = 1 To Me.Parent.SectorsLayersCount
                For k = 1 To Me.Parent.DefaultColorsCount - 1
                    .AddToList sListID, j & csKEY_BANDBOUND & Me.MapIDsHandler.MakeTwoDigitsSerial(k), 0
                    .AddToList sListID, j & csKEY_COLOR & Me.MapIDsHandler.MakeTwoDigitsSerial(k), 0
                Next
                .AddToList sListID, j & csKEY_DSCRETZNTYPE, peFCT_UFFRMT_DSCRETZN_QUANTILES
                '-- the groups are categories, not ranks : their level is qualitative by default,
                '   which is what sizes their hues by the groups rather than by the bands count
                .AddToList sListID, j & csKEY_PALETTETYPE, _
                    IIf(Me.MapIDsHandler.IsGroupLevel(sListID), _
                        peFCT_UFFRMT_CPALETTE_QUALITATIVE, peFCT_UFFRMT_CPALETTE_SEQUENTIAL)
                '-- the family's default scheme (Me>SchemesOfFamily, first entry)
                .AddToList sListID, j & csKEY_SCHEME, _
                    Me.SchemesOfFamily(IIf(Me.MapIDsHandler.IsGroupLevel(sListID), _
                        peFCT_UFFRMT_CPALETTE_QUALITATIVE, peFCT_UFFRMT_CPALETTE_SEQUENTIAL))(0)
                .AddToList sListID, j & csKEY_REVERSED, False
                .AddToList sListID, j & csKEY_COLORREGIME, peFCT_UFFRMT_COLORREGIME_DATA
                .AddToList sListID, j & csKEY_COLOR & Me.MapIDsHandler.MakeTwoDigitsSerial(k), 0
                .AddToList sListID, j & csKEY_DEFAULTCOLOR, vbWhite
                .AddToList sListID, j & csKEY_COLORSCOUNT, Me.Parent.DefaultColorsCount
                .AddToList sListID, j & csKEY_HUE, ciDEFAULT_HUE
                .AddToList sListID, j & csKEY_HUE2, ciDEFAULT_HUE2
                .AddToList sListID, j & csKEY_LUMINANCE, ciDEFAULT_CONTRAST
                .AddToList sListID, j & csKEY_PIVOT, 0
                .AddToList sListID, j & csKEY_INTERVALSIZE, 0
                .AddToList sListID, j & csKEY_INTERVALSPERSIDE, 2
                .AddToList sListID, j & csKEY_FILLVISIBLE, True
            Next
        End With
    Next
    
'---- One color row per group, on the level "0" list created just above
    For j = 1 To Me.Parent.SectorsLayersCount
        avColorsValues = LevelColorsCalculation(j, Me.MapIDsHandler.SetIDLevelID(peLevel0))
        i = 0
        For Each mxSctGrp In Me.Parent.SectorsGroups
        '-- the hue index advances on the group, never on what is missing : group 4 keeps hue 4
        '   even when row 3 already existed and was skipped
            If mxSctGrp.GroupID <> Me.MapIDsHandler.GetIDDefaultGroupID Then i = i + 1

            sKey = j & csKEY_GROUPCOLOR & mxSctGrp.GroupID
            If Not Me.SettingsForColoring.RowsHeaders.Exists(sKey) Then
                If mxSctGrp.GroupID = Me.MapIDsHandler.GetIDDefaultGroupID Then
                    Me.SetGroupColor j, mxSctGrp.GroupID, clCOLOR_NOGROUP
                Else
                    Me.SetGroupColor j, mxSctGrp.GroupID, avColorsValues(i)
                End If
            End If
        Next
    Next j

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.InitSettingsForColoring", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Saves SettingsForColoring to back up sheet
'-- Prerequisites : SettingsForColoring ; MapBackupSheet
'-- Invoked       : Me>ApplyColoring ; mxMap>InitDShpTypesDataDShapes, >ApplyDataToMap
'-- Args          : None
'----------------------------------------------------------
Public Sub SaveSettingsForColoring()
    
    On Error GoTo ErrH:
    
        Me.Parent.MapBackupSheet.SaveTableSettingsForColoring
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.SaveSettingsForColoring", Err.Description, Erl
 
End Sub

'----------------------------------------------------------
'-- Purpose       : Loads SettingsForColoring table from back up sheet
'-- Prerequisites : MapBackupSheet
'-- Invoked       : mxMaps>LoadMap
'-- Args          : none
'----------------------------------------------------------
Public Sub LoadSettingsForColoring()

    On Error GoTo ErrH:

    If Me.SettingsForColoring Is Nothing Then Set Me.SettingsForColoring = New gpcTable
    Me.Parent.MapBackupSheet.LoadTableSettingsForColoring Me.SettingsForColoring
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.LoadSettingsForColoring", Err.Description, Erl
 
End Sub

'----------------------------------------------------------
'-- Purpose       : Puts back the coloring settings of a formatting snapshot, then persists them
'-- Prerequisites : Me>SettingsForColoring is set ; gpcSnapshot is a clone of it (mxMapShapes>SaveFormattingSnapshot)
'-- Invoked       : mxMapShapes>RestoreFormattingSnapshot
'-- Args          : gpcSnapshot - the snapshot table, left untouched : a second restore reads it again
'-- N.B           : the same table is refilled, never replaced : it knows its backup block (Me>InitSettingsForColoring).
'                   Lists are copied the gpcTable>Clone way
'----------------------------------------------------------
Public Sub RestoreSettingsForColoring(ByVal gpcSnapshot As gpcTable)

    On Error GoTo ErrH:

Dim gpcList     As gpcSortableList
Dim sListID     As String
Dim i           As Long

    cpSettingsForColoring.Clear
    For i = 1 To gpcSnapshot.Count
        sListID = gpcSnapshot.GetList(i).ListID
        '-- gpcSortableList>Clone refuses the source ID while the source sits in a table : temporary ID, then renamed
        Set gpcList = gpcSnapshot.GetList(i).Clone(sListID & "_cloning")
        gpcList.ListID = sListID
        cpSettingsForColoring.AddExistingList gpcList
    Next i

    Me.SaveSettingsForColoring

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.RestoreSettingsForColoring", Err.Description, Erl

End Sub


'--------------------------
' Values discretization
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Recomputes the thresholds of a level with its own classification method
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>ColorAllSectors ; mxUfCtrlEventsHFormatting2>ClasfTp, >ClcBnds,
'                   >RecomputeFixedIntervals ; mxSectorsGroups>RecalculateGroupValuesOfType
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key
'----------------------------------------------------------
Public Sub ApplyDiscretization(ByVal iSctrsLayerNbr As Integer, ByVal sLvl As String)

    On Error GoTo ErrH:

Dim iCap As Integer

'---- Group level : never more classes than groups carrying a value, the extra ones would be empty in the
'     legend. The form and the drawing both pass here. The two methods that derive their count are left
'     alone : categories cannot exceed it, fixed intervals keep their 2N, where an empty band says "no
'     group in that range"
    If Me.MapIDsHandler.IsGroupLevel(sLvl) Then
        Select Case Me.GetDataDiscretizationType(iSctrsLayerNbr, sLvl)
            Case peFCT_UFFRMT_DSCRETZN_FIXEDINTERVALS, peFCT_UFFRMT_DSCRETZN_CATEGORIES
                'derived count : nothing to cap
            Case Else
                iCap = Me.CountClassifiedGroups(iSctrsLayerNbr)
                If iCap > 0 And Me.GetColorsCount(iSctrsLayerNbr, sLvl) > iCap Then _
                    Me.SetColorsCount iSctrsLayerNbr, sLvl, iCap
        End Select
    End If

    Select Case Me.GetDataDiscretizationType(iSctrsLayerNbr, sLvl)

        Case peFCT_UFFRMT_DSCRETZN_QUANTILES
            DiscretizeByQuantiles iSctrsLayerNbr, sLvl

        Case peFCT_UFFRMT_DSCRETZN_EQUALINTERVALS
            DiscretizeByEqualIntervals iSctrsLayerNbr, sLvl

        Case peFCT_UFFRMT_DSCRETZN_MANUAL
            'nothing to compute
        
        Case peFCT_UFFRMT_DSCRETZN_FIXEDINTERVALS
            DiscretizeByFixedIntervals iSctrsLayerNbr, sLvl

        Case peFCT_UFFRMT_DSCRETZN_STDDEVIATION
            DiscretizeByStandardDeviation iSctrsLayerNbr, sLvl
            
        Case peFCT_UFFRMT_DSCRETZN_CATEGORIES
            DiscretizeByCategories iSctrsLayerNbr, sLvl

        Case Else 'default is quantiles
            DiscretizeByQuantiles iSctrsLayerNbr, sLvl

    End Select

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.ApplyDiscretization", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Computes the color quantiles for a level from its numeric data and stores them in SettingsForColoring
'-- Prerequisites : Me>Parent>Data holds the color values for the layer
'-- Invoked       : Me>ApplyDiscretization
'-- Args          : iSctrsLayerNbr = sectors layer (1 to 4) ; sLvl = level key
'-- N.B           : one producer of thresholds among several - the values themselves come
'                   from GetLevelDataValues, shared with every other method
'----------------------------------------------------------
Public Sub DiscretizeByQuantiles(ByVal iSctrsLayerNbr As Integer, ByVal sLvl As String)

    On Error GoTo ErrH:

Dim avDataToDiscretize  As Variant
Dim iColorsCount        As Integer
Dim i                   As Long
Const iDigitsCount      As Integer = 4 'N.B:constant

    avDataToDiscretize = GetLevelDataValues(iSctrsLayerNbr, sLvl)
    If IsEmpty(avDataToDiscretize) Then Exit Sub      'no numeric value : message already issued

    iColorsCount = GetColorsCount(iSctrsLayerNbr, sLvl)

'---- Calculates quantiles and saves them in SettingsForColoring
    For i = 1 To iColorsCount - IIf(iColorsCount > 2, 1, 0) 'NB : count of quantiles is always equal to count of colors minus 1 for colors count > 2
        Me.SetClassBound iSctrsLayerNbr, sLvl, i, Round(Percentile(avDataToDiscretize, i / iColorsCount), iDigitsCount)
    Next

'---- Sets data discretization type
    Me.SetDataDiscretizationType iSctrsLayerNbr, sLvl, peFCT_UFFRMT_DSCRETZN_QUANTILES

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.DiscretizeByQuantiles", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Computes equal-interval thresholds for a level :
'                   the value range split into N bands of identical width, stored in SettingsForColoring
'-- Prerequisites : Me>Parent>Data holds the color values for the layer
'-- Invoked       : Me>ApplyDiscretization
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key
'-- N.B           : bounds are round and comparable from one map edition to the next, unlike
'                   quantiles whose bounds move with the data. Threshold count follows
'                   DefineFillColor, which is the consumer and therefore makes the rule
'----------------------------------------------------------
Public Sub DiscretizeByEqualIntervals(ByVal iSctrsLayerNbr As Integer, ByVal sLvl As String)

    On Error GoTo ErrH:

Dim avDataToDiscretize  As Variant
Dim dblMin              As Double, dblMax As Double
Dim bFirst              As Boolean
Dim iColorsCount        As Integer, iThresholds As Integer
Dim i                   As Long
Const iDigitsCount      As Integer = 4 'N.B:constant

    avDataToDiscretize = GetLevelDataValues(iSctrsLayerNbr, sLvl)
    If IsEmpty(avDataToDiscretize) Then Exit Sub      'no numeric value : message already issued

    iColorsCount = GetColorsCount(iSctrsLayerNbr, sLvl)

'---- Range over the numeric values only : the array may carry text cells
    bFirst = True
    For i = LBound(avDataToDiscretize) To UBound(avDataToDiscretize)
        If IsNumeric(avDataToDiscretize(i)) Then
            If bFirst Then
                dblMin = CDbl(avDataToDiscretize(i)): dblMax = dblMin: bFirst = False
            ElseIf CDbl(avDataToDiscretize(i)) < dblMin Then
                dblMin = CDbl(avDataToDiscretize(i))
            ElseIf CDbl(avDataToDiscretize(i)) > dblMax Then
                dblMax = CDbl(avDataToDiscretize(i))
            End If
        End If
    Next i

'---- Thresholds : min + (max - min) * i / N
    iThresholds = IIf(iColorsCount < 2, 1, iColorsCount - 1)
    For i = 1 To iThresholds
        Me.SetClassBound iSctrsLayerNbr, sLvl, i, _
            Round(dblMin + (dblMax - dblMin) * i / iColorsCount, iDigitsCount)
    Next i

'---- Sets data discretization type
    Me.SetDataDiscretizationType iSctrsLayerNbr, sLvl, peFCT_UFFRMT_DSCRETZN_EQUALINTERVALS

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.DiscretizeByEqualIntervals", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Computes fixed-interval thresholds around a pivot :
'                   N bands of width T on each side, so the bounds are round and identical from one edition of
'                   the map to the next - which quantiles can never be
'-- Prerequisites : Me>SettingsForColoring is loaded ; pivot, size and count are set - seeded from
'                   the values when the method is chosen with no size yet (Me>SeedFixedIntervals)
'-- Invoked       : Me>ApplyDiscretization
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key
'-- N.B           : the colors count is derived here (2N) and written back : in this method it is not a
'                   free choice, the interface must refresh its spin button
'----------------------------------------------------------
Public Sub DiscretizeByFixedIntervals(ByVal iSctrsLayerNbr As Integer, ByVal sLvl As String)

    On Error GoTo ErrH:

Dim dblPivot    As Double, dblSize As Double
Dim iPerSide    As Integer
Dim i           As Long

    dblPivot = Me.GetPivot(iSctrsLayerNbr, sLvl)
    dblSize = Me.GetIntervalSize(iSctrsLayerNbr, sLvl)
    iPerSide = Me.GetIntervalsPerSide(iSctrsLayerNbr, sLvl)

    '-- a null width would collapse every bound onto the pivot
    If dblSize <= 0 Then
        MsgBox ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFFORMTG_MSG_TEXT_VOIDINTERVALSIZE"), vbExclamation
        Exit Sub
    End If

    '-- 2N bands, hence 2N-1 bounds : the i-th is pivot + (i - N) * size, and the N-th is
    '   the pivot itself, where the two sides meet
    Me.SetColorsCount iSctrsLayerNbr, sLvl, 2 * iPerSide
    For i = 1 To 2 * iPerSide - 1
        Me.SetClassBound iSctrsLayerNbr, sLvl, i, dblPivot + (i - iPerSide) * dblSize
    Next i

'---- Sets data discretization type
    Me.SetDataDiscretizationType iSctrsLayerNbr, sLvl, peFCT_UFFRMT_DSCRETZN_FIXEDINTERVALS

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.DiscretizeByFixedIntervals", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Seeds the fixed-intervals parameters of a level from its values : an interval size
'                   that spreads the 2N bands over the values' range, rounded up to a round step, and
'                   a pivot at the mean, rounded to a multiple of that step
'-- Prerequisites : Me>Parent>Data holds the color values for the layer
'-- Invoked       : mxUfCtrlEventsHFormatting2>ClasfTp
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key
'-- N.B           : the size and the pivot are both round, so every bound pivot + k x size is round too.
'                   Both parameters are left untouched when the level has no numeric value (message issued
'                   by GetLevelDataValues) or a null range
'----------------------------------------------------------
Public Sub SeedFixedIntervals(ByVal iSctrsLayerNbr As Integer, ByVal sLvl As String)

    On Error GoTo ErrH:

Dim avValues    As Variant
Dim dblMin      As Double, dblMax As Double, dblSum As Double
Dim dblStep     As Double
Dim iPerSide    As Integer
Dim lCount      As Long
Dim i           As Long

    avValues = GetLevelDataValues(iSctrsLayerNbr, sLvl)
    If IsEmpty(avValues) Then Exit Sub                'no numeric value : message already issued

'---- Range and mean over the numeric values only : the array may carry text cells
    For i = LBound(avValues) To UBound(avValues)
        If IsNumeric(avValues(i)) Then
            If lCount = 0 Then
                dblMin = CDbl(avValues(i)): dblMax = dblMin
            ElseIf CDbl(avValues(i)) < dblMin Then
                dblMin = CDbl(avValues(i))
            ElseIf CDbl(avValues(i)) > dblMax Then
                dblMax = CDbl(avValues(i))
            End If
            dblSum = dblSum + CDbl(avValues(i))
            lCount = lCount + 1
        End If
    Next i
    If lCount = 0 Or dblMax <= dblMin Then Exit Sub

    iPerSide = Me.GetIntervalsPerSide(iSctrsLayerNbr, sLvl)
    If iPerSide < 1 Then iPerSide = 1

'---- The size first, the pivot snapped onto its grid. Round(.., ciDIGITSCOUNT) drops the binary
'     residue of the product (0.1 x 3 = 0.30000000000000004)
    dblStep = RoundStep((dblMax - dblMin) / (2 * iPerSide))
    Me.SetIntervalSize iSctrsLayerNbr, sLvl, dblStep
    Me.SetPivot iSctrsLayerNbr, sLvl, Round(Round((dblSum / lCount) / dblStep, 0) * dblStep, ciDIGITSCOUNT)

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.SeedFixedIntervals", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Computes standard-deviation thresholds for a level : bands one standard
'                   deviation wide, laid out symmetrically around the mean
'-- Prerequisites : Me>Parent>Data holds the color values for the layer
'-- Invoked       : Me>ApplyDiscretization
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key
'-- N.B           : the i-th bound is mean + (i - N/2) * sigma, so an even class count puts
'                   the mean on a bound and an odd one centres a band on it. A null sigma
'                   means every value is identical : loud, rather than N bounds on one point
'----------------------------------------------------------
Public Sub DiscretizeByStandardDeviation(ByVal iSctrsLayerNbr As Integer, ByVal sLvl As String)

    On Error GoTo ErrH:

Dim avDataToDiscretize  As Variant
Dim dblMean             As Double, dblSigma As Double
Dim iColorsCount        As Integer
Dim i                   As Long

    avDataToDiscretize = GetLevelDataValues(iSctrsLayerNbr, sLvl)
    If IsEmpty(avDataToDiscretize) Then Exit Sub      'no numeric value : message already issued

    iColorsCount = Me.GetColorsCount(iSctrsLayerNbr, sLvl)

    dblMean = Average(avDataToDiscretize)
    dblSigma = StdDeviation(avDataToDiscretize)
    If dblSigma <= 0 Then
        MsgBox ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFFORMTG_MSG_TEXT_NULLSTDDEVIATION"), vbExclamation
        Exit Sub
    End If

    For i = 1 To iColorsCount - IIf(iColorsCount > 2, 1, 0)
        Me.SetClassBound iSctrsLayerNbr, sLvl, i, _
            Round(dblMean + (i - iColorsCount / 2) * dblSigma, ciDIGITSCOUNT)
    Next i

'---- Sets data discretization type
    Me.SetDataDiscretizationType iSctrsLayerNbr, sLvl, peFCT_UFFRMT_DSCRETZN_STDDEVIATION

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.DiscretizeByStandardDeviation", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Builds the category table of a level : its distinct values, alphabetically
'                   ordered, one color rank each
'-- Prerequisites : Me>Parent>Data holds the column for the layer
'-- Invoked       : Me>ApplyDiscretization
'-- Args          : iSctrsLayerNbr = sectors layer ; sLevel = level key
'-- N.B           : no threshold is computed and none is used - this method is the second
'                   assignment route. The colors count is derived, like the 2N of fixed
'                   intervals : it is the number of distinct values found
'----------------------------------------------------------
Public Sub DiscretizeByCategories(ByVal iSctrsLayerNbr As Integer, ByVal sLevel As String)

    On Error GoTo ErrH:

Dim avDataToDiscretize  As Variant
Dim asDistinct()
Dim dctSeen             As gpcDictionary
Dim sValue              As String
Dim iCount              As Integer
Dim i                   As Long

    avDataToDiscretize = GetLevelDataValues(iSctrsLayerNbr, sLevel, bNumericRequired:=False)
    If IsEmpty(avDataToDiscretize) Then Exit Sub

'---- Distinct values, in one pass : deduplicated and sorted on their text, but each keeps its
'     value (dctSeen), which is what gets stored - see Me>SetCategoryValue
    Set dctSeen = New gpcDictionary
    ReDim asDistinct(1 To UBound(avDataToDiscretize) - LBound(avDataToDiscretize) + 1)
    For i = LBound(avDataToDiscretize) To UBound(avDataToDiscretize)
        sValue = CStr(avDataToDiscretize(i))
        If Len(sValue) > 0 Then
            If Not dctSeen.Exists(sValue) Then
                dctSeen(sValue) = avDataToDiscretize(i)

                iCount = iCount + 1
                asDistinct(iCount) = sValue
            End If
        End If
    Next i
    If iCount = 0 Then Exit Sub
    ReDim Preserve asDistinct(1 To iCount)

'---- Alphabetical order : the only one that does not move when the data changes, so a map keeps
'     its colors from one recompute to the next
    fmodArraysFunctions.Sort asDistinct, LBound(asDistinct), UBound(asDistinct)

'---- Cap : beyond it the extra values keep the default color, which reads as "other"
    If iCount > ciMAX_CATEGORIES Then
        MsgBox ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFFORMTG_MSG_TEXT_TOOMANYCATEGORIES"), vbInformation
        iCount = ciMAX_CATEGORIES
    End If

    Me.SetColorsCount iSctrsLayerNbr, sLevel, iCount
    For i = 1 To iCount
        Me.SetCategoryValue iSctrsLayerNbr, sLevel, CInt(i), dctSeen(asDistinct(i))
    Next i

'---- Sets discretization type
    Me.SetDataDiscretizationType iSctrsLayerNbr, sLevel, peFCT_UFFRMT_DSCRETZN_CATEGORIES

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.DiscretizeByCategories", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Color values of one level, as an array : the input every classification
'                   method works from
'-- Prerequisites : Me>Parent>Data holds the color values for the layer
'-- Invoked       : Me>DiscretizeByCategories, >DiscretizeByEqualIntervals, >DiscretizeByQuantiles,
'                   >DiscretizeByStandardDeviation, >SeedFixedIntervals
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key
'                   bNumericRequired : False for the categories method, whose values are read as they come -
'                   any column, text included. The "no numeric value" warning would be nonsense there
'-- Returns       : 1-based array of values, or an empty variant when the level carries no
'                   numeric value at all - the caller then just exits, the message is issued here
'-- N.B           : one value per sector, read on its main shape : a sector drawn in thirty pieces must not
'                   weigh thirty times in a quantile or a mean
'----------------------------------------------------------
Private Function GetLevelDataValues( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String, _
    Optional ByVal bNumericRequired As Boolean = True) As Variant

    On Error GoTo ErrH:

Dim gpcSLst             As gpcSortableList
Dim mxSctrShp           As mxSectorShape
Dim mxSctGrp            As mxSectorsGroup
Dim avValues()          As Variant
Dim bAtLeastOneNumData  As Boolean
Dim j                   As Long

    With Me.MapIDsHandler
    Set gpcSLst = _
      Me.Parent.Data.GetList(.SetSuffix(peSector, peColor, peDataObjType, .MakeTwoDigitsSerial(iSctrsLayerNbr)))
    j = 0

'---- Group level : nothing to iterate among the shapes, level 0 has none. The rows are the
'     groups, keyed by PseudoDShpId
    If .IsGroupLevel(sLvl) Then

        If gpcSLst.Count > 0 And Me.Parent.SectorsGroups.Count > 0 Then
            ReDim avValues(1 To Me.Parent.SectorsGroups.Count)
            For Each mxSctGrp In Me.Parent.SectorsGroups
                If gpcSLst.ContainsKey(mxSctGrp.PseudoDShpId) Then
                    j = j + 1
                    avValues(j) = gpcSLst(mxSctGrp.PseudoDShpId)
                    bAtLeastOneNumData = bAtLeastOneNumData Or IsNumeric(avValues(j))
                End If
            Next
            If j > 0 Then ReDim Preserve avValues(1 To j)
        End If

    ElseIf gpcSLst.Count > 0 And Me.Parent.SectorShapes.Count > 0 Then

        '---- Upper bound = the shapes iterated
        ReDim avValues(1 To Me.Parent.SectorShapes.Count)
        For Each mxSctrShp In Me.Parent.SectorShapes
            If mxSctrShp.IsMain And mxSctrShp.Level = sLvl Then
                If gpcSLst.ContainsKey(mxSctrShp.SectorSourceID) Then
                    j = j + 1
                    avValues(j) = gpcSLst(mxSctrShp.SectorSourceID)
                    bAtLeastOneNumData = bAtLeastOneNumData Or IsNumeric(avValues(j))
                End If
            End If
        Next
        If j > 0 Then ReDim Preserve avValues(1 To j)

    End If
    End With

    If bNumericRequired And bAtLeastOneNumData = False Then
        MsgBox ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFFORMTG_MSG_TEXT_NONUMERICVALUEINDATA"), vbInformation
        Exit Function
    End If

    GetLevelDataValues = avValues

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.GetLevelDataValues", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Counts the groups that carry a value on a sectors layer : the classes cap of the
'                   group level
'-- Prerequisites : SectorsGroups>CalculateAllValues has run
'-- Invoked       : Me>ApplyDiscretization ; mxUfCtrlEventsHFormatting2>ShowColorsCount
'-- Args          : iSctrsLayerNbr = sectors layer
'-- Returns       : the count, out-of-group bucket included ; 0 when the map has no group
'-- N.B           : the same rows as Me>GetLevelDataValues at the group level - the values the
'                   classes are cut from
'----------------------------------------------------------
Public Function CountClassifiedGroups(ByVal iSctrsLayerNbr As Integer) As Integer

    On Error GoTo ErrH:

Dim gpcSLst     As gpcSortableList
Dim mxSctGrp    As mxSectorsGroup

    If Not Me.Parent.AreGroupsDefined Then Exit Function

    Set gpcSLst = Me.Parent.Data.GetList(Me.MapIDsHandler.SetSuffix( _
        peSector, peColor, peDataObjType, Me.MapIDsHandler.MakeTwoDigitsSerial(iSctrsLayerNbr)))
    For Each mxSctGrp In Me.Parent.SectorsGroups
        If gpcSLst.ContainsKey(mxSctGrp.PseudoDShpId) Then CountClassifiedGroups = CountClassifiedGroups + 1
    Next

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.CountClassifiedGroups", Err.Description, Erl

End Function

'--------------------------
' Colors calculation
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Color scale of a level : its scheme (preset or Custom) in its palette family,
'                   reversed when asked
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>ColorSectorsAsGroups, >ColorSectorsAsSectors, >InitSettingsForColoring ;
'                   mxUfCtrlEventsHFormatting2>ShowPaletteSwatches
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key
'-- Returns       : array of RGB colors, 1-based, one per class ; uninitialised when a qualitative
'                   group level has no real group
'-- N.B           : the single door to the palette axis, even for groups - callers never pick a
'                   generator. Reads only : it can be called to show a scale (the form's strip)
'----------------------------------------------------------
Public Function LevelColorsCalculation( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String) As Variant()

    On Error GoTo ErrH:

Dim mxSctGrp        As mxSectorsGroup
Dim ePalette        As peFCT_UFFRMT_CPALETTE_OPTIONS
Dim avColors()      As Variant
Dim avReversed()    As Variant
Dim iCount          As Integer
Dim dblHue          As Double, dblHue2 As Double
Dim iContrast       As Integer
Dim dblChroma       As Double, dblL As Double, dblL2 As Double
Dim bAlternate      As Boolean
Dim i               As Long

    ePalette = Me.GetPaletteType(iSctrsLayerNbr, sLvl)

'---- How many colors : the groups for a qualitative group level, they are categories ; the level's
'     classes otherwise
    If Me.MapIDsHandler.IsGroupLevel(sLvl) And ePalette = peFCT_UFFRMT_CPALETTE_QUALITATIVE Then
        For Each mxSctGrp In Me.Parent.SectorsGroups
            If mxSctGrp.GroupID <> Me.MapIDsHandler.GetIDDefaultGroupID Then iCount = iCount + 1
        Next
        If iCount = 0 Then Exit Function
    Else
        iCount = CInt(Me.GetColorsCount(iSctrsLayerNbr, sLvl))
    End If

'---- The scheme's parameters, then the family's generator
    ReadSchemeParameters iSctrsLayerNbr, sLvl, Me.GetScheme(iSctrsLayerNbr, sLvl), _
                         dblHue, dblHue2, iContrast, dblChroma, dblL, dblL2, bAlternate
    Select Case ePalette
        Case peFCT_UFFRMT_CPALETTE_SEQUENTIAL
            avColors = CalculateColorsForSequentialPalette(iCount, dblHue, dblHue2, iContrast, dblChroma)
        Case peFCT_UFFRMT_CPALETTE_DIVERGING
            avColors = CalculateColorsForDivergingPalette(iCount, dblHue, dblHue2, iContrast, dblChroma)
        Case peFCT_UFFRMT_CPALETTE_QUALITATIVE
            avColors = CalculateColorsForQualitativePalette(iCount, dblHue, dblL, dblL2, dblChroma, bAlternate)
    End Select

'---- Reversed : the lightest class becomes the darkest (the low arm the high one, for diverging)
    If Me.GetReversed(iSctrsLayerNbr, sLvl) Then
        ReDim avReversed(1 To iCount)
        For i = 1 To iCount
            avReversed(i) = avColors(iCount + 1 - i)
        Next i
        avColors = avReversed
    End If

    LevelColorsCalculation = avColors

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.LevelColorsCalculation", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Builds a sequential OKLCH ramp : lightness evenly from light to dark, the hue
'                   gliding from the first to the second, the chroma peaking mid-ramp
'-- Prerequisites : none
'-- Invoked       : Me>LevelColorsCalculation
'-- Args          : iCount    - how many classes
'                   dblHue    - hue of the lightest class, OKLCH degrees
'                   dblHue2   - hue of the darkest class (= dblHue for a one-hue ramp)
'                   iContrast - 0..20, how dark the darkest class gets (Me>DarkestLightness)
'                   dblChroma - the scheme's chroma
'-- Returns       : array of RGB colors, 1-based
'-- N.B           : the classes are spaced on the perceived lightness : equal steps look equal whatever
'                   the hue and the count. No step accumulates, so no setting can leave the scale
'----------------------------------------------------------
Private Function CalculateColorsForSequentialPalette( _
    ByVal iCount As Integer, _
    ByVal dblHue As Double, ByVal dblHue2 As Double, _
    ByVal iContrast As Integer, ByVal dblChroma As Double) As Variant()

    On Error GoTo ErrH:

Dim avColors()  As Variant
Dim dblDark     As Double
Dim dblT        As Double
Dim i           As Long

    If iCount < 1 Then iCount = 1
    ReDim avColors(1 To iCount)
    dblDark = DarkestLightness(iContrast)

    For i = 1 To iCount
        If iCount = 1 Then dblT = 0.5 Else dblT = (i - 1) / (iCount - 1)
        avColors(i) = ThisWorkbook.Maps.MapsDisplayUtils.OklchToRGB( _
            cdblOK_TOP_SEQUENTIAL - (cdblOK_TOP_SEQUENTIAL - dblDark) * dblT, _
            dblChroma * cdblOK_CHROMA_BOOST * (cdblOK_CHROMA_FLOOR + (1 - cdblOK_CHROMA_FLOOR) * Sin(cdblPI * (0.08 + 0.8 * dblT))), _
            dblHue + (dblHue2 - dblHue) * dblT)
    Next i

    CalculateColorsForSequentialPalette = avColors

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.CalculateColorsForSequentialPalette", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Builds a diverging OKLCH scale : two arms meeting on a light neutral centre, the
'                   first hue darkening towards the low class and the second towards the high one
'-- Prerequisites : none
'-- Invoked       : Me>LevelColorsCalculation
'-- Args          : iCount    - how many classes
'                   dblHue    - hue of the low arm, OKLCH degrees
'                   dblHue2   - hue of the high arm
'                   iContrast - 0..20, how dark both ends get (Me>DarkestLightness)
'                   dblChroma - the scheme's chroma
'-- Returns       : array of RGB colors, 1-based
'-- N.B           : both arms share the same lightness at the same distance from the centre, so
'                   neither side dominates. An odd count puts its middle class on the centre, neutral ;
'                   an even one has none there
'----------------------------------------------------------
Private Function CalculateColorsForDivergingPalette( _
    ByVal iCount As Integer, _
    ByVal dblHue As Double, ByVal dblHue2 As Double, _
    ByVal iContrast As Integer, ByVal dblChroma As Double) As Variant()

    On Error GoTo ErrH:

Dim avColors()  As Variant
Dim dblDark     As Double
Dim dblHalf     As Double
Dim dblU        As Double, dblW As Double
Dim i           As Long

    If iCount < 1 Then iCount = 1
    ReDim avColors(1 To iCount)
    dblDark = DarkestLightness(iContrast)
    dblHalf = (iCount - 1) / 2

    For i = 1 To iCount
        '-- signed distance to the centre, -1..1 ; w = how far, whatever the side
        If dblHalf = 0 Then dblU = 0 Else dblU = (i - 1 - dblHalf) / dblHalf
        dblW = Abs(dblU)
        avColors(i) = ThisWorkbook.Maps.MapsDisplayUtils.OklchToRGB( _
            cdblOK_TOP_DIVERGING - (cdblOK_TOP_DIVERGING - dblDark) * dblW, _
            dblChroma * cdblOK_DIV_CHROMA_BOOST * dblW ^ cdblOK_DIV_CHROMA_CURVE, _
            IIf(dblU < 0, dblHue, dblHue2))
    Next i

    CalculateColorsForDivergingPalette = avColors

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.CalculateColorsForDivergingPalette", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Builds a qualitative OKLCH scale : iCount hues spread evenly around the circle,
'                   at one lightness and chroma - or two lightnesses, alternating
'-- Prerequisites : none
'-- Invoked       : Me>LevelColorsCalculation
'-- Args          : iCount     - how many colors
'                   dblHue     - hue of the first color, OKLCH degrees
'                   dblL       - lightness (of the odd colors, when alternating)
'                   dblL2      - lightness of the even colors, when alternating
'                   dblChroma  - share (0..1) of each hue's highest chroma (mxMapsDisplayUtils>MaxChroma) :
'                                every color as vivid as its hue allows. One fixed chroma for all would be
'                                capped by the weakest hue and look dull
'                   bAlternate - True : lightness alternates, which keeps neighbouring hues apart
'                                beyond 8 colors, and in greyscale
'-- Returns       : array of RGB colors, 1-based
'-- N.B           : the only family that carries no order - which is the point : groups are not
'                   ranked, and a ramp would suggest they were. Equal OKLCH lightness gives every
'                   hue the same visual weight, which HLS did not (its yellows outshone its blues)
'----------------------------------------------------------
Private Function CalculateColorsForQualitativePalette( _
    ByVal iCount As Integer, _
    ByVal dblHue As Double, ByVal dblL As Double, ByVal dblL2 As Double, _
    ByVal dblChroma As Double, ByVal bAlternate As Boolean) As Variant()

    On Error GoTo ErrH:

Dim avColors()  As Variant
Dim dblColorL   As Double
Dim dblColorHue As Double
Dim i           As Long

    If iCount < 1 Then iCount = 1
    ReDim avColors(1 To iCount)

    For i = 1 To iCount
        dblColorL = IIf(bAlternate And (i Mod 2 = 0), dblL2, dblL)
        dblColorHue = dblHue + (i - 1) * 360 / iCount
        With ThisWorkbook.Maps.MapsDisplayUtils
            avColors(i) = .OklchToRGB(dblColorL, dblChroma * .MaxChroma(dblColorL, dblColorHue), dblColorHue)
        End With
    Next i

    CalculateColorsForQualitativePalette = avColors

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.CalculateColorsForQualitativePalette", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The OKLCH lightness of a ramp's darkest class, for a contrast
'-- Prerequisites : none
'-- Invoked       : Me>CalculateColorsForDivergingPalette, >CalculateColorsForSequentialPalette
'-- Args          : iContrast - 0..ciCONTRAST_MAX
'-- Returns       : from cdblOK_DARK_CONTRAST0 (no ramp) down to cdblOK_DARK_CONTRASTMAX
'-- N.B           : a contrast outside the range is a corrupted setting : it raises
'----------------------------------------------------------
Private Function DarkestLightness(ByVal iContrast As Integer) As Double

    On Error GoTo ErrH:

    If iContrast < 0 Or iContrast > ciCONTRAST_MAX Then _
        Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxMapColoring.DarkestLightness", "Contrast out of 0.." & ciCONTRAST_MAX & " : " & iContrast

    DarkestLightness = cdblOK_DARK_CONTRAST0 - iContrast * (cdblOK_DARK_CONTRAST0 - cdblOK_DARK_CONTRASTMAX) / ciCONTRAST_MAX

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.DarkestLightness", Err.Description, Erl

End Function


'--------------------------
' Color schemes
'--------------------------

'----------------------------------------------------------
'-- Purpose       : The scheme IDs of a palette family, in the order the form lists them
'-- Prerequisites : none
'-- Invoked       : Me>GetScheme, >InitSettingsForColoring, >IsSchemeOfFamily ;
'                   mxUfCtrlEventsHFormatting2>FillSchemeComboBox
'-- Args          : ePalette - the family
'-- Returns       : 0-based array of IDs ; the first is the family's default, Custom is the last
'-- N.B           : the one list of the presets. A preset's parameters live in Me>PresetParameters,
'                   its name in Localized_Strings under UFM_UFFORMTG_CTL_VLUE_SCHM<ID>
'----------------------------------------------------------
Public Function SchemesOfFamily(ByVal ePalette As peFCT_UFFRMT_CPALETTE_OPTIONS) As Variant

    On Error GoTo ErrH:

    Select Case ePalette
        Case peFCT_UFFRMT_CPALETTE_SEQUENTIAL
            SchemesOfFamily = Array("SEQBLUE", "SEQGREEN", "SEQRED", "SEQPURPLE", "SEQORANGE", "SEQGREY", _
                                    "SEQYLBU", "SEQYLRD", "SEQGNBU", "SEQYLGN", csSCHEME_CUSTOM)
        Case peFCT_UFFRMT_CPALETTE_DIVERGING
            SchemesOfFamily = Array("DIVORBU", "DIVRDBU", "DIVPUGN", "DIVBRTQ", "DIVPKGN", "DIVPUOR", csSCHEME_CUSTOM)
        Case peFCT_UFFRMT_CPALETTE_QUALITATIVE
            SchemesOfFamily = Array("QUALLIGHT", "QUALDARK", "QUALPASTEL", "QUALVIVID", "QUALALT", csSCHEME_CUSTOM)
        Case Else
            Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxMapColoring.SchemesOfFamily", "Unknown palette family : " & ePalette
    End Select

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.SchemesOfFamily", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The ID of the Custom scheme, the one whose parameters the user sets
'-- Prerequisites : none
'-- Invoked       : mxUfCtrlEventsHFormatting2>ClrSchm
'-- Returns       : the ID
'----------------------------------------------------------
Public Property Get CustomSchemeID() As String
    CustomSchemeID = csSCHEME_CUSTOM
End Property

'----------------------------------------------------------
'-- Purpose       : The hues and contrast the level's scheme paints with - the preset's own, or the
'                   level's Custom settings
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : mxUfCtrlEventsHFormatting2>SyncPaletteControls
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key ;
'                   lHue, lHue2, iContrast - [out] what the form shows on its controls
'-- N.B           : the form shows a preset's values too : touching one of them turns the preset into
'                   Custom from there (Me>AdoptSchemeAsCustom)
'----------------------------------------------------------
Public Sub GetSchemeParameters( _
    ByVal iSctrsLayerNbr As Integer, ByVal sLvl As String, _
    ByRef lHue As Long, ByRef lHue2 As Long, ByRef iContrast As Integer)

    On Error GoTo ErrH:

Dim dblHue      As Double, dblHue2 As Double
Dim dblChroma   As Double, dblL As Double, dblL2 As Double
Dim bAlternate  As Boolean

    ReadSchemeParameters iSctrsLayerNbr, sLvl, Me.GetScheme(iSctrsLayerNbr, sLvl), _
                         dblHue, dblHue2, iContrast, dblChroma, dblL, dblL2, bAlternate
    lHue = CLng(dblHue) Mod 360
    lHue2 = CLng(dblHue2) Mod 360

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.GetSchemeParameters", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Turns the level's preset into Custom, starting from the preset's own hues and
'                   contrast. No-op when the scheme already is Custom
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : mxUfCtrlEventsHFormatting2>ClrHue2, >ClrSchm, >ColrHue, >ColrLum
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key
'-- N.B           : called before the touched value is written : the other values keep the preset's, so
'                   the map changes by the one setting the user moved
'----------------------------------------------------------
Public Sub AdoptSchemeAsCustom(ByVal iSctrsLayerNbr As Integer, ByVal sLvl As String)

    On Error GoTo ErrH:

Dim sScheme     As String
Dim dblHue      As Double, dblHue2 As Double
Dim iContrast   As Integer
Dim dblChroma   As Double, dblL As Double, dblL2 As Double
Dim bAlternate  As Boolean

    sScheme = Me.GetScheme(iSctrsLayerNbr, sLvl)
    If sScheme = csSCHEME_CUSTOM Then Exit Sub

    ReadSchemeParameters iSctrsLayerNbr, sLvl, sScheme, dblHue, dblHue2, iContrast, dblChroma, dblL, dblL2, bAlternate
    Me.SetHue iSctrsLayerNbr, sLvl, CLng(dblHue) Mod 360
    '-- a qualitative preset defines its first hue only : the Custom second hue and contrast keep theirs (its
    '   contrast of 0 is below the Min of the form's spin button)
    If Me.GetPaletteType(iSctrsLayerNbr, sLvl) <> peFCT_UFFRMT_CPALETTE_QUALITATIVE Then
        Me.SetHue2 iSctrsLayerNbr, sLvl, CLng(dblHue2) Mod 360
        Me.SetLuminance iSctrsLayerNbr, sLvl, iContrast
    End If
    Me.SetScheme iSctrsLayerNbr, sLvl, csSCHEME_CUSTOM

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.AdoptSchemeAsCustom", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Every parameter of a scheme : a preset's from Me>PresetParameters, Custom's from
'                   the level's settings
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>AdoptSchemeAsCustom, >GetSchemeParameters, >LevelColorsCalculation
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key ; sScheme = the scheme ID ;
'                   the rest [out] - see Me>PresetParameters
'-- N.B           : Custom qualitative takes the "spread (light)" lightness and chroma : only its
'                   first hue is the user's
'----------------------------------------------------------
Private Sub ReadSchemeParameters( _
    ByVal iSctrsLayerNbr As Integer, ByVal sLvl As String, ByVal sScheme As String, _
    ByRef dblHue As Double, ByRef dblHue2 As Double, ByRef iContrast As Integer, _
    ByRef dblChroma As Double, ByRef dblL As Double, ByRef dblL2 As Double, ByRef bAlternate As Boolean)

    On Error GoTo ErrH:

    If sScheme = csSCHEME_CUSTOM Then
        dblHue = Me.GetHue(iSctrsLayerNbr, sLvl)
        dblHue2 = Me.GetHue2(iSctrsLayerNbr, sLvl)
        iContrast = Me.GetLuminance(iSctrsLayerNbr, sLvl)
        dblChroma = cdblOK_CUSTOM_CHROMA
        dblL = cdblOK_QUAL_L
        dblL2 = cdblOK_QUAL_L
        bAlternate = False
        '-- a ramp's chroma ; a qualitative one is a share of each hue's highest (CalculateColorsForQualitativePalette)
        If Me.GetPaletteType(iSctrsLayerNbr, sLvl) = peFCT_UFFRMT_CPALETTE_QUALITATIVE Then dblChroma = cdblOK_QUAL_CHROMASHARE
    ElseIf Not PresetParameters(sScheme, dblHue, dblHue2, iContrast, dblChroma, dblL, dblL2, bAlternate) Then
        Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxMapColoring.ReadSchemeParameters", "Unknown color scheme : " & sScheme
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.ReadSchemeParameters", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The parameters of one preset
'-- Prerequisites : none
'-- Invoked       : Me>ReadSchemeParameters
'-- Args          : sScheme - the preset ID
'                   dblHue, dblHue2 - [out] OKLCH degrees : start and end of a ramp, the two arms of a
'                                     diverging scale, the first hue of a qualitative one
'                   iContrast       - [out] 0..20, ramps only
'                   dblChroma       - [out] the chroma ; for a qualitative scheme, a share (0..1) of each
'                                     hue's highest chroma
'                   dblL, dblL2     - [out] qualitative only : lightness, and the alternate one
'                   bAlternate      - [out] qualitative only : lightness alternates
'-- Returns       : False for an unknown ID - the caller raises
'-- N.B           : parameters, not colors : our own, no third-party table, no licence, tuned on screen at
'                   8 and 12 classes. Adding a preset = a line here, its ID in Me>SchemesOfFamily, its
'                   name in Localized_Strings
'----------------------------------------------------------
Private Function PresetParameters( _
    ByVal sScheme As String, _
    ByRef dblHue As Double, ByRef dblHue2 As Double, ByRef iContrast As Integer, _
    ByRef dblChroma As Double, ByRef dblL As Double, ByRef dblL2 As Double, ByRef bAlternate As Boolean) As Boolean

    PresetParameters = True
    dblL = cdblOK_QUAL_L: dblL2 = cdblOK_QUAL_L: bAlternate = False: iContrast = 0

    Select Case sScheme
        '-- sequential : start hue, end hue, contrast, chroma
        Case "SEQBLUE":     dblHue = 255: dblHue2 = 255: iContrast = 12: dblChroma = 0.15
        Case "SEQGREEN":    dblHue = 145: dblHue2 = 145: iContrast = 12: dblChroma = 0.15
        Case "SEQRED":      dblHue = 25:  dblHue2 = 25:  iContrast = 11: dblChroma = 0.18
        Case "SEQPURPLE":   dblHue = 305: dblHue2 = 305: iContrast = 12: dblChroma = 0.15
        Case "SEQORANGE":   dblHue = 55:  dblHue2 = 45:  iContrast = 11: dblChroma = 0.17
        Case "SEQGREY":     dblHue = 0:   dblHue2 = 0:   iContrast = 13: dblChroma = 0
        Case "SEQYLBU":     dblHue = 105: dblHue2 = 260: iContrast = 14: dblChroma = 0.15
        Case "SEQYLRD":     dblHue = 100: dblHue2 = 25:  iContrast = 13: dblChroma = 0.19
        Case "SEQGNBU":     dblHue = 150: dblHue2 = 245: iContrast = 14: dblChroma = 0.14
        Case "SEQYLGN":     dblHue = 108: dblHue2 = 150: iContrast = 13: dblChroma = 0.16
        '-- diverging : low arm, high arm, contrast, chroma
        Case "DIVORBU":     dblHue = 50:  dblHue2 = 250: iContrast = 12: dblChroma = 0.16
        Case "DIVRDBU":     dblHue = 25:  dblHue2 = 255: iContrast = 12: dblChroma = 0.17
        Case "DIVPUGN":     dblHue = 310: dblHue2 = 145: iContrast = 12: dblChroma = 0.14
        Case "DIVBRTQ":     dblHue = 65:  dblHue2 = 190: iContrast = 12: dblChroma = 0.1
        Case "DIVPKGN":     dblHue = 350: dblHue2 = 140: iContrast = 12: dblChroma = 0.14
        Case "DIVPUOR":     dblHue = 300: dblHue2 = 60:  iContrast = 12: dblChroma = 0.15
        '-- qualitative : first hue, lightness(es), share of each hue's highest chroma (0..1)
        Case "QUALLIGHT":   dblHue = 30: dblL = 0.74: dblL2 = 0.74: dblChroma = 0.8
        Case "QUALDARK":    dblHue = 30: dblL = 0.6:  dblL2 = 0.6:  dblChroma = 0.85
        Case "QUALPASTEL":  dblHue = 30: dblL = 0.87: dblL2 = 0.87: dblChroma = 0.55
        Case "QUALVIVID":   dblHue = 30: dblL = 0.66: dblL2 = 0.66: dblChroma = 1
        Case "QUALALT":     dblHue = 30: dblL = 0.8:  dblL2 = 0.55: dblChroma = 0.85: bAlternate = True
        Case Else:          PresetParameters = False
    End Select
    dblHue2 = IIf(Left$(sScheme, 4) = "QUAL", dblHue, dblHue2)

End Function

'----------------------------------------------------------
'-- Purpose       : True when a scheme is one of a family's - Custom belongs to every family
'-- Prerequisites : none
'-- Invoked       : Me>GetScheme
'-- Args          : sScheme - a scheme ID ; ePalette - the family
'----------------------------------------------------------
Private Function IsSchemeOfFamily(ByVal sScheme As String, ByVal ePalette As peFCT_UFFRMT_CPALETTE_OPTIONS) As Boolean

    On Error GoTo ErrH:

Dim vScheme As Variant

    For Each vScheme In Me.SchemesOfFamily(ePalette)
        If vScheme = sScheme Then IsSchemeOfFamily = True: Exit Function
    Next

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.IsSchemeOfFamily", Err.Description, Erl

End Function


'--------------------------
' Map coloring procedures
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Colors sectors on map drawing, or repaints them on restored settings
'-- Prerequisites : mxMap>MapLevels, >DataShapeTypes
'-- Invoked       : mxMap>InitDShpTypesDataDShapes, >ApplyDataToMap ; mxMapShapes>RestoreFormattingSnapshot
'-- Args          : bDiscretize - False : the thresholds in place are kept (a restore), only the colors are painted
'----------------------------------------------------------
Public Sub ColorAllSectors(Optional ByVal bDiscretize As Boolean = True)

    On Error GoTo ErrH:

Dim mxDShpType As mxDataShapeType
Dim dct        As gpcDictionary
Dim iLayer     As Integer, i As Long
Dim sLvl       As String

    With Me.ParentMap
    Set dct = .MapLevels
    For Each mxDShpType In .DataShapeTypes
        If mxDShpType.BuiltInShapeType = .Parent.MapsChartTypes.BuiltInShapeTypeForSectorsColor Then
            iLayer = CInt(Me.MapIDsHandler.GetIDSerialNumber(mxDShpType.InstanceUID))
            For i = 0 To dct.Count - 1
                sLvl = dct.Keys(i)
                If bDiscretize Then Me.ApplyDiscretization iLayer, sLvl
                Me.ApplyColoring iLayer, sLvl
            Next i
        End If
    Next
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.ColorAllSectors", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Colors one level's sector shapes, refreshes the colors scale legend,
'                   reorders the layers and saves SettingsForColoring
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>ColorAllSectors ; mxUfCtrlEventsHFormatting2 (13 procedures)
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key
'----------------------------------------------------------
Public Sub ApplyColoring(ByVal iSctrsLayerNbr As Integer, ByVal sLvl As String)
    
    On Error GoTo ErrH:

Dim bByGroup As Boolean
    
    bByGroup = Me.MapIDsHandler.IsGroupLevel(sLvl)

'---- Group level : there is no shape to paint at level 0. It classifies the groups, stores
'     their color, and hands the painting over to the levels that borrow it
    'Repaints every level whose regime is group, after the group colors changed
    '-- N.B : bCalculate is False on purpose - the levels' own data classification is not touched,
    '         it stays as the user left it and comes back untouched when the regime returns to data. Only the fill is redrawn
    If bByGroup Then
        ColorSectorsAsGroups iSctrsLayerNbr
    Else
        ColorSectorsAsSectors iSctrsLayerNbr, sLvl, bShowFill:=Me.GetFillVisible(iSctrsLayerNbr, sLvl)
    End If

'---- Saves SettingsForColoring
    Me.SaveSettingsForColoring
    
'---- Updates legends
    Me.ParentMap.LegendShapes.UpdateOneLegendType peOBJ_MTYPES_LGDTYPE_CLASSBOUNDS

    Exit Sub
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.ApplyColoring", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Classifies the groups on their aggregated values, stores one color per group and paints sectors as groups
'-- Prerequisites : SectorsGroups>CalculateAllValues has run ; the level 0 thresholds are set
'-- Invoked       : Me>ApplyColoring
'-- Args          : iSctrsLayerNbr = sectors layer
'-- N.B           : the group colors are then read by the levels whose regime is group, at whatever
'                   granularity the user chose : one classification of groups may paint regions as well as
'                   municipalities. The out-of-group bucket is classified like any group ; it keeps the
'                   neutral grey under a qualitative palette only, where groups are categories, not values
'----------------------------------------------------------
Private Sub ColorSectorsAsGroups(ByVal iSctrsLayerNbr As Integer)

    On Error GoTo ErrH:

Dim mxSctGrp        As mxSectorsGroup
Dim avColors()      As Variant
Dim sLevel0         As String
Dim iClrBandIndx    As Integer
Dim i               As Long, j As Long

    If Not Me.Parent.AreGroupsDefined Then Exit Sub

    sLevel0 = Me.MapIDsHandler.SetIDLevelID(peLevel0)

    avColors = Me.LevelColorsCalculation(iSctrsLayerNbr, sLevel0)


'---- qualitative means the groups are categories, not ranks : one hue each, no classification
'     at all. Running the banding below would hand out those hues in value order, which is
'     precisely what a qualitative palette must never do
    If Me.GetPaletteType(iSctrsLayerNbr, sLevel0) = peFCT_UFFRMT_CPALETTE_QUALITATIVE Then

    '---- Same palette on every sectors layer : a group is one group, whatever the layer
        For j = 1 To Me.Parent.SectorsLayersCount
            i = 0
            For Each mxSctGrp In Me.Parent.SectorsGroups
                If mxSctGrp.GroupID = Me.MapIDsHandler.GetIDDefaultGroupID Then
                    Me.SetGroupColor j, mxSctGrp.GroupID, clCOLOR_NOGROUP
                Else
                    i = i + 1
                    Me.SetGroupColor j, mxSctGrp.GroupID, avColors(i)
                End If
            Next
        Next j
    
    Else
    
    '---- The scale first : the palette family is resolved by LevelColorsCalculation, exactly as for a
    '     level of sectors - sequential, diverging or qualitative
        For i = 1 To Me.GetColorsCount(iSctrsLayerNbr, sLevel0)
            SetSectorColor iSctrsLayerNbr, sLevel0, i, avColors(i)
        Next i
    
    '---- Then one color per group, from its own aggregated value (Me>GetGroupClassIndex, the lookup
    '     the groups legend reads too)
        '-- the out-of-group bucket included : its value weighs on the thresholds like any group's
        '   (GetLevelDataValues reads every group row), so it takes its class color too
        For Each mxSctGrp In Me.Parent.SectorsGroups
            iClrBandIndx = Me.GetGroupClassIndex(iSctrsLayerNbr, mxSctGrp)

            If iClrBandIndx > 0 Then

                Me.SetGroupColor _
                  iSctrsLayerNbr, mxSctGrp.GroupID, Me.GetSectorColor(iSctrsLayerNbr, sLevel0, iClrBandIndx)
            Else
                Me.SetGroupColor _
                  iSctrsLayerNbr, mxSctGrp.GroupID, Me.GetDefaultColor(iSctrsLayerNbr, sLevel0)
            End If
        Next

    End If
    
    Dim vLevel As Variant
    With Me.ParentMap
        For Each vLevel In .MapLevels.Keys
            If Not Me.MapIDsHandler.IsGroupLevel(CStr(vLevel)) Then
                If .MapColoring.GetColorRegime(iSctrsLayerNbr, CStr(vLevel)) _
                   = peFCT_UFFRMT_COLORREGIME_GROUP Then
                    ColorSectorsAsSectors iSctrsLayerNbr, CStr(vLevel), _
                        bCalculate:=False, _
                        bShowFill:=.MapColoring.GetFillVisible(iSctrsLayerNbr, CStr(vLevel))
                End If
            End If
        Next
    End With


    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.ColorSectorsAsGroups", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Fills each sector shape of a level from SettingsForColoring
'                   Recomputes the color scale first unless bCalculate is False
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>ApplyColoring, >ColorSectorsAsGroups ; mxUfCtrlEventsHFormatting2>FillVis
'-- Args          : iSctrsLayerNbr = sectors layer ;
'                   sLvl = level key ;
'                   bCalculate = recompute colors first (default True) ;
'                   bShowFill = the fill is displayed (default True) : pass the level's fill visibility
'----------------------------------------------------------
Public Sub ColorSectorsAsSectors( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String, _
    Optional ByVal bCalculate As Boolean = True, _
    Optional ByVal bShowFill As Boolean = True)

    On Error GoTo ErrH:

Dim bByGroup        As Boolean
Dim lDefaultColor   As Long
Dim sSctSufx        As String
Dim mxSctShp        As Variant
Dim vValue          As Variant
Dim lSctrColor      As Long
Dim iColorBandIndex As Integer
 
    
    bByGroup = (Me.GetColorRegime(iSctrsLayerNbr, sLvl) = peFCT_UFFRMT_COLORREGIME_GROUP)
      
    lDefaultColor = Me.GetDefaultColor(iSctrsLayerNbr, sLvl)
    If lDefaultColor = 0 Then lDefaultColor = vbWhite
       
    If bCalculate Then
        If Not Me.MapIDsHandler.IsGroupLevel(sLvl) Then 'skips groups
        '---- Asks the coloring policy for the level's scale : the palette family is resolved there
            Dim avColorForLevel() As Variant
            Dim i As Long
            avColorForLevel = Me.LevelColorsCalculation(iSctrsLayerNbr, sLvl)
            For i = 1 To Me.GetColorsCount(iSctrsLayerNbr, sLvl)
                SetSectorColor iSctrsLayerNbr, sLvl, i, avColorForLevel(i)
            Next i
        End If
    End If
    
'---- Colors sectors using SettingsForColoring
    sSctSufx = Me.MapIDsHandler.SetSuffix(peSector, peShape, peSectorObjType, Me.MapIDsHandler.MakeTwoDigitsSerial(iSctrsLayerNbr))
    
    For Each mxSctShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sSctSufx)
        
        If bByGroup Then
            mxSctShp.SetFillColor Me.GetGroupColor(iSctrsLayerNbr, mxSctShp.GroupID)
        Else
        
            vValue = Me.Parent.Data(Me.MapIDsHandler.SetSuffix(peSector, peColor, peDataObjType, _
                            Me.MapIDsHandler.MakeTwoDigitsSerial(iSctrsLayerNbr)), mxSctShp.SectorSourceID)
            iColorBandIndex = ColorBandIndexOfValue(iSctrsLayerNbr, sLvl, vValue)
            If iColorBandIndex > 0 Then
                lSctrColor = Me.GetSectorColor(iSctrsLayerNbr, sLvl, iColorBandIndex)
            Else
                lSctrColor = lDefaultColor
            End If
            mxSctShp.SetFillColor lSctrColor
        End If
        
        mxSctShp.DisplayFill bShowFill
    
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.ColorSectorsAsSectors", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Hides the fill of a level's sector shapes and drops its colors scale legend. The
'                   colors are kept : hiding is a display state (_FillVisible, set by the caller),
'                   the fill comes back intact through ColorSectorsAsSectors(bCalculate:=False)
'-- Prerequisites : MapColoring>SetFillVisible False already done by the caller
'-- Invoked       : mxUfCtrlEventsHFormatting2>FillVis
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key
'----------------------------------------------------------
Public Sub UnColorSectorShapes(ByVal iSctrsLayerNbr As Integer, ByVal sLvl As String)

    On Error GoTo ErrH:

Dim mxSctShp As Variant
Dim sSctSufx As String

'---- Hides the sectors fill
    sSctSufx = Me.MapIDsHandler.SetSuffix(peSector, peShape, peSectorObjType, Me.MapIDsHandler.MakeTwoDigitsSerial(iSctrsLayerNbr))
    For Each mxSctShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sSctSufx)
        mxSctShp.DisplayFill False
    Next

'---- Removes the colors scale legend bound to this level : its marker is the fill visibility
    Me.ParentMap.LegendShapes.UpdateOneLegendType peOBJ_MTYPES_LGDTYPE_CLASSBOUNDS

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.UnColorSectorShapes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The band a value falls into, for a level's thresholds
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>ColorSectorsAsSectors, >GetGroupClassIndex
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key ; vValue = the value
'-- Returns       : the band index, 1-based ; 0 when the value is not numeric (no band)
'----------------------------------------------------------
Private Function ColorBandIndexOfValue( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String, _
    ByVal vValue As Variant) As Integer

    On Error GoTo ErrH:

Dim iColorsCount As Integer
Dim k            As Long

    iColorsCount = CInt(Me.GetColorsCount(iSctrsLayerNbr, sLvl))
    ColorBandIndexOfValue = 0

'---- Categories : no thresholds, the band is the value's position in the category table.
'     DiscretizeByCategories sorts that table alphabetically, the only order that does not move when the
'     data changes : any other would reshuffle the colors. A value absent from the table keeps the default
'     color, which reads as "other" : it appeared after the last compute, or fell beyond ciMAX_CATEGORIES
    If Me.GetDataDiscretizationType(iSctrsLayerNbr, sLvl) = peFCT_UFFRMT_DSCRETZN_CATEGORIES Then
        For k = 1 To iColorsCount
            If Me.GetCategoryValue(iSctrsLayerNbr, sLvl, CInt(k)) = CStr(vValue) Then
                ColorBandIndexOfValue = CInt(k)
                Exit Function
            End If
        Next k
        Exit Function                                    '0 = no class
    End If

    If Not IsNumeric(vValue) Then Exit Function          '0 = no class

    If vValue < Me.GetClassBound(iSctrsLayerNbr, sLvl, 1) Then
        ColorBandIndexOfValue = 1
        Exit Function
    End If

    ColorBandIndexOfValue = iColorsCount
    For k = 2 To iColorsCount - 1
        If vValue <= Me.GetClassBound(iSctrsLayerNbr, sLvl, k) Then
            ColorBandIndexOfValue = k
            Exit Function
        End If
    Next k

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.ColorBandIndexOfValue", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The class a group falls into on a sectors layer, from its aggregated value and the
'                   group level's classes
'-- Prerequisites : SectorsGroups>CalculateAllValues has run ; the level 0 classes are set
'-- Invoked       : Me>ColorSectorsAsGroups ; mxLegendShapes>AppendGroupsToClassLabels, >ListGroupsByClass
'-- Args          : iSctrsLayerNbr = sectors layer ; mxSctGrp = the group
'-- Returns       : the class index, 1-based ; 0 when the group has no value or no class
'-- N.B           : one lookup for the painting and the legend : a legend that recomputed it its own
'                   way could list a group under a class it is not painted in
'----------------------------------------------------------
Public Function GetGroupClassIndex( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal mxSctGrp As mxSectorsGroup) As Integer

    On Error GoTo ErrH:

Dim gpcSLst As gpcSortableList

    Set gpcSLst = Me.Parent.Data.GetList(Me.MapIDsHandler.SetSuffix( _
        peSector, peColor, peDataObjType, Me.MapIDsHandler.MakeTwoDigitsSerial(iSctrsLayerNbr)))
    If gpcSLst.ContainsKey(mxSctGrp.PseudoDShpId) Then _
        GetGroupClassIndex = ColorBandIndexOfValue(iSctrsLayerNbr, Me.MapIDsHandler.SetIDLevelID(peLevel0), _
                                                   gpcSLst(mxSctGrp.PseudoDShpId))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.GetGroupClassIndex", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Gives the sectors of every colors layer whose colors type was removed by the
'                   modification back the fill of a map drawn without colors : visible, white
'-- Prerequisites : Me>Parent>DataShapeTypesBackup holds the types as they were before the modification
'-- Invoked       : mxMap>UpdateDTypesAndDShapes
'-- Args          : none
'-- N.B           : white is the fill mxSectorShapes>InitSectorShapeFormatting gives at drawing - its twin
'-- N.B           : only a layer that lost its colors is touched : a map never colored keeps the fill
'                   the user may have set by hand
'----------------------------------------------------------
Public Sub UncolorRemovedLayers()

    On Error GoTo ErrH:

Dim mxDShpType  As mxDataShapeType
Dim mxSctShp    As Variant
Dim dct         As gpcDictionary
Dim sSctSufx    As String
Dim iLayer      As Integer
Dim i           As Long

    With Me.Parent
    If .DataShapeTypesBackup Is Nothing Then Exit Sub
    Set dct = .MapLevels
    For Each mxDShpType In .DataShapeTypesBackup
        If mxDShpType.BuiltInShapeType = .Parent.MapsChartTypes.BuiltInShapeTypeForSectorsColor Then
            If Not .DataShapeTypes.Exists(mxDShpType.InstanceUID) Then
                iLayer = CInt(Me.MapIDsHandler.GetIDSerialNumber(mxDShpType.InstanceUID))
                sSctSufx = Me.MapIDsHandler.SetSuffix(peSector, peShape, peSectorObjType, _
                                                      Me.MapIDsHandler.MakeTwoDigitsSerial(iLayer))
                For i = 0 To dct.Count - 1
                    For Each mxSctShp In .MapShapes.ByLevelAndTypeTokenID(dct.Keys(i), sSctSufx)
                        mxSctShp.SetFillColor vbWhite
                        mxSctShp.DisplayFill True
                    Next mxSctShp
                Next i
            End If
        End If
    Next mxDShpType
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.UncolorRemovedLayers", Err.Description, Erl

End Sub


'--------------------------
' SettingsForColoring table getters and setters
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Whether a level's sector fills are shown on the map
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : mxUfCtrlEventsHFormatting2>FillVis
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key ; bValue = shown
'-- N.B           : the level's own color scale keeps being computed and saved while hidden.
'                   This says whether to display it, nothing else
'----------------------------------------------------------
Public Sub SetFillVisible( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String, ByVal bValue As Boolean)

    On Error GoTo ErrH:

    Me.SettingsForColoring(sLvl, iSctrsLayerNbr & csKEY_FILLVISIBLE) = bValue

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.SetFillVisible", Err.Description, Erl

End Sub


'----------------------------------------------------------
'-- Purpose       : Whether a level's sector fills are shown on the map
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>ApplyColoring, >ColorSectorsAsGroups ;
'                   mxLegendShapes>EnumerateColoredLevelLayers ; mxUfCtrlEventsHFormatting2>ClrRegm
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key
'-- Returns       : the flag ; True when the key is absent (map backed up before the field
'                   existed : every colored level was displayed) - reading an absent key
'                   would create it
'----------------------------------------------------------
Public Function GetFillVisible( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String) As Boolean

    On Error GoTo ErrH:

Dim sKey As String

    sKey = iSctrsLayerNbr & csKEY_FILLVISIBLE
    If Not Me.SettingsForColoring.RowsHeaders.Exists(sKey) Then
        GetFillVisible = True
        Exit Function
    End If

    GetFillVisible = Me.SettingsForColoring(sLvl, sKey)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.GetFillVisible", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Sets the colors count for a level in SettingsForColoring
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>ApplyDiscretization, >DiscretizeByCategories, >DiscretizeByFixedIntervals ;
'                   mxUfCtrlEventsHFormatting2>ColrCnt
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key ; lValue = colors count
'----------------------------------------------------------
Public Sub SetColorsCount( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String, _
    ByVal lValue As Long)

    On Error GoTo ErrH:

    Me.SettingsForColoring(sLvl, iSctrsLayerNbr & csKEY_COLORSCOUNT) = lValue

    Exit Sub
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.SetColorsCount", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads the colors count for a level
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me (8 procedures) ; mxLegendShapes>ComputeClassBoundsInputs ;
'                   mxUfCtrlEventsHFormatting2>RefreshColorsBoundsLabels, >ShowColorsCount,
'                   >UpdateColorsBoundsTextBoxes
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key
'-- Returns       : the colors count
'----------------------------------------------------------
Public Function GetColorsCount( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String) As Long

    On Error GoTo ErrH:

    GetColorsCount = Me.SettingsForColoring(sLvl, iSctrsLayerNbr & csKEY_COLORSCOUNT)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.GetColorsCount", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Which source fills a level's sector colors : its data, or its groups
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : mxUfCtrlEventsHFormatting2>ClrRegm
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key ; eValue = the regime
'-- N.B           : per level, so one map may paint its regions by group and its departments by
'                   data. Only the display is decided here - the level's classification keeps
'                   being recomputed and saved either way
'----------------------------------------------------------
Public Sub SetColorRegime( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String, ByVal eValue As peFCT_UFFRMT_COLORREGIMES)

    On Error GoTo ErrH:

    Me.SettingsForColoring(sLvl, iSctrsLayerNbr & csKEY_COLORREGIME) = eValue

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.SetColorRegime", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Which source fills a level's sector colors : its data, or its groups
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>ColorSectorsAsGroups, >ColorSectorsAsSectors ;
'                   mxLegendShapes>ComputeItemsForLegendType ;
'                   mxUfCtrlEventsHFormatting2>SyncClassificationControls
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key
'-- Returns       : the regime ; data when the key is absent (map backed up before the field
'                   existed) - reading an absent key would create it
'----------------------------------------------------------
Public Function GetColorRegime( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String) As peFCT_UFFRMT_COLORREGIMES

    On Error GoTo ErrH:

Dim sKey As String

    sKey = iSctrsLayerNbr & csKEY_COLORREGIME
    If Not Me.SettingsForColoring.RowsHeaders.Exists(sKey) Then Exit Function   'DATA = 0

    GetColorRegime = Me.SettingsForColoring(sLvl, sKey)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.GetColorRegime", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Sets the classification method that filled the thresholds of a level
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>DiscretizeByCategories, >DiscretizeByEqualIntervals,
'                   >DiscretizeByFixedIntervals, >DiscretizeByQuantiles,
'                   >DiscretizeByStandardDeviation ; mxUfCtrlEventsHFormatting2>BndValN, >ClasfTp,
'                   >RecomputeFixedIntervals
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key ; eType = method
'----------------------------------------------------------
Public Sub SetDataDiscretizationType( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String, _
    ByVal eType As peFCT_UFFRMT_DSCRETZN_OPTIONS)

    On Error GoTo ErrH:

    Me.SettingsForColoring(sLvl, iSctrsLayerNbr & csKEY_DSCRETZNTYPE) = eType

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.SetDataDiscretizationType", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Classification method of a level : which producer filled its thresholds
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>ApplyDiscretization, >ColorBandIndexOfValue ;
'                   mxLegendShapes>ComputeClassBoundsInputs ;
'                   mxUfCtrlEventsHFormatting2>BuildColorsBoundsTextBoxes, >ClasfTp, >ClcBnds,
'                   >SyncClassificationControls, >SyncColoringCombos, >ValidateColoringInputs
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key
'-- Returns       : the method ; quantiles when the key is absent (map backed up before the
'                   field existed) - tolerant on purpose, that is the historical behaviour
'----------------------------------------------------------
Public Function GetDataDiscretizationType( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String) As peFCT_UFFRMT_DSCRETZN_OPTIONS

    On Error GoTo ErrH:

Dim sKey As String

    sKey = iSctrsLayerNbr & csKEY_DSCRETZNTYPE
    If Not Me.SettingsForColoring.RowsHeaders.Exists(sKey) Then Exit Function   'QUANTILES = 0
    GetDataDiscretizationType = Me.SettingsForColoring(sLvl, sKey)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.GetDataDiscretizationType", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Stores the category value at a given rank, for a level, in a form the backup sheet
'                   gives back unchanged
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>DiscretizeByCategories
'-- Args          : iSctrsLayerNbr = sectors layer ; sLevel = level key ; iRank = 1-based rank ;
'                   vValue = the category, as found in the data
'-- N.B           : a backup cell reads what is written into it by keyboard-entry rules : "01" would come
'                   back as 1, and no value would match its category any more. So a number is stored as a
'                   number, which round-trips exactly and whose CStr is the one Me>ColorBandIndexOfValue
'                   compares ; anything else, dates included, as text behind csCATEGORY_TEXTGUARD, which
'                   Excel drops from the cell value
'----------------------------------------------------------
Public Sub SetCategoryValue( _
    ByVal iSctrsLayerNbr As Integer, ByVal sLevel As String, _
    ByVal iRank As Integer, ByVal vValue As Variant)

    On Error GoTo ErrH:

Dim sKey As String

    sKey = iSctrsLayerNbr & csKEY_CATVALUE & Me.MapIDsHandler.MakeTwoDigitsSerial(iRank)
    Select Case VarType(vValue)
        Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal
            Me.SettingsForColoring(sLevel, sKey) = vValue
        Case Else
            Me.SettingsForColoring(sLevel, sKey) = csCATEGORY_TEXTGUARD & CStr(vValue)
    End Select

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.SetCategoryValue", Err.Description, Erl

End Sub


'----------------------------------------------------------
'-- Purpose       : The value a category class is keyed on, for one sector layer, one level
'                   and one rank. An empty result means the rank carries no category, which
'                   is a normal state : the classes are filled from rank 1 upwards.
'-- Prerequisites : SettingsForColoring is loaded.
'-- Invoked       : Me>ColorBandIndexOfValue ; mxLegendShapes>ComputeClassBoundsInputs
'-- Args          : iSctrsLayerNbr - the sectors layer
'                   sLevel         - the level key
'                   iRank          - the class rank, 1-based
'-- Returns       : the category value, or an empty string when that rank is unused
'-- N.B           : the key is probed before it is read : SettingsForColoring raises
'                   -986916309 on a missing row, and an unused rank is not a fault.
'                   A text category carries csCATEGORY_TEXTGUARD in session only (the backup cell
'                   drops it) : it is removed here, so both read the same (Me>SetCategoryValue)
'----------------------------------------------------------
Public Function GetCategoryValue( _
    ByVal iSctrsLayerNbr As Integer, ByVal sLevel As String, _
    ByVal iRank As Integer) As String

    On Error GoTo ErrH:

Dim sKey As String

    sKey = iSctrsLayerNbr & csKEY_CATVALUE & Me.MapIDsHandler.MakeTwoDigitsSerial(iRank)
    If Not Me.SettingsForColoring.RowsHeaders.Exists(sKey) Then Exit Function   'empty = no category

    GetCategoryValue = CStr(Me.SettingsForColoring(sLevel, sKey))
    If Left$(GetCategoryValue, 1) = csCATEGORY_TEXTGUARD Then GetCategoryValue = Mid$(GetCategoryValue, 2)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.GetCategoryValue", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Sets one class bound threshold for a level in SettingsForColoring
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>DiscretizeByEqualIntervals, >DiscretizeByFixedIntervals,
'                   >DiscretizeByQuantiles, >DiscretizeByStandardDeviation ;
'                   mxUfCtrlEventsHFormatting2>BndValN
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key ;
'                   iBoundNumber = bound slot ; lValue = threshold
'----------------------------------------------------------
Public Sub SetClassBound( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String, _
    ByVal iBoundNumber As Integer, _
    ByVal dblValue As Double)

    On Error GoTo ErrH:

    Me.SettingsForColoring(sLvl, iSctrsLayerNbr & csKEY_BANDBOUND & Me.MapIDsHandler.MakeTwoDigitsSerial(iBoundNumber)) = dblValue

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.SetClassBound", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads one bound threshold for a level
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>ColorBandIndexOfValue ; mxLegendShapes>FormatBoundLabel ;
'                   mxUfCtrlEventsHFormatting2>UpdateColorsBoundsTextBoxes
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key ; iBoundNumber = slot
'-- Returns       : the bound threshold
'----------------------------------------------------------
Public Function GetClassBound( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String, _
    ByVal iBoundNumber As Integer) As Double

    On Error GoTo ErrH:

    GetClassBound = Me.SettingsForColoring(sLvl, iSctrsLayerNbr & csKEY_BANDBOUND & Me.MapIDsHandler.MakeTwoDigitsSerial(iBoundNumber))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.GetClassBound", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Sets the pivot of the fixed-intervals classification for a level
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>SeedFixedIntervals ; mxUfCtrlEventsHFormatting2>PivotVl
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key ; dblValue = pivot
'----------------------------------------------------------
Public Sub SetPivot( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String, ByVal dblValue As Double)

    On Error GoTo ErrH:

    Me.SettingsForColoring(sLvl, iSctrsLayerNbr & csKEY_PIVOT) = dblValue

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.SetPivot", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Pivot of the fixed-intervals classification for a level
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>DiscretizeByFixedIntervals ; mxLegendShapes>ComputeClassBoundsInputs ;
'                   mxUfCtrlEventsHFormatting2>SyncClassificationControls
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key
'-- Returns       : the pivot ; 0 when the key is absent (map backed up before the field
'                   existed) - reading an absent key would create it, hence the test
'----------------------------------------------------------
Public Function GetPivot( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String) As Double

    On Error GoTo ErrH:

Dim sKey As String

    sKey = iSctrsLayerNbr & csKEY_PIVOT
    If Not Me.SettingsForColoring.RowsHeaders.Exists(sKey) Then Exit Function   '0
    GetPivot = Me.SettingsForColoring(sLvl, sKey)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.GetPivot", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Sets the band width of the fixed-intervals classification for a level
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>SeedFixedIntervals ; mxUfCtrlEventsHFormatting2>IntvSiz
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key ; dblValue = width
'----------------------------------------------------------
Public Sub SetIntervalSize( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String, ByVal dblValue As Double)

    On Error GoTo ErrH:

    Me.SettingsForColoring(sLvl, iSctrsLayerNbr & csKEY_INTERVALSIZE) = dblValue

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.SetIntervalSize", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Band width of the fixed-intervals classification for a level
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>DiscretizeByFixedIntervals ;
'                   mxUfCtrlEventsHFormatting2>ClasfTp, >SyncClassificationControls
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key
'-- Returns       : the width ; 0 when the key is absent - the producer treats 0 as invalid, and
'                   ClasfTp reads it as "never set" (Me>SeedFixedIntervals)
'                   and says so, rather than collapsing every bound onto the pivot
'----------------------------------------------------------
Public Function GetIntervalSize( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String) As Double

    On Error GoTo ErrH:

Dim sKey As String

    sKey = iSctrsLayerNbr & csKEY_INTERVALSIZE
    If Not Me.SettingsForColoring.RowsHeaders.Exists(sKey) Then Exit Function   '0
    GetIntervalSize = Me.SettingsForColoring(sLvl, sKey)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.GetIntervalSize", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Sets the number of intervals per side of the pivot for a level
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : mxUfCtrlEventsHFormatting2>IntvCnt
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key ; iValue = count
'-- N.B           : the colors count derives from it (2 x value), so it is bounded by the
'                   colors ceiling : 5 per side for a ceiling of 10
'----------------------------------------------------------
Public Sub SetIntervalsPerSide( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String, ByVal iValue As Integer)

    On Error GoTo ErrH:

    Me.SettingsForColoring(sLvl, iSctrsLayerNbr & csKEY_INTERVALSPERSIDE) = iValue

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.SetIntervalsPerSide", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Number of intervals per side of the pivot for a level
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>DiscretizeByFixedIntervals, >SeedFixedIntervals ;
'                   mxLegendShapes>ComputeClassBoundsInputs, >FormatBoundLabel ;
'                   mxUfCtrlEventsHFormatting2>SyncClassificationControls
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key
'-- Returns       : the count ; 2 when the key is absent, i.e. the seeded default
'----------------------------------------------------------
Public Function GetIntervalsPerSide( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String) As Integer

    On Error GoTo ErrH:

Dim sKey As String

    sKey = iSctrsLayerNbr & csKEY_INTERVALSPERSIDE
    If Not Me.SettingsForColoring.RowsHeaders.Exists(sKey) Then
        GetIntervalsPerSide = ciDFAULT_INTERVALSPERSIDE
        Exit Function
    End If
    GetIntervalsPerSide = Me.SettingsForColoring(sLvl, sKey)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.GetIntervalsPerSide", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Sets the palette family of a level
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : mxUfCtrlEventsHFormatting2>PaletTp
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key ; eType = family
'----------------------------------------------------------
Public Sub SetPaletteType( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String, _
    ByVal eType As peFCT_UFFRMT_CPALETTE_OPTIONS)

    On Error GoTo ErrH:

    Me.SettingsForColoring(sLvl, iSctrsLayerNbr & csKEY_PALETTETYPE) = eType

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.SetPaletteType", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Palette family of a level
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>AdoptSchemeAsCustom, >ColorSectorsAsGroups, >GetScheme, >LevelColorsCalculation,
'                   >ReadSchemeParameters ; mxLegendShapes>ComputeClassBoundsInputs ;
'                   mxUfCtrlEventsHFormatting2>FillColoringCombos, >SyncColoringCombos, >SyncPaletteControls
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key
'-- Returns       : the family ; sequential when the key is absent, which is the historical
'                   behaviour
'----------------------------------------------------------
Public Function GetPaletteType( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String) As peFCT_UFFRMT_CPALETTE_OPTIONS

    On Error GoTo ErrH:

Dim sKey As String

    sKey = iSctrsLayerNbr & csKEY_PALETTETYPE
    If Not Me.SettingsForColoring.RowsHeaders.Exists(sKey) Then Exit Function   'SEQUENTIAL = 0
    GetPaletteType = Me.SettingsForColoring(sLvl, sKey)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.GetPaletteType", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Reads the first hue of a level's Custom scheme, OKLCH degrees
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>ReadSchemeParameters
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key
'-- Returns       : the hue, 0..359
'----------------------------------------------------------
Public Function GetHue( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String) As Long

    On Error GoTo ErrH:

    GetHue = Me.SettingsForColoring(sLvl, iSctrsLayerNbr & csKEY_HUE)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.GetHue", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Sets the color scheme of a level
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>AdoptSchemeAsCustom ; mxUfCtrlEventsHFormatting2>ClrSchm
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key ; sScheme = a scheme ID
'----------------------------------------------------------
Public Sub SetScheme(ByVal iSctrsLayerNbr As Integer, ByVal sLvl As String, ByVal sScheme As String)

    On Error GoTo ErrH:

    Me.SettingsForColoring(sLvl, iSctrsLayerNbr & csKEY_SCHEME) = sScheme

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.SetScheme", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The color scheme of a level, as it applies to its current family
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>AdoptSchemeAsCustom, >GetSchemeParameters, >LevelColorsCalculation ;
'                   mxUfCtrlEventsHFormatting2>SyncPaletteControls
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key
'-- Returns       : the stored scheme ; the family's default when none is stored, or when the stored
'                   one is a preset of another family (the family changed since). Custom fits every family
'-- N.B           : the stored scheme is left as it is : back to its family, the level finds it again.
'                   Tolerant by contract - reading an absent key would create it
'----------------------------------------------------------
Public Function GetScheme(ByVal iSctrsLayerNbr As Integer, ByVal sLvl As String) As String

    On Error GoTo ErrH:

Dim sKey        As String
Dim ePalette    As peFCT_UFFRMT_CPALETTE_OPTIONS

    sKey = iSctrsLayerNbr & csKEY_SCHEME
    If Me.SettingsForColoring.RowsHeaders.Exists(sKey) Then GetScheme = CStr(Me.SettingsForColoring(sLvl, sKey))

    ePalette = Me.GetPaletteType(iSctrsLayerNbr, sLvl)
    If GetScheme <> csSCHEME_CUSTOM Then
        If Not IsSchemeOfFamily(GetScheme, ePalette) Then GetScheme = Me.SchemesOfFamily(ePalette)(0)
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.GetScheme", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Sets whether a level's colors run in reverse order
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : mxUfCtrlEventsHFormatting2>ClrRvrs
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key ; bReversed = reverse order
'----------------------------------------------------------
Public Sub SetReversed(ByVal iSctrsLayerNbr As Integer, ByVal sLvl As String, ByVal bReversed As Boolean)

    On Error GoTo ErrH:

    Me.SettingsForColoring(sLvl, iSctrsLayerNbr & csKEY_REVERSED) = bReversed

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.SetReversed", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Whether a level's colors run in reverse order
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>LevelColorsCalculation ; mxUfCtrlEventsHFormatting2>SyncPaletteControls
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key
'-- Returns       : the flag ; False when the key is absent
'----------------------------------------------------------
Public Function GetReversed(ByVal iSctrsLayerNbr As Integer, ByVal sLvl As String) As Boolean

    On Error GoTo ErrH:

Dim sKey As String

    sKey = iSctrsLayerNbr & csKEY_REVERSED
    If Not Me.SettingsForColoring.RowsHeaders.Exists(sKey) Then Exit Function
    GetReversed = CBool(Me.SettingsForColoring(sLvl, sKey))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.GetReversed", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Sets the first hue of a level's Custom scheme, OKLCH degrees
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>AdoptSchemeAsCustom ; mxUfCtrlEventsHFormatting2>ColrHue
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key ; lValue = hue
'----------------------------------------------------------
Public Sub SetHue( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String, ByVal lValue As Long)
    
    On Error GoTo ErrH:

    Me.SettingsForColoring(sLvl, iSctrsLayerNbr & csKEY_HUE) = lValue

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.SetHue", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets the second hue of a level's Custom scheme, OKLCH degrees : the end of a
'                   ramp, the high arm of a diverging scale
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>AdoptSchemeAsCustom ; mxUfCtrlEventsHFormatting2>ClrHue2
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key ; lValue = hue
'----------------------------------------------------------
Public Sub SetHue2( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String, ByVal lValue As Long)

    On Error GoTo ErrH:

    Me.SettingsForColoring(sLvl, iSctrsLayerNbr & csKEY_HUE2) = lValue

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.SetHue2", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Second hue of a level's Custom scheme, OKLCH degrees
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>ReadSchemeParameters
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key
'-- Returns       : the hue ; the seeded default when the key is absent (map backed up
'                   before the field existed) - reading an absent key would create it
'----------------------------------------------------------
Public Function GetHue2( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String) As Long

    On Error GoTo ErrH:

Dim sKey As String

    sKey = iSctrsLayerNbr & csKEY_HUE2
    If Not Me.SettingsForColoring.RowsHeaders.Exists(sKey) Then
        GetHue2 = ciDEFAULT_HUE2
        Exit Function
    End If
    GetHue2 = Me.SettingsForColoring(sLvl, sKey)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.GetHue2", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Reads the contrast of a level's Custom scheme, stored under the key csKEY_LUMINANCE
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>ReadSchemeParameters
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key
'-- Returns       : the contrast, 1..20
'----------------------------------------------------------
Public Function GetLuminance( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String) As Long

    On Error GoTo ErrH:

    GetLuminance = Me.SettingsForColoring(sLvl, iSctrsLayerNbr & csKEY_LUMINANCE)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.GetLuminance", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Sets the contrast of a level's Custom scheme, 1..20, stored under the key
'                   csKEY_LUMINANCE
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>AdoptSchemeAsCustom ; mxUfCtrlEventsHFormatting2>ColrLum
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key ; lValue = luminance
'----------------------------------------------------------
Public Sub SetLuminance( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String, ByVal lValue As Long)
    
    On Error GoTo ErrH:

    Me.SettingsForColoring(sLvl, iSctrsLayerNbr & csKEY_LUMINANCE) = lValue

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.SetLuminance", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets one class color for a level in SettingsForColoring
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>ColorSectorsAsGroups, >ColorSectorsAsSectors
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key ;
'                   iColorNumber = color slot ; lValue = color
'----------------------------------------------------------
Private Sub SetSectorColor( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String, _
    ByVal iColorNumber As Integer, _
    ByVal lValue As Long)

    On Error GoTo ErrH:

    Me.SettingsForColoring(sLvl, iSctrsLayerNbr & csKEY_COLOR & Me.MapIDsHandler.MakeTwoDigitsSerial(iColorNumber)) = lValue

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.SetSectorColor", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads one class color for a level
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>ColorSectorsAsGroups, >ColorSectorsAsSectors ;
'                   mxLegendShapes>ComputeClassBoundsInputs ; mxUfCtrlEventsHFormatting2>ClrRegm
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key ; iColorNumber = color slot
'-- Returns       : the RGB color
'----------------------------------------------------------
Public Function GetSectorColor( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String, _
    ByVal iColorNumber As Integer) As Long

    On Error GoTo ErrH:

    GetSectorColor = Me.SettingsForColoring(sLvl, iSctrsLayerNbr & csKEY_COLOR & Me.MapIDsHandler.MakeTwoDigitsSerial(iColorNumber))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.GetSectorColor", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The color carried by one group, whatever the level it is painted on
'-- Prerequisites : Me>SettingsForColoring is loaded and the map has groups
'-- Invoked       : Me>ColorSectorsAsGroups, >InitSettingsForColoring
'-- Args          : iSctrsLayerNbr = sectors layer ; sGroupID = the group ; lValue = RGB
'-- N.B           : addressed by GroupID, so a group keeps its color across ModifyGroups.
'                   Stored on the level "0" list : the group level, which mxMapLabels>Build already
'                   creates and InitSettingsForColoring already provisions - the layer 10x the model
'                   reserved for groups from the start
'----------------------------------------------------------
Public Sub SetGroupColor( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sGroupID As String, _
    ByVal lValue As Long)

    On Error GoTo ErrH:

    Me.SettingsForColoring(Me.MapIDsHandler.SetIDLevelID(peLevel0), _
                       iSctrsLayerNbr & csKEY_GROUPCOLOR & sGroupID) = lValue

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.SetGroupColor", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The color carried by one group, whatever the level it is painted on
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>ColorSectorsAsSectors ; mxLegendShapes>AppendGroupsToClassLabels, >ComputeGroupInputs,
'                   >ListGroupsByClass
'-- Args          : iSctrsLayerNbr = sectors layer ; sGroupID = the group
'-- Returns       : the group's RGB ; the neutral fill when nothing is stored - a group added by
'                   ModifyGroups after the seeding, or the out-of-group bucket
'-- N.B           : tolerant by contract, reading an absent key would create it
'----------------------------------------------------------
Public Function GetGroupColor( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sGroupID As String) As Long

    On Error GoTo ErrH:

Dim sKey As String

    sKey = iSctrsLayerNbr & csKEY_GROUPCOLOR & sGroupID
    If Not Me.SettingsForColoring.RowsHeaders.Exists(sKey) Then
        GetGroupColor = clCOLOR_NOGROUP
        Exit Function
    End If

    GetGroupColor = Me.SettingsForColoring(Me.MapIDsHandler.SetIDLevelID(peLevel0), sKey)
    If GetGroupColor = 0 Then GetGroupColor = clCOLOR_NOGROUP

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.GetGroupColor", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Sets the blank-sector (default) color for a level in SettingsForColoring
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : mxUfCtrlEventsHFormatting2>BlnkSec
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key ; lValue = color
'----------------------------------------------------------
Public Sub SetDefaultColor( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String, ByVal lValue As Long)
    
    On Error GoTo ErrH:

    Me.SettingsForColoring(sLvl, iSctrsLayerNbr & csKEY_DEFAULTCOLOR) = lValue

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.SetDefaultColor", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads the blank-sector (default) color for a level
'-- Prerequisites : Me>SettingsForColoring is loaded
'-- Invoked       : Me>ColorSectorsAsGroups, >ColorSectorsAsSectors ;
'                   mxUfCtrlEventsHFormatting2>BlnkSec, >SyncPaletteControls
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key
'-- Returns       : the RGB color
'----------------------------------------------------------
Public Function GetDefaultColor( _
    ByVal iSctrsLayerNbr As Integer, _
    ByVal sLvl As String) As Long

    On Error GoTo ErrH:

    GetDefaultColor = Me.SettingsForColoring(sLvl, iSctrsLayerNbr & csKEY_DEFAULTCOLOR)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.GetDefaultColor", Err.Description, Erl

End Function


'--------------------------
' Computation helpers
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Wrapper for the worksheet Percentile function (version-aware)
'-- Prerequisites : none
'-- Invoked       : Me>DiscretizeByQuantiles
'-- Args          : Arg1 = data array ; Arg2 = percentile in [0, 1]
'-- Returns       : the percentile value
'----------------------------------------------------------
Private Function Percentile(ByVal Arg1 As Variant, ByVal Arg2 As Variant) As Double
    
    On Error GoTo ErrH:

    Select Case Val(Application.Version)
        Case Is > 12 '12  Excel 2007 (Mac : 2008)
            Percentile = Application.WorksheetFunction.Percentile_Inc(Arg1, Arg2)
        Case Else
            Percentile = Application.WorksheetFunction.Percentile(Arg1, Arg2)
    End Select

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.Percentile", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Wrapper for the worksheet Average function
'-- Prerequisites : none
'-- Invoked       : Me>DiscretizeByStandardDeviation
'-- Args          : Arg1 - the values
'-- Returns       : the mean of the numeric values, text ignored as the worksheet does
'----------------------------------------------------------
Private Function Average(ByVal Arg1 As Variant) As Double

    On Error GoTo ErrH:

    Average = Application.WorksheetFunction.Average(Arg1)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.Average", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Wrapper for the worksheet StDevP function
'-- Prerequisites : none
'-- Invoked       : Me>DiscretizeByStandardDeviation
'-- Args          : Arg1 - the values
'-- Returns       : the population standard deviation - a map carries every sector, not a
'                   sample of them
'----------------------------------------------------------
Private Function StdDeviation(ByVal Arg1 As Variant) As Double

    On Error GoTo ErrH:

    StdDeviation = Application.WorksheetFunction.StDevP(Arg1)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.StdDeviation", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The round step at or above a value : 1, 2, 2.5 or 5 times a power of ten
'-- Prerequisites : none
'-- Invoked       : Me>SeedFixedIntervals
'-- Args          : dblRaw - a strictly positive value
'-- Returns       : the round step
'-- N.B           : rounded up, so the 2N bands span at least the range they were derived from. A
'                   Log quotient landing just under an integer (Log(1000) / Log(10) = 2.9999..) only
'                   shifts the mantissa to 10, which the last case maps to the same step
'----------------------------------------------------------
Private Function RoundStep(ByVal dblRaw As Double) As Double

    On Error GoTo ErrH:

Dim dblPower    As Double
Dim dblMantissa As Double

    dblPower = 10 ^ Int(Log(dblRaw) / Log(10))
    dblMantissa = dblRaw / dblPower

    Select Case True
        Case dblMantissa <= 1:      RoundStep = dblPower
        Case dblMantissa <= 2:      RoundStep = 2 * dblPower
        Case dblMantissa <= 2.5:    RoundStep = 2.5 * dblPower
        Case dblMantissa <= 5:      RoundStep = 5 * dblPower
        Case Else:                  RoundStep = 10 * dblPower
    End Select

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapColoring.RoundStep", Err.Description, Erl

End Function




