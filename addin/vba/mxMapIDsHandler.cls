VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapIDsHandler"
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
' Class name    :   mxMapIDsHandler
' Hierarchy     :   ThisWorkbook > mxMaps > mxMap > mxMapIDsHandler
' Purpose       :   Builds and parses the string IDs of the map : shape IDs and control names
' Depends on    :   mxMap
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
'
' Public Enum peIDS_SCTSHP_IDLNGTHS                                                             : ID length floors and ceiling
' Public Enum peIDS_MAPSHP_LEVELIDS                                                             : level IDs
' Public Enum peIDS_MAPOBJ_SHPTYPES                                                             : mx shapes types
' Public Enum peIDS_MAPOBJ_EXLTYPES                                                             : Excel shapes
' Public Enum peIDS_MAPOBJ_OBJTYPES                                                             : mx objects types
' Public Enum peCTL_ALLUFS_CTLTYPES                                                             : mx controls types
' Public Enum peCTL_ALLUFS_CTLFCTNS                                                             : mx controls functions
'
'--------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
'
' Public IDsDefaultSeparator               ()                                                  : the separator of the ID segments (read only)
' Public PaddingCharacter                  ()                                                  : the left-pad character of the SourceIDs (read only)
'
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
'
' Public DefineIDLengths                   (ByVal iMapPaddedIDLength As Integer)               : computes and caches all ID sub-part lengths from the map's short-ID length
' Public GetGroupIDLength                  () As Integer                                       : the group-ID prefix length
' Public GetParentedIDMaxLength            () As Integer                                       : the maximum long-ID length (maxLevels * (PaddedID + 1) - 1)
'
' === A/ Shape-nature functions ===
'----------------------------
' Public IsShapeAMapObject                 (ByVal sShapeID As String) As Boolean               : True if a shape name is a MapeXlsm shape (length + separators at level positions)
' Public HasIDAMapObjectPrefix             (ByVal sId As String) As Boolean                    : True if an ID starts with a map-object UID (suffixed names pass)
' Public HasIDALegendShapePrefix           (ByVal sId As String) As Boolean                    : True if an ID starts with a legend-shape UID (suffixed names pass)
' Public IsShapeABackgroundShape           (ByVal sShapeID As String) As Boolean               : True if a shape ID is a background shape
' Public IsShapeALegendShape               (ByVal sShapeID As String) As Boolean               : True if a shape ID is a legend shape
' Public IsShapeACreditsBox                (ByVal sShapeID As String) As Boolean               : True if a shape is the credits box
'
' === B/ Level-ID functions ===
'----------------------------
' Public GetPrefixLengthFromLevelID        (ByVal sLvlID As String) As Integer                 : the grouped-ID prefix length for a level ID
' Public GetLvlFromID                      (ByVal sId As String) As String                     : the level of a full ID (all but background shapes)
' Public GetLvlFromParentedID              (ByVal sLngID As String) As Integer                 : the level of a ParentedID (its segment count)
' Public GetLvlFromGroupedIDLength         (ByVal sGroupedID As String) As String              : the level derived from a grouped-ID length
' Public IsGroupLevel                      (ByVal sLevelID As String) As Boolean               : True if a level ID is the group level (0)
' Public SetIDLevelID                      (ByVal eLvlID As peIDS_MAPSHP_LEVELIDS) As String   : the 1-char level-ID string for a level enum
'
' === C.1/ IDs functions : general ===
'----------------------------
' Public GetIDWithoutSuffix                (ByVal sId As String) As String                     : the ID without its trailing suffix
' Public GetIDWithoutSerialID              (ByVal sId As String) As String                     : the ID without its trailing token serial
' Public GetIDWithoutGroupPrefix           (ByVal sId As String) As String                     : the ID without its leading group prefix
' Public HasIDPrefix                       (ByVal sId As String, _
'                                           ByVal sPrefix As String) As Boolean                : True if an ID (or any name) begins with the given segment
' Public GetIDSourceIDFromGroupedID        (ByVal sGroupedID As String) As String              : the short ID (last segment) of a grouped ID
' Public GetIDSourceIDFromParentedID       (ByVal sParentedID As String) As String             : the SourceID of a ParentedID (last segment, unpadded)
' Public GetIDParentSourceIDFromParentedID (ByVal sParentedID As String) As String             : the parent's SourceID of a ParentedID
' Public GetIDParentedIDFromGroupedID      (ByVal sGroupedID As String, _
'                                           ByVal iLvl As Integer) As String                   : the long ID of a grouped ID, for a given level
' Public GetIDGroupID                      (ByVal sId As String) As String                     : the group ID (leading prefix) of an ID
' Public PadGroupID                        (ByVal sRawGroupID As String) As String             : pads a raw group code to the group-ID width
' Public UnpadGroupID                      (ByVal sPaddedGroupID As String) As String          : the raw group code of a padded GroupID
' Public GetIDDefaultGroupID               () As String                                        : the default groups ID (depends on the short-ID length)
' Public HasIDAGroupIDSuffix               (ByVal sId As String) As Boolean                    : True if an ID carries a group-shape suffix
' Public GetIDSectorSerialID               (ByVal sId As String) As String                     : the sector serial ID of a shape ID ("____" for the main sector)
' Public GetIDParentSectorParentedIDFromParentedID
'                                          (ByVal sParentedID As String, _
'                                           ByVal iLvl As Integer) As String                   : the parent sector ID of a long ID (empty at level 1)
' Public HasIDSectorParentedID             (ByVal sShapeUID As String, _
'                                           ByVal sSctrParentedID As String) As Boolean        : True if a shape UID sits under a sector or group ID
' Public GetIDLevel1ParentSectorParentedIDFromParentedID
'                                          (ByVal sParentedID As String) As String             : the level-1 parent sector ID (first short-ID segment)
'
' === C.2/ IDs functions : layer IDs ===
'----------------------------
' Public GetIDLayerID                      (ByVal sId As String) As String                     : the layer-ID segment of an ID
' Public GetIDDefaultLayerIDFromObjectType (ByRef mxObject) As String                          : the default layer ID for a map object, by its class type
' Public GetIDDefaultLayerIDFromDTypeTokenID
'                                          (ByVal sLvlDTypeToken As String, _
'                                           Optional vAdditionalArg As Variant) As String      : the default layer ID for a data-shape-type token
' Public GetIDLayerDefaultOrder            () As Variant                                       : the default draw order of the layers
' Private SectorsLayerDefaultOrder         () As String                                        : the default order of the sector layers (comma-separated)
' Public GetIDSectorsLayerNumber           (ByVal sId As String) As Integer                    : the sectors-layer number encoded in an ID
'
' === C.3/ IDs functions : Background Shapes ===
'----------------------------
' Public GetIDBackgroundGroupID            () As String                                        : the background group ID
' Public GetBckgdTypeFromID                (ByVal sId As String) As String                     : the background type encoded in an ID
' Public HasIDABackgroundGroupID           (ByVal sId As String) As Boolean                    : True if a grouped ID begins with the background group prefix
' Public GetIDBackGroundPseudoSectorParentedIDFromShapeID
'                                          (ByVal sShpID As String) As String                  : the pseudo-sector short ID of a background shape ID
'
' === D.1/ Suffix functions : generic ===
'----------------------------
' Public GetDataShapeTypeFromID            (ByVal sId As String) As String                     : the data-shape type (suffix without the token) of an ID
' Public SetDataShapeTypeTokenID           (ByVal eMapObjectType As peIDS_MAPOBJ_OBJTYPES, _
'                                           ByVal sSerialNumber As String) As String           : a data-shape-type token ID, from an object type and a serial number
' Public GetDataShapeTypeTokenID           (ByVal sId As String) As String                     : the data-shape-type token ID (trailing suffix) of an ID
' Public GetIDSerialID                     (ByVal sId As String) As String                     : the token serial ID (last 4 chars) of an ID
' Public GetIDSerialNumber                 (ByVal sId As String) As String                     : the token serial number (last 2 chars) of an ID
' Public SetMapShapeType                   (ByVal eMapShapeType As peIDS_MAPOBJ_SHPTYPES, _
'                                           ByVal eShapeColorChartOrLabel As peIDS_MAPOBJ_EXLTYPES) As String
'                                                                                              : the map-shape-type segment (e.g. _sctShp) for a shape type + Excel type
' Public SetMapObjectType                  (ByVal eMapObjectType As peIDS_MAPOBJ_OBJTYPES) As String
'                                                                                              : the map-object-type segment (e.g. _S) for an object-type enum
' Public GetMapObjectType                  (ByVal sDShpTypeTokenID As String) As peIDS_MAPOBJ_OBJTYPES
'                                                                                              : the map-object-type enum read from a token ID
' Public SetSuffix                         (ByVal eShapeType As peIDS_MAPOBJ_SHPTYPES, _
'                                           ByVal eShapeColorChartLabel As peIDS_MAPOBJ_EXLTYPES, _
'                                           ByVal eMapObjectType As peIDS_MAPOBJ_OBJTYPES, _
'                                           ByVal sSerialNumber As String, _
'                                           Optional ByVal bSectorAsGroup As Boolean = False) As String
'                                                                                              : a full suffix (map-shape type + map-object type + serial)
' Public IsType                            (ByVal sId As String, _
'                                           eMapShapeType As peIDS_MAPOBJ_SHPTYPES, _
'                                           eShapeColorChartLabel As peIDS_MAPOBJ_EXLTYPES, _
'                                           Optional ByVal eMapObjectType As peIDS_MAPOBJ_OBJTYPES = peNoneObjType, _
'                                           Optional ByVal sSerialNumber As String = vbNullString) As Boolean
'                                                                                              : True if an ID matches a shape / Excel / object type (3 modes per the optional args)
' Public IsMxChartType                     (ByVal sId As String, _
'                                           eMapShapeType As peIDS_MAPOBJ_SHPTYPES) As Boolean : True if an ID is a chart of a given shape type
' Public HasIDSuffix                       (ByVal sId As String, _
'                                           ByVal sSuffix As String) As Boolean                : True if an ID (or any name) carries the given suffix segment
' Public HasIDDataShapeTypeTokenID         (ByVal sId As String, _
'                                           ByVal sDShpTypeTokenID As String) As Boolean       : True if an ID (or a shape or series name) carries the given token ID
'
' === D.2/ Suffix functions : specific ===
'----------------------------
' Public MakeTwoDigitsSerial               (ByVal vSerial As Variant) As String                : pads a serial to two digits (3 -> "03")
' Public SetDataShapeTypeTokenSerialIDAll  () As String                                        : the "all" token serial ID (_AAA)
' Public SetDataShapeTypeTokenSerialIDTemplate
'                                          () As String                                        : the template token serial ID (_TMP)
' Public SetSectorLabelTypeSerialNumber    () As String                                        : the sector-label token serial number ("00")
' Public SetSectorLabelTypeSerialID        () As String                                        : the sector-label token serial ID (data object type + 00)
' Public SetSectorLabelSuffix              () As String                                        : the sector-label suffix
' Public SetSectorLabelTypeID              () As String                                        : the sector-label type ID (_sctLbl_T00)
' Public GetIDSectorShapeTokenFromColorToken
'                                          (ByVal sColorTokenID As String) As String           : the sector-shape token matching a sector-color token
' Public GetIDColorTokenFromGroupColorToken
'                                          (ByVal sGroupColorTokenID As String) As String      : the sector-color token (sctClr) of a group-color token (grpClr)
' Public GetIDGroupColorTokenFromColorToken
'                                          (ByVal sColorTokenID As String) As String           : the group counterpart of a sector-color token
' Public SetSectorsColorsFrameSerialNumber () As String                                        : the sectors-colors frame serial number ("00")
' Public SetSectorsColorsFrameSerialID     () As String                                        : the sectors-colors frame token ID (container type + 00)
' Public SetFirstDataSerialNumber          () As Integer                                       : the first data serial number (1)
' Public SetMainSectorsSerialID            () As String                                        : the main-sectors serial ID ("____")
' Public SetSuffixDefaultSectorShapeSuffix () As String                                        : the default sector-shape suffix
' Public SetSuffixBackgroundShapeSuffix    () As String                                        : the default background-shape suffix
' Public SetSuffixGeocodedShapeSuffix      () As String                                        : the default geocoded-shape suffix
' Public GetSeriesPointSerialNumber        (ByVal sMxPointID As String) As Integer             : the point serial number of a data-series point ID
' Public GetChartLabelTokenID              (ByVal sChartTokenID As String) As String           : the chart-label token ID matching a chart token ID
' Public HasIDALabelType                   (ByVal sId As String) As Boolean                    : True if an ID carries a label type (data or sector label)
'
' === E/ Controls IDs functions ===
'----------------------------
' Public IsControlAnActionableOne          (ByVal sControlName As String) As Boolean           : True if a control name is an actionable control
' Public SetControlType                    (ByVal eCtlType As peCTL_ALLUFS_CTLTYPES) As String : the control-type prefix string for a control-type enum
' Public GetControlType                    (ByVal sControlName As String) As String            : the control-type prefix of a control name
' Public SetControlFunction                (ByVal eFunction As peCTL_ALLUFS_CTLFCTNS) As String
'                                                                                              : the control-function string for a control-function enum
' Public GetControlFunction                (ByVal sControlName As String) As String            : the control-function segment of a control name
' Public IsControlFunction                 (ByVal sControlName As String, _
'                                           eFunction As peCTL_ALLUFS_CTLFCTNS) As Boolean     : True if a control name has a given function
' Public GetControlTypeAndFunction         (ByVal sControlName As String) As String            : the type + function segment of a control name
' Public GetControlFunctionSerialNumber    (ByVal sCtrlID As String) As String                 : the trailing digit (serial number) of a control function
' Public GetControlNameTail                (ByVal sControlName As String) As String            : what follows the type and function segments of a control name
' Public SetControlPrefix                  (ByVal eCtlType As peCTL_ALLUFS_CTLTYPES, _
'                                           Optional ByVal eCtlFunction As peCTL_ALLUFS_CTLFCTNS) As String
'                                                                                              : a control-name prefix, from a control type and an optional function
' Public HasControlPrefix                  (ByVal sControlName As String, _
'                                           ByVal eCtlType As peCTL_ALLUFS_CTLTYPES, _
'                                           Optional ByVal eCtlFunction As peCTL_ALLUFS_CTLFCTNS) As Boolean
'                                                                                              : True if a control or page name carries a control type (and function) prefix
' Public SetControlName                    (ByVal eCtlType As peCTL_ALLUFS_CTLTYPES, _
'                                           ByVal eFunction As peCTL_ALLUFS_CTLFCTNS, _
'                                           ByVal eLvlID As peIDS_MAPSHP_LEVELIDS, _
'                                           ByVal eShapeType As peIDS_MAPOBJ_SHPTYPES, _
'                                           ByVal eShapeColorChartLabel As peIDS_MAPOBJ_EXLTYPES, _
'                                           ByVal eMapObjectType As peIDS_MAPOBJ_OBJTYPES, _
'                                           ByVal sSerialNumber As String) As String           : a full control name (prefix + level + suffix)
' Public SetControlNameWithGenericLevelAndSuffix
'                                          (ByVal eCtlType As peCTL_ALLUFS_CTLTYPES, _
'                                           ByVal eFunction As peCTL_ALLUFS_CTLFCTNS)          : a control name with a generic level and the "all" suffix
' Public GetControlFunctionGroupSerials    (ByVal sControlFunction As String, _
'                                           ByRef sFromSerial As String, _
'                                           ByRef sToSerial As String)                         : reads the source and target group serials encoded in a "Gr<X>toG<Y>" control function
'
' === F/ ID-maker functions ===
'----------------------------
' Public MakePaddedID                      (ByVal sPrefix As String, _
'                                           ByVal sSerial As String, _
'                                           ByVal iLen As Long) As String                      : an ID of iLen characters from a prefix and a serial
' Public MakeSectorShapeID                 (ByVal sSctrParentedID As String, _
'                                           ByVal sGroupID As String, _
'                                           ByVal sLevelID As String, _
'                                           ByVal iSerialID As Integer, _
'                                           ByVal iSctrsLayerNbr As Integer) As String         : a full sector-shape InstanceUID
' Public MakeMainSectorShapeID             (ByVal sGroupedID As String, _
'                                           ByVal sLayerID As String, _
'                                           ByVal sLvl As String, _
'                                           ByVal iSctrsLayerNbr As Integer) As String         : a full main sector-shape InstanceUID
' Public MakeDataShapeID                   (ByVal sShapeID As String, _
'                                           ByVal sLayerID As String) As String                : a data-shape InstanceUID, from a shape ID and a layer ID
' Public MakeBgdShapeID                    (ByVal iBgdType As Integer, _
'                                           ByVal sParentedIDOrSerialID As String, _
'                                           Optional ByVal vShapeSerial As Variant) As String  : a full background-shape InstanceUID
' Public MakeBackgroundPaddedID            (ByVal sSerial As String, _
'                                           ByVal iLen As Long) As String                      : a background ID of iLen characters from a serial
' Public MakeManualGroupGroupID            (ByVal sSerial As String) As String                 : the GroupID of a manual group
' Public MakeFreeGroupID                   (ByVal dctTaken As gpcDictionary) As String         : a GroupID no group of the map holds
' Public MakeGroupPseudoShapeID            (ByVal sGroupID As String) As String                : a group pseudo-shape InstanceUID
' Public MakeGCodedShapeID                 (ByVal lSerial As Long) As String                   : a geocoded-shape InstanceUID
' Public MakeLegendShapeID                 (ByVal eExlType As peIDS_MAPOBJ_EXLTYPES, _
'                                           ByVal iSerial As Integer) As String                : the full InstanceUID for a new legend shape
'
' === G/ Labels functions ===
'----------------------------
' Public GetLabelFromSuffix                (ByVal sSuffix As String, _
'                                           Optional ByVal sLang As String = "") As String     : the label of a data-shape type from its suffix
'
' === H/ Localization ===
'----------------------------
' Private GetText                          (ByVal sStringID As String, _
'                                           Optional ByVal sLang As String = "") As String     : localized text for a string ID (MapsLocalizer wrapper)
'
'--------------------------------------



Option Explicit

'---- ID patterns : class variables, constants and enums

'>>>>>> Shapes ID pattern

    '= SectorShape or DataShape ID pattern
    '= [Grouped ID]_                      [SerialID]_ [LayerID]_  [LevelID]_  [Suffix]
    '= [Group ID]_[Parented ID]
    '= [GGG_      SSS(_SSS)(_SSS)(_SSS)]_ [SSSS]_     [LLL]_      [L]_        [SSSSSSSSS]
    ' See below for constants
    
    '--- ShapeUID ---'
        Private clShapeUIDPrefixLen                         As Long 'ShapeUID without suffix
        Private clShapeUIDTotalLen                          As Long
    
    '--- PaddedID ---'
        ' = last SSS sequence of a ParentedID whatever the level.
        ' From peIDS_SCTSHP_IDLNGTH_PADDED_MIN to peIDS_SCTSHP_IDLNGTH_SOURCE_MAX characters
        ' Is defined when the source of ParentMap is initialized. See mxMapSourceSheet
        Private clPaddedIDLen                                As Long
        ' See below for padded IDs length
    
    '--- GroupedID ---'
        '= [GroupID]_SSS(_SSS)(_SSS)(_SSS) =>
        Private clGroupedIDLvl1Len                          As Long
        Private clGroupedIDLvl2Len                          As Long
        Private clGroupedIDLvl3Len                          As Long
        Private clGroupedIDLvl4Len                          As Long
        
    '--- GroupID ---'
        Private clGrpPrefixIDLen                            As Long
        Private csDefaultGroupPrefixID                      As String
        Private Const csManualGroupsPrefixID                As String = "GRPSMANUAL" 'prefix for groups ; default group = serial 0

    '--- ParentedID ---' (=SectorParentedID for SectorShapes)
        '= SSS(_SSS)(_SSS)(_SSS) depending on the level.
        'Maximum length = 4 * (clPaddedIDLen + 1) - 1, where 4 is the maximum number of levels.
        Private Const csIDS_SHPUID_PADCHAR                  As String = "$"   'SourceID left-pad ; must match the map source template formulas (columns E & F)
        'See below ciOBJ_MAXLEVELCOUNT and GetParentedIDMaxLength
    
    '--- ParentSectorParentedID ---'
        '= all characters preceding PaddedID (minus last _) for level>1 otherwise null string for level=0
    
    '--- Sector serialID ---'
        ' SSSS = serial number of sector shape
        ' for main sector := csIDS_SHPUID_SCTSERIALID_MAIN ; otherwise := a string between 0001 and 9999
        Private clSctSerialID1stChar                        As Long
        Private Const ciIDS_SHPUID_LEN_SCTSERIALID          As Integer = 4
        Private Const csIDS_SHPUID_SCTSERIALID_MAIN         As String = "____"
    
    '--- LayerID ---'
        Private clLayerID1stChar                            As Long
        Private Const ciIDS_SHPUID_LEN_LAYERUID             As Integer = 3
        
        Private Const csIDS_SHPUID_LAYERID_FRAME            As String = "000" 'Background frame
        Private Const csIDS_SHPUID_LAYERID_LEGENDS          As String = "001"
        Private Const csIDS_SHPUID_LAYERID_OCEANS           As String = "002" 'Oceans and seas
        Private Const csIDS_SHPUID_LAYERID_LAND             As String = "003" 'Neighbour land
        Private Const csIDS_SHPUID_LAYERID_SCTSHAPES        As String = "1"   '
        Private Const csIDS_SHPUID_LAYERID_SCTSHAPES0       As String = "10"  '
        Private Const csIDS_SHPUID_LAYERID_SCTSHAPES1       As String = "11"  '
        Private Const csIDS_SHPUID_LAYERID_SCTSHAPES2       As String = "12"
        Private Const csIDS_SHPUID_LAYERID_SCTSHAPES3       As String = "13"
        Private Const csIDS_SHPUID_LAYERID_SCTSHAPES4       As String = "14"
        Private Const csIDS_SHPUID_LAYERID_WATERSHAPES      As String = "200"
        Private Const csIDS_SHPUID_LAYERID_GCSHAPES         As String = "300"
        Private Const csIDS_SHPUID_LAYERID_DATASHAPES1      As String = "400"
        Private Const csIDS_SHPUID_LAYERID_CREDITS          As String = "500" 'Credits box, above everything
    
    '--- LevelID ---'
        ' Depth level of SectorShape/DataShape ; 0 is group level
        ' Controls level is identical as SectorShapes/DataShapes level they act upon,
        '  except for controls which functions concern all SectorShapes/DataShapes levels
        Private clLevelID1stChar                            As Long
        Private Const ciOBJ_MAXLEVELCOUNT                   As Integer = 4
        Private Const ciIDS_SHPUID_LEN_LEVELUID             As Integer = 1
        'See below for levelDs enum
    
    '--- Suffix ---'
        '>>> Suffix pattern : suffixes are generated by SetSuffix function
        '=_[MapShapeType]_                            [MapShapeTypeTokenID]
        '=_[MapShapeTypePrefix][ShapeColorChartLabel]_[MapObjectType]       [SerialNumber]
        '=_peIDS_MAPOBJ_SHPTYPESpeIDS_MAPOBJ_EXLTYPES_peIDS_MAPOBJ_OBJTYPES
        '=_TTT                  SSS                  _O                     NN
        
        Private clSuffix1stChar                             As Long
        Private Const ciIDS_SHPUID_LEN_SUFFIX               As Integer = 11
        Private Const ciIDS_SHPUID_LEN_MAPSHPTYPE           As Integer = 7
        Private Const ciIDS_SHPUID_LEN_MAPOBJECTTYPE        As Integer = 1
        Private Const ciIDS_SHPUID_LEN_MSHPTYPETOKENID      As Integer = 4
        Private Const ciIDS_SHPUID_LEN_MSHPTTOKENSERIAL     As Integer = 2
        Private Const ciOBJ_DEFAULTSERIALNUMBER             As Integer = 1
        'see suffixes enums below : peIDS_MAPOBJ_SHPTYPES, peIDS_MAPOBJ_EXLTYPES, peIDS_MAPOBJ_OBJTYPES
    
    
'>>>>>> Groups PseudoShapeID pattern ---'
    '= [GroupID]_/20 underscores/_LY_0_[group suffix ID] where LY is layer ID, see above


'>>>>>> Background shapes ID pattern ---'
    '= B[GRD]_/15+-3 underscores/_SSSS_LY_T_psOBJ_SHAPEUID_SUFFIX_BKGROUND
    'where B[GRD] prefix length equals clGrpPrefixIDLen
    'see mxMaps for default background group ID : Private Const csPREFIX_SHAPEUID_BACKGROUNDGROUPID As String = "BKGRNDSHPES",
    'cut to the prefix length by MakePaddedID
    'where LY is layer ID, see above, and T is Background type (see mxBackgroundShapes)


'>>>>>> Legend objects ID pattern ---'
    '= L[GND]_/15+-3 underscores/_SSSS_LY_L_[Suffix]
    'where L[GND] prefix length equals clGrpPrefixIDLen
    'see mxMaps for default legend group ID : Private Const csPREFIX_SHAPEUID_LEGENDGROUPID As String = "LEGENDSHPES",
    'cut to the prefix length by MakePaddedID
    'where LY is layer ID, see above, and suffix is the type of data


'>>>>> Controls ID pattern
    '= [Control prefix]                 _[Level]_[Suffix]
    '= [Control type]_[Control function]_[Level]_[SuffixID_Serial]
    '= TTTTTT        _FFFFFFF           _L      _SSSSSS_SSS
    ' where TTTTTT length = 6; FFFFFFF length = 7); L is level; SSSSS_SSS is suffix
    ' see above for Level and Suffix/Serial

    '-- Controls prefixes
        Private Const ciCTL_PRFIXLEN_TYPE                   As Integer = 6
        Private Const ciCTL_PRFIXLEN_FUNCTION1STCHAR        As Integer = 8
        Private Const ciCTL_PRFIXLEN_FUNCTION               As Integer = 7
        Private Const csCTL_PREFIXES_ACTVCTRL1STCHAR        As String = "C"
        ' Control types : See below Public Enum peCTL_ALLUFS_CTLTYPES
        ' Control functions : see below Public Enum peCTL_ALLUFS_CTLFCTNS


'----------------------------------------------------------
' Public enumerations
'----------------------------------------------------------

'-- ID lengths
'   PADDED_MIN : floor of the PaddedIDs ; below it, two groups could share an ID
'   SOURCE_MIN : floor of the SourceIDs ; a 1-char code is padded to the PaddedID width
Public Enum peIDS_SCTSHP_IDLNGTHS
    peIDS_SCTSHP_IDLNGTH_PADDED_MIN = 2
    peIDS_SCTSHP_IDLNGTH_SOURCE_MAX = 12
    peIDS_SCTSHP_IDLNGTH_SOURCE_MIN = 1
End Enum

'-- LevelIDs
Public Enum peIDS_MAPSHP_LEVELIDS
    peLevel0 = 0
    peLevel1
    peLevel2
    peLevel3
    peLevel4
    peAllLevels
    peBackgroundShapesLevel
    peGeocodedShapesLevel
    peLegendShapesLevel
End Enum


'-- Shapes suffixes
'MapShape objects types
Public Enum peIDS_MAPOBJ_SHPTYPES '3 chars (or 6 chars for specific controls)
    peBackground            'bgd
    peSector                'sct
    peColorShape            'clr
    peCircle                'ccl
    peBar                   'bar
    pePie                   'pie
    peRadar                 'rdr
    peLine                  'lne
    peLabelShape            'aut
    peGeocodedObject        'gcd
    peLegend                'lgd
    peGroup                 'grp
    peSeries                'series
    peGeneric               'gneric
    peTopLevel              'toplvl
End Enum

'Excel shapes types
Public Enum peIDS_MAPOBJ_EXLTYPES '3 chars or null string
    peShape                 'Shp
    peColor                 'Clr
    peChart                 'Cht
    peLabel                 'Lbl
    peNone                  'null string
End Enum

'Map objects types
Public Enum peIDS_MAPOBJ_OBJTYPES '1 char or null string
    peTypeObjType           'T > suffix used for type pages in ufFormatting2
    peBackgroundObjType     'B > suffix used for Background Shapes
    peSectorObjType         'S > suffix used for Sectors Shapes/controls
    peContainerObjType      'C > suffix used for Chart Shapes/controls
    peDataObjType           'D > suffix used for Data in charts controls or DataLabel Shapes/controls
    peGeocodedObjectObjType 'O > suffix used for GeoCoded Shapes/controls
    peLegendObjType         'L > suffix used for Legend Shapes/controls
    peGroupObjType          'G > suffix used for group controls
    peAllObjType            'A > suffix used for sectors and sector-label controls in ufFormatting2, and for unspecified controls elsewhere
    peNoneObjType           'null string : used when MapShapeTypeTokenID='AAA'
End Enum


'-- Controls suffixes
' Control type
Public Enum peCTL_ALLUFS_CTLTYPES
    peChkBox = 1
    peCLabel
    peClPage
    peCLstBx
    peCmbBox
    peCmdBtn
    peCMltpg
    peCOptBt
    peCSclBr
    peCSpBtn
    peCTgBtn
    peCTxBox
    peFrameC
    peLabelC
End Enum

'-- Controls functions
Public Enum peCTL_ALLUFS_CTLFCTNS '(ufFormatting2 if no comment)
    peActions = 1
    peAllLvls 'control & page in ufFormatting2
    peAllShps 'control & page in ufFormatting2
    peBackShp 'control & page in ufFormatting2
    peBackVis
    peBarStgs 'page in ufFormatting2
    peBChtGap
    peBckColr 'page in ufFormatting2
    peBlnkSec
    peBrWidth 'control & page in ufFormatting2
    peClasfTp
    peClasses
    peClrsBds
    peClrHue2
    peClsPrms
    peClrRegm
    peClrRvrs
    peClrSchm
    peClrSwts
    peColrCnt
    peColrHue
    peColrLum
    peColVals 'page in ufFormatting2
    peComplxt 'control & page in ufFormatting2
    peDataFmt 'control & page in ufFormatting2
    peDgtsCnt
    peFillCol
    peFillVis
    peFllStgs
    peFixBnds
    peFntColr
    peFntSize
    peFntStgs
    peGeoCodg 'control & page in ufFormatting2
    peGObjDel
    peGObjIns
    peGObjLbl
    peGObjRep
    peGObjSrc
    peGrpCalc 'control & page in ufFormatting2
    peGrpLevl
    peGrpStgs 'page in ufFormatting2
    peGrpWght
    peIntvCnt
    peIntvSiz
    peLbAWdth
    peLbelFmt 'page in ufFormatting2
    peLbelStg 'page in ufFormatting2
    peLbelTxt
    peLblFill
    peLblFont
    peLblLgth
    peLblLine
    peLblPcnt
    peLblPos
    peLblPos1
    peLblPos2
    peLblPos3
    peLblPos4
    peLblPosn
    peLblStgs
    peLblVlue
    peLblVisb
    peLbMWdth
    peLegends 'page in ufFormatting2
    peLDtaLgd
    peLDtaNme
    peLFilCol
    peLFilVis
    peLFntClr
    peLFntSiz
    peLgdOrdr
    peLgdText
    peLgdTitl
    peLgdUniq
    peLgndVis
    peLgdZone
    peLineCol
    peLineVis
    peLLneCol
    peLLneVis
    peLneStgs
    peLongLbl
    peMainSct
    peObjects 'control & page in ufFormatting2
    peOffsetH
    peOffsetV
    pePaletTp
    pePivotVl
    pePositnH
    pePositnP
    pePositnV
    peClcBnds
    peBndVal
    peRvrsVis
    peSeasVis
    peSetCoef
    peSetPosn
    peSetWdth 'page in ufFormatting2
    peShapeUp
    peShpDown
    peShpLine 'page in ufFormatting2
    peShpOrdr 'control & page in ufFormatting2
    peShpPosn 'page in ufFormatting2
    peShpVisb
    peShrtLbl
    peTFilCol
    peTFilVis
    peTFntClr
    peTFntSiz
    peTLneCol
    peTLneVis
    peTtleFmt
    peTtlFill
    peTtlFont
    peTtlLine
    peTtlVisb
    peTxtFrmt
    peTxtVisb
    peAddGrps 'ufGroupsModification
    peAddSMap 'ufAddNewMapSource
    peAllScts 'ufMapChoice
    peBackLbl 'ufProgressBar
    peBckGrnd 'ufAddNewMapSource
    peBGDeflt 'ufAddNewMapSource
    peBGDfTyp 'ufAddNewMapSource
    peBGInSrc 'ufAddNewMapSource
    peByGroup 'ufMapChoice
    peByLevel 'ufMapChoice
    peCatFont 'ufReloadShapesAttributes
    peCatText 'ufReloadShapesAttributes
    peCatFill 'ufReloadShapesAttributes
    peCatLine 'ufReloadShapesAttributes
    peCatPosn 'ufReloadShapesAttributes
    peCatVisb 'ufReloadShapesAttributes
    peCatLblC 'ufReloadShapesAttributes
    peChrtTyp 'ufDataChoice
    peCnclMdf 'ufGroupsModification
    peCmbBxes 'ufDataChoice
    peDatActv 'ufDataChoice
    peDChoice 'ufDataChoice
    peDfltOri 'ufAddNewMapSource
    peDPrntFt 'ufAddNewMapSource
    peDrwDShp 'ufDataChoice
    peDSrcSht 'ufDataChoice
    peDrawMap 'ufMapChoice
    peDsplShp 'ufShapesVisibility
    peGpsLsts 'ufAddNewMapSource
    peGrpMbsh 'ufGroupsAssignment
    peGrpTggl 'ufGroupsAssignment
    peGr1toG2 'ufGroupsModification
    peGr2toG1 'ufGroupsModification
    peGr2toG3 'ufGroupsModification
    peGr3toG2 'ufGroupsModification
    peGr3toG4 'ufGroupsModification
    peGr4toG3 'ufGroupsModification
    peGrpLabl 'ufGroupsModification
    peGrpsDyn 'ufAddNewMapSource
    peGrpSltn 'ufMapChoice
    peGrpsMdf 'ufGroupsModification
    peHideShp 'ufShapesVisibility
    peInstctn 'ufDataChoice
    peLangSlt 'ufMapChoice
    peLGpSltn 'ufMapChoice
    peLoadFmt 'ufReloadShapesAttributes
    peLstMdfy 'ufGroupsModification
    peMapChce 'ufMapChoice
    peMapGrps 'ufAddNewMapSource
    peMapLbel 'ufAddNewMapSource
    peMapsSht 'ufImportFormatting
    peMngGrps 'ufGroupsAssignment
    peMpSetUp 'ufAddNewMapSource
    peMssages 'ufProgressBar
    peObjSerl 'ufDataChoice
    peObjtCnt 'ufDataChoice
    pePgrsBar 'ufProgressBar
    pePrgresn 'ufProgressBar
    peSctAsgn 'ufGroupsAssignment
    peSctSltn 'ufMapChoice
    peSersCnt 'ufDataChoice
    peSLblVis 'ufDataChoice
    peSlctAtt 'ufReloadShapesAttributes
    peSlctGrp 'ufGroupsModification
    peTreeCtl 'ufMapChoice
End Enum


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Returns the separator of the ID segments.
'-- Prerequisites : none
'-- Invoked       : Me>IsShapeAMapObject, >GetLvlFromParentedID, >GetIDParentSourceIDFromParentedID,
'                   >SetMapShapeType, >SetMapObjectType, >SetDataShapeTypeTokenSerialIDAll,
'                   >SetDataShapeTypeTokenSerialIDTemplate, >GetControlTypeAndFunction,
'                   >SetControlPrefix, >MakeSectorShapeID, >MakeMainSectorShapeID, >MakeDataShapeID,
'                   >MakeBgdShapeID, >MakeGroupPseudoShapeID, >MakeGCodedShapeID, >MakeLegendShapeID ;
'                   public API
'-- Returns       : the separator
'----------------------------------------------------------
Public Property Get IDsDefaultSeparator()
    IDsDefaultSeparator = ThisWorkbook.PROJECTSTRINGSPLITTER
End Property

'----------------------------------------------------------
'-- Purpose       : Returns the left-pad character of the SourceIDs.
'-- Prerequisites : none
'-- Invoked       : Me>PadGroupID, >UnpadGroupID ; public API
'-- Returns       : the pad character
'----------------------------------------------------------
Public Property Get PaddingCharacter()
    PaddingCharacter = csIDS_SHPUID_PADCHAR
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Computes and caches all ID sub-part lengths from the map's short-ID length.
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : iMapPaddedIDLength - the map's padded-ID length
'----------------------------------------------------------
Public Sub DefineIDLengths(ByVal iMapPaddedIDLength As Integer)

    clPaddedIDLen = iMapPaddedIDLength
    
    'GroupID
    clGrpPrefixIDLen = clPaddedIDLen 'Same length by definition. See coordinates sheets in ThisWorkbook
    csDefaultGroupPrefixID = MakePaddedID(csManualGroupsPrefixID, "0", clGrpPrefixIDLen) 'default group = serial 0 (GRPS00 / GRP00 / ...)
    
    'GroupedID
    clGroupedIDLvl1Len = clGrpPrefixIDLen + 1 + clPaddedIDLen
    clGroupedIDLvl2Len = clGroupedIDLvl1Len + 1 + clPaddedIDLen
    clGroupedIDLvl3Len = clGroupedIDLvl2Len + 1 + clPaddedIDLen
    clGroupedIDLvl4Len = clGroupedIDLvl3Len + 1 + clPaddedIDLen
    
    'ParentedID
    Dim iParentedIDMaxLen As Integer
    iParentedIDMaxLen = GetParentedIDMaxLength
    
    'SerialID
    clSctSerialID1stChar = clGrpPrefixIDLen + 1 + iParentedIDMaxLen + 2
    
    'LayerID
    clLayerID1stChar = clSctSerialID1stChar + ciIDS_SHPUID_LEN_SCTSERIALID + 1
    
    'Level
    clLevelID1stChar = clLayerID1stChar + ciIDS_SHPUID_LEN_LAYERUID + 1
    
    'ShapeUID
    clShapeUIDPrefixLen = clLevelID1stChar
    clShapeUIDTotalLen = clShapeUIDPrefixLen + ciIDS_SHPUID_LEN_SUFFIX
    
    'Suffix
    clSuffix1stChar = clLevelID1stChar + 1
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Returns the group-ID prefix length.
'-- Prerequisites : none
'-- Invoked       : Me>PadGroupID ; public API
'-- Args          : none
'-- Returns       : the group-ID length (Integer)
'----------------------------------------------------------
Public Function GetGroupIDLength() As Integer
    GetGroupIDLength = clGrpPrefixIDLen
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the maximum long-ID length (maxLevels * (PaddedID + 1) - 1).
'-- Prerequisites : none
'-- Invoked       : Me>DefineIDLengths ; public API
'-- Args          : none
'-- Returns       : the max long-ID length (Integer)
'----------------------------------------------------------
Public Function GetParentedIDMaxLength() As Integer
    GetParentedIDMaxLength = ciOBJ_MAXLEVELCOUNT * (clPaddedIDLen + 1) - 1
End Function


'--------------------------
' A/ Shape-nature functions
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Tests whether a shape name is a MapeXlsm shape (total length +
'                   separators at the level positions).
'-- Prerequisites : none
'-- Invoked       : Me>HasIDAMapObjectPrefix, >IsShapeABackgroundShape, >IsShapeALegendShape ; public API
'-- Args          : sShapeID - the shape name to test
'-- Returns       : True if the name matches a MapeXlsm shape
'----------------------------------------------------------
Public Function IsShapeAMapObject(ByVal sShapeID As String) As Boolean
    IsShapeAMapObject = _
        IIf( _
            (Len(sShapeID) = clShapeUIDTotalLen _
            And Mid(sShapeID, clGroupedIDLvl1Len + 1, 1) = Me.IDsDefaultSeparator _
            And Mid(sShapeID, clGroupedIDLvl2Len + 1, 1) = Me.IDsDefaultSeparator), True, False)
End Function

'----------------------------------------------------------
'-- Purpose       : Tests whether an ID starts with a map-object UID ; suffixed names (legend labels, titles, frames) pass too
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sId - the ID to test
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function HasIDAMapObjectPrefix(ByVal sID As String) As Boolean
    HasIDAMapObjectPrefix = IsShapeAMapObject(Left$(sID, clShapeUIDTotalLen))
End Function

'----------------------------------------------------------
'-- Purpose       : Tests whether an ID starts with a legend-shape UID ; suffixed legend names pass too
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sId - the ID to test
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function HasIDALegendShapePrefix(ByVal sID As String) As Boolean
    HasIDALegendShapePrefix = IsShapeALegendShape(Left$(sID, clShapeUIDTotalLen))
End Function

'----------------------------------------------------------
'-- Purpose       : Tests whether a shape ID is a background shape
'-- Prerequisites : none
'-- Invoked       : Me>IsShapeACreditsBox ; public API
'-- Args          : sShapeID - the shape ID to test
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function IsShapeABackgroundShape(ByVal sShapeID As String) As Boolean
    If IsShapeAMapObject(sShapeID) Then
        IsShapeABackgroundShape = _
            IIf(IsShapeAMapObject(sShapeID) And HasIDABackgroundGroupID(sShapeID), True, False)
    End If
End Function

'----------------------------------------------------------
'-- Purpose       : Tests whether a shape ID is a legend shape
'-- Prerequisites : none
'-- Invoked       : Me>HasIDALegendShapePrefix
'-- Args          : sShapeID - the shape ID to test
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function IsShapeALegendShape(ByVal sShapeID As String) As Boolean
    If IsShapeAMapObject(sShapeID) Then
        IsShapeALegendShape = (GetMapObjectType(sShapeID) = peLegendObjType)
    End If
End Function

'----------------------------------------------------------
'-- Purpose       : Tests whether a shape is the credits box (a background shape of the credits type)
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sShapeID - the shape name
'-- Returns       : True for the credits box only
'-- N.B           : hiding map shapes is a feature (ufShapesVisibility) : refusals target the box only
'----------------------------------------------------------
Public Function IsShapeACreditsBox(ByVal sShapeID As String) As Boolean
    If Not IsShapeABackgroundShape(sShapeID) Then Exit Function
    IsShapeACreditsBox = (Val(Me.GetBckgdTypeFromID(sShapeID)) = peOBJ_MTYPES_BGSTYPE_CREDITS)
End Function

'--------------------------
' B/ Level-ID functions
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Returns the grouped-ID prefix length for a level ID
'-- Prerequisites : none
'-- Invoked       : Me>GetIDParentedIDFromGroupedID, >GetIDBackGroundPseudoSectorParentedIDFromShapeID
'-- Args          : sLvlId - the level ID
'-- Returns       : the prefix length (Integer)
'----------------------------------------------------------
Public Function GetPrefixLengthFromLevelID(ByVal sLvlID As String) As Integer

    Select Case sLvlID
        Case SetIDLevelID(peLevel0): GetPrefixLengthFromLevelID = clGrpPrefixIDLen
        Case SetIDLevelID(peLevel1): GetPrefixLengthFromLevelID = clGroupedIDLvl1Len
        Case SetIDLevelID(peLevel2): GetPrefixLengthFromLevelID = clGroupedIDLvl2Len
        Case SetIDLevelID(peLevel3): GetPrefixLengthFromLevelID = clGroupedIDLvl3Len
        Case SetIDLevelID(peLevel4): GetPrefixLengthFromLevelID = clGroupedIDLvl4Len
        Case SetIDLevelID(peBackgroundShapesLevel): GetPrefixLengthFromLevelID = clGrpPrefixIDLen
    End Select

End Function

'----------------------------------------------------------
'-- Purpose       : Gets the level from a full ID (control and shape IDs alike, except background shapes)
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sID - the ID to parse
'-- Returns       : the level ID (String)
'----------------------------------------------------------
Public Function GetLvlFromID(ByVal sID As String) As String
    GetLvlFromID = Right(GetIDWithoutSuffix(sID), ciIDS_SHPUID_LEN_LEVELUID)
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the level of a ParentedID (its segment count)
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sLngID - the ParentedID
'-- Returns       : the level (Integer)
'----------------------------------------------------------
Public Function GetLvlFromParentedID(ByVal sLngID As String) As Integer

    GetLvlFromParentedID = UBound(Split(sLngID, Me.IDsDefaultSeparator)) + 1

End Function

'----------------------------------------------------------
'-- Purpose       : Derives the level from a grouped-ID length
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sGroupedID - the grouped ID
'-- Returns       : the level
'----------------------------------------------------------
Public Function GetLvlFromGroupedIDLength(ByVal sGroupedID As String) As String
    GetLvlFromGroupedIDLength = (Len(sGroupedID) - clGrpPrefixIDLen) \ (clPaddedIDLen + 1)
End Function

'----------------------------------------------------------
'-- Purpose       : Tests whether a level ID is the group level (0)
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sLevelID - the level ID
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function IsGroupLevel(ByVal sLevelID As String) As Boolean
    IsGroupLevel = sLevelID = SetIDLevelID(peLevel0)
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the 1-char level-ID string for a level enum
'-- Prerequisites : none
'-- Invoked       : Me>GetPrefixLengthFromLevelID, >IsGroupLevel,
'                   >GetIDBackGroundPseudoSectorParentedIDFromShapeID, >SetControlName,
'                   >MakeGroupPseudoShapeID, >MakeGCodedShapeID, >MakeLegendShapeID ; public API
'-- Args          : eLvlID - the level enum
'-- Returns       : the level-ID string
'----------------------------------------------------------
Public Function SetIDLevelID(ByVal eLvlID As peIDS_MAPSHP_LEVELIDS) As String

    Select Case eLvlID
    
        Case peLevel0:                  SetIDLevelID = "0"
        Case peLevel1:                  SetIDLevelID = "1"
        Case peLevel2:                  SetIDLevelID = "2"
        Case peLevel3:                  SetIDLevelID = "3"
        Case peLevel4:                  SetIDLevelID = "4"
        Case peAllLevels:               SetIDLevelID = "A"
        Case peBackgroundShapesLevel:   SetIDLevelID = "Z"
        Case peGeocodedShapesLevel:     SetIDLevelID = "Z"
        Case peLegendShapesLevel:       SetIDLevelID = "L"
            
    End Select

End Function



'--------------------------
' C.1/ IDs functions : general
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Returns the ID without its trailing suffix
'-- Prerequisites : none
'-- Invoked       : Me>GetLvlFromID, >GetBckgdTypeFromID ; public API
'-- Args          : sID - the ID to parse
'-- Returns       : the ID without suffix
'----------------------------------------------------------
Public Function GetIDWithoutSuffix(ByVal sID As String) As String
    GetIDWithoutSuffix = Left(sID, Len(sID) - ciIDS_SHPUID_LEN_SUFFIX)
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the ID without its trailing token serial
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sID - the ID to parse
'-- Returns       : the ID without token serial
'----------------------------------------------------------
Public Function GetIDWithoutSerialID(ByVal sID As String) As String
    GetIDWithoutSerialID = Left(sID, Len(sID) - ciIDS_SHPUID_LEN_MSHPTTOKENSERIAL)
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the ID without its leading group prefix
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sID - the ID to parse
'-- Returns       : the ID without group prefix
'----------------------------------------------------------
Public Function GetIDWithoutGroupPrefix(ByVal sID As String) As String
    GetIDWithoutGroupPrefix = Right(sID, Len(sID) - clGrpPrefixIDLen - 1)
End Function

'----------------------------------------------------------
'-- Purpose       : Tests whether an ID (or any name) begins with the given segment
'-- Prerequisites : none
'-- Invoked       : Me>HasControlPrefix ; public API
'-- Args          : sID     - the ID or name to test
'                   sPrefix - the segment the ID must begin with
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function HasIDPrefix(ByVal sID As String, ByVal sPrefix As String) As Boolean
    HasIDPrefix = sID Like sPrefix & "*"
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the short ID (last segment) of a grouped ID
'-- Prerequisites : none
'-- Invoked       : Me>GetIDBackGroundPseudoSectorParentedIDFromShapeID ; public API
'-- Args          : sGroupedID - the grouped ID
'-- Returns       : the short ID
'----------------------------------------------------------
Public Function GetIDSourceIDFromGroupedID(ByVal sGroupedID As String) As String
    GetIDSourceIDFromGroupedID = Right(sGroupedID, clPaddedIDLen)
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the SourceID of a ParentedID (its last segment, unpadded)
'-- Prerequisites : DefineIDLengths run
'-- Invoked       : Me>GetIDParentSourceIDFromParentedID ; public API
'-- Args          : sParentedID - a sector ParentedID
'-- Returns       : the raw source code
'----------------------------------------------------------
Public Function GetIDSourceIDFromParentedID(ByVal sParentedID As String) As String
    GetIDSourceIDFromParentedID = Replace(Right(sParentedID, clPaddedIDLen), csIDS_SHPUID_PADCHAR, vbNullString)
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the parent's SourceID of a ParentedID (its second-to-last segment, unpadded)
'-- Prerequisites : DefineIDLengths run
'-- Invoked       : public API
'-- Args          : sParentedID - a sector ParentedID
'-- Returns       : the parent's SourceID ; "" at level 1
'----------------------------------------------------------
Public Function GetIDParentSourceIDFromParentedID(ByVal sParentedID As String) As String
    Dim lSep As Long
    lSep = InStrRev(sParentedID, Me.IDsDefaultSeparator)
    If lSep = 0 Then
        GetIDParentSourceIDFromParentedID = vbNullString 'single segment -> no parent
    Else
        GetIDParentSourceIDFromParentedID = GetIDSourceIDFromParentedID(Left$(sParentedID, lSep - 1))
    End If
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the long ID of a grouped ID for a given level
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sGroupedID - the grouped ID
'                   iLvl       - the level
'-- Returns       : the long ID
'----------------------------------------------------------
Public Function GetIDParentedIDFromGroupedID(ByVal sGroupedID As String, ByVal iLvl As Integer) As String
    GetIDParentedIDFromGroupedID = Mid(sGroupedID, clGrpPrefixIDLen + 2, _
            Me.GetPrefixLengthFromLevelID(iLvl) - clGrpPrefixIDLen - 1)
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the group ID (leading prefix) of an ID
'-- Prerequisites : none
'-- Invoked       : Me>HasIDABackgroundGroupID ; public API
'-- Args          : sID - the ID to parse
'-- Returns       : the group ID
'----------------------------------------------------------
Public Function GetIDGroupID(ByVal sID As String) As String
    GetIDGroupID = Left(sID, clGrpPrefixIDLen)
End Function

'----------------------------------------------------------
'-- Purpose       : Pads a raw group code to the group-ID width : groups lists index raw codes, sector IDs carry padded ones.
'-- Prerequisites : none ; an empty code returns empty, an over-long one unchanged (the import guard rejects it)
'-- Invoked       : public API
'-- Args          : sRawGroupID - the raw group code
'-- Returns       : the padded GroupID
'----------------------------------------------------------
Public Function PadGroupID(ByVal sRawGroupID As String) As String
    PadGroupID = sRawGroupID
    If Len(sRawGroupID) > 0 And Len(sRawGroupID) < Me.GetGroupIDLength Then _
        PadGroupID = String(Me.GetGroupIDLength - Len(sRawGroupID), Me.PaddingCharacter) & sRawGroupID
End Function

'----------------------------------------------------------
'-- Purpose       : The raw group code of a padded GroupID : the key of a groups list and of its translation matrix
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sPaddedGroupID - a GroupID as the map carries it ; a raw code comes back unchanged
'-- Returns       : the code without its leading pad characters
'-- N.B           : a groups list serves sources whose group-ID width differs (it is the source's PaddedID length) :
'                   its keys can only be raw. Look a list's group up with this, never with the padded GroupID
'----------------------------------------------------------
Public Function UnpadGroupID(ByVal sPaddedGroupID As String) As String
    
Dim i As Long

    i = 1
    Do While i <= Len(sPaddedGroupID)
        If Mid$(sPaddedGroupID, i, 1) <> Me.PaddingCharacter Then Exit Do
        i = i + 1
    Loop
    UnpadGroupID = Mid$(sPaddedGroupID, i)

End Function

'----------------------------------------------------------
'-- Purpose       : Returns the default groups ID (depends on the short-ID length)
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : none
'-- Returns       : the default groups ID
'----------------------------------------------------------
Public Function GetIDDefaultGroupID() As String
    GetIDDefaultGroupID = csDefaultGroupPrefixID
End Function

'----------------------------------------------------------
'-- Purpose       : Tests whether an ID carries a group-shape suffix
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sID - the ID to parse
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function HasIDAGroupIDSuffix(ByVal sID As String) As Boolean
    HasIDAGroupIDSuffix = sID Like "*" & SetMapShapeType(peGroup, peShape) & "*"
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the sector serial ID of a shape ID ("____" for the main sector)
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sID - the ID to parse
'-- Returns       : the sector serial ID
'----------------------------------------------------------
Public Function GetIDSectorSerialID(ByVal sID As String) As String
    GetIDSectorSerialID = Mid(sID, clSctSerialID1stChar, ciIDS_SHPUID_LEN_SCTSERIALID)
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the parent sector ID of a long ID (empty at level 1)
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sParentedID - the long ID
'                   iLvl    - the level
'-- Returns       : the parent sector ID
'----------------------------------------------------------
Public Function GetIDParentSectorParentedIDFromParentedID(ByVal sParentedID As String, ByVal iLvl As Integer) As String
    If iLvl > 1 Then
        GetIDParentSectorParentedIDFromParentedID = Left(sParentedID, Len(sParentedID) - clPaddedIDLen - 1)
    Else
        GetIDParentSectorParentedIDFromParentedID = vbNullString
    End If
End Function

'----------------------------------------------------------
'-- Purpose       : Tests whether a shape UID sits under a sector or group ID (a segment of the UID)
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sShapeUID - the shape UID to test
'                   sSctrParentedID - the ancestor sector ID or group ID
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function HasIDSectorParentedID(ByVal sShapeUID As String, ByVal sSctrParentedID As String) As Boolean
    HasIDSectorParentedID = sShapeUID Like "*" & sSctrParentedID & "*"
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the level-1 parent sector ID (first short-ID segment)
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sParentedID - the long ID
'-- Returns       : the level-1 parent sector ID
'----------------------------------------------------------
Public Function GetIDLevel1ParentSectorParentedIDFromParentedID(ByVal sParentedID As String) As String
    GetIDLevel1ParentSectorParentedIDFromParentedID = Left(sParentedID, clPaddedIDLen)
End Function


'--------------------------
' C.2/ IDs functions : layer IDs
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Returns the layer-ID segment of an ID
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sID - the ID to parse
'-- Returns       : the layer ID
'----------------------------------------------------------
Public Function GetIDLayerID(ByVal sID As String) As String
    GetIDLayerID = Mid(sID, clLayerID1stChar, ciIDS_SHPUID_LEN_LAYERUID)
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the default layer ID for a map object, by its class type
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : mxObject - the map object
'-- Returns       : the default layer ID
'----------------------------------------------------------
Public Function GetIDDefaultLayerIDFromObjectType(ByRef mxObject) As String

    On Error GoTo ErrH:

    Select Case TypeName(mxObject)
    
        Case "mxGeoCodedShape"
            GetIDDefaultLayerIDFromObjectType = csIDS_SHPUID_LAYERID_GCSHAPES
        
        Case "mxSectorShape"
            GetIDDefaultLayerIDFromObjectType = csIDS_SHPUID_LAYERID_SCTSHAPES
                
        Case "mxDataShapeBarChart"
            GetIDDefaultLayerIDFromObjectType = csIDS_SHPUID_LAYERID_DATASHAPES1
        
        Case "mxDataShapeCircleChart"
            GetIDDefaultLayerIDFromObjectType = csIDS_SHPUID_LAYERID_DATASHAPES1
    
        Case "mxDataShapePieChart"
            GetIDDefaultLayerIDFromObjectType = csIDS_SHPUID_LAYERID_DATASHAPES1
    
        Case "mxDataShapeLabel"
                GetIDDefaultLayerIDFromObjectType = csIDS_SHPUID_LAYERID_DATASHAPES1
    
        Case "mxBackgroundShape"
            Select Case mxObject.BgdType
                Case peOBJ_MTYPES_BGSTYPE_FRAME
                    GetIDDefaultLayerIDFromObjectType = csIDS_SHPUID_LAYERID_FRAME
                Case peOBJ_MTYPES_BGSTYPE_OCEAN
                    GetIDDefaultLayerIDFromObjectType = csIDS_SHPUID_LAYERID_OCEANS
            End Select
            
        Case "mxLegendShape"
            GetIDDefaultLayerIDFromObjectType = csIDS_SHPUID_LAYERID_LEGENDS
        
    End Select

    Exit Function
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapIDsHandler.GetIDDefaultLayerIDFromObjectType", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Returns the default layer ID for a data-shape-type token (background / sector / geocoded / legend / data)
'-- Prerequisites : none
'-- Invoked       : Me>MakeBgdShapeID ; public API
'-- Args          : sLvlDTypeToken - the level + data-shape-type token
'                   vAdditionalArg - optional (background type or sector layer serial)
'-- Returns       : the default layer ID
'----------------------------------------------------------
Public Function GetIDDefaultLayerIDFromDTypeTokenID(ByVal sLvlDTypeToken As String, Optional vAdditionalArg As Variant) As String

    Select Case True
        
        Case sLvlDTypeToken Like "*" & SetMapShapeType(peBackground, peShape) & "*"
            Select Case vAdditionalArg
                Case peOBJ_MTYPES_BGSTYPE_FRAME
                    GetIDDefaultLayerIDFromDTypeTokenID = csIDS_SHPUID_LAYERID_FRAME                '000
                Case peOBJ_MTYPES_BGSTYPE_OCEAN
                    GetIDDefaultLayerIDFromDTypeTokenID = csIDS_SHPUID_LAYERID_OCEANS               '002
                Case peOBJ_MTYPES_BGSTYPE_LAND
                    GetIDDefaultLayerIDFromDTypeTokenID = csIDS_SHPUID_LAYERID_LAND                 '003
                Case peOBJ_MTYPES_BGSTYPE_RIVER, peOBJ_MTYPES_BGSTYPE_LAKE
                    GetIDDefaultLayerIDFromDTypeTokenID = csIDS_SHPUID_LAYERID_WATERSHAPES          '200
                Case peOBJ_MTYPES_BGSTYPE_CREDITS
                    GetIDDefaultLayerIDFromDTypeTokenID = csIDS_SHPUID_LAYERID_CREDITS              '500
            End Select
            
        Case sLvlDTypeToken Like "*" & SetMapShapeType(peSector, peShape) & "*"
            GetIDDefaultLayerIDFromDTypeTokenID = csIDS_SHPUID_LAYERID_SCTSHAPES & vAdditionalArg   '1xy where x=level and y=layer serial
                        
        Case sLvlDTypeToken Like "*" & SetMapShapeType(peGeocodedObject, peShape) & "*"
            GetIDDefaultLayerIDFromDTypeTokenID = csIDS_SHPUID_LAYERID_GCSHAPES                     '300
            
        Case sLvlDTypeToken Like "*" & SetMapShapeType(peLegend, peShape) & "*"
            GetIDDefaultLayerIDFromDTypeTokenID = csIDS_SHPUID_LAYERID_LEGENDS                      '001
            
        Case Else
            GetIDDefaultLayerIDFromDTypeTokenID = csIDS_SHPUID_LAYERID_DATASHAPES1                  '400
                        
    End Select

End Function

'----------------------------------------------------------
'-- Purpose       : Returns the default draw order of the layers
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : none
'-- Returns       : an array of layer IDs in draw order
'----------------------------------------------------------
Public Function GetIDLayerDefaultOrder() As Variant

Dim avTmp(), avTmp2() As String
Dim vItem
Dim sTmps As String

    avTmp = Array( _
        csIDS_SHPUID_LAYERID_FRAME, _
        csIDS_SHPUID_LAYERID_LEGENDS, _
        csIDS_SHPUID_LAYERID_OCEANS, _
        csIDS_SHPUID_LAYERID_LAND)
        
    sTmps = SectorsLayerDefaultOrder
    avTmp2 = Split(sTmps, ",")
    
    For Each vItem In avTmp2
        ReDim Preserve avTmp(LBound(avTmp) To UBound(avTmp) + 1)
        avTmp(UBound(avTmp)) = vItem
    Next
    ReDim Preserve avTmp(LBound(avTmp) To UBound(avTmp) + 4)
    avTmp(UBound(avTmp) - 3) = csIDS_SHPUID_LAYERID_WATERSHAPES
    avTmp(UBound(avTmp) - 2) = csIDS_SHPUID_LAYERID_GCSHAPES
    avTmp(UBound(avTmp) - 1) = csIDS_SHPUID_LAYERID_DATASHAPES1
    avTmp(UBound(avTmp)) = csIDS_SHPUID_LAYERID_CREDITS
        
    GetIDLayerDefaultOrder = avTmp
        
End Function

'----------------------------------------------------------
'-- Purpose       : Builds the default order of the sector layers (comma-separated)
'-- Prerequisites : none
'-- Invoked       : Me>GetIDLayerDefaultOrder
'-- Args          : none
'-- Returns       : the sector-layer order (String)
'----------------------------------------------------------
Private Function SectorsLayerDefaultOrder() As String

'TOIMPROVE(feat.): adapt when several sector layers become available
Dim i As Integer
Const iSectorsLayerCount As Integer = 1

    SectorsLayerDefaultOrder = _
            csIDS_SHPUID_LAYERID_SCTSHAPES0 & "1" & ","
    
    For i = 2 To iSectorsLayerCount
    SectorsLayerDefaultOrder = SectorsLayerDefaultOrder & _
            csIDS_SHPUID_LAYERID_SCTSHAPES0 & i & ","
    Next
         
    For i = 1 To iSectorsLayerCount
    SectorsLayerDefaultOrder = SectorsLayerDefaultOrder & _
            csIDS_SHPUID_LAYERID_SCTSHAPES1 & i & ","
    Next
    
    For i = 1 To iSectorsLayerCount
    SectorsLayerDefaultOrder = SectorsLayerDefaultOrder & _
            csIDS_SHPUID_LAYERID_SCTSHAPES2 & i & ","
    Next
    
    For i = 1 To iSectorsLayerCount
    SectorsLayerDefaultOrder = SectorsLayerDefaultOrder & _
            csIDS_SHPUID_LAYERID_SCTSHAPES3 & i & ","
    Next
    
    For i = 1 To iSectorsLayerCount
    SectorsLayerDefaultOrder = SectorsLayerDefaultOrder & _
            csIDS_SHPUID_LAYERID_SCTSHAPES4 & i
    Next

End Function

'----------------------------------------------------------
'-- Purpose       : Returns the sectors-layer number encoded in an ID
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sID - the ID to parse
'-- Returns       : the sectors-layer number (Integer)
'----------------------------------------------------------
Public Function GetIDSectorsLayerNumber(ByVal sID As String) As Integer
    GetIDSectorsLayerNumber = Val(Mid(sID, clLayerID1stChar + ciIDS_SHPUID_LEN_LAYERUID - 1, 1))
End Function


'--------------------------
'C.3/ IDs functions : Background Shapes
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Returns the background group ID
'-- Prerequisites : none
'-- Invoked       : Me>HasIDABackgroundGroupID, >MakeBgdShapeID ; public API
'-- Args          : none
'-- Returns       : the background group ID
'----------------------------------------------------------
Public Function GetIDBackgroundGroupID() As String
    GetIDBackgroundGroupID = MakePaddedID(ThisWorkbook.Maps.BackgroundGroupID, "0", clGrpPrefixIDLen)
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the background type encoded in an ID
'-- Prerequisites : none
'-- Invoked       : Me>IsShapeACreditsBox ; public API
'-- Args          : sID - the ID to parse
'-- Returns       : the background type
'----------------------------------------------------------
Public Function GetBckgdTypeFromID(ByVal sID As String) As String
    GetBckgdTypeFromID = Right(GetIDWithoutSuffix(sID), ciIDS_SHPUID_LEN_LEVELUID)
End Function

'----------------------------------------------------------
'-- Purpose       : Tests whether an ID begins with the background group ID
'-- Prerequisites : none
'-- Invoked       : Me>IsShapeABackgroundShape ; public API
'-- Args          : sID - the ID (or any value whose leading segment is a group ID)
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function HasIDABackgroundGroupID(ByVal sID As String) As Boolean
    HasIDABackgroundGroupID = (GetIDGroupID(sID) = Me.GetIDBackgroundGroupID)
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the coordinates-sheet ID (pseudo sector ID) of a background shape ID
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sShpID - the background shape ID
'-- Returns       : the pseudo sector ID
'-- N.B           : a background shape ID has the level-1 pattern
'----------------------------------------------------------
Public Function GetIDBackGroundPseudoSectorParentedIDFromShapeID(ByVal sShpID As String) As String
    GetIDBackGroundPseudoSectorParentedIDFromShapeID = _
      GetIDSourceIDFromGroupedID(Left(sShpID, GetPrefixLengthFromLevelID(SetIDLevelID(peLevel1))))
End Function


'--------------------------
' D.1/ Suffix functions : generic
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Returns the data-shape type (suffix without the token) of an ID
'-- Prerequisites : none
'-- Invoked       : Me>IsType ; public API
'-- Args          : sID - the ID to parse
'-- Returns       : the data-shape type
'----------------------------------------------------------
Public Function GetDataShapeTypeFromID(ByVal sID As String) As String
    If Len(sID) < ciIDS_SHPUID_LEN_SUFFIX Then
        GetDataShapeTypeFromID = sID
    Else
        GetDataShapeTypeFromID = Left(GetDataShapeTypeTokenID(sID), ciIDS_SHPUID_LEN_SUFFIX - ciIDS_SHPUID_LEN_MSHPTYPETOKENID)
    End If
End Function

'----------------------------------------------------------
'-- Purpose       : Builds a data-shape-type token ID from an object type and serial number
'-- Prerequisites : none
'-- Invoked       : Me>SetSectorsColorsFrameSerialID
'-- Args          : eMapObjectType - the map-object type
'                   sSerialNumber  - the serial number
'-- Returns       : the token ID
'----------------------------------------------------------
Public Function SetDataShapeTypeTokenID( _
    ByVal eMapObjectType As peIDS_MAPOBJ_OBJTYPES, _
    ByVal sSerialNumber As String) As String
    SetDataShapeTypeTokenID = Me.SetMapObjectType(eMapObjectType) & sSerialNumber
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the data-shape-type token ID (trailing suffix) of an ID
'-- Prerequisites : none
'-- Invoked       : Me>GetDataShapeTypeFromID, >IsType ; public API
'-- Args          : sID - the ID to parse
'-- Returns       : the token ID
'----------------------------------------------------------
Public Function GetDataShapeTypeTokenID(ByVal sID As String) As String
    GetDataShapeTypeTokenID = Right(sID, ciIDS_SHPUID_LEN_SUFFIX)
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the token serial ID (last 4 chars) of an ID
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sID - the ID to parse
'-- Returns       : the token serial ID
'----------------------------------------------------------
Public Function GetIDSerialID(ByVal sID As String) As String
    GetIDSerialID = Right(sID, ciIDS_SHPUID_LEN_MSHPTYPETOKENID)
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the token serial number (last 2 chars) of an ID
'-- Prerequisites : none
'-- Invoked       : Me>GetChartLabelTokenID ; public API
'-- Args          : sID - the ID to parse
'-- Returns       : the token serial number
'----------------------------------------------------------
Public Function GetIDSerialNumber(ByVal sID As String) As String
    GetIDSerialNumber = Right(sID, ciIDS_SHPUID_LEN_MSHPTTOKENSERIAL)
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the map-shape-type suffix segment (e.g. _sctShp) for a shape type + Excel type
'-- Prerequisites : none
'-- Invoked       : Me>HasIDAGroupIDSuffix, >GetIDDefaultLayerIDFromDTypeTokenID, >SetSuffix,
'                   >IsType, >IsMxChartType, >SetSectorLabelTypeID,
'                   >GetIDSectorShapeTokenFromColorToken, >GetIDColorTokenFromGroupColorToken,
'                   >GetIDGroupColorTokenFromColorToken, >HasIDALabelType, >MakeSectorShapeID,
'                   >MakeMainSectorShapeID, >MakeBgdShapeID, >MakeGroupPseudoShapeID,
'                   >MakeGCodedShapeID, >GetLabelFromSuffix ; public API
'-- Args          : eMapShapeType           - the map-shape type
'                   eShapeColorChartOrLabel - the Excel type (shape/color/chart/label)
'-- Returns       : the map-shape-type segment
'----------------------------------------------------------
Public Function SetMapShapeType( _
    ByVal eMapShapeType As peIDS_MAPOBJ_SHPTYPES, _
    ByVal eShapeColorChartOrLabel As peIDS_MAPOBJ_EXLTYPES) As String

Dim sMapShapeType           As String
Dim sShapeColorChartOrLabel As String

    Select Case eMapShapeType
        Case peBackground:      sMapShapeType = "bgd"
        Case peSector:          sMapShapeType = "sct"
        Case peColorShape:      sMapShapeType = "clr"
        Case peCircle:          sMapShapeType = "ccl"
        Case peBar:             sMapShapeType = "bar"
        Case pePie:             sMapShapeType = "pie"
        Case peLabelShape:      sMapShapeType = "aut"
        Case peGeocodedObject:  sMapShapeType = "gcd"
        Case peLegend:          sMapShapeType = "lgd"
        Case peGroup:           sMapShapeType = "grp"
        Case peSeries:          sMapShapeType = "series"
        Case peGeneric:         sMapShapeType = "gneric"
        Case peTopLevel:        sMapShapeType = "toplvl"
    End Select
    
    Select Case eShapeColorChartOrLabel
        Case peShape:           sShapeColorChartOrLabel = "Shp"
        Case peColor:           sShapeColorChartOrLabel = "Clr"
        Case peChart:           sShapeColorChartOrLabel = "Cht"
        Case peLabel:           sShapeColorChartOrLabel = "Lbl"
        Case peNone:            sShapeColorChartOrLabel = vbNullString
    End Select

    SetMapShapeType = Me.IDsDefaultSeparator & sMapShapeType & sShapeColorChartOrLabel

End Function

'----------------------------------------------------------
'-- Purpose       : Returns the map-object-type segment (e.g. _S) for an object-type enum
'-- Prerequisites : none
'-- Invoked       : Me>SetDataShapeTypeTokenID, >SetSuffix, >SetDataShapeTypeTokenSerialIDAll,
'                   >SetSectorLabelTypeSerialID, >SetSectorLabelTypeID,
'                   >GetIDSectorShapeTokenFromColorToken, >MakeSectorShapeID,
'                   >MakeMainSectorShapeID, >MakeBgdShapeID, >MakeGroupPseudoShapeID,
'                   >MakeGCodedShapeID ; public API
'-- Args          : eMapObjectType - the map-object type
'-- Returns       : the map-object-type segment
'----------------------------------------------------------
Public Function SetMapObjectType(ByVal eMapObjectType As peIDS_MAPOBJ_OBJTYPES) As String

    Select Case eMapObjectType
        Case peTypeObjType:            SetMapObjectType = "T"
        Case peBackgroundObjType:      SetMapObjectType = "B"
        Case peSectorObjType:          SetMapObjectType = "S"
        Case peContainerObjType:       SetMapObjectType = "C"
        Case peDataObjType:            SetMapObjectType = "D"
        Case peGeocodedObjectObjType:  SetMapObjectType = "O"
        Case peLegendObjType:          SetMapObjectType = "L"
        Case peGroupObjType:           SetMapObjectType = "G"
        Case peAllObjType:             SetMapObjectType = "A"
        Case peNoneObjType:            SetMapObjectType = vbNullString
    End Select

    SetMapObjectType = IIf(SetMapObjectType = vbNullString, vbNullString, Me.IDsDefaultSeparator) & SetMapObjectType

End Function

'----------------------------------------------------------
'-- Purpose       : Returns the map-object-type enum from a token ID
'-- Prerequisites : none
'-- Invoked       : Me>IsShapeALegendShape, >IsType ; public API
'-- Args          : sDShpTypeTokenID - the token ID
'-- Returns       : the map-object type (enum)
'----------------------------------------------------------
Public Function GetMapObjectType(ByVal sDShpTypeTokenID As String) As peIDS_MAPOBJ_OBJTYPES

    Select Case Left(Right(sDShpTypeTokenID, ciIDS_SHPUID_LEN_MSHPTYPETOKENID - 1), ciIDS_SHPUID_LEN_MAPOBJECTTYPE)
        Case "T": GetMapObjectType = peTypeObjType
        Case "B": GetMapObjectType = peBackgroundObjType
        Case "S": GetMapObjectType = peSectorObjType
        Case "C": GetMapObjectType = peContainerObjType
        Case "D": GetMapObjectType = peDataObjType
        Case "O": GetMapObjectType = peGeocodedObjectObjType
        Case "L": GetMapObjectType = peLegendObjType
        Case "G": GetMapObjectType = peGroupObjType
        Case "A": GetMapObjectType = peAllObjType
    End Select

End Function

'----------------------------------------------------------
'-- Purpose       : Builds a full suffix (map-shape type + map-object type + serial)
'-- Prerequisites : none
'-- Invoked       : Me>IsType, >SetSectorLabelSuffix, >SetSuffixDefaultSectorShapeSuffix,
'                   >SetSuffixBackgroundShapeSuffix, >SetSuffixGeocodedShapeSuffix,
'                   >GetChartLabelTokenID, >SetControlName, >MakeLegendShapeID ; public API
'-- Args          : eShapeType            - the map-shape type
'                   eShapeColorChartLabel - the Excel type
'                   eMapObjectType        - the map-object type
'                   sSerialNumber         - the serial number
'-- Returns       : the suffix
'----------------------------------------------------------
Public Function SetSuffix( _
    ByVal eShapeType As peIDS_MAPOBJ_SHPTYPES, _
    ByVal eShapeColorChartLabel As peIDS_MAPOBJ_EXLTYPES, _
    ByVal eMapObjectType As peIDS_MAPOBJ_OBJTYPES, _
    ByVal sSerialNumber As String, _
    Optional ByVal bSectorAsGroup As Boolean = False) As String

    If bSectorAsGroup And eShapeType = peSector Then eShapeType = peGroup

    SetSuffix = SetMapShapeType(eShapeType, eShapeColorChartLabel) & SetMapObjectType(eMapObjectType) & sSerialNumber
End Function

'----------------------------------------------------------
'-- Purpose       : Tests whether an ID matches a shape type / Excel type / object type /
'                   serial (3 matching modes depending on the optional args)
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sID                   - the ID to test
'                   eMapShapeType         - the map-shape type
'                   eShapeColorChartLabel - the Excel type
'                   eMapObjectType        - optional map-object type
'                   sSerialNumber         - optional serial number
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function IsType( _
    ByVal sID As String, _
    eMapShapeType As peIDS_MAPOBJ_SHPTYPES, _
    eShapeColorChartLabel As peIDS_MAPOBJ_EXLTYPES, _
    Optional ByVal eMapObjectType As peIDS_MAPOBJ_OBJTYPES = peNoneObjType, _
    Optional ByVal sSerialNumber As String = vbNullString) As Boolean

Dim sSuffix As String

    Select Case True
    
    Case eMapObjectType = peNoneObjType And sSerialNumber = vbNullString
        sSuffix = SetSuffix(eMapShapeType, eShapeColorChartLabel, eMapObjectType, sSerialNumber)
        IsType = GetDataShapeTypeFromID(sID) = sSuffix
        
    Case eMapObjectType <> peNoneObjType And sSerialNumber = vbNullString
        IsType = (GetDataShapeTypeFromID(sID) = SetMapShapeType(eMapShapeType, eShapeColorChartLabel)) _
             And (GetMapObjectType(sID) = eMapObjectType)
        
    Case eMapObjectType <> peNoneObjType And sSerialNumber <> vbNullString
        sSuffix = SetSuffix(eMapShapeType, eShapeColorChartLabel, eMapObjectType, sSerialNumber)
        IsType = GetDataShapeTypeTokenID(sID) = sSuffix

    End Select
        
End Function

'----------------------------------------------------------
'-- Purpose       : Tests whether an ID is a chart of a given shape type
'-- Prerequisites : none
'-- Invoked       : Me>GetChartLabelTokenID ; public API
'-- Args          : sID           - the ID to test
'                   eMapShapeType - the map-shape type
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function IsMxChartType(ByVal sID As String, eMapShapeType As peIDS_MAPOBJ_SHPTYPES) As Boolean
    IsMxChartType = sID Like "*" & SetMapShapeType(eMapShapeType, peChart) & "*"
End Function

'----------------------------------------------------------
'-- Purpose       : Tests whether an ID (or any name) carries the given suffix segment
'-- Prerequisites : none
'-- Invoked       : Me>HasIDDataShapeTypeTokenID, >HasIDALabelType ; public API
'-- Args          : sID     - the ID or name to test
'                   sSuffix - the segment the ID must end with
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function HasIDSuffix(ByVal sID As String, ByVal sSuffix As String) As Boolean
    HasIDSuffix = sID Like "*" & sSuffix & "*"
End Function

'----------------------------------------------------------
'-- Purpose       : Tests whether an ID (or a shape or series name) carries the given token ID
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sID              - the ID or name to test
'                   sDShpTypeTokenID - the token the ID must end with
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function HasIDDataShapeTypeTokenID(ByVal sID As String, ByVal sDShpTypeTokenID As String) As Boolean
    HasIDDataShapeTypeTokenID = HasIDSuffix(sID, sDShpTypeTokenID)
End Function


'--------------------------
'D.2/ Suffix functions : specific
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Pads a serial to two digits (e.g. 3 -> "03")
'-- Prerequisites : none
'-- Invoked       : Me>SetSectorLabelTypeSerialNumber, >SetSectorsColorsFrameSerialNumber,
'                   >SetSuffixDefaultSectorShapeSuffix, >SetSuffixBackgroundShapeSuffix,
'                   >SetSuffixGeocodedShapeSuffix, >GetControlFunctionGroupSerials, >MakePaddedID,
'                   >MakeSectorShapeID, >MakeMainSectorShapeID, >MakeBgdShapeID,
'                   >MakeGroupPseudoShapeID, >MakeGCodedShapeID, >MakeLegendShapeID ; public API
'-- Args          : vSerial - the serial
'-- Returns       : the 2-digit serial
'----------------------------------------------------------
Public Function MakeTwoDigitsSerial(ByVal vSerial As Variant) As String
    MakeTwoDigitsSerial = IIf(Val(vSerial) <= 9, "0" & vSerial, vSerial)
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the "all" token serial ID (_AAA)
'-- Prerequisites : none
'-- Invoked       : Me>SetControlNameWithGenericLevelAndSuffix ; public API
'-- Args          : none
'-- Returns       : the _AAA token serial ID
'----------------------------------------------------------
Public Function SetDataShapeTypeTokenSerialIDAll() As String
    SetDataShapeTypeTokenSerialIDAll = Me.IDsDefaultSeparator & _
       Application.WorksheetFunction.Rept(Right(SetMapObjectType(peAllObjType), 1), ciIDS_SHPUID_LEN_MSHPTTOKENSERIAL + 1)
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the template token serial ID (_TMP)
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : none
'-- Returns       : the _TMP token serial ID
'----------------------------------------------------------
Public Function SetDataShapeTypeTokenSerialIDTemplate() As String
    SetDataShapeTypeTokenSerialIDTemplate = Me.IDsDefaultSeparator & "TMP"
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the sector-label type serial number (00 by construct)
'-- Prerequisites : none
'-- Invoked       : Me>SetSectorLabelTypeSerialID, >SetSectorLabelSuffix, >SetSectorLabelTypeID ;
'                   public API
'-- Args          : none
'-- Returns       : the serial number
'----------------------------------------------------------
Public Function SetSectorLabelTypeSerialNumber() As String
    SetSectorLabelTypeSerialNumber = MakeTwoDigitsSerial(ciOBJ_DEFAULTSERIALNUMBER - 1)
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the sector-label type serial ID (_D00)
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : none
'-- Returns       : the serial ID
'----------------------------------------------------------
Public Function SetSectorLabelTypeSerialID() As String
    SetSectorLabelTypeSerialID = SetMapObjectType(peDataObjType) & SetSectorLabelTypeSerialNumber
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the sector-label suffix
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : none
'-- Returns       : the sector-label suffix
'----------------------------------------------------------
Public Function SetSectorLabelSuffix() As String
    SetSectorLabelSuffix = Me.SetSuffix(peSector, peLabel, peDataObjType, SetSectorLabelTypeSerialNumber)
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the sector-label type ID (_sctLbl_T00)
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : none
'-- Returns       : the type instance ID
'-- N.B           : the static sector-labels page of ufFormatting2 is named _sctLbl_AAA, not after this ID
'----------------------------------------------------------
Public Function SetSectorLabelTypeID() As String
    SetSectorLabelTypeID = SetMapShapeType(peSector, peLabel) & SetMapObjectType(peTypeObjType) & SetSectorLabelTypeSerialNumber
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the sector-shape token matching a sector-color token
'-- Prerequisites : sColorTokenID is a sector-color token (cf. IsType(.., peSector, peColor))
'-- Invoked       : public API
'-- Args          : sColorTokenID - the sector-color token ID
'-- Returns       : the matching sector-shape token ID
'----------------------------------------------------------
Public Function GetIDSectorShapeTokenFromColorToken(ByVal sColorTokenID As String) As String
    GetIDSectorShapeTokenFromColorToken = _
        Replace( _
            Replace(sColorTokenID, SetMapObjectType(peDataObjType), SetMapObjectType(peSectorObjType)), _
            SetMapShapeType(peSector, peColor), SetMapShapeType(peSector, peShape))
End Function

'----------------------------------------------------------
'-- Purpose       : Turns a group-color token (grpClr) into the sector-color token the model
'                   keys (sctClr) ; inverse of GetIDGroupColorTokenFromColorToken
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sGroupColorTokenID - the token read off a control or a page name
'-- Returns       : the token as the model keys it ; unchanged when it carries no group color
'-- N.B           : the model keys a group color as sctClr at the group level : the level, not
'                   the token, says "group"
'----------------------------------------------------------
Public Function GetIDColorTokenFromGroupColorToken(ByVal sGroupColorTokenID As String) As String
    GetIDColorTokenFromGroupColorToken = Replace(sGroupColorTokenID, _
        SetMapShapeType(peGroup, peColor), SetMapShapeType(peSector, peColor))
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the group-color token of a sector-color token (sctClr_D01 -> grpClr_D01)
'-- Prerequisites : sColorTokenID is a sector-color token
'-- Invoked       : public API
'-- Args          : sColorTokenID - the sector-color token
'-- Returns       : the group-color token
'----------------------------------------------------------
Public Function GetIDGroupColorTokenFromColorToken(ByVal sColorTokenID As String) As String
    GetIDGroupColorTokenFromColorToken = Replace(sColorTokenID, _
        SetMapShapeType(peSector, peColor), SetMapShapeType(peGroup, peColor))
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the sectors-colors frame serial number (00 by construct)
'-- Prerequisites : none
'-- Invoked       : Me>SetSectorsColorsFrameSerialID ; public API
'-- Args          : none
'-- Returns       : the serial number
'----------------------------------------------------------
Public Function SetSectorsColorsFrameSerialNumber() As String
    SetSectorsColorsFrameSerialNumber = MakeTwoDigitsSerial(ciOBJ_DEFAULTSERIALNUMBER - 1)
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the sectors-colors frame serial ID (_C00)
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : none
'-- Returns       : the serial ID
'----------------------------------------------------------
Public Function SetSectorsColorsFrameSerialID() As String
    SetSectorsColorsFrameSerialID = SetDataShapeTypeTokenID(peContainerObjType, SetSectorsColorsFrameSerialNumber)
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the first data serial number (1, immutable : sctClr_D01).
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : none
'-- Returns       : the first data serial number (Integer)
'----------------------------------------------------------
Public Function SetFirstDataSerialNumber() As Integer
    SetFirstDataSerialNumber = ciOBJ_DEFAULTSERIALNUMBER
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the main-sectors serial ID ("____")
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : none
'-- Returns       : the main-sectors serial ID
'----------------------------------------------------------
Public Function SetMainSectorsSerialID() As String
    SetMainSectorsSerialID = csIDS_SHPUID_SCTSERIALID_MAIN
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the default sector-shape suffix
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : none
'-- Returns       : the sector-shape suffix
'----------------------------------------------------------
Public Function SetSuffixDefaultSectorShapeSuffix() As String
    SetSuffixDefaultSectorShapeSuffix = SetSuffix(peSector, peShape, peSectorObjType, Me.MakeTwoDigitsSerial(ciOBJ_DEFAULTSERIALNUMBER))
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the default background-shape suffix
'-- Prerequisites : none
'-- Invoked       : Me>MakeBgdShapeID ; public API
'-- Args          : none
'-- Returns       : the background-shape suffix
'----------------------------------------------------------
Public Function SetSuffixBackgroundShapeSuffix() As String
    SetSuffixBackgroundShapeSuffix = Me.SetSuffix(peBackground, peShape, peBackgroundObjType, Me.MakeTwoDigitsSerial(ciOBJ_DEFAULTSERIALNUMBER))
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the default geocoded-shape suffix
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : none
'-- Returns       : the geocoded-shape suffix
'----------------------------------------------------------
Public Function SetSuffixGeocodedShapeSuffix() As String
    SetSuffixGeocodedShapeSuffix = Me.SetSuffix(peGeocodedObject, peShape, peGeocodedObjectObjType, Me.MakeTwoDigitsSerial(ciOBJ_DEFAULTSERIALNUMBER))
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the point serial number of a data-series point ID
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sMxPointID - the point ID
'-- Returns       : the point serial number (Integer)
'----------------------------------------------------------
Public Function GetSeriesPointSerialNumber(ByVal sMxPointID As String) As Integer
    GetSeriesPointSerialNumber = Val(Right(sMxPointID, 1))
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the chart-label token ID matching a chart token ID
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sChartTokenID - the chart token ID
'-- Returns       : the chart-label token ID
'----------------------------------------------------------
Public Function GetChartLabelTokenID(ByVal sChartTokenID As String) As String

    On Error GoTo ErrH:

Dim eType As peIDS_MAPOBJ_SHPTYPES

    Select Case True
        Case IsMxChartType(sChartTokenID, peBar):    eType = peBar
        Case IsMxChartType(sChartTokenID, peCircle): eType = peCircle
        Case IsMxChartType(sChartTokenID, pePie):    eType = pePie
        Case Else: Exit Function
    End Select

    GetChartLabelTokenID = SetSuffix(eType, peLabel, peDataObjType, GetIDSerialNumber(sChartTokenID))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapIDsHandler.GetChartLabelTokenID", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Tests whether an ID (shape UID or token ID) carries a label type (data or sector label)
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sID - the ID to test
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function HasIDALabelType(ByVal sID As String) As Boolean
    HasIDALabelType = _
        HasIDSuffix(sID, SetMapShapeType(peLabelShape, peLabel)) _
        Or HasIDSuffix(sID, SetMapShapeType(peSector, peLabel))
End Function


'--------------------------
' E/ Controls IDs functions
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Tests whether a control name is an actionable control
'-- Prerequisites : none
'-- Invoked       : none
'-- Args          : sControlName - the control name
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function IsControlAnActionableOne(ByVal sControlName As String) As Boolean
    IsControlAnActionableOne = sControlName Like csCTL_PREFIXES_ACTVCTRL1STCHAR & "*"
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the control-type prefix string for a control-type enum
'-- Prerequisites : none
'-- Invoked       : Me>SetControlPrefix ; public API
'-- Args          : eCtlType - the control-type enum
'-- Returns       : the control-type prefix
'----------------------------------------------------------
Public Function SetControlType(ByVal eCtlType As peCTL_ALLUFS_CTLTYPES) As String

Dim sType As String

    Select Case True
        Case eCtlType = peChkBox: sType = "ChkBox"
        Case eCtlType = peCLabel: sType = "CLabel"
        Case eCtlType = peClPage: sType = "ClPage"
        Case eCtlType = peCLstBx: sType = "CLstBx"
        Case eCtlType = peCmbBox: sType = "CmbBox"
        Case eCtlType = peCmdBtn: sType = "CmdBtn"
        Case eCtlType = peCMltpg: sType = "CMltpg"
        Case eCtlType = peCOptBt: sType = "COptBt"
        Case eCtlType = peCSclBr: sType = "CSclBr"
        Case eCtlType = peCSpBtn: sType = "CSpBtn"
        Case eCtlType = peCTgBtn: sType = "CTgBtn"
        Case eCtlType = peCTxBox: sType = "CTxBox"
        Case eCtlType = peFrameC: sType = "FrameC"
        Case eCtlType = peLabelC: sType = "LabelC"
    End Select

    SetControlType = sType

End Function

'----------------------------------------------------------
'-- Purpose       : Returns the control-type prefix of a control name
'-- Prerequisites : none
'-- Invoked       : Me>GetControlTypeAndFunction ; public API
'-- Args          : sControlName - the control name
'-- Returns       : the control-type prefix
'----------------------------------------------------------
Public Function GetControlType(ByVal sControlName As String) As String
    GetControlType = Left(sControlName, ciCTL_PRFIXLEN_TYPE)
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the control-function string for a control-function enum
'-- Prerequisites : none
'-- Invoked       : Me>IsControlFunction, >SetControlPrefix ; public API
'-- Args          : eFunction - the control-function enum
'-- Returns       : the control-function string
'----------------------------------------------------------
Public Function SetControlFunction(ByVal eFunction As peCTL_ALLUFS_CTLFCTNS) As String
    
Dim sFunction As String
    
    Select Case True
        ' ufFormatting2
        Case eFunction = peActions: sFunction = "Actions"
        Case eFunction = peAllLvls: sFunction = "AllLvls"
        Case eFunction = peAllShps: sFunction = "AllShps"
        Case eFunction = peBackShp: sFunction = "BackShp"
        Case eFunction = peBackVis: sFunction = "BackVis"
        Case eFunction = peBarStgs: sFunction = "BarStgs"
        Case eFunction = peBChtGap: sFunction = "BChtGap"
        Case eFunction = peBckColr: sFunction = "BckColr"
        Case eFunction = peBlnkSec: sFunction = "BlnkSec"
        Case eFunction = peBrWidth: sFunction = "BrWidth"
        Case eFunction = peClasfTp: sFunction = "ClasfTp"
        Case eFunction = peClasses: sFunction = "Classes"
        Case eFunction = peClrHue2: sFunction = "ClrHue2"
        Case eFunction = peClsPrms: sFunction = "ClsPrms"
        Case eFunction = peClrRegm: sFunction = "ClrRegm"
        Case eFunction = peClrRvrs: sFunction = "ClrRvrs"
        Case eFunction = peClrSchm: sFunction = "ClrSchm"
        Case eFunction = peClrSwts: sFunction = "ClrSwts"
        Case eFunction = peClrsBds: sFunction = "ClrsBds"
        Case eFunction = peColrCnt: sFunction = "ColrCnt"
        Case eFunction = peColrHue: sFunction = "ColrHue"
        Case eFunction = peColrLum: sFunction = "ColrLum"
        Case eFunction = peColVals: sFunction = "ColVals"
        Case eFunction = peComplxt: sFunction = "Complxt"
        Case eFunction = peDataFmt: sFunction = "DataFmt"
        Case eFunction = peDgtsCnt: sFunction = "DgtsCnt"
        Case eFunction = peFillCol: sFunction = "FillCol"
        Case eFunction = peFillVis: sFunction = "FillVis"
        Case eFunction = peFllStgs: sFunction = "FllStgs"
        Case eFunction = peFixBnds: sFunction = "FixBnds"
        Case eFunction = peFntColr: sFunction = "FntColr"
        Case eFunction = peFntSize: sFunction = "FntSize"
        Case eFunction = peFntStgs: sFunction = "FntStgs"
        Case eFunction = peGeoCodg: sFunction = "GeoCodg"
        Case eFunction = peGObjDel: sFunction = "GObjDel"
        Case eFunction = peGObjIns: sFunction = "GObjIns"
        Case eFunction = peGObjLbl: sFunction = "GObjLbl"
        Case eFunction = peGObjRep: sFunction = "GObjRep"
        Case eFunction = peGObjSrc: sFunction = "GObjSrc"
        Case eFunction = peGrpCalc: sFunction = "GrpCalc"
        Case eFunction = peGrpLevl: sFunction = "GrpLevl"
        Case eFunction = peGrpStgs: sFunction = "GrpStgs"
        Case eFunction = peGrpWght: sFunction = "GrpWght"
        Case eFunction = peIntvCnt: sFunction = "IntvCnt"
        Case eFunction = peIntvSiz: sFunction = "IntvSiz"
        Case eFunction = peLbAWdth: sFunction = "LbAWdth"
        Case eFunction = peLbelFmt: sFunction = "LbelFmt"
        Case eFunction = peLbelStg: sFunction = "LbelStg"
        Case eFunction = peLbelTxt: sFunction = "LbelTxt"
        Case eFunction = peLblFill: sFunction = "LblFill"
        Case eFunction = peLblFont: sFunction = "LblFont"
        Case eFunction = peLblLgth: sFunction = "LblLgth"
        Case eFunction = peLblLine: sFunction = "LblLine"
        Case eFunction = peLblPcnt: sFunction = "LblPcnt"
        Case eFunction = peLblPos:  sFunction = "LblPos" 'prefix of LblPosX controls
        Case eFunction = peLblPos1: sFunction = "LblPos1"
        Case eFunction = peLblPos2: sFunction = "LblPos2"
        Case eFunction = peLblPos3: sFunction = "LblPos3"
        Case eFunction = peLblPos4: sFunction = "LblPos4"
        Case eFunction = peLblPosn: sFunction = "LblPosn"
        Case eFunction = peLblStgs: sFunction = "LblStgs"
        Case eFunction = peLblVlue: sFunction = "LblVlue"
        Case eFunction = peLblVisb: sFunction = "LblVisb"
        Case eFunction = peLbMWdth: sFunction = "LbMWdth"
        Case eFunction = peLDtaLgd: sFunction = "LDtaLgd"
        Case eFunction = peLDtaNme: sFunction = "LDtaNme"
        Case eFunction = peLegends: sFunction = "Legends"
        Case eFunction = peLFilVis: sFunction = "LFilVis"
        Case eFunction = peLFilCol: sFunction = "LFilCol"
        Case eFunction = peLFntClr: sFunction = "LFntClr"
        Case eFunction = peLFntSiz: sFunction = "LFntSiz"
        Case eFunction = peLgdOrdr: sFunction = "LgdOrdr"
        Case eFunction = peLgdZone: sFunction = "LgdZone"
        Case eFunction = peLgdTitl: sFunction = "LgdTitl"
        Case eFunction = peLgdText: sFunction = "LgdText"
        Case eFunction = peLgdUniq: sFunction = "LgdUniq"
        Case eFunction = peLgndVis: sFunction = "LgndVis"
        Case eFunction = peLineCol: sFunction = "LineCol"
        Case eFunction = peLineVis: sFunction = "LineVis"
        Case eFunction = peLLneCol: sFunction = "LLneCol"
        Case eFunction = peLneStgs: sFunction = "LneStgs"
        Case eFunction = peLLneVis: sFunction = "LLneVis"
        Case eFunction = peLongLbl: sFunction = "LongLbl"
        Case eFunction = peMainSct: sFunction = "MainSct"
        Case eFunction = peObjects: sFunction = "Objects"
        Case eFunction = peOffsetH: sFunction = "OffsetH"
        Case eFunction = peOffsetV: sFunction = "OffsetV"
        Case eFunction = pePaletTp: sFunction = "PaletTp"
        Case eFunction = pePivotVl: sFunction = "PivotVl"
        Case eFunction = pePositnH: sFunction = "PositnH"
        Case eFunction = pePositnP: sFunction = "PositnP"
        Case eFunction = pePositnV: sFunction = "PositnV"
        Case eFunction = peClcBnds: sFunction = "ClcBnds"
        Case eFunction = peBndVal:  sFunction = "BndVal" 'prefix of BndValX controls
        Case eFunction = peRvrsVis: sFunction = "RvrsVis"
        Case eFunction = peSeasVis: sFunction = "SeasVis"
        Case eFunction = peSetCoef: sFunction = "SetCoef"
        Case eFunction = peSetPosn: sFunction = "SetPosn"
        Case eFunction = peSetWdth: sFunction = "SetWdth"
        Case eFunction = peShapeUp: sFunction = "ShapeUp"
        Case eFunction = peShpDown: sFunction = "ShpDown"
        Case eFunction = peShpLine: sFunction = "ShpLine"
        Case eFunction = peShpOrdr: sFunction = "ShpOrdr"
        Case eFunction = peShpPosn: sFunction = "ShpPosn"
        Case eFunction = peShpVisb: sFunction = "ShpVisb"
        Case eFunction = peShrtLbl: sFunction = "ShrtLbl"
        Case eFunction = peTFilCol: sFunction = "TFilCol"
        Case eFunction = peTFilVis: sFunction = "TFilVis"
        Case eFunction = peTFntClr: sFunction = "TFntClr"
        Case eFunction = peTFntSiz: sFunction = "TFntSiz"
        Case eFunction = peTLneCol: sFunction = "TLneCol"
        Case eFunction = peTLneVis: sFunction = "TLneVis"
        Case eFunction = peTtleFmt: sFunction = "TtleFmt"
        Case eFunction = peTtlFill: sFunction = "TtlFill"
        Case eFunction = peTtlFont: sFunction = "TtlFont"
        Case eFunction = peTtlLine: sFunction = "TtlLine"
        Case eFunction = peTtlVisb: sFunction = "TtlVisb"
        Case eFunction = peTxtFrmt: sFunction = "TxtFrmt"
        Case eFunction = peTxtVisb: sFunction = "TxtVisb"
        ' Other ufs
        Case eFunction = peAddGrps: sFunction = "AddGrps"
        Case eFunction = peAddSMap: sFunction = "AddSMap"
        Case eFunction = peAllScts: sFunction = "AllScts"
        Case eFunction = peBackLbl: sFunction = "BackLbl"
        Case eFunction = peBckGrnd: sFunction = "BckGrnd"
        Case eFunction = peBGDeflt: sFunction = "BGDeflt"
        Case eFunction = peBGDfTyp: sFunction = "BGDfTyp"
        Case eFunction = peBGInSrc: sFunction = "BGInSrc"
        Case eFunction = peByGroup: sFunction = "ByGroup"
        Case eFunction = peByLevel: sFunction = "ByLevel"
        Case eFunction = peCatFont: sFunction = "CatFont"
        Case eFunction = peCatText: sFunction = "CatText"
        Case eFunction = peCatFill: sFunction = "CatFill"
        Case eFunction = peCatLine: sFunction = "CatLine"
        Case eFunction = peCatPosn: sFunction = "CatPosn"
        Case eFunction = peCatVisb: sFunction = "CatVisb"
        Case eFunction = peCatLblC: sFunction = "CatLblC"
        Case eFunction = peChrtTyp: sFunction = "ChrtTyp"
        Case eFunction = peCmbBxes: sFunction = "CmbBxes"
        Case eFunction = peCnclMdf: sFunction = "CnclMdf"
        Case eFunction = peDatActv: sFunction = "DatActv"
        Case eFunction = peDChoice: sFunction = "DChoice"
        Case eFunction = peDfltOri: sFunction = "DfltOri"
        Case eFunction = peDPrntFt: sFunction = "DPrntFt"
        Case eFunction = peDrawMap: sFunction = "DrawMap"
        Case eFunction = peDSrcSht: sFunction = "DSrcSht"
        Case eFunction = peDrwDShp: sFunction = "DrwDShp"
        Case eFunction = peDsplShp: sFunction = "DsplShp"
        Case eFunction = peGpsLsts: sFunction = "GpsLsts"
        Case eFunction = peGr1toG2: sFunction = "Gr1toG2"
        Case eFunction = peGr2toG1: sFunction = "Gr2toG1"
        Case eFunction = peGr2toG3: sFunction = "Gr2toG3"
        Case eFunction = peGr3toG2: sFunction = "Gr3toG2"
        Case eFunction = peGr3toG4: sFunction = "Gr3toG4"
        Case eFunction = peGr4toG3: sFunction = "Gr4toG3"
        Case eFunction = peGrpLabl: sFunction = "GrpLabl"
        Case eFunction = peGrpMbsh: sFunction = "GrpMbsh"
        Case eFunction = peGrpsDyn: sFunction = "GrpsDyn"
        Case eFunction = peGrpSltn: sFunction = "GrpSltn"
        Case eFunction = peGrpsMdf: sFunction = "GrpsMdf"
        Case eFunction = peGrpTggl: sFunction = "GrpTggl"
        Case eFunction = peHideShp: sFunction = "HideShp"
        Case eFunction = peInstctn: sFunction = "Instctn"
        Case eFunction = peLangSlt: sFunction = "LangSlt"
        Case eFunction = peLGpSltn: sFunction = "LGpSltn"
        Case eFunction = peLoadFmt: sFunction = "LoadFmt"
        Case eFunction = peLstMdfy: sFunction = "LstMdfy"
        Case eFunction = peMapChce: sFunction = "MapChce"
        Case eFunction = peMapGrps: sFunction = "MapGrps"
        Case eFunction = peMapLbel: sFunction = "MapLbel"
        Case eFunction = peMapsSht: sFunction = "MapsSht"
        Case eFunction = peMngGrps: sFunction = "MngGrps"
        Case eFunction = peMpSetUp: sFunction = "MpSetUp"
        Case eFunction = peMssages: sFunction = "Mssages"
        Case eFunction = peObjSerl: sFunction = "ObjSerl"
        Case eFunction = peObjtCnt: sFunction = "ObjtCnt"
        Case eFunction = pePgrsBar: sFunction = "PgrsBar"
        Case eFunction = pePrgresn: sFunction = "Prgresn"
        Case eFunction = peSctAsgn: sFunction = "SctAsgn"
        Case eFunction = peSctSltn: sFunction = "SctSltn"
        Case eFunction = peSersCnt: sFunction = "SersCnt"
        Case eFunction = peSLblVis: sFunction = "SLblVis"
        Case eFunction = peSlctAtt: sFunction = "SlctAtt"
        Case eFunction = peSlctGrp: sFunction = "SlctGrp"
        Case eFunction = peTreeCtl: sFunction = "TreeCtl"
    
    End Select
    
    SetControlFunction = sFunction

End Function

'----------------------------------------------------------
'-- Purpose       : Returns the control-function segment of a control name
'-- Prerequisites : none
'-- Invoked       : Me>IsControlFunction, >GetControlTypeAndFunction,
'                   >GetControlFunctionSerialNumber ; public API
'-- Args          : sControlName - the control name
'-- Returns       : the control-function segment
'----------------------------------------------------------
Public Function GetControlFunction(ByVal sControlName As String) As String
    GetControlFunction = Mid(sControlName, ciCTL_PRFIXLEN_FUNCTION1STCHAR, ciCTL_PRFIXLEN_FUNCTION)
End Function

'----------------------------------------------------------
'-- Purpose       : Tests whether a control name has a given function
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sControlName - the control name
'                   eFunction    - the control-function enum
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function IsControlFunction(ByVal sControlName As String, eFunction As peCTL_ALLUFS_CTLFCTNS) As Boolean
    IsControlFunction = GetControlFunction(sControlName) = SetControlFunction(eFunction)
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the type + function segment of a control name
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sControlName - the control name
'-- Returns       : the type+function segment
'----------------------------------------------------------
Public Function GetControlTypeAndFunction(ByVal sControlName As String) As String
    GetControlTypeAndFunction = GetControlType(sControlName) & Me.IDsDefaultSeparator & GetControlFunction(sControlName)
End Function

'----------------------------------------------------------
'-- Purpose       : Returns the trailing digit (serial number) of a control function.
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sCtrlID - the control ID
'-- Returns       : the function serial number
'----------------------------------------------------------
Public Function GetControlFunctionSerialNumber(ByVal sCtrlID As String) As String
    GetControlFunctionSerialNumber = Val(Right(GetControlFunction(sCtrlID), 1))
End Function

'----------------------------------------------------------
'-- Purpose       : Returns what follows the type and function segments of a control name
'                   (e.g. the row key of "ChkBox_CatFont_<key>")
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sControlName - the control name
'-- Returns       : the tail segment
'----------------------------------------------------------
Public Function GetControlNameTail(ByVal sControlName As String) As String
    GetControlNameTail = Mid(sControlName, _
        ciCTL_PRFIXLEN_FUNCTION1STCHAR + ciCTL_PRFIXLEN_FUNCTION _
        + Len(ThisWorkbook.PROJECTSTRINGSPLITTER))
End Function

'----------------------------------------------------------
'-- Purpose       : Builds a control-name prefix from a control type and optional function
'-- Prerequisites : none
'-- Invoked       : Me>HasControlPrefix, >SetControlName ; public API
'-- Args          : eCtlType     - the control type
'                   eCtlFunction - optional control function
'-- Returns       : the control-name prefix
'----------------------------------------------------------
Public Function SetControlPrefix( _
    ByVal eCtlType As peCTL_ALLUFS_CTLTYPES, _
    Optional ByVal eCtlFunction As peCTL_ALLUFS_CTLFCTNS) As String

Dim sType As String
Dim sFunction As String

    sType = SetControlType(eCtlType)
    sFunction = SetControlFunction(eCtlFunction)

    If sFunction <> vbNullString Then
        SetControlPrefix = sType & Me.IDsDefaultSeparator & sFunction & Me.IDsDefaultSeparator
    Else
        SetControlPrefix = sType
    End If

End Function

'----------------------------------------------------------
'-- Purpose       : Tests whether a control or page name carries the prefix of a control type and optional function
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sControlName - the control or page name to test
'                   eCtlType     - the control type
'                   eCtlFunction - optional control function
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function HasControlPrefix(ByVal sControlName As String, _
    ByVal eCtlType As peCTL_ALLUFS_CTLTYPES, _
    Optional ByVal eCtlFunction As peCTL_ALLUFS_CTLFCTNS) As Boolean
    HasControlPrefix = HasIDPrefix(sControlName, SetControlPrefix(eCtlType, eCtlFunction))
End Function

'----------------------------------------------------------
'-- Purpose       : Builds a full control name (prefix + level + suffix)
'-- Prerequisites : none
'-- Invoked       : Me>SetControlNameWithGenericLevelAndSuffix ; public API
'-- Args          : eCtlType              - the control type
'                   eFunction             - the control function
'                   eLvlID                - the level
'                   eShapeType            - the map-shape type
'                   eShapeColorChartLabel - the Excel type
'                   eMapObjectType        - the map-object type
'                   sSerialNumber         - the serial number
'-- Returns       : the control name
'----------------------------------------------------------
Public Function SetControlName( _
    ByVal eCtlType As peCTL_ALLUFS_CTLTYPES, _
    ByVal eFunction As peCTL_ALLUFS_CTLFCTNS, _
    ByVal eLvlID As peIDS_MAPSHP_LEVELIDS, _
    ByVal eShapeType As peIDS_MAPOBJ_SHPTYPES, _
    ByVal eShapeColorChartLabel As peIDS_MAPOBJ_EXLTYPES, _
    ByVal eMapObjectType As peIDS_MAPOBJ_OBJTYPES, _
    ByVal sSerialNumber As String) As String
    
    SetControlName = _
        SetControlPrefix(eCtlType, eFunction) & SetIDLevelID(eLvlID) & SetSuffix(eShapeType, eShapeColorChartLabel, eMapObjectType, sSerialNumber)
    
End Function

'----------------------------------------------------------
'-- Purpose       : Builds a control name with a generic level and the "all" suffix
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : eCtlType  - the control type
'                   eFunction - the control function
'-- Returns       : the control name
'----------------------------------------------------------
Public Function SetControlNameWithGenericLevelAndSuffix( _
    ByVal eCtlType As peCTL_ALLUFS_CTLTYPES, _
    ByVal eFunction As peCTL_ALLUFS_CTLFCTNS)

    SetControlNameWithGenericLevelAndSuffix = SetControlName(eCtlType, eFunction, peAllLevels, peGeneric, peNone, peNoneObjType, SetDataShapeTypeTokenSerialIDAll)

End Function

'----------------------------------------------------------
'-- Purpose       : Reads the source and target group serials encoded in a "Gr<X>toG<Y>" control function
'-- Prerequisites : sControlFunction follows the Gr<X>toG<Y> pattern
'-- Invoked       : public API
'-- Args          : sControlFunction - the control function segment
'                   sFromSerial      - out : source group 2-digit serial
'                   sToSerial        - out : target group 2-digit serial
'----------------------------------------------------------
Public Sub GetControlFunctionGroupSerials(ByVal sControlFunction As String, _
    ByRef sFromSerial As String, ByRef sToSerial As String)

Const iCTL_GRXTOGY_FROMPOS = 3 '3 = X position in "Gr<X>toG<Y>"

    sFromSerial = MakeTwoDigitsSerial(Mid(sControlFunction, iCTL_GRXTOGY_FROMPOS, 1))
    sToSerial = MakeTwoDigitsSerial(Right(sControlFunction, 1))

End Sub


'--------------------------
'F/ ID-maker functions
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Builds an ID of exactly iLen characters from a prefix and a serial (2 digits, 1 at the minimum length)
'-- Prerequisites : none
'-- Invoked       : Me>DefineIDLengths, >GetIDBackgroundGroupID, >MakeBackgroundPaddedID,
'                   >MakeManualGroupGroupID, >MakeLegendShapeID
'-- Args          : sPrefix - the prefix
'                   sSerial - the serial
'                   iLen    - the total length
'-- Returns       : the padded ID
'----------------------------------------------------------
Public Function MakePaddedID(ByVal sPrefix As String, ByVal sSerial As String, ByVal iLen As Long) As String
Dim lSerialLen As Long
    lSerialLen = IIf(iLen <= peIDS_SCTSHP_IDLNGTH_PADDED_MIN, iLen - 1, 2)
    MakePaddedID = Left(sPrefix, iLen - lSerialLen) _
        & IIf(lSerialLen >= 2, Me.MakeTwoDigitsSerial(sSerial), sSerial)
End Function

'----------------------------------------------------------
'-- Purpose       : Builds a full sector-shape InstanceUID
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sSctrParentedID       - the sector ID
'                   sGroupID        - the group ID
'                   sLevelID        - the level ID
'                   iSerialID       - the sector serial
'                   iSctrsLayerNbr  - the sectors layer number
'-- Returns       : the sector-shape InstanceUID
'----------------------------------------------------------
Public Function MakeSectorShapeID( _
    ByVal sSctrParentedID As String, _
    ByVal sGroupID As String, _
    ByVal sLevelID As String, _
    ByVal iSerialID As Integer, _
    ByVal iSctrsLayerNbr As Integer) As String
    
    MakeSectorShapeID = _
                    sGroupID & Me.IDsDefaultSeparator & sSctrParentedID _
                    & Application.WorksheetFunction.Rept(Me.IDsDefaultSeparator, clGroupedIDLvl4Len - Len(sGroupID & Me.IDsDefaultSeparator & sSctrParentedID) + 1) _
                    & Application.WorksheetFunction.Rept("0", ciIDS_SHPUID_LEN_SCTSERIALID - Len(iSerialID & vbNullString)) & iSerialID & Me.IDsDefaultSeparator _
                    & csIDS_SHPUID_LAYERID_SCTSHAPES & sLevelID & iSctrsLayerNbr & Me.IDsDefaultSeparator _
                    & sLevelID _
                    & SetMapShapeType(peSector, peShape) _
                    & SetMapObjectType(peSectorObjType) & Me.MakeTwoDigitsSerial(iSctrsLayerNbr)
                    
End Function

'----------------------------------------------------------
'-- Purpose       : Builds a full main sector-shape InstanceUID
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sGroupedID      - the grouped ID
'                   sLayerID        - the layer ID
'                   sLvl          - the level
'                   iSctrsLayerNbr  - the sectors layer number
'-- Returns       : the main-sector-shape InstanceUID
'----------------------------------------------------------
Public Function MakeMainSectorShapeID( _
    ByVal sGroupedID As String, _
    ByVal sLayerID As String, _
    ByVal sLvl As String, _
    ByVal iSctrsLayerNbr As Integer) As String

    MakeMainSectorShapeID = _
                    sGroupedID & Me.IDsDefaultSeparator _
                    & Application.WorksheetFunction.Rept(Me.IDsDefaultSeparator, clGroupedIDLvl4Len - Len(sGroupedID)) _
                    & csIDS_SHPUID_SCTSERIALID_MAIN & Me.IDsDefaultSeparator _
                    & sLayerID & Me.IDsDefaultSeparator _
                    & sLvl _
                    & SetMapShapeType(peSector, peShape) _
                    & SetMapObjectType(peSectorObjType) & Me.MakeTwoDigitsSerial(iSctrsLayerNbr)

End Function

'----------------------------------------------------------
'-- Purpose       : Builds a data-shape InstanceUID from a shape ID and a layer ID
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sShapeID - the source shape ID
'                   sLayerID - the layer ID
'-- Returns       : the data-shape InstanceUID
'----------------------------------------------------------
Public Function MakeDataShapeID( _
    ByVal sShapeID As String, _
    ByVal sLayerID As String) As String

    MakeDataShapeID = _
                Left(sShapeID, clLayerID1stChar - 1) _
                & sLayerID & Me.IDsDefaultSeparator _
                & Right(sShapeID, ciIDS_SHPUID_LEN_SUFFIX + 1)
        
End Function
    
'----------------------------------------------------------
'-- Purpose       : Builds a full background-shape InstanceUID
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : iBgdType              - the background type
'                   sParentedIDOrSerialID - with vShapeSerial, a parented ID, kept as is ; without it, a serial
'                   vShapeSerial          - the shape serial within the parented ID ; missing for a single shape
'-- Returns       : the background-shape InstanceUID
'-- N.B           : a parented ID may be a number (75, 201) : only vShapeSerial tells it from a serial.
'                   A serial too long for the padded ID raises : Me>IsShapeAMapObject would not know the name
'----------------------------------------------------------
Public Function MakeBgdShapeID( _
    ByVal iBgdType As Integer, _
    ByVal sParentedIDOrSerialID As String, _
    Optional ByVal vShapeSerial As Variant) As String
    
Dim sGroupedID      As String, sParentedID As String
Dim sLayerID        As String
Dim iSerialNumber   As Integer
    
    If IsMissing(vShapeSerial) Then
        sParentedID = Me.MakeBackgroundPaddedID(sParentedIDOrSerialID, clPaddedIDLen)
        If Len(sParentedID) <> clPaddedIDLen Then _
            Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxMapIDsHandler.MakeBgdShapeID", _
                      "Background shape serial out of range : " & sParentedIDOrSerialID
        iSerialNumber = CInt(sParentedIDOrSerialID)
    Else
        sParentedID = sParentedIDOrSerialID
        iSerialNumber = CInt(vShapeSerial)
    End If
    
    sGroupedID = Me.GetIDBackgroundGroupID & Me.IDsDefaultSeparator & sParentedID
    sLayerID = Me.GetIDDefaultLayerIDFromDTypeTokenID(iBgdType & Me.SetSuffixBackgroundShapeSuffix, iBgdType)
    
    MakeBgdShapeID = _
            sGroupedID & Me.IDsDefaultSeparator _
            & Application.WorksheetFunction.Rept(Me.IDsDefaultSeparator, clGroupedIDLvl4Len - Len(sGroupedID)) _
            & Application.WorksheetFunction.Rept("0", ciIDS_SHPUID_LEN_SCTSERIALID - Len(iSerialNumber & vbNullString)) & iSerialNumber & Me.IDsDefaultSeparator _
            & sLayerID & Me.IDsDefaultSeparator _
            & iBgdType _
            & SetMapShapeType(peBackground, peShape) _
            & SetMapObjectType(peBackgroundObjType) & Me.MakeTwoDigitsSerial(ciOBJ_DEFAULTSERIALNUMBER)
            
End Function

'----------------------------------------------------------
'-- Purpose       : Builds a background ID of iLen characters from a serial
'-- Prerequisites : none
'-- Invoked       : Me>MakeBgdShapeID
'-- Args          : sSerial - the serial
'                   iLen    - the total length
'-- Returns       : the background padded ID
'----------------------------------------------------------
Public Function MakeBackgroundPaddedID(ByVal sSerial As String, ByVal iLen As Long) As String
    MakeBackgroundPaddedID = MakePaddedID(ThisWorkbook.Maps.BackgroundGroupID, sSerial, iLen)
End Function

'----------------------------------------------------------
'-- Purpose       : Builds the GroupID of a manual group from its serial
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sSerial - the group serial
'-- Returns       : the GroupID
'----------------------------------------------------------
Public Function MakeManualGroupGroupID(ByVal sSerial As String) As String
    MakeManualGroupGroupID = MakePaddedID(csManualGroupsPrefixID, sSerial, clGrpPrefixIDLen)
End Function

'----------------------------------------------------------
'-- Purpose       : A GroupID no group of the map holds, for a group added by hand : a manual ID first
'                   (prefix and serial, the readable form), then any code of the group-ID width
'-- Prerequisites : Me>DefineIDLengths has run
'-- Invoked       : public API
'-- Args          : dctTaken - the GroupIDs in use, as keys
'-- Returns       : the GroupID
'-- N.B           : upper-case letters and digits only : the groups collection and Excel's shape names
'                   ignore the case. The group IDs the map reserves - out-of-group, background, legend -
'                   are never returned
'-- N.B           : step 1 stops where the format of Me>MakePaddedID stops (9 at the minimum width, 99
'                   above : a 3-digit serial would overflow the width). It is no ceiling on the groups :
'                   step 2 walks every code of the width, 36 per character - 1 296 at width 2
'----------------------------------------------------------
Public Function MakeFreeGroupID(ByVal dctTaken As gpcDictionary) As String

    On Error GoTo ErrH:

Const csALPHABET    As String = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ"
Dim dctReserved     As gpcDictionary
Dim sCandidate      As String
Dim lSerial         As Long
Dim lMaxSerial      As Long
Dim lCode           As Long
Dim lValue          As Long
Dim i               As Long

    Set dctReserved = New gpcDictionary
    dctReserved.Add Me.GetIDDefaultGroupID, True
    dctReserved.Add Me.GetIDBackgroundGroupID, True
    dctReserved.Add MakePaddedID(ThisWorkbook.Maps.LegendGroupID, "0", clGrpPrefixIDLen), True

'---- 1. A manual ID, the readable form, as far as the format of Me>MakePaddedID goes
    If clGrpPrefixIDLen <= peIDS_SCTSHP_IDLNGTH_PADDED_MIN Then
        lMaxSerial = 9
    Else
        lMaxSerial = 99
    End If
    For lSerial = 1 To lMaxSerial
        sCandidate = Me.MakeManualGroupGroupID(CStr(lSerial))
        If Not dctTaken.Exists(sCandidate) And Not dctReserved.Exists(sCandidate) Then
            MakeFreeGroupID = sCandidate
            Exit Function
        End If
    Next lSerial

'---- 2. Any code of the width, in order : the first (taken + reserved + 1) codes hold a free one
    For lCode = 0 To dctTaken.Count + dctReserved.Count
        sCandidate = vbNullString
        lValue = lCode
        For i = 1 To clGrpPrefixIDLen
            sCandidate = Mid$(csALPHABET, (lValue Mod 36) + 1, 1) & sCandidate
            lValue = lValue \ 36
        Next i
        If Not dctTaken.Exists(sCandidate) And Not dctReserved.Exists(sCandidate) Then
            MakeFreeGroupID = sCandidate
            Exit Function
        End If
    Next lCode

    Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxMapIDsHandler.MakeFreeGroupID", _
              "No free GroupID of width " & clGrpPrefixIDLen & " (" & dctTaken.Count & " taken)."

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapIDsHandler.MakeFreeGroupID", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Builds a group pseudo-shape InstanceUID
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sGroupID - the group ID
'-- Returns       : the group pseudo-shape InstanceUID
'----------------------------------------------------------
Public Function MakeGroupPseudoShapeID(ByVal sGroupID As String) As String
                        
    MakeGroupPseudoShapeID = _
            sGroupID _
            & Application.WorksheetFunction.Rept(Me.IDsDefaultSeparator, clLayerID1stChar - clGrpPrefixIDLen - 1) _
            & csIDS_SHPUID_LAYERID_SCTSHAPES0 & ciOBJ_DEFAULTSERIALNUMBER & Me.IDsDefaultSeparator _
            & SetIDLevelID(peLevel0) _
            & SetMapShapeType(peGroup, peShape) _
            & SetMapObjectType(peGroupObjType) & Me.MakeTwoDigitsSerial(ciOBJ_DEFAULTSERIALNUMBER)

End Function

'----------------------------------------------------------
'-- Purpose       : Builds a geocoded-shape InstanceUID
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : lSerial - the object's serial, 1 to 9999
'-- Returns       : the geocoded-shape InstanceUID
'-- N.B           : the user's ID never enters the name : a free-length ID breaks the fixed layout
'----------------------------------------------------------
Public Function MakeGCodedShapeID(ByVal lSerial As Long) As String

    If lSerial < 1 Or Len(lSerial & vbNullString) > ciIDS_SHPUID_LEN_SCTSERIALID Then _
        Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, Err.Source, "Geocoded shape serial out of range : " & lSerial

    MakeGCodedShapeID = csDefaultGroupPrefixID _
            & Application.WorksheetFunction.Rept(Me.IDsDefaultSeparator, clSctSerialID1stChar - 1 - Len(csDefaultGroupPrefixID)) _
            & Application.WorksheetFunction.Rept("0", ciIDS_SHPUID_LEN_SCTSERIALID - Len(lSerial & vbNullString)) & lSerial & Me.IDsDefaultSeparator _
            & csIDS_SHPUID_LAYERID_GCSHAPES & Me.IDsDefaultSeparator _
            & SetIDLevelID(peGeocodedShapesLevel) _
            & SetMapShapeType(peGeocodedObject, peShape) _
            & SetMapObjectType(peGeocodedObjectObjType) & Me.MakeTwoDigitsSerial(ciOBJ_DEFAULTSERIALNUMBER)

End Function

'----------------------------------------------------------
'-- Purpose       : Builds the full InstanceUID for a new legend shape
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : eExlType - the Excel type
'                   iSerial  - the legend serial
'-- Returns       : the legend InstanceUID
'----------------------------------------------------------
Public Function MakeLegendShapeID(ByVal eExlType As peIDS_MAPOBJ_EXLTYPES, ByVal iSerial As Integer) As String

    MakeLegendShapeID = MakePaddedID(ThisWorkbook.Maps.LegendGroupID, "0", clGrpPrefixIDLen) _
            & String(clLayerID1stChar - 1 - clGrpPrefixIDLen, Me.IDsDefaultSeparator) _
            & csIDS_SHPUID_LAYERID_LEGENDS & Me.IDsDefaultSeparator _
            & Me.SetIDLevelID(peLegendShapesLevel) _
            & Me.SetSuffix(peLegend, eExlType, peLegendObjType, Me.MakeTwoDigitsSerial(iSerial))

End Function


'--------------------------
'G/ Labels functions
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Returns the label of a data-shape type from its suffix
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sSuffix - the data-shape-type suffix
'                   sLang   - the language ; "" = the interface one
'-- Returns       : the localized label
'----------------------------------------------------------
Public Function GetLabelFromSuffix( _
    ByVal sSuffix As String, _
    Optional ByVal sLang As String = "") As String
    
    On Error GoTo ErrH:

Dim asTmp()             As String
Dim i                   As Integer
Dim sObjTypesAndLabels  As String
Dim sSep                As String

' Concatenation of all DataShapeTypes suffixes and labels

    sSep = ThisWorkbook.PROJECTFIELDSPLITTER

    With Me
        sObjTypesAndLabels = _
        .SetMapShapeType(peSector, peColor) & sSep & GetText("PJT_DATATYPE_OBJ_LBEL_COLOR", sLang) & sSep & _
        .SetMapShapeType(peColorShape, peLabel) & sSep & GetText("PJT_DATATYPE_OBJ_LBEL_COLORLBL", sLang) & sSep & _
        .SetMapShapeType(peSector, peLabel) & sSep & GetText("PJT_DATATYPE_OBJ_LBEL_SECTLBL", sLang) & sSep & _
        .SetMapShapeType(peCircle, peChart) & sSep & GetText("PJT_DATATYPE_OBJ_LBEL_CIRCLE", sLang) & sSep & _
        .SetMapShapeType(peCircle, peLabel) & sSep & GetText("PJT_DATATYPE_OBJ_LBEL_CIRCLELBL", sLang) & sSep & _
        .SetMapShapeType(peBar, peChart) & sSep & GetText("PJT_DATATYPE_OBJ_LBEL_BAR", sLang) & sSep & _
        .SetMapShapeType(peBar, peLabel) & sSep & GetText("PJT_DATATYPE_OBJ_LBEL_BARLBL", sLang) & sSep & _
        .SetMapShapeType(pePie, peChart) & sSep & GetText("PJT_DATATYPE_OBJ_LBEL_DIAG", sLang) & sSep & _
        .SetMapShapeType(pePie, peLabel) & sSep & GetText("PJT_DATATYPE_OBJ_LBEL_DIAGLBL", sLang) & sSep & _
        .SetMapShapeType(peLabelShape, peLabel) & sSep & GetText("PJT_DATATYPE_OBJ_LBEL_LABEL", sLang) & sSep & _
        .SetMapShapeType(peBackground, peShape) & sSep & GetText("PJT_DATATYPE_OBJ_LBEL_BGD", sLang) & sSep & _
        .SetMapShapeType(peGeocodedObject, peShape) & sSep & GetText("PJT_DATATYPE_OBJ_LBEL_GCD", sLang)
    End With

    asTmp = Split(sObjTypesAndLabels, sSep)
    For i = LBound(asTmp) To UBound(asTmp)
        If asTmp(i) = sSuffix Then
            GetLabelFromSuffix = asTmp(i + 1)
            Exit For
        End If
    Next i

    Exit Function
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapIDsHandler.GetLabelFromSuffix", Err.Description, Erl

End Function


'--------------------------
'H/ Localization
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Wrapper over mxMapsLocalizer>GetText
'-- Prerequisites : none
'-- Invoked       : Me>GetLabelFromSuffix
'-- Args          : sStringID - the string ID
'                   sLang     - the language ; "" = the interface one
'-- Returns       : the localized text
'----------------------------------------------------------
Private Function GetText(ByVal sStringID As String, Optional ByVal sLang As String = "") As String

    On Error GoTo ErrH:
    
    GetText = ThisWorkbook.Maps.MapsLocalizer.GetText(sStringID, sLang)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapIDsHandler.GetText", Err.Description, Erl

End Function


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
    #If mxDEBUG Then
    plIDsHandlerInstances = plIDsHandlerInstances + 1
    #End If
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plIDsHandlerInstances = plIDsHandlerInstances - 1
    #End If
End Sub

