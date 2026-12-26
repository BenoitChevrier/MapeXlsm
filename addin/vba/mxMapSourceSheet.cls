VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapSourceSheet"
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

'--------------------------------------
'
' Class name    :   mxMapSourceSheet
' Hierarchy     :   ThisWorkbook > mxMaps > mxMap > mxMapSourceSheet
' Purpose       :   Wraps a map-source sheet : its settings block, its sector/
'                   background data ranges, source validation + test-draw +
'                   import authoring, and the new-map group/level derivations.
' Depends on    :   mxMap, mxMapIDsHandler, mxSector, mxSectors, mxMapsLocalizer, gpcTable, gpcDictionary,
'                   fmodArraysFunctions, fmodRangesFunctions, ufProgressBar
'
' N.B           :   Parsing a mapshaper SVG, its labels CSV and its "-info" blocks lives in mxMapsSvgImport
'
'--------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Private Enum ceARR_MAPSRC_ROW_DEFSTGS                                                 : map source default settings rows
' Private Enum ceARR_MAPSRC_COL_SRCDATA                                                 : map source data columns
' Private Enum ceARR_MAPSRC_COL_SCTRSIDS                                                : map source sectors IDs columns
' Public  Enum peOBJ_MAPSRC_TXTTYPES                                                    : map source texts types
'--------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' Parent                                    mxMap                           Read-Write  : owning map
' ParentMap                                 mxMap                           Read-Write  : also wires MapIDsHandler
' MapIDsHandler                             mxMapIDsHandler                 Read-Only   : set through ParentMap ; nothing on a bare wrapper
' SourceSheetName                           String                          Read-Write  : visible name of the source sheet ; setter invalidates caches
' SourceSheetCodeName                       String                          Read-Write  : codename leg of the identity ; setter invalidates caches
' SourceSheet                               Worksheet                       Read-Only   : the source Worksheet, tolerant : Nothing when it is found nowhere
' SourceLibraryUID                          String                          Read-Write  : library leg of the identity ; a stored UID is a constraint
' MapSourceArray                            Variant()                       Read-Only   : ParentedID -> coordinates cache (lazy)
' IsSourceInVisibleWorkbook                 Boolean                         Read-Write  : authoring mode : source lives in the visible workbook
' AuthoringSourceCodeName                   String                          Read-Write  : codename pin of the sheet being authored
' DataTableChecked                          Boolean                         Read-Write  : ControlNewMapSourceSheet passed
' MapDrawingChecked                         Boolean                         Read-Write  : TestMapDrawing passed
' PaddedIDLength                            Integer                         Read-Write  : length of a sector SourceID = the padding width
' AreGroupsStatic                           Boolean                         Read-Write  : groups defined on the source (vs dynamic groups lists)
' LevelLabels                               Object                          Read-Write  : level -> level label dictionary (lazy)
' SelectedGroupedIDs                        Variant()                       Read-Write  : GroupedIDs selected for the new map
' SelectedNeighbourIDs                      Variant()                       Read-Write  : unchecked siblings of the selection heads, drawn as inert LAND context
' GroupsListsSheetCodeName                  String                          Read-Write  : codename of the chosen groups list (wizard instance only)
' GroupID                                   String                          Read-Write  : chosen group ID (new map) ; the Let pads it, single frontier
' GroupLabel                                String                          Read-Write  : chosen group label (new map)
' MapTranslationSheetCodeName               String                          Read-Only   : MapT codename (the settings pointer, checked in the source's workbook)
' MapTranslationWorkbook                    Workbook                        Read-Only   : the source sheet's workbook, where its matrix is looked for
' WizardLanguage                            String                          Read-Write  : language of the map being drawn, set by ufMapChoice ; empty outside the wizard
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
'
' === Identity, resolution & caches ===
' Public  SetSourceSheetIdentity            (ByRef oSheet As Worksheet)                 : pins the three identity legs from the sheet itself
' Public  RequiredSourceSheet               () As Worksheet                             : the source sheet, fail-loud twin of the tolerant SourceSheet
' Public  InvalidateSourceArrays            ()                                          : drops the cached attribute arrays
' Public  MapSourceRowsOf                   (ByVal sParentedID As String) As Collection : source row indexes of a ParentedID ; empty when unknown (set query)
'
' === Derived IDs and inventory, written at import ===
' Public  SetPaddedIDLength                 ()                                          : computes SourceID length + propagates ID lengths
' Public  SetPaddedIDLengthFromSettings     ()                                          : reads the stamped SourceID length + propagates ID lengths
' Private WriteDerivedIDs                   ()                                          : computes and writes GroupedID (col E) and ParentedID (col F)
' Private ResolveParentedID                 (ByVal sSrc As String, ByRef avPar, _       : full padded ParentedID by walking the parent chain (memoized)
'                                            ByRef dctRow As gpcDictionary, _
'                                            ByRef dctParentedID As gpcDictionary, _
'                                            ByVal lPad As Long, _
'                                            ByVal sPad As String) As String            :
' Private WriteSourceInventory              ()                                          : stamps the levels held and the sector count into the settings
' Private SourceDataLastRow                 (ByRef oSh As Worksheet) As Long            : last row of the source data block, bounded on its whole width
'
' === Data ranges ===
' Public  HasSourceBackgroundType           (ByVal eBgdType As peOBJ_MTYPES_BGSTYPES) _
'                                                                            As Boolean : True when the source carries that background family
' Public  GetMapDataSectorsTable            () As gpcTable                              : source sector block as a gpcTable
' Public  GetMapDataParentedIDToBgdTypeArray() As Variant                               : ParentedID -> BackgroundType range
' Public  GetMapDataParentedIDToCoordinatesArray _
'                                           () As Variant                               : ParentedID -> Coordinates range
' Public  GetMapDataParentedIDToLongLabelArray _
'                                           () As Variant()                             : ParentedID -> LongLabel (deduped, sorted, localized)
' Public  GetMapDataGroupedIDToParentedIDArray _
'                                           () As Variant()                             : GroupedID -> ParentedID (deduped, sorted)
' Public  GetMapDataGroupedIDToBgdTypeArray () As Variant()                             : GroupedID -> BackgroundType (deduped, sorted)
' Public  GetMapDataTopLevelSourceIDsArray  () As Variant                               : raw SourceIDs of the top level : the join key of a groups list
' Public  GetMapDataGroupsArray             () As Variant                               : GroupID -> GroupLabel range (static groups)
'
' === Map source settings getters & setters ===
' Public  GetSettingsMapCreditSourceName    () As String                                : gets source name / URL
' Public  SetSettingsMapCreditSourceName    (ByVal sSource As String)                   : sets source name / URL
' Public  GetSettingsMapCreditSourceLabel   () As String                                : source name alone, "<source>|<URL>" split
' Public  GetSettingsMapCreditSourceUrl     () As String                                : URL part of the credit field, "" when none
' Public  GetSettingsMapCreditLicence       () As String                                : gets licence
' Public  SetSettingsMapCreditLicence       (ByVal sLicence As String)                  : sets licence
' Public  GetSettingsMapCreditAttribution   () As String                                : gets attribution / credit line
' Public  SetSettingsMapCreditAttribution   (ByVal sAttrib As String)                   : sets attribution / credit line
' Public  GetSettingsMapAddInAddingDate     () As String                                : gets source adding date
' Public  SetSettingsMapAddInAddingDate     (ByVal sDate As String)                     : sets source adding date
' Public  GetSettingsMapCreditSourceLastModifiedInAddIn _
'                                           () As String                                : gets source last-modified in add-in date
' Public  SetSettingsMapCreditSourceLastModifiedInAddIn _
'                                           (ByVal sDate As String)                     : sets source last-modified in add-in date
' Public  GetSettingsMapCreditSourceLastModified _
'                                           () As String                                : gets source last-modified date (the provider's data vintage)
' Public  SetSettingsMapCreditSourceLastModified _
'                                           (ByVal sLastMod As String)                  : sets source last-modified date (the provider's data vintage)
' Public  GetSettingsMapLabel               () As String                                : map label (localized through its translation sheet)
' Public  SetSettingsMapLabel               (ByVal sMpLbl As String)                    : sets the map label
' Public  GetSettingsMapLanguage            () As String                                : source's native language
' Public  SetSettingsMapLanguage            (ByVal sMpLang As String)                   : sets the native language
' Public  GetSettingsGroupsAreStatic        () As Boolean                               : static-groups flag
' Public  SetSettingsGroupsAreStatic        (ByVal bGroupsStatic As Boolean)            : sets the static-groups flag
' Public  GetSettingsBackgroundDefaultNeeded () As Boolean                              : default-background-needed flag
' Public  SetSettingsBackgroundDefaultNeeded (ByVal bDefaultNeeded As Boolean)          : sets the default-background-needed flag
' Public  GetSettingsBackgroundDefaultType  () As Integer                               : default background mode
' Public  SetSettingsBackgroundDefaultType  (ByVal emxDefaultType As _
'                                                            peOBJ_MTYPES_BGSMODES)     : sets the default background mode
' Public  GetSettingsBackFrameGeometry      () As Integer                               : gets the back-frame geometry
' Public  SetSettingsBackFrameGeometry      (ByVal emxGeom As peOBJ_MTYPES_BGSGEOMS)    : sets the back-frame geometry
' Public  GetSettingsProjectionType         () As String                                : gets projection type (localized label)
' Public  SetSettingsProjectionType         (ByVal sType As String)                     : sets projection type (localized label)
' Public  GetSettingsProjectionCode         () As peOBJ_MAPSRC_PJNTYPES                 : gets projection code
' Public  SetSettingsProjectionCode         (ByVal eCode As peOBJ_MAPSRC_PJNTYPES)      : sets projection code
' Public  GetSettingsProjectionInfo         () As String                                : gets the compact proj4 + mx-drawn-* annotations
' Public  SetSettingsProjectionInfo         (ByVal sInfo As String)                     : sets the compact proj4 + mx-drawn-* annotations
' Public  GetSettingsGeocodingIsAvailable   () As Boolean                               : gets geocoding-available flag
' Public  SetSettingsGeocodingIsAvailable   (ByVal bAvailable As Boolean)               : sets geocoding-available flag
' Public  GetSettingsGeocodingNorth         () As Double                                : gets north bound (latitude)
' Public  SetSettingsGeocodingNorth         (ByVal dblLat As Double)                    : sets north bound (latitude)
' Public  GetSettingsGeocodingSouth         () As Double                                : gets south bound (latitude)
' Public  SetSettingsGeocodingSouth         (ByVal dblLat As Double)                    : sets south bound (latitude)
' Public  GetSettingsGeocodingEast          () As Double                                : gets east bound (longitude)
' Public  SetSettingsGeocodingEast          (ByVal dblLong As Double)                   : sets east bound (longitude)
' Public  GetSettingsGeocodingWest          () As Double                                : gets west bound (longitude)
' Public  SetSettingsGeocodingWest          (ByVal dblLong As Double)                   : sets west bound (longitude)
' Public  GetSettingsDefaultPaperFormat     () As Integer                               : gets default paper format
' Public  SetSettingsDefaultPaperFormat     (ByVal exPFormat As XlPaperSize)            : sets the default paper format
' Public  GetSettingsDefaultOrientation     () As Integer                               : default page orientation
' Public  SetSettingsDefaultPaperOrientation _
'                                           (ByVal exPOrientation As XlPageOrientation) : sets the default orientation
' Public  GetSettingsMapDescription         () As String                                : gets source description (localized)
' Public  SetSettingsMapDescription         (ByVal sDescription As String)              : sets the source description (native)
' Public  GetSettingsIsAvailableForDrawing  () As Boolean                               : available-for-drawing flag
' Public  SetSettingsIsAvailableForDrawing  (ByVal bIsAvailabelForDrawing As Boolean)   : sets the available-for-drawing flag
' Public  GetSettingsMapTranslationShtCodeName _
'                                           () As String                                : gets the companion MapT codename
' Public  SetSettingsMapTranslationShtCodeName _
'                                           (ByVal sCode As String)                     : sets the companion MapT codename
' Public  GetSettingsMapTaxonomyID          () As String                                : map's taxonomy node ID
' Public  SetSettingsMapTaxonomyID          (ByVal sTaxonomyID As String)               : sets map's taxonomy node ID
' Public  GetSettingsLevelCodeSpaces        () As String                                : raw level->code-space declaration ("" = undeclared)
' Public  SetSettingsLevelCodeSpaces        (ByVal sCodeSpaces As String)               : sets the level->code-space declaration
' Public  GetSettingsSourceLevels           () As String                                : levels the source holds, "1|2|3" - stamped at import
' Public  SetSettingsSourceLevels           (ByVal sLevels As String)                   : stamps the levels inventory
' Public  GetSettingsSectorsCount           () As Long                                  : distinct sectors count, backgrounds excluded - stamped
' Public  SetSettingsSectorsCount           (ByVal lCount As Long)                      : stamps the sectors count
' Public  GetSettingsPaddedIDLength         () As Long                                  : gets map padded ID length
' Public  SetSettingsPaddedIDLength         (ByVal lWidth As Long)                      : sets map padded ID length
' Public  GetSettingsCodeSpaceOfLevel       (ByVal iLvl As Integer) As String           : code space of one level ("" = undeclared, malformed raises)
' Public  GetSettingsDeclaredCodeSpaces     () As Collection                            : every declared code space, any level, each once
' Private LevelCodeSpacesDictionary         () As gpcDictionary                         : the declaration read and checked : level -> space
' Public  LoadMapSourceSettingsArray        ()                                          : loads + transposes the settings block into cache
'
' === Source creation & validation ===
' Public  InitSourceSectors                 ()                                          : populates Map>SourceSectors
' Public  InitSourceBackgroundShapes        ()                                          : populates Map>SourceBackgroundShapes
' Private RawIDsFindings                    () As Collection                            : the raw-ID faults WriteDerivedIDs refuses, as report lines - run before it
' Private UpperCaseCodeSpace                () As String                                : the code space the codes fall into in upper case, when none as they stand
' Private UpperCaseSourceCodes              ()                                          : writes the raw codes (G, H) in upper case
' Public  ControlNewMapSourceSheet          () As Boolean                               : validates a source sheet : raw IDs first, then derives the IDs and runs the checks
' Private ControlErrorCapReached            (ByVal lLocalErrorCount As Long) As Boolean : True once the per-check error cap is reached
' Private SectorsWithSeveralValues          (ByVal gpcTbl As gpcTable, _
'                                            ByVal eColumn As ceARR_MAPSRC_COL_SRCDATA) _
'                                                                         As Collection : the sectors whose rows disagree on one column (checks 11 to 13)

' Public  TestMapDrawing                    (Optional ByVal lMaxDrawnShps As Long) _
'                                                               As Boolean  : test-draw : reads every path, builds freeforms only when few enough
' Public  WriteRows                         (ByVal oTarget As Worksheet, _
'                                           ByVal cRows As Collection)                  : writes the built rows into the source table
' Public  FinalizeMapSource                 ([ByVal eLibrary As peOBJ_MXTPES_LIBROLES = 0])  : moves / replaces the source into its library
' Public  ShowMapSourceExample              ()                                          : copies the source template to the visible workbook
' Public  GetSourceLevels                   () As Variant                               : the levels present in the source, with their labels
' Public  GetSourceSectorsAtLevel           (ByVal iLvl As Integer) As Variant          : (SourceID, LongLabel) of the sectors of one level
'
' === New map ===
' Public  GetNewMapSectorsGroupsArray       () As Variant                               : groups + labels for the new map (static, partition or tags)
' Public  IsPartitionGrouping               () As Boolean                               : the chosen grouping is a list read as one partition
' Public  GetNewMapGroupsBySourceID         (ByVal sGrpsListCodeName As String, _
'                                           ByVal sSelectedGroupID As String, _
'                                           Optional ByRef bSomeOutOfGroup As Boolean) _
'                                                                      As gpcDictionary : SourceID -> padded GroupID of every top-level sector
' Public  GetNewMapGroupSectorCounts        (ByVal sGrpsListCodeName As String) _
'                                                                      As gpcDictionary : raw GroupID -> count of this map's sectors in it, every group of the list at once
' Public  GetNewMapGroupAndMapIntersection  () As Variant()                             : facade : the map short IDs that belong to a group of the list
' Public  IsWholeMapInGroup                 (ByRef avIntersection) As Boolean           : True if all top-level sectors are in the group
' Public  GetNewMapGroupedIDs               () As Variant()                             : GroupedIDs of all sectors per chosen group
' Private GetNewMapLevelLabels              () As Object                                : level -> level title dictionary (GetLevelTitle)
' Public  GetLevelTitle                     (ByVal iLvl As Integer, _
'                                            ByVal sNativeLabel As String, _
'                                            ByVal sLang As String) As String           : a level's title : native, level override, sectors type
' Public  GetSectorLabel                    (ByVal sParentedID As String, _
'                                            ByVal sSourceID As String, _
'                                            ByVal iLvl As Integer, _
'                                            ByVal sNativeLabel As String, _
'                                            ByVal eTxtType As peOBJ_MAPSRC_TXTTYPES, _
'                                            ByVal sLang As String, _
'                                            [ByVal vTranslatSheetCodeName]) As String  : a sector's label : matrix, code space, native
' Private DisplayLanguage                   () As String                                : the language the source's texts are read in : map, wizard, interface
' Public  ResetNewMapVariables              ()                                          : resets the new-map class variables (wipes GroupID and the list)
' Public  ClearNewMapSelection              ()                                          : drops the new-map selection
'
' === i18n ===
' Public  Get18nMatrixSheetArray            () As Variant                               : native i18n seed rows (KEY|KIND|native)
' Private AddI18nMatrixRow                  (ByRef oSeen As gpcDictionary, _
'                                           ByRef oRows As Collection, _
'                                           ByVal sMapObjectKey As String, _
'                                           ByVal eMapSrcTextType As peOBJ_MAPSRC_TXTTYPES, _
'                                           ByVal vNative As Variant)                    : appends one deduped seed row
' Private Localize                          (ByVal sKey As String, _
'                                           ByVal eTextType As peOBJ_MAPSRC_TXTTYPES, _
'                                           ByVal vNative As Variant) As Variant        : this source's MapT overlay lookup
' Private GetText                           (ByVal sStringID As String) As String       : wrapper over MapsLocalizer.GetText
'--------------------------------------

'--------------------------------------
' Events (Class)
'--------------------------------------
' Private Class_Initialize                  ()                                          : counts the live instances (mxDEBUG only)
' Private Class_Terminate                   ()                                          : counts the live instances (mxDEBUG only)
'--------------------------------------


Option Explicit

'----- Properties variables
Private cpParent                            As mxMap
Private cpParentMap                         As mxMap
Private cpMapIDsHandler                     As mxMapIDsHandler

Private cpSourceSheetName                   As String
Private cpSourceSheetCodeName               As String
Private cpSourceSheet                       As Worksheet
Private cpSourceCodeName                    As String
Private cpSourceLibraryUID                  As String

Private cpMapSourceArray()
Private cpIsSourceInVisibleWorkbook         As Boolean

Private cpAuthoringSourceCodeName           As String
Private cpDataTableChecked                  As Boolean
Private cpMapDrawingChecked                 As Boolean
Private cpPaddedIDLength                    As Integer
Private cpAreGroupsStatic                   As Boolean
Private cpLevelLabels                       As Object
Private cpSelectedGroupedIDs()
Private cpSelectedNeighbourIDs()
Private cpGroupsListsSheetCodeName          As String
Private cpGroupID                           As String
Private cpGroupLabel                        As String
Private cpWizardLanguage                    As String

'----- Class variables
Private cavSettings()                       As Variant
Private cavParentedIDToLongLabel()          As Variant
Private cavGroupedIDToParentedID()          As Variant
Private cavGroupedIDToBgdType()             As Variant
Private cdctMapSourcesIndex                 As gpcDictionary    'ParentedID -> row indexes into cpMapSourceArray
Private cdctLevelCodeSpaces                 As gpcDictionary    'level -> code space, as LevelCodeSpacesDictionary last read it
Private csLevelCodeSpacesRaw                As String           '...from that declaration : another one is read again

'----- Class constants
Private Const csMAPSOURCEEXAMPLENAME        As String = "Coord_DEU" 'N.B: constant
Private Const clMAX_CONTROL_ERRORS          As Long = 50   ' max control errors
Private Const clCOLOR_REPORTED              As Long = &H78E6& ' RGB(230, 120, 0) : a reported, non-blocking control line
Private Const csI18N_KEY_LEVELPREFIX        As String = "#"    ' matrix key of a level-title override : "#" & level ; "#" never occurs in a ParentedID

'- Map source defaut settings range constants - see sheets in project
Private Const ciRNG_MAPSRC_COL_DEFSTGS      As Integer = 3
' See ceARR_MAPSRC_ROW_DEFSTGS below

'- Map source data range constants
Private Const ciRNG_MAPSRC_ROW_SOURCE_INIT  As Integer = 2
Private Const ciRNG_MAPSRC_COL_SOURCE_INIT  As Integer = 5
' See Private Enum ceARR_MAPSRC_COL_SRCDATA below


'----- Class private enumerations
Private Enum ceARR_MAPSRC_ROW_DEFSTGS
    ceARR_MAPSRC_ROW_DEFSTGS_SOURCE = 1
    ceARR_MAPSRC_ROW_DEFSTGS_MAPLICENCE
    ceARR_MAPSRC_ROW_DEFSTGS_MAPATTRIBUTION
    ceARR_MAPSRC_ROW_DEFSTGS_MAPSOURCELASTUPDATED
    ceARR_MAPSRC_ROW_DEFSTGS_MAPLABEL
    ceARR_MAPSRC_ROW_DEFSTGS_MAPDESCRIPTION
    ceARR_MAPSRC_ROW_DEFSTGS_MAPADDINADDINGDATE
    ceARR_MAPSRC_ROW_DEFSTGS_MAPADDINLASTMODIFIED
    ceARR_MAPSRC_ROW_DEFSTGS_GROUPSARESTATIC
    ceARR_MAPSRC_ROW_DEFSTGS_BACKGROUNDDEFAULTNEEDED
    ceARR_MAPSRC_ROW_DEFSTGS_BACKGROUNDDEFAULTTYPE
    ceARR_MAPSRC_ROW_DEFSTGS_BACKFRAMEGEOMETRY
    ceARR_MAPSRC_ROW_DEFSTGS_PROJECTIONTYPE
    ceARR_MAPSRC_ROW_DEFSTGS_PROJECTIONCODE
    ceARR_MAPSRC_ROW_DEFSTGS_PROJECTIONINFO
    ceARR_MAPSRC_ROW_DEFSTGS_GEOCODINGAVAILABLE
    ceARR_MAPSRC_ROW_DEFSTGS_NORTHLATITUDE
    ceARR_MAPSRC_ROW_DEFSTGS_SOUTHLATITUDE
    ceARR_MAPSRC_ROW_DEFSTGS_WESTLONGITUDE
    ceARR_MAPSRC_ROW_DEFSTGS_EASTLONGITUDE
    ceARR_MAPSRC_ROW_DEFSTGS_PAPERFORMATDEFAULT
    ceARR_MAPSRC_ROW_DEFSTGS_ORIENTATIONDEFAULT
    ceARR_MAPSRC_ROW_DEFSTGS_ISAVAILABLEFORDRAWING
    ceARR_MAPSRC_ROW_DEFSTGS_LANGUAGE
    ceARR_MAPSRC_ROW_DEFSTGS_TRANSLATIONSHEET
    ceARR_MAPSRC_ROW_DEFSTGS_TAXONOMYID
    ceARR_MAPSRC_ROW_DEFSTGS_LEVELCODESPACES
    ceARR_MAPSRC_ROW_DEFSTGS_SOURCELEVELS
    ceARR_MAPSRC_ROW_DEFSTGS_SECTORSCOUNT
    ceARR_MAPSRC_ROW_DEFSTGS_PADDEDIDLENGTH
    ceARR_MAPSRC_ROW_DEFSTGS_LASTROW = ceARR_MAPSRC_ROW_DEFSTGS_PADDEDIDLENGTH
End Enum

Private Enum ceARR_MAPSRC_COL_SRCDATA
    ceARR_MAPSRC_COL_SRCDATA_GROUPEDID = 1
    ceARR_MAPSRC_COL_SRCDATA_PARENTEDID
    ceARR_MAPSRC_COL_SRCDATA_SOURCEID
    ceARR_MAPSRC_COL_SRCDATA_PARENTSECTORPARENTEDID
    ceARR_MAPSRC_COL_SRCDATA_SHORTLABEL
    ceARR_MAPSRC_COL_SRCDATA_LONGLABEL
    ceARR_MAPSRC_COL_SRCDATA_GROUPID
    ceARR_MAPSRC_COL_SRCDATA_GROUPLBL
    ceARR_MAPSRC_COL_SRCDATA_SECTTYPELBL
    ceARR_MAPSRC_COL_SRCDATA_BACKGROUNDTYPE
    ceARR_MAPSRC_COL_SECTONMAP_LONLATREFPOINT
    ceARR_MAPSRC_COL_SRCDATA_BBOX
    ceARR_MAPSRC_COL_SRCDATA_COORD
End Enum

Private Enum ceARR_MAPSRC_COL_SCTRSIDS      'N.B. : modifications of this enum must be repercuted in ufMapChoice>DisplayTree
    ceARR_MAPSRC_COL_SCTRSID_GROUPEDID = 1
    ceARR_MAPSRC_COL_SCTRSID_GROUPID
    ceARR_MAPSRC_COL_SCTRSID_PARENTNODEID
    ceARR_MAPSRC_COL_SCTRSID_LEVEL
    ceARR_MAPSRC_COL_SCTRSID_LONGLABEL
End Enum


'----------------------------------------------------------
' Public enumerations
'----------------------------------------------------------

Public Enum peOBJ_MAPSRC_TXTTYPES
    peOBJ_MAPSRC_TXTTYPE_NOTLOCALIZABLE = 0
    peOBJ_MAPSRC_TXTTYPE_LONGLABEL            'LongLabel
    peOBJ_MAPSRC_TXTTYPE_SHORTLABEL           'ShortLabel
    peOBJ_MAPSRC_TXTTYPE_LEVELLABEL           'LevelLabel
    peOBJ_MAPSRC_TXTTYPE_LONGGROUPLABEL       'LongGroupLabel
    peOBJ_MAPSRC_TXTTYPE_SHORTGROUPLABEL      'ShortGroupLabel
    peOBJ_MAPSRC_TXTTYPE_GROUPSLISTTITLE      'GroupsListTitle
    peOBJ_MAPSRC_TXTTYPE_METADATATEXT         'MetadataText
    peOBJ_MAPSRC_TXTTYPE_TAXONOMYLABEL        'TaxonomyLabel
    peOBJ_MAPSRC_TXTTYPE_CODESPACELABEL       'CodeSpaceLabel
    peOBJ_MAPSRC_TXTTYPE_SECTORSTYPELABEL     'SectorsTypeLabel
    peOBJ_MAPSRC_TXTTYPE_SECTORSTYPEUNITLABEL 'SectorsTypeUnitLabel
End Enum


Private Const clTESTDRAW_PREVIEW_MAX As Long = 2000   ' beyond this : structural check only
Private Const clTESTDRAW_MAX_ERRORS  As Long = 50     ' a systematic fault repeats, 50 is enough


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

'--------------------------
' General properties
'--------------------------

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(ByVal mxParent As mxMap)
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

''''''''''''''
' SourceSheetName
''''''''''''''
Public Property Let SourceSheetName(ByVal sSourceSheetName As String)
    If sSourceSheetName <> cpSourceSheetName Then
        Erase cavSettings
        Erase cpMapSourceArray
        Set cdctMapSourcesIndex = Nothing
        Set cpSourceSheet = Nothing
    End If
    cpSourceSheetName = sSourceSheetName
End Property

Public Property Get SourceSheetName() As String
    SourceSheetName = cpSourceSheetName
End Property

''''''''''''''
' SourceSheetCodeName
''''''''''''''
Public Property Let SourceSheetCodeName(ByVal sCodeName As String)
    If sCodeName <> cpSourceSheetCodeName Then
        Erase cavSettings
        Erase cpMapSourceArray
        Set cdctMapSourcesIndex = Nothing
        Set cpSourceSheet = Nothing
    End If
    cpSourceSheetCodeName = sCodeName
End Property

Public Property Get SourceSheetCodeName() As String
    SourceSheetCodeName = cpSourceSheetCodeName
End Property

''''''''''''''
' SourceSheet
''''''''''''''
Public Property Get SourceSheet() As Worksheet

    On Error GoTo ErrH:

    '-- Case of sourcesheet authoring
    If Me.IsSourceInVisibleWorkbook Then
        '   a specific sheet of the visible workbook, pinned by codename and resolved fresh every call.
        '   Not ActiveSheet : the user may have navigated to another sheet (e.g. an
        '   old source displayed for copy/paste) and the tab may have been renamed. Fallback to
        '   ActiveSheet only before the pin is set (every authoring entry pins it right after).
        If Len(Me.AuthoringSourceCodeName) > 0 Then
            Set SourceSheet = ThisWorkbook.Maps.MapsSheets.SetRequiredSheetByCodeName(ActiveWorkbook, Me.AuthoringSourceCodeName)
        Else
            Set SourceSheet = ActiveSheet
        End If
        
    '-- Case of sourcesheet imported
    Else
        '-- The source lives in a library. The cache is checked first : closing a library invalidates every
        '   reference into it. With a library UID, SheetByKey and nothing else : a fallback would return the
        '   first homonym, user library first, and rebind a product map onto a user source. Without one, the
        '   codename, then the visible name, across the libraries
        Dim bIsCachedSourceSheetAlive As Boolean
        Dim sProbe As String
        If cpSourceSheet Is Nothing Then
            bIsCachedSourceSheetAlive = False
        Else
            On Error Resume Next
            sProbe = cpSourceSheet.Name
            bIsCachedSourceSheetAlive = (Err.Number = 0)
            Err.Clear
            On Error GoTo ErrH:
        End If
    
        If Not bIsCachedSourceSheetAlive Then
            Set cpSourceSheet = Nothing
            With ThisWorkbook.Maps.MapsLibraries
                If Len(Me.SourceLibraryUID) > 0 Then
                    If Len(Me.SourceSheetCodeName) > 0 Then _
                        Set cpSourceSheet = .SheetByKey(Me.SourceLibraryUID, Me.SourceSheetCodeName)
                Else
                    If Len(Me.SourceSheetCodeName) > 0 Then _
                        Set cpSourceSheet = .SheetByCodeName(Me.SourceSheetCodeName)
                    If cpSourceSheet Is Nothing And Len(Me.SourceSheetName) > 0 Then _
                        Set cpSourceSheet = .SheetByName(Me.SourceSheetName)
                End If
            End With
        End If
        Set SourceSheet = cpSourceSheet
    End If

    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SourceSheet(Get)", Err.Description, Erl

End Property

''''''''''''''
' SourceLibraryUID
''''''''''''''
Public Property Let SourceLibraryUID(ByVal sUID As String)
    '-- third leg of the identity, beside name and codename : same cache contract
    If sUID <> cpSourceLibraryUID Then
        Erase cavSettings
        Set cpSourceSheet = Nothing
        InvalidateSourceArrays
    End If
    cpSourceLibraryUID = sUID
End Property

Public Property Get SourceLibraryUID() As String
    SourceLibraryUID = cpSourceLibraryUID
End Property

''''''''''''''
' MapSourceArray
''''''''''''''
Private Property Let MapSourceArray(ByVal aMapSourceArray)
    cpMapSourceArray = aMapSourceArray
End Property

Public Property Get MapSourceArray()

    On Error GoTo ErrH:
    
    If fmodArraysFunctions.IsArrayEmpty(cpMapSourceArray) Then cpMapSourceArray = GetMapDataParentedIDToCoordinatesArray
    MapSourceArray = cpMapSourceArray

    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.MapSourceArray(Get)", Err.Description, Erl

End Property

''''''''''''''
' IsSourceInVisibleWorkbook
''''''''''''''
Public Property Let IsSourceInVisibleWorkbook(ByVal bIsSourceInVisibleWorkbook As Boolean)
    cpIsSourceInVisibleWorkbook = bIsSourceInVisibleWorkbook
End Property

Public Property Get IsSourceInVisibleWorkbook() As Boolean
    IsSourceInVisibleWorkbook = cpIsSourceInVisibleWorkbook
End Property

''''''''''''''
' AuthoringSourceCodeName
'   Codename of the sheet being authored in the visible workbook
'   Captured once when the authoring flag is raised on a reliable ActiveSheet, then used to resolve Me>SourceSheet by codename
''''''''''''''
Public Property Let AuthoringSourceCodeName(ByVal sCodeName As String)
    cpAuthoringSourceCodeName = sCodeName
End Property

Public Property Get AuthoringSourceCodeName() As String
    AuthoringSourceCodeName = cpAuthoringSourceCodeName
End Property

''''''''''''''
' DataTableChecked
''''''''''''''
Public Property Let DataTableChecked(ByVal bDataTableChecked As Boolean)
    cpDataTableChecked = bDataTableChecked
End Property

Public Property Get DataTableChecked() As Boolean
    DataTableChecked = cpDataTableChecked
End Property

''''''''''''''
' MapDrawingChecked
''''''''''''''
Public Property Let MapDrawingChecked(ByVal bMapDrawingChecked As Boolean)
    cpMapDrawingChecked = bMapDrawingChecked
End Property

Public Property Get MapDrawingChecked() As Boolean
    MapDrawingChecked = cpMapDrawingChecked
End Property

''''''''''''''
' PaddedIDLength
''''''''''''''
Public Property Let PaddedIDLength(ByVal iPaddedIDLength As Integer)
    cpPaddedIDLength = iPaddedIDLength
End Property

Public Property Get PaddedIDLength() As Integer
    PaddedIDLength = cpPaddedIDLength
End Property

''''''''''''''
' AreGroupsStatic
''''''''''''''
Public Property Let AreGroupsStatic(ByVal bAreGroupsStatic As Boolean)
    cpAreGroupsStatic = bAreGroupsStatic
End Property

Public Property Get AreGroupsStatic() As Boolean
    AreGroupsStatic = cpAreGroupsStatic
End Property

''''''''''''''
' LevelLabels
''''''''''''''
Public Property Set LevelLabels(ByVal oLevelLabels As Object)
    Set cpLevelLabels = oLevelLabels
End Property

Public Property Get LevelLabels()

    On Error GoTo ErrH:
    
    If cpLevelLabels Is Nothing Then Set cpLevelLabels = GetNewMapLevelLabels
    Set LevelLabels = cpLevelLabels

    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.LevelLabels", Err.Description, Erl

End Property

''''''''''''''
' SelectedGroupedIDs
''''''''''''''
Public Property Let SelectedGroupedIDs(ByVal aSelectedGroupedIDs)
    cpSelectedGroupedIDs = aSelectedGroupedIDs
End Property

Public Property Get SelectedGroupedIDs()

    On Error GoTo ErrH:
    
    SelectedGroupedIDs = cpSelectedGroupedIDs

    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SelectedGroupedIDs(Get)", Err.Description, Erl

End Property

''''''''''''''
' SelectedNeighbourIDs
''''''''''''''
Public Property Let SelectedNeighbourIDs(ByVal aNeighbourIDs)
    cpSelectedNeighbourIDs = aNeighbourIDs
End Property

Public Property Get SelectedNeighbourIDs()
    SelectedNeighbourIDs = cpSelectedNeighbourIDs
End Property

''''''''''''''
' GroupsListsSheetCodeName
''''''''''''''
Public Property Let GroupsListsSheetCodeName(ByVal sGroupsListsSheetCodeName As String)
    cpGroupsListsSheetCodeName = sGroupsListsSheetCodeName
End Property

Public Property Get GroupsListsSheetCodeName() As String
    GroupsListsSheetCodeName = cpGroupsListsSheetCodeName
End Property

''''''''''''''
' GroupID
''''''''''''''
'-- Left-pads to the group prefix length, as every ID of the project is.
'   Groups declared on a map source are padded by WriteDerivedIDs ;
'   those coming from a groups list arrive raw, and nothing padded them.
'   Idempotent : an already-sized value, or an empty one, passes through untouched
Public Property Let GroupID(ByVal sGroupID As String)

    If Not Me.MapIDsHandler Is Nothing Then
       If Len(sGroupID) > 0 And Len(sGroupID) < Me.MapIDsHandler.GetGroupIDLength Then _
            sGroupID = String(Me.MapIDsHandler.GetGroupIDLength - Len(sGroupID), _
                          Me.MapIDsHandler.PaddingCharacter) & sGroupID
    End If
    cpGroupID = sGroupID

End Property

Public Property Get GroupID() As String
    GroupID = cpGroupID
End Property

''''''''''''''
' GroupLabel
''''''''''''''
Public Property Let GroupLabel(ByVal sGroupLabel As String)
    cpGroupLabel = sGroupLabel
End Property

Public Property Get GroupLabel() As String
    GroupLabel = cpGroupLabel
End Property

''''''''''''''
' MapTranslationSheetCodeName
''''''''''''''
Public Property Get MapTranslationSheetCodeName() As String
    
    On Error Resume Next
    MapTranslationSheetCodeName = GetSettingsMapTranslationShtCodeName
    On Error GoTo ErrH:
    
'---- a matrix lives in its source's own workbook, and is looked for there only : a codename is unique
'     within one workbook. A copied source carries its model's pointer : followed elsewhere, it would give
'     another map's label, without an error
    If Len(MapTranslationSheetCodeName) > 0 Then
        Dim oTransWbk As Workbook
        Set oTransWbk = Me.MapTranslationWorkbook
        If oTransWbk Is Nothing Then
            MapTranslationSheetCodeName = vbNullString
        ElseIf ThisWorkbook.Maps.MapsSheets.SetSheetByCodeName(oTransWbk, MapTranslationSheetCodeName) Is Nothing Then
            MapTranslationSheetCodeName = vbNullString
        End If
    End If

'---- no pointer, no matrix. The sheet of the same serial is not a fallback : Excel gives a copied sheet
'     the first free serial of its destination, so MapS<n> and MapT<n> are unrelated. Every matrix
'     creation writes the pointer (CreateTranslationMatrix, DeriveTranslationMatrix)
    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.MapTranslationSheetCodeName", Err.Description, Erl
End Property

''''''''''''''
' MapTranslationWorkbook
''''''''''''''
'-- the workbook the source sheet sits in : its translation matrix is looked for there, and only there
Public Property Get MapTranslationWorkbook() As Workbook
    On Error GoTo ErrH:
    If Not Me.SourceSheet Is Nothing Then Set MapTranslationWorkbook = Me.SourceSheet.Parent
    Exit Property
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.MapTranslationWorkbook", Err.Description, Erl
End Property

''''''''''''''
' WizardLanguage
''''''''''''''
'-- the language the map being drawn will carry, set by ufMapChoice before its tree is built.
'   Empty outside the wizard, where the parent map answers. The scratch wrapper the wizard works
'   on (mxMaps>SourceSheetForNewMap) has no parent map : without this, its tree and its group
'   labels come out in the interface language while the map comes out in another
Public Property Let WizardLanguage(ByVal sLang As String)
    cpWizardLanguage = sLang
End Property

Public Property Get WizardLanguage() As String
    WizardLanguage = cpWizardLanguage
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------


'--------------------------
' Identity, resolution & caches
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Sets the wrapper's whole source sheet identity from a sheet - library UID,
'                   codename and visible name - and caches that very sheet
'-- Prerequisites : oSheet is a map source sheet
'-- Invoked       : 17 procedures in 10 modules : mxMapsTranslationAuthoring (5), mxMapsGroupsListSheet (3),
'                   xdevProjectObjectsTests (2), mxMap (1), mxMapBackupSheet (1), mxMapsSourcesSearch (1),
'                   mxMapsTaxonomyCoverage (1), ufAddNewGroupsMatrix (1), ufMapChoice (1), ufMapsInfos (1)
'-- Args          : oSheet - the sheet to become this wrapper's source
'-- N.B           : to point at a precise sheet : with the codename alone, SourceSheet is resolved again,
'                   and answers the wrong sheet when two libraries carry the same codename. Each setter
'                   drops the cache, so the sheet is stored last
'----------------------------------------------------------
Public Sub SetSourceSheetIdentity(ByRef oSheet As Worksheet)
    On Error GoTo ErrH:

'---- The settings and the sector arrays read from the previous sheet are erased here : a setter below
'     only erases them when its value changes
    Erase cavSettings
    InvalidateSourceArrays

    Me.SourceLibraryUID = ThisWorkbook.Maps.MapsLibraries.LibraryUIDOfSheet(oSheet)
    Me.SourceSheetCodeName = oSheet.CodeName
    Me.SourceSheetName = oSheet.Name
    Set cpSourceSheet = oSheet

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSourceSheetIdentity", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The source sheet, or a named failure - the loud twin of SourceSheet
'-- Prerequisites : none
'-- Invoked       : Me (53 procedures) ; mxMap>DrawMap ; mxMapsSvgImport>ImportSvgToMapSource
'-- Returns       : the worksheet ; raises when it cannot be reached
'-- N.B           : same pair as mxMapsSheets>SheetByCodeName / >RequiredSheetByCodeName
'----------------------------------------------------------
Public Function RequiredSourceSheet() As Worksheet

    On Error GoTo ErrH:

    Set RequiredSourceSheet = Me.SourceSheet
    If Not RequiredSourceSheet Is Nothing Then Exit Function

    Err.Raise peERR_ERRHDL_CODENBR_SOURCESHEETNOTFOUND, "mxMapSourceSheet.RequiredSourceSheet", _
        GetText("ERR_ERRHDLNG_MSG_TEXT_SOURCESHEETNOTFOUND") & _
        " [" & Me.SourceSheetCodeName & " / " & Me.SourceSheetName & _
        IIf(Len(Me.SourceLibraryUID) > 0, " / " & Me.SourceLibraryUID, vbNullString) & "]"

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.RequiredSourceSheet", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Drops the cached attribute arrays
'-- Prerequisites : none
'-- Invoked       : Me>SetSourceSheetIdentity, >SourceLibraryUID ; mxMap>RelabelMap ;
'                   ufMapChoice>CmbBox_LangSlt_Change
'-- Args          : none
'-- N.B           : ParentedIDToLongLabel carries localized labels : a map-language change must
'                   drop it, or the tree and the shapes would keep the previous language
'----------------------------------------------------------
Public Sub InvalidateSourceArrays()
    Erase cpMapSourceArray
    Set cdctMapSourcesIndex = Nothing
    Erase cavParentedIDToLongLabel
    Erase cavGroupedIDToParentedID
    Erase cavGroupedIDToBgdType
End Sub

'----------------------------------------------------------
'-- Purpose       : The source row indexes carrying a given sector ParentedID
'-- Prerequisites : none
'-- Invoked       : mxMapShapesDrawer>GetCoordinates
'-- Args          : sParentedID - the sector's ParentedID
'-- Returns       : a Collection of Long row indexes into MapSourceArray ; an empty one when
'                   the ParentedID is unknown - a set query, not an identity resolution
'-- N.B           : built once, lazily, and dropped with cpMapSourceArray
'----------------------------------------------------------
Public Function MapSourceRowsOf(ByVal sParentedID As String) As Collection

    On Error GoTo ErrH:

    If cdctMapSourcesIndex Is Nothing Then
    
        Dim avSource    As Variant
        Dim cRows       As Collection
        Dim sKey        As String
        Dim lRow        As Long
        Dim lKeyCol     As Long
    
        Set cdctMapSourcesIndex = New gpcDictionary
        avSource = Me.MapSourceArray
        If fmodArraysFunctions.IsArrayEmpty(avSource) Then GoTo ExitIf:
    
        lKeyCol = LBound(avSource, 2) 'ParentedIDs column
        For lRow = LBound(avSource, 1) + 1 To UBound(avSource, 1)
            sKey = CStr(avSource(lRow, lKeyCol))
            If Len(sKey) > 0 Then
                If cdctMapSourcesIndex.Exists(sKey) Then
                    Set cRows = cdctMapSourcesIndex(sKey)
                Else
                    Set cRows = New Collection
                    cdctMapSourcesIndex.Add sKey, cRows
                End If
                cRows.Add lRow
            End If
        Next lRow
ExitIf:
    End If

    If cdctMapSourcesIndex.Exists(sParentedID) Then
        Set MapSourceRowsOf = cdctMapSourcesIndex(sParentedID)
    Else
        Set MapSourceRowsOf = New Collection
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.MapSourceRowsOf", Err.Description, Erl

End Function


'--------------------------
' Derived IDs and inventory, written at import
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Computes the SourceID length from the source and propagates
'                   all ID lengths to the MapIDsHandler.
'-- Prerequisites : Me>SourceSheetName
'-- Invoked       : Me>ControlNewMapSourceSheet, >TestMapDrawing ; mxMap>DrawMap ;
'                   ufMapsInfos>coMapsTrvw_NodeSelected ;
'                   xdevProjectObjectsTests>xdevProbeGroupWidth ; xdevSmokeTest>DrawMapHeadless
'----------------------------------------------------------
Public Sub SetPaddedIDLength()

    On Error GoTo ErrH:

Dim oWSh        As Worksheet
Dim avTmp       As Variant
Dim lColGIndx   As Long
Dim lFirstRow   As Long, lLastRow As Long
Dim lMaxLength  As Long
Dim i As Long

'---- Sets pad length to the longest sector's SourceID...
    Set oWSh = Me.RequiredSourceSheet
    lColGIndx = ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_SOURCEID
    lFirstRow = ciRNG_MAPSRC_ROW_SOURCE_INIT
    lLastRow = SourceDataLastRow(oWSh)
    If lLastRow >= lFirstRow Then
        avTmp = fmodRangesFunctions.GetBlockAsArray(oWSh, lFirstRow, lColGIndx, lLastRow, lColGIndx, True)
        For i = 1 To UBound(avTmp, 1)
            If Len(CStr(avTmp(i, 1))) > lMaxLength Then lMaxLength = Len(CStr(avTmp(i, 1)))
        Next i
    End If
'---- ... with a minimum of 2 chars, which is the geometry's floor, not the source's :
'     a source whose codes are all one character long would otherwise derive a pad width of 1,
'     where the ID model is incoherent (see mxMapIDsHandler).
'     The source keeps its one-character codes ; they are simply padded one character wider.
    If lMaxLength < peIDS_SCTSHP_IDLNGTH_PADDED_MIN Then lMaxLength = peIDS_SCTSHP_IDLNGTH_PADDED_MIN
    
'---- sets final length
    Me.PaddedIDLength = lMaxLength

'---- Propagates all ID sub-lengths
    Me.MapIDsHandler.DefineIDLengths Me.PaddedIDLength

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetPaddedIDLength", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets the SourceID length from the width stamped in the source settings and
'                   propagates all ID lengths to the MapIDsHandler - without scanning the source
'-- Prerequisites : Me>SourceSheetName ; Me>ParentMap set (the handler comes from it)
'-- Invoked       : ufMapChoice>CmbBox_MapChce_Change
'-- Args          : none
'-- N.B           : the twin of SetPaddedIDLength for a source that went through the authoring chain. An
'                   unstamped source raises : deriving the width here would take a column scan
'----------------------------------------------------------
Public Sub SetPaddedIDLengthFromSettings()

    On Error GoTo ErrH:

Dim lWidth As Long

    lWidth = Me.GetSettingsPaddedIDLength
    If lWidth > 0 And lWidth < peIDS_SCTSHP_IDLNGTH_PADDED_MIN Then _
        Err.Raise peERR_ERRHDL_CODENBR_SETTINGNOTSTAMPED, "mxMapSourceSheet.SetPaddedIDLengthFromSettings", _
            "The stamped SourceID width of '" & Me.SourceSheetName & "' is " & lWidth & _
            ", below the geometry floor of " & peIDS_SCTSHP_IDLNGTH_PADDED_MIN & "."
    
    If lWidth = 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_SETTINGNOTSTAMPED, "mxMapSourceSheet.SetPaddedIDLengthFromSettings", _
            "Source '" & Me.SourceSheetName & "' carries no ID pad width : re-finalize it."

    Me.PaddedIDLength = lWidth
    Me.MapIDsHandler.DefineIDLengths Me.PaddedIDLength

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetPaddedIDLengthFromSettings", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Computes ParentedID (col F) + GroupedID (col E) from the user inputs (SectorID G,
'                   ParentID H, GroupID K, BackgroundType O) and writes them. This code is their only
'                   source
'-- Prerequisites : SetPaddedIDLength done (Me.PaddedIDLength = pad length = max SourceID len)
'-- Invoked       : Me>ControlNewMapSourceSheet
'-- N.B           : its three guards (parent unknown, SourceID under two parents, GroupID wider than
'                   the pad) raise by contract. Me>RawIDsFindings reports the same faults first, in
'                   the control : reaching a raise here means the two have drifted apart - a bug
'----------------------------------------------------------
Private Sub WriteDerivedIDs()

    On Error GoTo ErrH:

Dim oSh As Worksheet
Dim dctRowBySrc As gpcDictionary, dctParentedID As gpcDictionary
Dim lFirst As Long, lLast As Long, lPad As Long, i As Long
Dim cG As Long, ch As Long, cK As Long, co As Long, cE As Long, cF As Long
Dim avSrc As Variant, avPar As Variant, avGrp As Variant, avBgt As Variant, avE As Variant, avF As Variant
Dim sSrc As String, sPrefix As String

    Set oSh = Me.RequiredSourceSheet
    lPad = Me.PaddedIDLength
    cG = ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_SOURCEID
    ch = ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_PARENTSECTORPARENTEDID
    cK = ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_GROUPID
    co = ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_BACKGROUNDTYPE
    cE = ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_GROUPEDID
    cF = ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_PARENTEDID

    lFirst = ciRNG_MAPSRC_ROW_SOURCE_INIT
    lLast = SourceDataLastRow(oSh)
    If lLast < lFirst Then Exit Sub

    avSrc = fmodRangesFunctions.GetBlockAsArray(oSh, lFirst, cG, lLast, cG, True)
    avPar = fmodRangesFunctions.GetBlockAsArray(oSh, lFirst, ch, lLast, ch, True)
    avGrp = fmodRangesFunctions.GetBlockAsArray(oSh, lFirst, cK, lLast, cK, True)
    avBgt = fmodRangesFunctions.GetBlockAsArray(oSh, lFirst, co, lLast, co, True)

    Set dctRowBySrc = New gpcDictionary
    For i = 1 To UBound(avSrc, 1)
        If Len(CStr(avSrc(i, 1))) > 0 Then
            '-- SourceIDs must be unique map-wide (all levels) : the parent chain is resolved
            '   through a flat SourceID lookup, so the same SourceID under two different parents
            '   silently corrupts every derived ParentedID (in France, a region and a department may share a code).
            If dctRowBySrc.Exists(CStr(avSrc(i, 1))) Then
                If CStr(avPar(dctRowBySrc(CStr(avSrc(i, 1))), 1)) <> CStr(avPar(i, 1)) Then
                    Err.Raise peERR_ERRHDL_CODENBR_TYPETOKENNOTINDEXED, "mxMapSourceSheet.WriteDerivedIDs", _
                        "SourceID '" & CStr(avSrc(i, 1)) & "' must have only one parent ('" & _
                        CStr(avPar(dctRowBySrc(CStr(avSrc(i, 1))), 1)) & "' et '" & CStr(avPar(i, 1)) & _
                        "') : SourceIDS must be unique on map for all levels."
                End If
            End If
            dctRowBySrc(CStr(avSrc(i, 1))) = i
        End If
    Next i

    Set dctParentedID = New gpcDictionary
    ReDim avE(1 To UBound(avSrc, 1), 1 To 1)
    ReDim avF(1 To UBound(avSrc, 1), 1 To 1)
    For i = 1 To UBound(avSrc, 1)
        sSrc = CStr(avSrc(i, 1))
        If Len(sSrc) > 0 Then
            avF(i, 1) = ResolveParentedID(sSrc, avPar, dctRowBySrc, dctParentedID, lPad, Me.MapIDsHandler.PaddingCharacter)
            If Len(CStr(avGrp(i, 1))) > 0 Then
                '-- fail loud before String() turns an oversized GroupID into a cryptic #5
                If Len(CStr(avGrp(i, 1))) > lPad Then Err.Raise peERR_ERRHDL_CODENBR_TYPETOKENNOTINDEXED, _
                    "mxMapSourceSheet.WriteDerivedIDs", "GroupID '" & CStr(avGrp(i, 1)) & _
                    "' exceeds PaddedIDLength (" & lPad & ") : groups IDs must fit the pattern."
                sPrefix = String(lPad - Len(CStr(avGrp(i, 1))), Me.MapIDsHandler.PaddingCharacter) & CStr(avGrp(i, 1))
            ElseIf Len(CStr(avBgt(i, 1))) > 0 Then
                sPrefix = Me.MapIDsHandler.GetIDBackgroundGroupID
            Else
                sPrefix = Me.MapIDsHandler.GetIDDefaultGroupID
            End If
            avE(i, 1) = sPrefix & ThisWorkbook.PROJECTSTRINGSPLITTER & avF(i, 1)
        End If
    Next i

'---- the two ID columns are set to text before writing : Range.Value parses what it receives, and a
'     padded numeric code is a currency literal - "$1" would come back as the number 1, its padding lost
    oSh.Range(oSh.Cells(lFirst, cE), oSh.Cells(lLast, cE)).NumberFormat = "@"
    oSh.Range(oSh.Cells(lFirst, cF), oSh.Cells(lLast, cF)).NumberFormat = "@"

    oSh.Range(oSh.Cells(lFirst, cE), oSh.Cells(lLast, cE)).Value = avE
    oSh.Range(oSh.Cells(lFirst, cF), oSh.Cells(lLast, cF)).Value = avF
    
    Exit Sub
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.WriteDerivedIDs", Err.Description, Erl
End Sub


'----------------------------------------------------------
'-- Purpose       : Full ParentedID of a sector : its own padded SourceID, preceded by the
'                   padded SourceID of every ancestor, joined by "_". Walks the parent chain
'                   upwards and memoizes each result, so a chain shared by n sectors is
'                   climbed once instead of n times.
'-- Prerequisites : dctRow maps every SourceID to its row index in avPar ; lPad is the
'                   stamped padding width of the source (see GetSettingsPaddedIDLength).
'-- Invoked       : Me>WriteDerivedIDs
'-- Args          : sSrc          - the sector SourceID to resolve
'                   avPar         - the parent column, read as an array
'                   dctRow        - SourceID to row index
'                   dctParentedID - the memo, filled as the chain is climbed
'                   lPad          - padding width
'                   sPad          - padding character
'-- Returns       : the ParentedID
'-- N.B           : a parent that names no known sector is a broken chain, and it raises :
'                   silently returning the bare padded ID would build a second root. The control
'                   reports that fault before deriving (Me>RawIDsFindings) : it never reaches here
'----------------------------------------------------------
Private Function ResolveParentedID( _
        ByVal sSrc As String, _
        ByRef avPar As Variant, _
        ByRef dctRow As gpcDictionary, ByRef dctParentedID As gpcDictionary, _
        ByVal lPad As Long, ByVal sPad As String) As String

    On Error GoTo ErrH:

Dim sPar As String, sPadded As String

    If dctParentedID.Exists(sSrc) Then ResolveParentedID = dctParentedID(sSrc): Exit Function
    sPadded = String(lPad - Len(sSrc), sPad) & sSrc
    sPar = CStr(avPar(dctRow(sSrc), 1))
    If Len(sPar) = 0 Then
        ResolveParentedID = sPadded
    ElseIf Not dctRow.Exists(sPar) Then
        Err.Raise peERR_ERRHDL_CODENBR_PARENTEDIDUNRESOLVED, "mxMapSourceSheet.ResolveParentedID", _
            "ParentID not found : '" & sPar & "' (sector '" & sSrc & "')"
    Else
        ResolveParentedID = ResolveParentedID(sPar, avPar, dctRow, dctParentedID, lPad, sPad) & "_" & sPadded
    End If
    dctParentedID(sSrc) = ResolveParentedID

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.ResolveParentedID", Err.Description, Erl

End Function


'----------------------------------------------------------
'-- Purpose       : Stamps the source's inventory into its settings : the levels it actually holds, and its distinct sector count
'-- Prerequisites : WriteDerivedIDs done - the ParentedID column is written
'-- Invoked       : Me>ControlNewMapSourceSheet
'-- Args          : none
'----------------------------------------------------------
Private Sub WriteSourceInventory()

    On Error GoTo ErrH:

Dim oSh          As Worksheet
Dim dctSectors   As gpcDictionary
Dim dctLevels    As gpcDictionary
Dim avParentedID As Variant, avBgt As Variant
Dim sParentedID  As String, sLevels As String
Dim lFirst       As Long, lLast As Long
Dim lColF        As Long, lColN As Long
Dim lLvl         As Long, lMaxLvl As Long
Dim i            As Long

    Set oSh = Me.RequiredSourceSheet
    lColF = ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_PARENTEDID
    lColN = ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_BACKGROUNDTYPE
    lFirst = ciRNG_MAPSRC_ROW_SOURCE_INIT

    lLast = SourceDataLastRow(oSh)
    If lLast < lFirst Then Exit Sub

    avParentedID = fmodRangesFunctions.GetBlockAsArray(oSh, lFirst, lColF, lLast, lColF, True)
    avBgt = fmodRangesFunctions.GetBlockAsArray(oSh, lFirst, lColN, lLast, lColN, True)

    Set dctSectors = New gpcDictionary
    Set dctLevels = New gpcDictionary

    For i = LBound(avParentedID, 1) To UBound(avParentedID, 1)
        sParentedID = Trim$(CStr(avParentedID(i, 1) & vbNullString))
        '-- background rows are not sectors : they carry a BackgroundType
        If Len(sParentedID) > 0 And Len(Trim$(CStr(avBgt(i, 1) & vbNullString))) = 0 Then
            If Not dctSectors.Exists(sParentedID) Then dctSectors(sParentedID) = vbNullString
            lLvl = UBound(Split(sParentedID, ThisWorkbook.PROJECTSTRINGSPLITTER)) + 1
            If Not dctLevels.Exists(CStr(lLvl)) Then dctLevels(CStr(lLvl)) = vbNullString
            If lLvl > lMaxLvl Then lMaxLvl = lLvl
        End If
    Next i

    '-- levels emitted in ascending order : the set is tiny, and the order must not depend on
    '   the order the sectors happen to sit in the sheet
    For i = 1 To lMaxLvl
        If dctLevels.Exists(CStr(i)) Then _
            sLevels = sLevels & IIf(Len(sLevels) > 0, ThisWorkbook.PROJECTFIELDSPLITTER, vbNullString) & CStr(i)
    Next i

    Me.SetSettingsSourceLevels sLevels
    Me.SetSettingsSectorsCount dctSectors.Count
    Me.SetSettingsPaddedIDLength Me.PaddedIDLength

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.WriteSourceInventory", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The last row of the source data block - columns GroupedID to Coord, from the
'                   first data row
'-- Prerequisites : none
'-- Invoked       : Me>SetPaddedIDLength, >WriteDerivedIDs, >WriteSourceInventory, >RawIDsFindings,
'                   >UpperCaseSourceCodes
'-- Args          : oSh - the source sheet
'-- Returns       : the row ; ciRNG_MAPSRC_ROW_SOURCE_INIT - 1 when the block is empty
'-- N.B           : bounded on the whole width of the block, never on one column : a hole in a column does
'                   not end the table, and a single data row does not jump to the edge of the sheet
'                   (fmodRangesFunctions). Every reader of the block shares this extent
'----------------------------------------------------------
Private Function SourceDataLastRow(ByRef oSh As Worksheet) As Long

    On Error GoTo ErrH:

    SourceDataLastRow = fmodRangesFunctions.LastBlockRow(oSh, _
        ciRNG_MAPSRC_ROW_SOURCE_INIT, _
        ciRNG_MAPSRC_COL_SOURCE_INIT, _
        ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_COORD)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SourceDataLastRow", Err.Description, Erl

End Function


'--------------------------
' Data ranges methods
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Does the source carry at least one background line of that type
'-- Invoked       : ufMapChoice>CmbBox_MapChce_Change
'-- Args          : eBgdType - the background type looked for
'-- Returns       : True when such a line exists
'----------------------------------------------------------
Public Function HasSourceBackgroundType(ByVal eBgdType As peOBJ_MTYPES_BGSTYPES) As Boolean

    On Error GoTo ErrH:

Dim avMapSource()
Dim i As Long

    avMapSource = Me.GetMapDataParentedIDToBgdTypeArray
    For i = LBound(avMapSource, 1) To UBound(avMapSource, 1)
        If Val(avMapSource(i, UBound(avMapSource, 2))) = eBgdType Then
            HasSourceBackgroundType = True
            Exit Function
        End If
    Next i

    Exit Function
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.HasSourceBackgroundType", Err.Description, Erl
    
End Function

'----------------------------------------------------------
'-- Purpose       : Reads the source sector data block into a gpcTable.
'-- Prerequisites : SourceSheet
'-- Invoked       : Me>ControlNewMapSourceSheet
'-- Returns       : the map source as a gpcTable
'----------------------------------------------------------
Public Function GetMapDataSectorsTable() As gpcTable

    On Error GoTo ErrH:

Dim oWSht As Worksheet

    Set GetMapDataSectorsTable = New gpcTable
    Set oWSht = Me.RequiredSourceSheet
    
    GetMapDataSectorsTable.FromSheet oWSht.Cells( _
        ciRNG_MAPSRC_ROW_SOURCE_INIT, ciRNG_MAPSRC_COL_SOURCE_INIT), , , ceARR_MAPSRC_COL_SRCDATA_COORD

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetMapDataSectorsTable", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Reads the ParentedID -> BackgroundType range of the source as an array.
'-- Prerequisites : SourceSheet
'-- Invoked       : Me>HasSourceBackgroundType ; mxBackgroundShapes>DrawFromMapSource ;
'                   mxSectors>Init
'-- Returns       : the range as a Variant array
'----------------------------------------------------------
Public Function GetMapDataParentedIDToBgdTypeArray() As Variant

    On Error GoTo ErrH:

    GetMapDataParentedIDToBgdTypeArray = _
        fmodRangesFunctions.GetBlockAsArray( _
            Me.RequiredSourceSheet, _
            ciRNG_MAPSRC_ROW_SOURCE_INIT - 1, _
            ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_PARENTEDID, , _
            ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_BACKGROUNDTYPE)
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetMapDataParentedIDToBgdTypeArray", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Reads the ParentedID -> Coordinates range of the source as an array.
'-- Prerequisites : SourceSheet
'-- Invoked       : Me>GetNewMapLevelLabels, >MapSourceArray
'-- Returns       : the range as a Variant array
'----------------------------------------------------------
Public Function GetMapDataParentedIDToCoordinatesArray() As Variant

    On Error GoTo ErrH:

    GetMapDataParentedIDToCoordinatesArray = _
        fmodRangesFunctions.GetBlockAsArray( _
            Me.RequiredSourceSheet, _
            ciRNG_MAPSRC_ROW_SOURCE_INIT - 1, _
            ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_PARENTEDID, , _
            ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_COORD)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetMapDataParentedIDToCoordinatesArray", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Reads the ParentedID -> LongLabel range (deduplicated, sorted),
'                   then overlays the localized LongLabel per ParentedID.
'-- Prerequisites : SourceSheet
'-- Invoked       : Me>GetNewMapGroupedIDs
'-- Returns       : the range as a Variant array
'----------------------------------------------------------
Public Function GetMapDataParentedIDToLongLabelArray() As Variant()

    On Error GoTo ErrH:

    If Not fmodArraysFunctions.IsArrayEmpty(cavParentedIDToLongLabel) Then
        GetMapDataParentedIDToLongLabelArray = cavParentedIDToLongLabel
        Exit Function
    End If

    GetMapDataParentedIDToLongLabelArray = _
        fmodRangesFunctions.GetBlockAsArray( _
            Me.RequiredSourceSheet, _
            ciRNG_MAPSRC_ROW_SOURCE_INIT, _
            ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_PARENTEDID, , _
            ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_LONGLABEL)
    
    GetMapDataParentedIDToLongLabelArray = _
        fmodArraysFunctions.DeleteDuplicateRowsByKeyCol( _
            GetMapDataParentedIDToLongLabelArray, LBound(GetMapDataParentedIDToLongLabelArray, 2))
            
    GetMapDataParentedIDToLongLabelArray = fmodArraysFunctions.SortedRowsByTextColumn( _
            GetMapDataParentedIDToLongLabelArray, _
            UBound(GetMapDataParentedIDToLongLabelArray, 2))

    Dim k As Long, iID As Long, iLbl As Long, avTmp()
    Dim sMtxCode As String, sLang As String
    Dim oLoc As mxMapsLocalizer
    Dim oMtxWbk As Workbook

    Set oLoc = ThisWorkbook.Maps.MapsLocalizer
    sMtxCode = Me.MapTranslationSheetCodeName
    Set oMtxWbk = Me.MapTranslationWorkbook
    sLang = DisplayLanguage

    avTmp = GetMapDataParentedIDToLongLabelArray
    iID = LBound(avTmp, 2)
    iLbl = UBound(avTmp, 2)
    For k = LBound(avTmp, 1) To UBound(avTmp, 1)
        avTmp(k, iLbl) = oLoc.GetLocalizedMapItemText( _
            oMtxWbk, sMtxCode, sLang, CStr(avTmp(k, iID)), peOBJ_MAPSRC_TXTTYPE_LONGLABEL, avTmp(k, iLbl))
    Next
    
    GetMapDataParentedIDToLongLabelArray = avTmp
    cavParentedIDToLongLabel = GetMapDataParentedIDToLongLabelArray

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetMapDataParentedIDToLongLabelArray", Err.Description, Erl

End Function


'----------------------------------------------------------
'-- Purpose       : Reads the GroupedID -> ParentedID range (deduplicated, sorted).
'-- Prerequisites : SourceSheet
'-- Invoked       : Me>GetNewMapGroupedIDs ; xdevSmokeTest>DrawMapHeadless
'-- Returns       : the range as a Variant array
'----------------------------------------------------------
Public Function GetMapDataGroupedIDToParentedIDArray() As Variant()

    On Error GoTo ErrH:

    If Not fmodArraysFunctions.IsArrayEmpty(cavGroupedIDToParentedID) Then
        GetMapDataGroupedIDToParentedIDArray = cavGroupedIDToParentedID
        Exit Function
    End If
    
    GetMapDataGroupedIDToParentedIDArray = _
        fmodRangesFunctions.GetBlockAsArray( _
            Me.RequiredSourceSheet, _
            ciRNG_MAPSRC_ROW_SOURCE_INIT, _
            ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_GROUPEDID, , _
            ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_PARENTEDID)
    
    'GetMapDataGroupedIDToParentedIDArray = fmodArraysFunctions.DeleteDuplicatesNCol(GetMapDataGroupedIDToParentedIDArray)
    cavGroupedIDToParentedID = GetMapDataGroupedIDToParentedIDArray
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetMapDataGroupedIDToParentedIDArray", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Reads the GroupedID -> BackgroundType range (deduplicated, sorted).
'-- Prerequisites : SourceSheet
'-- Invoked       : Me>GetNewMapGroupedIDs, >IsWholeMapInGroup
'-- Returns       : the range as a Variant array
'----------------------------------------------------------
Public Function GetMapDataGroupedIDToBgdTypeArray() As Variant()

    On Error GoTo ErrH:

    If Not fmodArraysFunctions.IsArrayEmpty(cavGroupedIDToBgdType) Then
        GetMapDataGroupedIDToBgdTypeArray = cavGroupedIDToBgdType
        Exit Function
    End If

    GetMapDataGroupedIDToBgdTypeArray = _
        fmodRangesFunctions.GetBlockAsArray( _
            Me.RequiredSourceSheet, _
            ciRNG_MAPSRC_ROW_SOURCE_INIT, _
            ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_GROUPEDID, , _
            ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_BACKGROUNDTYPE)
    
    'GetMapDataGroupedIDToBgdTypeArray = fmodArraysFunctions.DeleteDuplicatesNCol(GetMapDataGroupedIDToBgdTypeArray)
    cavGroupedIDToBgdType = GetMapDataGroupedIDToBgdTypeArray
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetMapDataGroupedIDToBgdTypeArray", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : SourceIDs of the topmost-level sectors, backgrounds excluded.
'                   Groups are matched at the topmost level and inherited downwards
'-- Prerequisites : SourceSheet
'-- Invoked       : Me>GetNewMapGroupsBySourceID, >GetNewMapGroupSectorCounts
'-- Args          : none
'-- Returns       : 1-D array of SourceIDs (1-based)
'-- N.B           : explicit range bounds, never the auto-sized block : a sheet derived by deleting rows
'                   keeps the used range of the original, i.e. thousands of empty rows
'----------------------------------------------------------
Public Function GetMapDataTopLevelSourceIDsArray() As Variant

    On Error GoTo ErrH:

Dim avRaw           As Variant
Dim avOut()         As Variant
Dim sParentedID     As String
Dim i               As Long, n As Long
Const iParentedID   As Long = 1
Const iSOURCEID     As Long = 2
Const iBGTYPE       As Long = 9


    avRaw = fmodRangesFunctions.GetBlockAsArray( _
            Me.RequiredSourceSheet, _
            ciRNG_MAPSRC_ROW_SOURCE_INIT, _
            ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_PARENTEDID, , _
            ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_BACKGROUNDTYPE)

    ReDim avOut(1 To UBound(avRaw, 1) - LBound(avRaw, 1) + 1)
    For i = LBound(avRaw, 1) To UBound(avRaw, 1)
        sParentedID = Trim$(CStr(avRaw(i, iParentedID)))
        '-- sector rows only (empty BackgroundType) and topmost level only (no separator).
        '   Never compare SourceID to ParentedID here : a topmost-level ParentedID is padded ('$DE')
        '   while the SourceID is raw ('DE')
        If Len(sParentedID) > 0 _
           And Len(Trim$(CStr(avRaw(i, iBGTYPE)))) = 0 _
           And InStr(1, sParentedID, ThisWorkbook.PROJECTSTRINGSPLITTER) = 0 Then
            n = n + 1
            '-- SourceID : the raw code, which is what a groups-list matrix carries
            avOut(n) = Trim$(CStr(avRaw(i, iSOURCEID)))
        End If
    Next i

    If n = 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_PARENTEDIDUNRESOLVED, _
            "mxMapSourceSheet.GetMapDataTopLevelSourceIDsArray", _
            "No topmost-level sector in '" & Me.SourceSheetName & "' : the source cannot be grouped."

    ReDim Preserve avOut(1 To n)
    GetMapDataTopLevelSourceIDsArray = avOut

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetMapDataTopLevelSourceIDsArray", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : GroupID -> GroupLabel pairs of the sector rows. Background rows are
'                   skipped whatever their GroupID carries. Returns Empty when no sector row carries a group.
'-- Prerequisites : Me>RequiredSourceSheet resolves ; SetPaddedIDLength done - the GroupID comes
'                   back padded and the pad width is the source's own (all three callers set it :
'                   ufMapsInfos and ufMapChoice on every source click, mxMap>DrawMap before Init)
'-- Invoked       : Me>Get18nMatrixSheetArray, >GetNewMapSectorsGroupsArray ;
'                   mxSectorsGroups>InitStatic
'-- Returns       : (1..n, 1..2) array : padded GroupID, GroupLabel - or Empty
'----------------------------------------------------------
Public Function GetMapDataGroupsArray() As Variant

    On Error GoTo ErrH:

Dim avRaw       As Variant
Dim avOut()     As Variant
Dim i           As Long, n As Long
Const iColK     As Long = 1         'GroupID (col K) inside the raw K:N block
Const iColL     As Long = 2         'GroupLabel (col L)
Const iColN     As Long = 4         'BackgroundType (col N)

    avRaw = _
        fmodRangesFunctions.GetBlockAsArray( _
            Me.RequiredSourceSheet, _
            ciRNG_MAPSRC_ROW_SOURCE_INIT, _
            ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_GROUPID, , _
            ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_BACKGROUNDTYPE)

    For i = LBound(avRaw, 1) To UBound(avRaw, 1)
        If Len(Trim$(CStr(avRaw(i, iColK)))) > 0 And Len(Trim$(CStr(avRaw(i, iColN)))) = 0 Then n = n + 1
    Next i
    If n = 0 Then Exit Function

    ReDim avOut(1 To n, 1 To 2)
    n = 0
    For i = LBound(avRaw, 1) To UBound(avRaw, 1)
        If Len(Trim$(CStr(avRaw(i, iColK)))) > 0 And Len(Trim$(CStr(avRaw(i, iColN)))) = 0 Then
            n = n + 1
        '-- Padded here, once, for the three consumers. Idempotent : a code already at full width passes through untouched
            avOut(n, 1) = Me.MapIDsHandler.PadGroupID(CStr(avRaw(i, iColK)))
            avOut(n, 2) = avRaw(i, iColL)
        End If
    Next i

    GetMapDataGroupsArray = avOut

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetMapDataGroupsArray", Err.Description, Erl

End Function

'--------------------------
' Map source settings setters and getters methods
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Returns the source name / URL from the source settings block
'-- Prerequisites : SourceSheet
'-- Invoked       : Me>GetSettingsMapCreditSourceLabel, >GetSettingsMapCreditSourceUrl ;
'                   mxMap>DrawMap ; ufMapsInfos>coMapsTrvw_NodeSelected
'-- Returns       : the source name / URL
'----------------------------------------------------------
Public Function GetSettingsMapCreditSourceName() As String
    On Error GoTo ErrH:
    If Len(Me.SourceSheetName) = 0 Then
        If Not Me.Parent Is Nothing Then GetSettingsMapCreditSourceName = Me.Parent.SourceCredit
        Exit Function
    End If
    If fmodArraysFunctions.IsArrayEmpty(cavSettings) Then LoadMapSourceSettingsArray
    GetSettingsMapCreditSourceName = cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_SOURCE)
    Exit Function
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsMapCreditSourceName", Err.Description, Erl
End Function

'----------------------------------------------------------
'-- Purpose       : Writes the source credit to the source settings block, then reloads the settings cache.
'-- Prerequisites : SourceSheet
'-- Invoked       : ufAddNewMapSource>UserForm_QueryClose ; xdevMapshaper>BuildSourceFromGeoJson
'-- Args          : sSource - the source credit : "<source>|<URL>", or the bare source name
'----------------------------------------------------------
Public Sub SetSettingsMapCreditSourceName(ByVal sSource As String)
    On Error GoTo ErrH:
    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_SOURCE, ciRNG_MAPSRC_COL_DEFSTGS).Value2 = sSource
    LoadMapSourceSettingsArray
    Exit Sub
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsMapCreditSourceName", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : The source part of the credit field, split on the "<source>|<URL>" pattern
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMapsSourcesSearch>BuildSourcesIndex
'-- Returns       : the source name alone ; the whole field when no separator is present
'-- N.B           : tolerant by design : a bare name, without a separator, is answered as it is. The
'                   separator is PROJECTFIELDSPLITTER, the project's own
'----------------------------------------------------------
Public Function GetSettingsMapCreditSourceLabel() As String

    On Error GoTo ErrH:

Dim sRaw As String
Dim lSep As Long

    sRaw = Me.GetSettingsMapCreditSourceName
    lSep = InStr(sRaw, ThisWorkbook.PROJECTFIELDSPLITTER)
    If lSep = 0 Then
        GetSettingsMapCreditSourceLabel = Trim$(sRaw)
    Else
        GetSettingsMapCreditSourceLabel = Trim$(Left$(sRaw, lSep - 1))
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsMapCreditSourceLabel", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The URL part of the credit field, "" when none is declared
'-- Prerequisites : SourceSheet
'-- Invoked       : none yet - meant for ufMapsInfos (info panel, later a clickable link)
'-- Returns       : everything after the first separator, trimmed
'-- N.B           : everything after the first separator, not "the second segment" : a field that
'                   grows a third pattern one day keeps answering something usable here
'----------------------------------------------------------
Public Function GetSettingsMapCreditSourceUrl() As String

    On Error GoTo ErrH:

Dim sRaw As String
Dim lSep As Long

    sRaw = Me.GetSettingsMapCreditSourceName
    lSep = InStr(sRaw, ThisWorkbook.PROJECTFIELDSPLITTER)
    If lSep > 0 Then GetSettingsMapCreditSourceUrl = Trim$(Mid$(sRaw, lSep + 1))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsMapCreditSourceUrl", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Returns the license text from the source settings block
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMap>DrawMap ; ufMapsInfos>coMapsTrvw_NodeSelected
'-- Returns       : the licence line
'----------------------------------------------------------
Public Function GetSettingsMapCreditLicence() As String
    On Error GoTo ErrH:
    If Len(Me.SourceSheetName) = 0 Then
        If Not Me.Parent Is Nothing Then GetSettingsMapCreditLicence = Me.Parent.Licence
        Exit Function
    End If
    If fmodArraysFunctions.IsArrayEmpty(cavSettings) Then LoadMapSourceSettingsArray
    GetSettingsMapCreditLicence = Localize("LICENCE", peOBJ_MAPSRC_TXTTYPE_METADATATEXT, cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_MAPLICENCE))
    Exit Function
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsMapCreditLicence", Err.Description, Erl
End Function

'----------------------------------------------------------
'-- Purpose       : Writes the license line to the source settings block, then reloads the settings cache.
'-- Prerequisites : SourceSheet
'-- Invoked       : ufAddNewMapSource>UserForm_QueryClose ; xdevMapshaper>BuildSourceFromGeoJson
'-- Args          : sLicence - the license line to store
'----------------------------------------------------------
Public Sub SetSettingsMapCreditLicence(ByVal sLicence As String)
    On Error GoTo ErrH:
    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_MAPLICENCE, ciRNG_MAPSRC_COL_DEFSTGS).Value2 = sLicence
    LoadMapSourceSettingsArray
    Exit Sub
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsMapCreditLicence", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Returns the attribution text from the source settings block
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMap>DrawMap
'-- Returns       : the attribution / credit line
'----------------------------------------------------------
Public Function GetSettingsMapCreditAttribution() As String
    
    On Error GoTo ErrH:

    If Len(Me.SourceSheetName) = 0 Then
        If Not Me.Parent Is Nothing Then GetSettingsMapCreditAttribution = Me.Parent.Attribution
        Exit Function
    End If
    
    If fmodArraysFunctions.IsArrayEmpty(cavSettings) Then LoadMapSourceSettingsArray
    GetSettingsMapCreditAttribution = cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_MAPATTRIBUTION)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsMapCreditAttribution", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Writes the attribution / credit line to the source settings block, then reloads the settings cache.
'-- Prerequisites : SourceSheet
'-- Invoked       : ufAddNewMapSource>UserForm_QueryClose ; xdevMapshaper>BuildSourceFromGeoJson
'-- Args          : sAttrib - the attribution / credit line to store
'----------------------------------------------------------
Public Sub SetSettingsMapCreditAttribution(ByVal sAttrib As String)

    On Error GoTo ErrH:

    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_MAPATTRIBUTION, ciRNG_MAPSRC_COL_DEFSTGS).Value2 = sAttrib
    LoadMapSourceSettingsArray

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsMapCreditAttribution", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Returns the source adding to the add-in date from the source settings block
'-- Prerequisites : SourceSheet
'-- Invoked       : Me>FinalizeMapSource ; mxMap>DrawMap ; xdevMapshaper>BuildSourceFromGeoJson
'-- Returns       : the source adding to the add-in date
'----------------------------------------------------------
Public Function GetSettingsMapAddInAddingDate() As String
    On Error GoTo ErrH:
    If fmodArraysFunctions.IsArrayEmpty(cavSettings) Then LoadMapSourceSettingsArray
    GetSettingsMapAddInAddingDate = _
        fmodRangesFunctions.CellValueAsText(cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_MAPADDINADDINGDATE))
    Exit Function
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsMapAddInAddingDate", Err.Description, Erl
End Function

'----------------------------------------------------------
'-- Purpose       : Writes source adding date to the source settings block, then reloads the settings cache.
'-- Prerequisites : SourceSheet
'-- Invoked       : Me>FinalizeMapSource ; xdevMapshaper>BuildSourceFromGeoJson
'-- Args          : sDate - source adding date to store
'----------------------------------------------------------
Public Sub SetSettingsMapAddInAddingDate(ByVal sDate As String)
    On Error GoTo ErrH:
    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_MAPADDINADDINGDATE, ciRNG_MAPSRC_COL_DEFSTGS).Value2 = sDate
    LoadMapSourceSettingsArray
    Exit Sub
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsMapAddInAddingDate", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Returns the source last-modified in add-in date from the source settings block
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMap>DrawMap
'-- Returns       : the source last-modified in add-in date
'----------------------------------------------------------
Public Function GetSettingsMapCreditSourceLastModifiedInAddIn() As String
    
    On Error GoTo ErrH:
    
    If Len(Me.SourceSheetName) = 0 Then
        If Not Me.Parent Is Nothing Then GetSettingsMapCreditSourceLastModifiedInAddIn = Me.Parent.LastModified
        Exit Function
    End If
    
    If fmodArraysFunctions.IsArrayEmpty(cavSettings) Then LoadMapSourceSettingsArray
    
    GetSettingsMapCreditSourceLastModifiedInAddIn = _
        fmodRangesFunctions.CellValueAsText(cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_MAPADDINLASTMODIFIED))
    
    Exit Function
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsMapCreditSourceLastModifiedInAddIn", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Writes the source last modification in add-in date to the source settings block, then reloads the settings cache.
'-- Prerequisites : SourceSheet
'-- Invoked       : Me>FinalizeMapSource ; xdevMapshaper>BuildSourceFromGeoJson
'-- Args          : sDate - source last modification in add-in date
'----------------------------------------------------------
Public Sub SetSettingsMapCreditSourceLastModifiedInAddIn(ByVal sDate As String)
    
    On Error GoTo ErrH:
    
    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_MAPADDINLASTMODIFIED, ciRNG_MAPSRC_COL_DEFSTGS).Value2 = sDate
    
    LoadMapSourceSettingsArray
    
    Exit Sub
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsMapCreditSourceLastModifiedInAddIn", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Returns the source last-modified date from the source settings block
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMap>DrawMap ; ufMapsInfos>coMapsTrvw_NodeSelected
'-- Returns       : the source last-modified date
'----------------------------------------------------------
Public Function GetSettingsMapCreditSourceLastModified() As String
    
    On Error GoTo ErrH:
    
    If Len(Me.SourceSheetName) = 0 Then
        If Not Me.Parent Is Nothing Then GetSettingsMapCreditSourceLastModified = Me.Parent.SourceLastModified
        Exit Function
    End If

    If fmodArraysFunctions.IsArrayEmpty(cavSettings) Then LoadMapSourceSettingsArray
    GetSettingsMapCreditSourceLastModified = _
        fmodRangesFunctions.CellValueAsText(cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_MAPSOURCELASTUPDATED))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsMapCreditSourceLastModified", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Writes the source data vintage - the date of the provider's data - to the source
'                   settings block, then reloads the settings cache.
'-- Prerequisites : SourceSheet
'-- Invoked       : ufAddNewMapSource>UserForm_QueryClose ; xdevMapshaper>BuildSourceFromGeoJson
'-- Args          : sLastMod - the vintage : a year (yyyy) or an ISO date (yyyy-mm-dd), the formats
'                   the creation form enforces ; empty clears it
'----------------------------------------------------------
Public Sub SetSettingsMapCreditSourceLastModified(ByVal sLastMod As String)
    On Error GoTo ErrH:
    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_MAPSOURCELASTUPDATED, ciRNG_MAPSRC_COL_DEFSTGS).Value2 = sLastMod
    LoadMapSourceSettingsArray
    Exit Sub
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsMapCreditSourceLastModified", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Returns the map label (localized) from the source settings block
'                   (lazy-loaded via LoadMapSourceSettingsArray).
'-- Prerequisites : SourceSheet
'-- Invoked       : 7 procedures in 6 modules : mxMapsTranslationAuthoring (2), mxMap (1),
'                   mxMapBackupSheet (1), mxMapsSourcesSearch (1), ufMapChoice (1), ufMapsInfos (1)
'-- Returns       : the map label (localized)
'----------------------------------------------------------
Public Function GetSettingsMapLabel() As String
    
    On Error GoTo ErrH:

    If fmodArraysFunctions.IsArrayEmpty(cavSettings) Then LoadMapSourceSettingsArray
    GetSettingsMapLabel = Localize("LABEL", peOBJ_MAPSRC_TXTTYPE_METADATATEXT, _
                                        cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_MAPLABEL))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsMapLabel", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Writes the map label to the source settings block,
'                   then reloads the settings cache.
'-- Prerequisites : SourceSheet
'-- Invoked       : ufAddNewMapSource>UserForm_QueryClose ; xdevMapshaper>BuildSourcesFromArgSheet
'-- Args          : sMpLbl - the map label to store
'----------------------------------------------------------
Public Sub SetSettingsMapLabel(ByVal sMpLbl As String)
    
    On Error GoTo ErrH:

    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_MAPLABEL, ciRNG_MAPSRC_COL_DEFSTGS).Value2 = sMpLbl
    LoadMapSourceSettingsArray
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsMapLabel", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Returns the source's native language from the source settings block
'                   (lazy-loaded via LoadMapSourceSettingsArray).
'-- Prerequisites : SourceSheet
'-- Invoked       : Me>GetLevelTitle, >GetSectorLabel ; mxMap>DrawMap ;
'                   mxMapBackupSheet>LoadSettingsMapSourceSettings ; mxMapLabels>Build ;
'                   mxMapsLocalizer>GetSourceAvailableLanguages ;
'                   mxMapsTranslationAuthoring>CreateTranslationMatrix ;
'                   ufAddNewGroupsMatrix>CmbBox_SrcSlct_Change
'-- Returns       : the source's native language
'----------------------------------------------------------
Public Function GetSettingsMapLanguage() As String
    
    On Error GoTo ErrH:

    If fmodArraysFunctions.IsArrayEmpty(cavSettings) Then LoadMapSourceSettingsArray
    GetSettingsMapLanguage = cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_LANGUAGE)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsMapLanguage", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Writes the source's native language to the source settings block,
'                   then reloads the settings cache.
'-- Prerequisites : SourceSheet
'-- Invoked       : ufAddNewMapSource>UserForm_QueryClose ; xdevMapshaper>BuildSourcesFromArgSheet
'-- Args          : sMpLang - the source's native language to store
'----------------------------------------------------------
Public Sub SetSettingsMapLanguage(ByVal sMpLang As String)
    
    On Error GoTo ErrH:

    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_LANGUAGE, ciRNG_MAPSRC_COL_DEFSTGS).Value2 = sMpLang
    LoadMapSourceSettingsArray
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsMapLanguage", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Returns the static-groups flag from the source settings block
'                   (lazy-loaded via LoadMapSourceSettingsArray).
'-- Prerequisites : SourceSheet
'-- Invoked       : Me>ControlNewMapSourceSheet, >Get18nMatrixSheetArray ; mxMap>DrawMap ;
'                   mxMapBackupSheet>LoadSettingsMapSourceSettings ;
'                   ufMapChoice>CmbBox_MapChce_Change ; ufMapsInfos>coMapsTrvw_NodeSelected ;
'                   xdevSmokeTest>DrawMapHeadless
'-- Returns       : the static-groups flag
'----------------------------------------------------------
Public Function GetSettingsGroupsAreStatic() As Boolean

    On Error GoTo ErrH:

    If fmodArraysFunctions.IsArrayEmpty(cavSettings) Then LoadMapSourceSettingsArray
    GetSettingsGroupsAreStatic = cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_GROUPSARESTATIC)
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsGroupsAreStatic", Err.Description, Erl
    
End Function

'----------------------------------------------------------
'-- Purpose       : Writes the static-groups flag to the source settings block,
'                   then reloads the settings cache.
'-- Prerequisites : SourceSheet
'-- Invoked       : ufAddNewMapSource>UserForm_QueryClose ; xdevMapshaper>BuildSourcesFromArgSheet
'-- Args          : bGroupsStatic - the static-groups flag to store
'----------------------------------------------------------
Public Sub SetSettingsGroupsAreStatic(ByVal bGroupsStatic As Boolean)
    
    On Error GoTo ErrH:

    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_GROUPSARESTATIC, ciRNG_MAPSRC_COL_DEFSTGS).Value2 = bGroupsStatic
    LoadMapSourceSettingsArray
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsGroupsAreStatic", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Returns the default-background-needed flag from the source settings block
'-- Prerequisites : SourceSheet
'-- Invoked       : ufMapChoice>CmbBox_MapChce_Change
'-- Returns       : the default-background-needed flag
'----------------------------------------------------------
Public Function GetSettingsBackgroundDefaultNeeded() As Boolean

    On Error GoTo ErrH:

    If fmodArraysFunctions.IsArrayEmpty(cavSettings) Then LoadMapSourceSettingsArray
    GetSettingsBackgroundDefaultNeeded = cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_BACKGROUNDDEFAULTNEEDED)
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsBackgroundDefaultNeeded", Err.Description, Erl
    
End Function

'----------------------------------------------------------
'-- Purpose       : Writes the default-background-needed flag to the source settings block,
'                   then reloads the settings cache.
'-- Prerequisites : SourceSheet
'-- Invoked       : ufAddNewMapSource>UserForm_QueryClose ; xdevMapshaper>BuildSourceFromGeoJson
'-- Args          : bDefaultNeeded - the default-background-needed flag to store
'----------------------------------------------------------
Public Sub SetSettingsBackgroundDefaultNeeded(ByVal bDefaultNeeded As Boolean)
    
    On Error GoTo ErrH:

    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_BACKGROUNDDEFAULTNEEDED, ciRNG_MAPSRC_COL_DEFSTGS).Value2 = bDefaultNeeded
    LoadMapSourceSettingsArray
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsBackgroundDefaultNeeded", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Returns the default background type from the source settings block
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMapsSvgImport>ImportSvgToMapSource ; ufMapChoice>CmbBox_MapChce_Change
'-- Returns       : the default background drawing mode
'----------------------------------------------------------
Public Function GetSettingsBackgroundDefaultType() As Integer

    On Error GoTo ErrH:

    If fmodArraysFunctions.IsArrayEmpty(cavSettings) Then LoadMapSourceSettingsArray
    GetSettingsBackgroundDefaultType = cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_BACKGROUNDDEFAULTTYPE)
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsBackgroundDefaultType", Err.Description, Erl
    
End Function

'----------------------------------------------------------
'-- Purpose       : Writes the default background type to the source settings block,
'                   then reloads the settings cache.
'-- Prerequisites : SourceSheet
'-- Invoked       : ufAddNewMapSource>UserForm_QueryClose ; xdevMapshaper>BuildSourceFromGeoJson
'-- Args          : emxDefaultType - the default background drawing mode
'----------------------------------------------------------
Public Sub SetSettingsBackgroundDefaultType(ByVal emxDefaultType As peOBJ_MTYPES_BGSMODES)
    
    On Error GoTo ErrH:

    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_BACKGROUNDDEFAULTTYPE, ciRNG_MAPSRC_COL_DEFSTGS).Value2 = emxDefaultType
    LoadMapSourceSettingsArray
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsBackgroundDefaultType", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : the back-frame geometry (rectangle / ellipse) from the source settings
'-- Prerequisites : SourceSheet
'-- Invoked       : mxBackgroundShapes>DrawBackgroundComponent
'-- Returns       : a peOBJ_MTYPES_BGSFRAMEGEOMS value ; rectangle if the cell is empty
'                   (existing sources predate this setting)
'----------------------------------------------------------
Public Function GetSettingsBackFrameGeometry() As Integer

    On Error GoTo ErrH:

    If fmodArraysFunctions.IsArrayEmpty(cavSettings) Then LoadMapSourceSettingsArray
    GetSettingsBackFrameGeometry = _
        IIf(Val(cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_BACKFRAMEGEOMETRY)) = 0, _
            peOBJ_MTYPES_BGSFRAMEGEOM_RECTANGLE, _
            cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_BACKFRAMEGEOMETRY))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsBackFrameGeometry", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : writes the back-frame geometry to the source settings, then reloads the cache
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMapsSvgImport>ApplySvgGeoreferencing
'-- Args          : emxGeom - a peOBJ_MTYPES_BGSFRAMEGEOMS value
'----------------------------------------------------------
Public Sub SetSettingsBackFrameGeometry(ByVal emxGeom As peOBJ_MTYPES_BGSGEOMS)

    On Error GoTo ErrH:

    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_BACKFRAMEGEOMETRY, ciRNG_MAPSRC_COL_DEFSTGS).Value2 = emxGeom
    LoadMapSourceSettingsArray

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsBackFrameGeometry", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Returns the projection type label (localized) from the source settings block
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMap>DrawMap ; ufMapsInfos>coMapsTrvw_NodeSelected
'-- Returns       : the projection type label (localized)
'----------------------------------------------------------
Public Function GetSettingsProjectionType() As String
    
    On Error GoTo ErrH:
    
    If fmodArraysFunctions.IsArrayEmpty(cavSettings) Then LoadMapSourceSettingsArray
    
    GetSettingsProjectionType = cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_PROJECTIONTYPE)
    
    If Len(GetSettingsProjectionType) = 0 Then _
        GetSettingsProjectionType = ThisWorkbook.Maps.MapsProjections.GetLabel(Me.GetSettingsProjectionCode)
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsProjectionType", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Writes the projection type (localized label) to the source settings block, then reloads the cache.
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMapsSvgImport>ApplySvgGeoreferencing
'----------------------------------------------------------
Public Sub SetSettingsProjectionType(ByVal sType As String)

    On Error GoTo ErrH:
    
    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_PROJECTIONTYPE, ciRNG_MAPSRC_COL_DEFSTGS).Value2 = sType
    LoadMapSourceSettingsArray
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsProjectionType", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Returns the projection code from the source settings block
'-- Prerequisites : SourceSheet
'-- Invoked       : Me>GetSettingsProjectionType ; mxMap>DrawMap ;
'                   mxMapsSourcesSearch>BuildSourcesIndex
'-- Returns       : the projection code
'----------------------------------------------------------
Public Function GetSettingsProjectionCode() As peOBJ_MAPSRC_PJNTYPES

    On Error GoTo ErrH:

    If fmodArraysFunctions.IsArrayEmpty(cavSettings) Then LoadMapSourceSettingsArray
    GetSettingsProjectionCode = cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_PROJECTIONCODE)
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsProjectionCode", Err.Description, Erl
    
End Function

'----------------------------------------------------------
'-- Purpose       : Writes the projection code to the source settings block, then reloads the cache.
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMapsSvgImport>ApplySvgGeoreferencing
'----------------------------------------------------------
Public Sub SetSettingsProjectionCode(ByVal eCode As peOBJ_MAPSRC_PJNTYPES)
    On Error GoTo ErrH:
    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_PROJECTIONCODE, ciRNG_MAPSRC_COL_DEFSTGS).Value2 = eCode
    LoadMapSourceSettingsArray
    Exit Sub
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsProjectionCode", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Returns the projection info
'-- Prerequisites : SourceSheet
'-- Invoked       : mxBackgroundShapes>DrawBackFrame ; mxGeoCodedShapes>DrawGCShape ; mxMap>DrawMap
'-- Returns       : the projection info
'----------------------------------------------------------
Public Function GetSettingsProjectionInfo() As String
    On Error GoTo ErrH:
    If Len(Me.SourceSheetName) = 0 Then                 'source missing -> the value the map carries
        If Not Me.Parent Is Nothing Then GetSettingsProjectionInfo = Me.Parent.ProjectionInfo
        Exit Function
    End If
    If fmodArraysFunctions.IsArrayEmpty(cavSettings) Then LoadMapSourceSettingsArray
    GetSettingsProjectionInfo = cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_PROJECTIONINFO)
    Exit Function
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsProjectionInfo", Err.Description, Erl
End Function

'----------------------------------------------------------
'-- Purpose       : Writes the projection info - the compact proj4 and its mx-drawn-* annotations - to the
'                   source settings block, then reloads the cache
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMapsSvgImport>ApplySvgGeoreferencing
'-- Args          : info to write
'----------------------------------------------------------
Public Sub SetSettingsProjectionInfo(ByVal sInfo As String)
    
    On Error GoTo ErrH:
    
    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_PROJECTIONINFO, ciRNG_MAPSRC_COL_DEFSTGS).Value2 = sInfo
    LoadMapSourceSettingsArray
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsProjectionInfo", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Returns the geocoding-available flag from the source settings block
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMap>InitGCShapes ; mxMapsSourcesSearch>BuildSourcesIndex ;
'                   ufMapChoice>CmbBox_MapChce_Change ; ufMapsInfos>coMapsTrvw_NodeSelected
'-- Returns       : the geocoding-available flag
'----------------------------------------------------------
Public Function GetSettingsGeocodingIsAvailable() As Boolean

    On Error GoTo ErrH:

    If fmodArraysFunctions.IsArrayEmpty(cavSettings) Then LoadMapSourceSettingsArray
    GetSettingsGeocodingIsAvailable = cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_GEOCODINGAVAILABLE)
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsGeocodingIsAvailable", Err.Description, Erl
    
End Function

'----------------------------------------------------------
'-- Purpose       : Writes the geocoding-available flag to the source settings block, then reloads the cache
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMapsSvgImport>ApplySvgGeoreferencing, >ImportSvgInteractive
'----------------------------------------------------------
Public Sub SetSettingsGeocodingIsAvailable(ByVal bAvailable As Boolean)
    On Error GoTo ErrH:
    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_GEOCODINGAVAILABLE, ciRNG_MAPSRC_COL_DEFSTGS).Value2 = bAvailable
    LoadMapSourceSettingsArray
    Exit Sub
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsGeocodingIsAvailable", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Returns the north geocoding bound (latitude) from the source settings block
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMap>InitGCShapes
'-- Returns       : the north geocoding bound (latitude)
'----------------------------------------------------------
Public Function GetSettingsGeocodingNorth() As Double

    On Error GoTo ErrH:

    If fmodArraysFunctions.IsArrayEmpty(cavSettings) Then LoadMapSourceSettingsArray
    GetSettingsGeocodingNorth = cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_NORTHLATITUDE)
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsGeocodingNorth", Err.Description, Erl
    
End Function

'----------------------------------------------------------
'-- Purpose       : Writes the north geocoding bound (latitude) to the source settings block, then reloads the cache
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMapsSvgImport>ApplySvgGeoreferencing
'----------------------------------------------------------
Public Sub SetSettingsGeocodingNorth(ByVal dblLat As Double)
    On Error GoTo ErrH:
    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_NORTHLATITUDE, ciRNG_MAPSRC_COL_DEFSTGS).Value2 = dblLat
    LoadMapSourceSettingsArray
    Exit Sub
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsGeocodingNorth", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Returns the south geocoding bound (latitude) from the source settings block
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMap>InitGCShapes
'-- Returns       : the south geocoding bound (latitude)
'----------------------------------------------------------
Public Function GetSettingsGeocodingSouth() As Double

    On Error GoTo ErrH:

    If fmodArraysFunctions.IsArrayEmpty(cavSettings) Then LoadMapSourceSettingsArray
    GetSettingsGeocodingSouth = cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_SOUTHLATITUDE)
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsGeocodingSouth", Err.Description, Erl
    
End Function

'----------------------------------------------------------
'-- Purpose       : Writes the south geocoding bound (latitude) to the source settings block, then reloads the cache
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMapsSvgImport>ApplySvgGeoreferencing
'----------------------------------------------------------
Public Sub SetSettingsGeocodingSouth(ByVal dblLat As Double)
    On Error GoTo ErrH:
    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_SOUTHLATITUDE, ciRNG_MAPSRC_COL_DEFSTGS).Value2 = dblLat
    LoadMapSourceSettingsArray
    Exit Sub
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsGeocodingSouth", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Returns the east geocoding bound (longitude) from the source settings block
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMap>InitGCShapes
'-- Returns       : the east geocoding bound (longitude)
'----------------------------------------------------------
Public Function GetSettingsGeocodingEast() As Double

    On Error GoTo ErrH:

    If fmodArraysFunctions.IsArrayEmpty(cavSettings) Then LoadMapSourceSettingsArray
    GetSettingsGeocodingEast = cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_EASTLONGITUDE)
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsGeocodingEast", Err.Description, Erl
    
End Function

'----------------------------------------------------------
'-- Purpose       : Writes the east geocoding bound (longitude) to the source settings block, then reloads the cache
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMapsSvgImport>ApplySvgGeoreferencing
'----------------------------------------------------------
Public Sub SetSettingsGeocodingEast(ByVal dblLong As Double)
    On Error GoTo ErrH:
    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_EASTLONGITUDE, ciRNG_MAPSRC_COL_DEFSTGS).Value2 = dblLong
    LoadMapSourceSettingsArray
    Exit Sub
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsGeocodingEast", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Returns the west geocoding bound (longitude) from the source settings block
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMap>InitGCShapes
'-- Returns       : the west geocoding bound (longitude)
'----------------------------------------------------------
Public Function GetSettingsGeocodingWest() As Double

    On Error GoTo ErrH:

    If fmodArraysFunctions.IsArrayEmpty(cavSettings) Then LoadMapSourceSettingsArray
    GetSettingsGeocodingWest = cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_WESTLONGITUDE)
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsGeocodingWest", Err.Description, Erl
    
End Function

'----------------------------------------------------------
'-- Purpose       : Writes the west geocoding bound (longitude) to the source settings block, then reloads the cache
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMapsSvgImport>ApplySvgGeoreferencing
'----------------------------------------------------------
Public Sub SetSettingsGeocodingWest(ByVal dblLong As Double)
    On Error GoTo ErrH:
    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_WESTLONGITUDE, ciRNG_MAPSRC_COL_DEFSTGS).Value2 = dblLong
    LoadMapSourceSettingsArray
    Exit Sub
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsGeocodingWest", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Returns the default paper format from the source settings block
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMapBackupSheet>LoadSettingsMapLayout ; mxMapLayout>InitMapLayout
'-- Returns       : the default paper format
'----------------------------------------------------------
Public Function GetSettingsDefaultPaperFormat() As Integer

    On Error GoTo ErrH:

    If fmodArraysFunctions.IsArrayEmpty(cavSettings) Then LoadMapSourceSettingsArray
    GetSettingsDefaultPaperFormat = cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_PAPERFORMATDEFAULT)
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsDefaultPaperFormat", Err.Description, Erl
    
End Function

'----------------------------------------------------------
'-- Purpose       : Writes the default paper format to the source settings block, then reloads the settings cache.
'-- Prerequisites : SourceSheet
'-- Invoked       : ufAddNewMapSource>UserForm_QueryClose ; xdevMapshaper>BuildSourcesFromArgSheet
'-- Args          : exPFormat - the default paper format to store
'----------------------------------------------------------
Public Sub SetSettingsDefaultPaperFormat(ByVal exPFormat As XlPaperSize)
    
    On Error GoTo ErrH:

    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_PAPERFORMATDEFAULT, ciRNG_MAPSRC_COL_DEFSTGS).Value2 = exPFormat
    LoadMapSourceSettingsArray
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsDefaultPaperFormat", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Returns the default page orientation from the source settings block
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMapBackupSheet>LoadSettingsMapLayout ; mxMapLayout>InitMapLayout
'-- Returns       : the default page orientation
'----------------------------------------------------------
Public Function GetSettingsDefaultOrientation() As Integer

    On Error GoTo ErrH:

    If fmodArraysFunctions.IsArrayEmpty(cavSettings) Then LoadMapSourceSettingsArray
    GetSettingsDefaultOrientation = cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_ORIENTATIONDEFAULT)
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsDefaultOrientation", Err.Description, Erl
    
End Function

'----------------------------------------------------------
'-- Purpose       : Writes the default page orientation to the source settings block,
'                   then reloads the settings cache.
'-- Prerequisites : SourceSheet
'-- Invoked       : ufAddNewMapSource>UserForm_QueryClose ; xdevMapshaper>BuildSourcesFromArgSheet
'-- Args          : exPOrientation - the default page orientation to store
'----------------------------------------------------------
Public Sub SetSettingsDefaultPaperOrientation(ByVal exPOrientation As XlPageOrientation)
    
    On Error GoTo ErrH:

    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_ORIENTATIONDEFAULT, ciRNG_MAPSRC_COL_DEFSTGS).Value2 = exPOrientation
    LoadMapSourceSettingsArray
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsDefaultPaperOrientation", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Returns the source description (localized) from the source settings block
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMap>DrawMap ; ufMapsInfos>coMapsTrvw_NodeSelected
'-- Returns       : the source description (localized)
'----------------------------------------------------------
Public Function GetSettingsMapDescription() As String

    On Error GoTo ErrH:

    If Len(Me.SourceSheetName) = 0 Then
        If Not Me.Parent Is Nothing Then GetSettingsMapDescription = Me.Parent.Description
        Exit Function
    End If

    If fmodArraysFunctions.IsArrayEmpty(cavSettings) Then LoadMapSourceSettingsArray
    GetSettingsMapDescription = Localize("DESCRIPTION", peOBJ_MAPSRC_TXTTYPE_METADATATEXT, _
                                        cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_MAPDESCRIPTION))
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsMapDescription", Err.Description, Erl
    
End Function

'----------------------------------------------------------
'-- Purpose       : Writes the source description to the source settings block, then reloads the
'                   settings cache
'-- Prerequisites : SourceSheet
'-- Invoked       : ufAddNewMapSource>UserForm_QueryClose
'-- Args          : sDescription - the description, in the source's native language
'-- N.B           : the native text, like the label : its translations live in the matrix, and are
'                   resolved at read time (GetSettingsMapDescription)
'----------------------------------------------------------
Public Sub SetSettingsMapDescription(ByVal sDescription As String)

    On Error GoTo ErrH:

    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_MAPDESCRIPTION, ciRNG_MAPSRC_COL_DEFSTGS).Value2 = sDescription
    LoadMapSourceSettingsArray

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsMapDescription", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Returns the available-for-drawing flag from the source settings block
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMapsSourcesSearch>BuildSourcesIndex ;
'                   ufMapsInfos>RefreshSourceInfosAndTreeView, >UserForm_QueryClose
'-- Returns       : the available-for-drawing flag
'----------------------------------------------------------
Public Function GetSettingsIsAvailableForDrawing() As Boolean

    On Error GoTo ErrH:

    If fmodArraysFunctions.IsArrayEmpty(cavSettings) Then LoadMapSourceSettingsArray
    GetSettingsIsAvailableForDrawing = cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_ISAVAILABLEFORDRAWING)
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsIsAvailableForDrawing", Err.Description, Erl
    
End Function

'----------------------------------------------------------
'-- Purpose       : Writes the available-for-drawing flag to the source settings block,
'                   then reloads the settings cache.
'-- Prerequisites : SourceSheet
'-- Invoked       : ufMapsInfos>UserForm_QueryClose
'-- Args          : bIsAvailabelForDrawing - the available-for-drawing flag to store
'----------------------------------------------------------
Public Sub SetSettingsIsAvailableForDrawing(ByVal bIsAvailabelForDrawing As Boolean)

    On Error GoTo ErrH:
    
    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_ISAVAILABLEFORDRAWING, ciRNG_MAPSRC_COL_DEFSTGS).Value2 = bIsAvailabelForDrawing
    LoadMapSourceSettingsArray
        
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsIsAvailableForDrawing", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Returns the companion MapT codename stored in the settings block (empty = none).
'-- Prerequisites : SourceSheet
'-- Invoked       : Me>MapTranslationSheetCodeName ; mxMapsTranslationAuthoring (5 procedures) ;
'                   xdevMapshaper>BuildTranslationMatrixForImportedSource
'-- Returns       : the MapT codename, or ""
'----------------------------------------------------------
Public Function GetSettingsMapTranslationShtCodeName() As String
    On Error GoTo ErrH:
    If Len(Me.SourceSheetName) = 0 Then                 'source missing -> the value the map carries
        If Not Me.Parent Is Nothing Then GetSettingsMapTranslationShtCodeName = Me.Parent.TranslationSheetCodeName
        Exit Function
    End If
    GetSettingsMapTranslationShtCodeName = _
        CStr(Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_TRANSLATIONSHEET, ciRNG_MAPSRC_COL_DEFSTGS).Value2)
    Exit Function
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsMapTranslationShtCodeName", Err.Description, Erl
End Function

'----------------------------------------------------------
'-- Purpose       : Sets the companion MapT codename in the settings block
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMapsTranslationAuthoring>CreateTranslationMatrix, >DeriveTranslationMatrix,
'                   >DiscardTranslationMatrix
'-- Args          : sCode - the MapT codename to store
'----------------------------------------------------------
Public Sub SetSettingsMapTranslationShtCodeName(ByVal sCode As String)
    
    On Error GoTo ErrH:
    
    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_TRANSLATIONSHEET, ciRNG_MAPSRC_COL_DEFSTGS).Value2 = sCode
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsMapTranslationShtCodeName", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Returns the source's taxonomy node ID from the source settingsblock (lazy-loaded via LoadMapSourceSettingsArray)
'-- Prerequisites : SourceSheet
'-- Invoked       : Me>GetLevelTitle ; mxMapsSourcesSearch>BuildSourcesIndex
'-- Returns       : the taxonomy node ID (materialized path, "|" separated) ;
'                   empty string if the source is not tagged
'----------------------------------------------------------
Public Function GetSettingsMapTaxonomyID() As String

    On Error GoTo ErrH:

    If fmodArraysFunctions.IsArrayEmpty(cavSettings) Then LoadMapSourceSettingsArray
    GetSettingsMapTaxonomyID = CStr(cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_TAXONOMYID))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsMapTaxonomyID", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Writes the source's taxonomy node ID to the source settings block, then reloads the settings cache
'-- Prerequisites : SourceSheet ; sTaxonomyID is a node of the Maps_Taxonomy sheet
'-- Invoked       : ufAddNewMapSource>UserForm_QueryClose ; xdevMapshaper>BuildSourcesFromArgSheet
'-- Args          : sTaxonomyID - the taxonomy node ID (materialized path, "|" separated)
'----------------------------------------------------------
Public Sub SetSettingsMapTaxonomyID(ByVal sTaxonomyID As String)
    
    On Error GoTo ErrH:

    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_TAXONOMYID, ciRNG_MAPSRC_COL_DEFSTGS).Value2 = sTaxonomyID
    LoadMapSourceSettingsArray
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsMapTaxonomyID", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Raw level-to-code-space declaration of the source, from the settings
'                   block (lazy-loaded via LoadMapSourceSettingsArray).
'                   Format : "<level>=<code space>" pairs, PROJECTFIELDSPLITTER between
'                   pairs - e.g. "1=ISO-3166-1-A3|2=EU-NUTS-2024-L1"
'-- Prerequisites : SourceSheet
'-- Invoked       : Me>ControlNewMapSourceSheet, >LevelCodeSpacesDictionary ;
'                   mxMapsLocalizer>GetSourceAvailableLanguages ; mxMapsSourcesSearch>BuildSourcesIndex ;
'                   xdevProjectObjectsTests>xdevProbeDetectCodeSpaces
'-- Returns       : the raw declaration ; empty when the source declares nothing : such a source matches
'                   no groups list
'----------------------------------------------------------
Public Function GetSettingsLevelCodeSpaces() As String

    On Error GoTo ErrH:

    If fmodArraysFunctions.IsArrayEmpty(cavSettings) Then LoadMapSourceSettingsArray
    GetSettingsLevelCodeSpaces = Trim$(CStr(cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_LEVELCODESPACES)))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsLevelCodeSpaces", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Writes the level-to-code-space declaration, then reloads the cache
'-- Prerequisites : SourceSheet
'-- Invoked       : ufSourceCodeSpaces>UserForm_QueryClose ; xdevMapshaper>BuildSourceFromGeoJson
'-- Args          : sCodeSpaces - the declaration, e.g. "1=ISO-3166-1-A3|2=MX-FR-REG-WIKI"
'----------------------------------------------------------
Public Sub SetSettingsLevelCodeSpaces(ByVal sCodeSpaces As String)

    On Error GoTo ErrH:

    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_LEVELCODESPACES, _
                                 ciRNG_MAPSRC_COL_DEFSTGS).Value2 = sCodeSpaces
    LoadMapSourceSettingsArray

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsLevelCodeSpaces", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The levels the source actually holds, as "1|2|3" - stamped at import
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMapsSourcesSearch>BuildSourcesIndex
'-- Returns       : the raw list ; empty on a source that carries no such stamp
'-- N.B           : read from the rows at stamping time, never from the code-space declaration : a source
'                   may hold levels it never declared
'----------------------------------------------------------
Public Function GetSettingsSourceLevels() As String

    On Error GoTo ErrH:

    If fmodArraysFunctions.IsArrayEmpty(cavSettings) Then LoadMapSourceSettingsArray
    GetSettingsSourceLevels = Trim$(CStr(cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_SOURCELEVELS)))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsSourceLevels", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Writes the levels inventory, then reloads the cache
'-- Prerequisites : SourceSheet
'-- Invoked       : Me>WriteSourceInventory
'-- Args          : sLevels - the list, e.g. "1|2|3"
'----------------------------------------------------------
Public Sub SetSettingsSourceLevels(ByVal sLevels As String)

    On Error GoTo ErrH:

    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_SOURCELEVELS, _
                                 ciRNG_MAPSRC_COL_DEFSTGS).Value2 = sLevels
    LoadMapSourceSettingsArray

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsSourceLevels", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Number of distinct sectors of the source, backgrounds excluded - stamped at import
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMapsSourcesSearch>BuildSourcesIndex
'-- Returns       : the count ; 0 on a source stamped before this field existed
'-- N.B           : distinct ParentedIDs, not rows : a multi-polygon sector spans several coordinate rows
'----------------------------------------------------------
Public Function GetSettingsSectorsCount() As Long

    On Error GoTo ErrH:

    If fmodArraysFunctions.IsArrayEmpty(cavSettings) Then LoadMapSourceSettingsArray
    GetSettingsSectorsCount = Val(CStr(cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_SECTORSCOUNT)))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsSectorsCount", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Writes the sectors count, then reloads the cache
'-- Prerequisites : SourceSheet
'-- Invoked       : Me>WriteSourceInventory
'-- Args          : lCount - the number of distinct sectors
'----------------------------------------------------------
Public Sub SetSettingsSectorsCount(ByVal lCount As Long)

    On Error GoTo ErrH:

    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_SECTORSCOUNT, _
                                 ciRNG_MAPSRC_COL_DEFSTGS).Value2 = lCount
    LoadMapSourceSettingsArray

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsSectorsCount", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Pad width of the source - its longest raw SourceID - stamped at import
'-- Prerequisites : SourceSheet
'-- Invoked       : Me>SetPaddedIDLengthFromSettings ; mxMapsTaxonomyCoverage>BuildSourcesGroups
'-- Returns       : the width
'-- N.B           : a source answering 0 has not been through the authoring chain. The caller raises
'                   rather than deriving it, which would take a full column scan and a scratch mxMap
'----------------------------------------------------------
Public Function GetSettingsPaddedIDLength() As Long

    On Error GoTo ErrH:

    If fmodArraysFunctions.IsArrayEmpty(cavSettings) Then LoadMapSourceSettingsArray
    GetSettingsPaddedIDLength = Val(CStr(cavSettings(ceARR_MAPSRC_ROW_DEFSTGS_PADDEDIDLENGTH)))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsPaddedIDLength", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Writes the pad width, then reloads the cache
'-- Prerequisites : SourceSheet
'-- Invoked       : Me>WriteSourceInventory
'-- Args          : lWidth - the width, i.e. Me.PaddedIDLength
'----------------------------------------------------------
Public Sub SetSettingsPaddedIDLength(ByVal lWidth As Long)

    On Error GoTo ErrH:

    Me.RequiredSourceSheet.Cells(ceARR_MAPSRC_ROW_DEFSTGS_PADDEDIDLENGTH, _
                                 ciRNG_MAPSRC_COL_DEFSTGS).Value2 = lWidth
    LoadMapSourceSettingsArray

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SetSettingsPaddedIDLength", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Code space declared for one sector level, normalized upper case.
'-- Prerequisites : SourceSheet
'-- Invoked       : 11 procedures in 7 modules : Me (5), mxMapsGroupsListSheet (1),
'                   mxMapsSourcesSearch (1), mxMapsTaxonomyCoverage (1), ufAddNewGroupsMatrix (1),
'                   ufMapChoice (1), xdevProjectObjectsTests (1)
'-- Args          : iLvl - the sector level (1 = topmost)
'-- Returns       : the code space token, or empty when this level declares none
'-- N.B           : the declaration is read and checked by LevelCodeSpacesDictionary : a malformed one
'                   raises, an empty one answers empty
'----------------------------------------------------------
Public Function GetSettingsCodeSpaceOfLevel(ByVal iLvl As Integer) As String

    On Error GoTo ErrH:

Dim dctLevels As gpcDictionary

    Set dctLevels = LevelCodeSpacesDictionary()
    If dctLevels.Exists(CStr(iLvl)) Then GetSettingsCodeSpaceOfLevel = CStr(dctLevels.Item(CStr(iLvl)))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsCodeSpaceOfLevel", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Every code space the source declares, whatever its level, each once
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMapsSourcesSearch>BuildSourcesIndex
'-- Args          : none
'-- Returns       : a Collection of code space tokens, upper case, in declaration order ; empty when
'                   the source declares nothing
'-- N.B           : what the catalogue searches on : a map of Europe drawn from NUTS 0 to NUTS 3 codes
'                   Bulgarian districts at its level 4, and must be found by them
'----------------------------------------------------------
Public Function GetSettingsDeclaredCodeSpaces() As Collection

    On Error GoTo ErrH:

Dim dctLevels   As gpcDictionary
Dim dctSeen     As gpcDictionary
Dim vLevel      As Variant
Dim sSpace      As String

    Set GetSettingsDeclaredCodeSpaces = New Collection
    Set dctSeen = New gpcDictionary
    Set dctLevels = LevelCodeSpacesDictionary()

    For Each vLevel In dctLevels.Keys
        sSpace = CStr(dctLevels.Item(vLevel))
        If Len(sSpace) > 0 Then
            If Not dctSeen.Exists(sSpace) Then
                dctSeen.Add sSpace, vbNullString
                GetSettingsDeclaredCodeSpaces.Add sSpace
            End If
        End If
    Next vLevel

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSettingsDeclaredCodeSpaces", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The level-to-code-space declaration, read and checked : level -> its code space,
'                   normalized upper case
'-- Prerequisites : SourceSheet
'-- Invoked       : Me>GetSettingsCodeSpaceOfLevel, >GetSettingsDeclaredCodeSpaces
'-- Args          : none
'-- Returns       : a gpcDictionary keyed by the level as text ("1", "2"...), in declaration order ;
'                   empty when the source declares nothing. Shared : the callers read it, never write it
'-- N.B           : the only reader of the declaration's grammar. An empty declaration is legitimate, and
'                   matches no groups list ; one that cannot be read is a data fault, and raises. Every
'                   pair is checked, whichever level is asked ; a level declared twice keeps its first
'                   space
'-- N.B           : the dictionary is kept with the declaration it was read from, and served again while
'                   the declaration is the same, as a label table asks for it at every sector. The cache
'                   checks itself on its content : the places that reset the settings (Erase cavSettings)
'                   need not know about it. A malformed declaration is never kept
'----------------------------------------------------------
Private Function LevelCodeSpacesDictionary() As gpcDictionary

    On Error GoTo ErrH:

Dim dctLevels   As gpcDictionary
Dim asPairs()   As String
Dim asPair()    As String
Dim sRaw        As String
Dim sLevel      As String
Dim i           As Long

    sRaw = Me.GetSettingsLevelCodeSpaces

'---- the declaration has not changed since the last reading : the same dictionary
    If Not cdctLevelCodeSpaces Is Nothing Then
        If StrComp(sRaw, csLevelCodeSpacesRaw, vbBinaryCompare) = 0 Then
            Set LevelCodeSpacesDictionary = cdctLevelCodeSpaces
            Exit Function
        End If
    End If

'---- read and checked, then kept with the declaration it comes from
    Set dctLevels = New gpcDictionary
    If Len(sRaw) > 0 Then                       'undeclared : matches nothing, never an error
        asPairs = Split(sRaw, ThisWorkbook.PROJECTFIELDSPLITTER)
        For i = LBound(asPairs) To UBound(asPairs)
            If Len(Trim$(asPairs(i))) > 0 Then
                asPair = Split(asPairs(i), ThisWorkbook.PROJECTPAIRSPLITTER)
                If UBound(asPair) <> 1 Then _
                    Err.Raise peERR_ERRHDL_CODENBR_CODESPACEMALFORMED, _
                        "mxMapSourceSheet.LevelCodeSpacesDictionary", _
                        "Malformed code-space declaration in '" & Me.SourceSheetName & "' : '" & _
                        asPairs(i) & "' (expected <level>" & ThisWorkbook.PROJECTPAIRSPLITTER & "<code space>)."
                If Not IsNumeric(Trim$(asPair(0))) Then _
                    Err.Raise peERR_ERRHDL_CODENBR_CODESPACEMALFORMED, _
                        "mxMapSourceSheet.LevelCodeSpacesDictionary", _
                        "Non-numeric level in the code-space declaration of '" & _
                        Me.SourceSheetName & "' : '" & asPairs(i) & "'."
                sLevel = CStr(CInt(Trim$(asPair(0))))
                If Not dctLevels.Exists(sLevel) Then dctLevels.Add sLevel, UCase$(Trim$(asPair(1)))
            End If
        Next i
    End If

    Set cdctLevelCodeSpaces = dctLevels
    csLevelCodeSpacesRaw = sRaw
    Set LevelCodeSpacesDictionary = dctLevels

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.LevelCodeSpacesDictionary", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Loads and transposes the source settings block into the cavSettings cache
'-- Prerequisites : SourceSheet
'-- Invoked       : 69 procedures in 7 modules : Me (60), mxMapsGroupsListSheet (3),
'                   xdevProjectObjectsTests (2), mxMap (1), mxMapBackupSheet (1), mxMapsSourcesSearch (1),
'                   ufAddNewGroupsMatrix (1)
'----------------------------------------------------------
Public Sub LoadMapSourceSettingsArray()

    On Error GoTo ErrH:

    cavSettings = _
        fmodRangesFunctions.GetBlockAsArray( _
            Me.RequiredSourceSheet, _
            ceARR_MAPSRC_ROW_DEFSTGS_SOURCE, _
            ciRNG_MAPSRC_COL_DEFSTGS, _
            ceARR_MAPSRC_ROW_DEFSTGS_LASTROW, _
            ciRNG_MAPSRC_COL_DEFSTGS)
    
    cavSettings = fmodArraysFunctions.GetColumnAsFlatArray(cavSettings)

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.LoadMapSourceSettingsArray", Err.Description, Erl

End Sub

'--------------------------
' Source creation & validation methods
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Initializes Map>SourceSectors
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMap>DrawMap ; mxMaps>LoadMap
'-- Args          : none
'----------------------------------------------------------
Public Sub InitSourceSectors()

    On Error GoTo ErrH:

Dim mxSct           As mxSector
Dim avMapSource()   As Variant
Dim i               As Long

    If Me.SourceSheet Is Nothing Then Exit Sub

'---- Loads coordinates array
    With Me.RequiredSourceSheet
        If .AutoFilterMode Then .AutoFilter.ShowAllData
    End With
    avMapSource = _
        fmodRangesFunctions.GetBlockAsArray( _
            Me.RequiredSourceSheet, ciRNG_MAPSRC_ROW_SOURCE_INIT - 1, ciRNG_MAPSRC_COL_SOURCE_INIT)
    
'---- Populates SourceSectors
    For i = LBound(avMapSource, 1) + 1 To UBound(avMapSource, 1)
        If Me.Parent.SourceSectors Is Nothing Then Set Me.Parent.SourceSectors = New mxSectors
        If avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_BACKGROUNDTYPE) = vbNullString Then 'skips backgroundshapes
            If Me.Parent.SourceSectors.Exists(avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_PARENTEDID)) = True Then
                ' Ignores ParentedIDs duplicated on MapSource
            Else
                Set mxSct = Me.Parent.SourceSectors.Add(avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_PARENTEDID))
                With mxSct
                    .SourceGroupedID = avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_GROUPEDID)
                    .GroupedID = avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_GROUPEDID)
                    .GroupID = avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_GROUPID)
                    .ParentedID = avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_PARENTEDID)
                    .SourceID = avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_SOURCEID)
                    .ParentSectorParentedID = avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_PARENTSECTORPARENTEDID)
                    .Level = Me.MapIDsHandler.GetLvlFromGroupedIDLength(.GroupedID)
                    
                    .LongLabel = avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_LONGLABEL)
                    .ShortLabel = avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_SHORTLABEL)
                    .LevelLabel = avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_SECTTYPELBL)
                    
                    .LonLatRefPoint = avMapSource(i, ceARR_MAPSRC_COL_SECTONMAP_LONLATREFPOINT)
                    .Bbox = avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_BBOX)
                                        
                End With
            End If
        End If
    Next i
            
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.InitSourceSectors", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Initializes Map>SourceBackgroundShapes
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMap>DrawMap ; mxMaps>LoadMap
'-- Args          : none
'----------------------------------------------------------
Public Sub InitSourceBackgroundShapes()

    On Error GoTo ErrH:

Dim mxBgrdShp       As mxSector
Dim avMapSource()   As Variant
Dim i               As Long

    If Me.SourceSheet Is Nothing Then Exit Sub

'---- Loads coordinates array
    With Me.RequiredSourceSheet
        If .AutoFilterMode Then .AutoFilter.ShowAllData
    End With
    avMapSource = _
        fmodRangesFunctions.GetBlockAsArray( _
            Me.RequiredSourceSheet, ciRNG_MAPSRC_ROW_SOURCE_INIT - 1, ciRNG_MAPSRC_COL_SOURCE_INIT)
    
'---- Populates SourceBackgroundShapes
    For i = LBound(avMapSource, 1) + 1 To UBound(avMapSource, 1)
        If Me.Parent.SourceBackgroundShapes Is Nothing Then Set Me.Parent.SourceBackgroundShapes = New mxSectors
        If avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_BACKGROUNDTYPE) <> vbNullString Then 'N.B: skips all sectors
            If Me.Parent.SourceBackgroundShapes.Exists(avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_PARENTEDID)) = True Then
                'N.B: Ignores ParentedIDs duplicated on MapSource
            Else
                Set mxBgrdShp = Me.Parent.SourceBackgroundShapes.Add(avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_PARENTEDID))
                With mxBgrdShp
                    Set .ParentMap = Me.Parent
                    .SourceGroupedID = avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_GROUPEDID)
                    .GroupedID = avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_GROUPEDID)
                    .GroupID = avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_GROUPID)
                    .ParentedID = avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_PARENTEDID)
                    .SourceID = avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_SOURCEID)
                    .ParentSectorParentedID = avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_PARENTSECTORPARENTEDID)
                    .Level = Me.MapIDsHandler.GetLvlFromGroupedIDLength(.GroupedID)
                    
                    .LongLabel = avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_LONGLABEL)
                    .ShortLabel = avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_SHORTLABEL)
                    .LevelLabel = avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_SECTTYPELBL)
                    
                    If (.GroupID = vbNullString Or .GroupID = Me.MapIDsHandler.GetIDDefaultGroupID) Then _
                      .GroupedID = Me.MapIDsHandler.GetIDBackgroundGroupID & ThisWorkbook.PROJECTSTRINGSPLITTER & .ParentedID
                
                End With
            End If
        End If
    Next i
            
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.InitSourceBackgroundShapes", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Reports, on the raw ID columns (SourceID G, ParentID H, GroupID K), the three
'                   faults WriteDerivedIDs refuses to derive from : a ParentID that names no sector,
'                   a SourceID under two different parents, a GroupID wider than the pad
'-- Prerequisites : Me>SetPaddedIDLength done
'-- Invoked       : Me>ControlNewMapSourceSheet
'-- Args          : none
'-- Returns       : a Collection of localized report lines, empty when the derivation may run ;
'                   capped at clMAX_CONTROL_ERRORS lines
'-- N.B           : the twin of the guards of WriteDerivedIDs : same columns, same rows, same lookup, same
'                   tests. Those guards stay : once this pass came back empty, a raise there is a bug
'-- N.B           : one line per faulty sector, not per row : a sector spans one row per chunk of its
'                   coordinates
'----------------------------------------------------------
Private Function RawIDsFindings() As Collection

    On Error GoTo ErrH:

Dim oSh             As Worksheet
Dim cFindings       As Collection
Dim dctParentBySrc  As gpcDictionary, dctReported As gpcDictionary
Dim avSrc           As Variant, avPar As Variant, avGrp As Variant
Dim sSrc            As String, sPar As String, sGrp As String
Dim lFirst          As Long, lLast As Long, lPad As Long, i As Long
Dim cG              As Long, ch As Long, cK As Long

    Set cFindings = New Collection
    Set RawIDsFindings = cFindings

    Set oSh = Me.RequiredSourceSheet
    lPad = Me.PaddedIDLength
    cG = ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_SOURCEID
    ch = ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_PARENTSECTORPARENTEDID
    cK = ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_GROUPID

    lFirst = ciRNG_MAPSRC_ROW_SOURCE_INIT
    lLast = SourceDataLastRow(oSh)
    If lLast < lFirst Then Exit Function

    avSrc = fmodRangesFunctions.GetBlockAsArray(oSh, lFirst, cG, lLast, cG, True)
    avPar = fmodRangesFunctions.GetBlockAsArray(oSh, lFirst, ch, lLast, ch, True)
    avGrp = fmodRangesFunctions.GetBlockAsArray(oSh, lFirst, cK, lLast, cK, True)

    Set dctParentBySrc = New gpcDictionary
    Set dctReported = New gpcDictionary

'---- every SourceID and its parent : the flat lookup WriteDerivedIDs climbs the chain through. A
'     SourceID met again under another parent would make every ParentedID derived through it wrong
    For i = 1 To UBound(avSrc, 1)
        sSrc = CStr(avSrc(i, 1))
        If Len(sSrc) > 0 Then
            sPar = CStr(avPar(i, 1))
            If Not dctParentBySrc.Exists(sSrc) Then
                dctParentBySrc.Add sSrc, sPar
            ElseIf CStr(dctParentBySrc(sSrc)) <> sPar And Not dctReported.Exists("P|" & sSrc) Then
                dctReported.Add "P|" & sSrc, Empty
                cFindings.Add GetText("UFM_UFPRGSBR_MSG_TEXT_SOURCEIDTWOPARENTS") & " " & sSrc & _
                              " : " & CStr(dctParentBySrc(sSrc)) & " / " & sPar
                If ControlErrorCapReached(cFindings.Count) Then Exit Function
            End If
        End If
    Next i

'---- the parents that name no sector, and the GroupIDs wider than the pad
    For i = 1 To UBound(avSrc, 1)
        sSrc = CStr(avSrc(i, 1))
        If Len(sSrc) > 0 Then
            sPar = CStr(avPar(i, 1))
            If Len(sPar) > 0 Then
                If Not dctParentBySrc.Exists(sPar) And Not dctReported.Exists("O|" & sSrc) Then
                    dctReported.Add "O|" & sSrc, Empty
                    cFindings.Add GetText("UFM_UFPRGSBR_MSG_TEXT_PARENTIDNOTFOUND") & " " & sSrc & " : " & sPar
                    If ControlErrorCapReached(cFindings.Count) Then Exit Function
                End If
            End If
            sGrp = CStr(avGrp(i, 1))
            If Len(sGrp) > lPad And Not dctReported.Exists("G|" & sSrc) Then
                dctReported.Add "G|" & sSrc, Empty
                cFindings.Add GetText("UFM_UFPRGSBR_MSG_TEXT_GROUPIDTOOWIDE") & " " & sSrc & " : " & sGrp
                If ControlErrorCapReached(cFindings.Count) Then Exit Function
            End If
        End If
    Next i

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.RawIDsFindings", Err.Description, Erl

End Function


'----------------------------------------------------------
'-- Purpose       : The code space the source's codes fall into once written in upper case, when they
'                   fall into none as they stand : "fr" is in no list of the reference, "FR" is
'-- Prerequisites : the derived IDs are written (WriteDerivedIDs) : the levels come from the ParentedIDs
'-- Invoked       : Me>ControlNewMapSourceSheet
'-- Args          : none
'-- Returns       : the best space detected in upper case for the first level that finds none as it
'                   stands ; "" when no code holds a lower-case letter, when no level gains a space, or
'                   when upper case would merge two distinct codes
'-- N.B           : no list of the reference holds a lower-case code, and the lookups are binary
'                   (mxMapsCodeListsSheet>DetectCodeSpaces, check 18) : making them case-blind would only
'                   move the refusal to check 18. Two codes differing by case alone would become one
'                   sector in upper case : nothing is offered then
'----------------------------------------------------------
Private Function UpperCaseCodeSpace() As String

    On Error GoTo ErrH:

Dim avLevels    As Variant, avSectors As Variant
Dim avAsIs      As Variant, avUpper As Variant
Dim acAsIs()    As Collection, acUpper() As Collection
Dim dctUpper    As gpcDictionary
Dim sCode       As String
Dim bLower      As Boolean
Dim iRow        As Long, i As Long

    avLevels = Me.GetSourceLevels
    If Not IsArray(avLevels) Then Exit Function

'---- the codes of every level, as they stand and in upper case ; a merge forbids the offer
    ReDim acAsIs(1 To UBound(avLevels, 1))
    ReDim acUpper(1 To UBound(avLevels, 1))
    Set dctUpper = New gpcDictionary
    For iRow = 1 To UBound(avLevels, 1)
        Set acAsIs(iRow) = New Collection
        Set acUpper(iRow) = New Collection
        avSectors = Me.GetSourceSectorsAtLevel(CInt(avLevels(iRow, 1)))
        If IsArray(avSectors) Then
            For i = LBound(avSectors, 1) To UBound(avSectors, 1)
                sCode = CStr(avSectors(i, 1))
                If StrComp(sCode, UCase$(sCode), vbBinaryCompare) <> 0 Then bLower = True
                If dctUpper.Exists(UCase$(sCode)) Then
                    If StrComp(CStr(dctUpper(UCase$(sCode))), sCode, vbBinaryCompare) <> 0 Then Exit Function
                Else
                    dctUpper.Add UCase$(sCode), sCode
                End If
                acAsIs(iRow).Add sCode
                acUpper(iRow).Add UCase$(sCode)
            Next i
        End If
    Next iRow
    If Not bLower Then Exit Function

'---- the first level that finds no space as it stands, and one in upper case
    For iRow = 1 To UBound(avLevels, 1)
        If acAsIs(iRow).Count > 0 Then
            avAsIs = ThisWorkbook.Maps.MapsCodeListsSheet.DetectCodeSpaces(acAsIs(iRow))
            If Not IsArray(avAsIs) Then
                avUpper = ThisWorkbook.Maps.MapsCodeListsSheet.DetectCodeSpaces(acUpper(iRow))
                If IsArray(avUpper) Then
                    UpperCaseCodeSpace = CStr(avUpper(1, peFCT_CDLIST_DETECTION_COL_SPACE))
                    Exit Function
                End If
            End If
        End If
    Next iRow

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.UpperCaseCodeSpace", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Writes the raw codes - SourceID (G) and ParentID (H) - in upper case, on the source
'                   being authored
'-- Prerequisites : Me>UpperCaseCodeSpace answered a space and the user accepted ; the caller derives the
'                   IDs again right after (WriteDerivedIDs), columns E and F being built from G and H
'-- Invoked       : Me>ControlNewMapSourceSheet
'-- Args          : none
'-- N.B           : only the cells that change are written, each formatted as text first : Range.Value
'                   parses what it receives, and a code like "1e5" would come back as the number 100000.
'                   The labels (I, J) are left alone
'----------------------------------------------------------
Private Sub UpperCaseSourceCodes()

    On Error GoTo ErrH:

Dim oSh         As Worksheet
Dim avCodes     As Variant
Dim vColumn     As Variant
Dim sValue      As String
Dim lFirst      As Long, lLast As Long, lCol As Long, i As Long

    Set oSh = Me.RequiredSourceSheet
    lFirst = ciRNG_MAPSRC_ROW_SOURCE_INIT
    lLast = SourceDataLastRow(oSh)
    If lLast < lFirst Then Exit Sub

    For Each vColumn In Array(ceARR_MAPSRC_COL_SRCDATA_SOURCEID, ceARR_MAPSRC_COL_SRCDATA_PARENTSECTORPARENTEDID)
        lCol = ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + vColumn
        avCodes = fmodRangesFunctions.GetBlockAsArray(oSh, lFirst, lCol, lLast, lCol, True)
        For i = 1 To UBound(avCodes, 1)
            sValue = CStr(avCodes(i, 1))
            If StrComp(sValue, UCase$(sValue), vbBinaryCompare) <> 0 Then
                With oSh.Cells(lFirst + i - 1, lCol)
                    .NumberFormat = "@"
                    .Value2 = UCase$(sValue)
                End With
            End If
        Next i
    Next vColumn

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.UpperCaseSourceCodes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Controls that a map source sheet is correctly filled : the raw IDs first
'                   (Me>RawIDsFindings), as nothing can be derived from broken ones ; then the derived IDs
'                   are written and checks 1 to 18 run, except 9 and 10, which the raw pass covers
'-- Prerequisites : Me>MapIDsHandler, >GetSettingsGroupsAreStatic
'-- Invoked       : mmodCustomRibbon>RCbControlMapSource ; xdevMapshaper>BuildSourcesFromArgSheet
'-- Args          : none
'-- Returns       : False if one of the controls fails, True otherwise
'----------------------------------------------------------
Public Function ControlNewMapSourceSheet() As Boolean

    On Error GoTo ErrH:

Dim oSrcSht             As Worksheet
Dim dctTmp1             As gpcDictionary
Dim dctTmp2             As gpcDictionary
Dim dctSeenCodes        As gpcDictionary
Dim gpcTbl              As gpcTable
Dim cRawFindings        As Collection
Dim v                   As Variant
Dim sColumnKey          As String
Dim sExpectedPrefix     As String
Dim sUnknownSpaces      As String
Dim sCode               As String
Dim sUpperSpace         As String
Dim lEndRow             As Long, lNonBlanksCount As Long, i As Long
Dim lLocalErrorCount    As Long
Dim iLevelCount         As Long, iLevelCount2 As Long
Dim lLevel              As Long, lCodeLength As Long
Dim lRetiredCount       As Long, lHeaderMessage As Long
Dim iControlCount       As Integer, iControlsTotalCount As Integer
Dim bCodesOutOfSpace    As Boolean
Dim bErrorRaised        As Boolean, bErrorInControlRaised As Boolean
Dim bAskCodeSpaces      As Boolean

Dim asLevelSpace(peLevel1 To peLevel4)  As String
Dim alLengthMin(peLevel1 To peLevel4)   As Long
Dim alLengthMax(peLevel1 To peLevel4)   As Long
Dim abLevelListed(peLevel1 To peLevel4) As Boolean

    
'---- Initializations
    Me.IsSourceInVisibleWorkbook = True
    '-- Pins the authoring source
    '   ActiveSheet is the controlled source, and its codename holds for the whole authoring session (Control, Test, Import)
    Me.AuthoringSourceCodeName = ActiveSheet.CodeName
    Set oSrcSht = Me.RequiredSourceSheet
    '-- Sets count of controls
    If Me.GetSettingsGroupsAreStatic Then
        iControlsTotalCount = 17 'see checks numerotation below : check 0, the table load, then checks 2 to 18 but 9 and 10
    Else
        iControlsTotalCount = 15 'check 16 runs on static groups only
    End If
    iControlCount = 0
    '-- Sets IDs lengths
    Me.SetPaddedIDLength

'---- 0/ Checks the raw IDs before deriving : WriteDerivedIDs raises on a parent that names no sector, a
'     SourceID under two parents and a GroupID wider than the pad. This pass reports them (checks 9 and
'     10), and the control stops here when it finds any : nothing below can run on such data
    Set cRawFindings = RawIDsFindings()
    If cRawFindings.Count > 0 Then
        With ufProgressBar
            .SetUfAppearanceOnLoading
            .Show vbModeless
            .UpdateProgressBar 0
            .AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_TESTINGRAWIDS")
            lHeaderMessage = .MessageCount
            For Each v In cRawFindings
                .AddMessage CStr(v)
            Next v
            .FormatMessage lHeaderMessage, False, vbRed
            .UpdateProgressBar 1        'the control is over : the bar says so, and accepts its X
        End With
        Me.DataTableChecked = False
        MsgBox GetText("PJT_EDTMXSHT_MSG_TEXT_NEWMAPSRCERRORS"), vbExclamation, GetText("PJT_EDTMXSHT_MSG_TITL_NEWMAPSRCERRORS")
        Exit Function
    End If

    WriteDerivedIDs
    WriteSourceInventory

'---- The code spaces, asked when the source declares none : the interactive path creates
'     a source before any level exists, so its levels are first known here, right after the inventory.
'     Closing the prompt without declaring goes on - the source then pairs with no groups list - and the
'     prompt comes back at the next control. The scripted import never gets here undeclared : its arg row is refused before mapshaper
    If Len(Me.GetSettingsLevelCodeSpaces) = 0 Then
        If IsArray(Me.GetSourceLevels) Then
            bAskCodeSpaces = True
            '-- codes in lower case that the reference knows in upper case ("fr" / "FR") :
            '   offered before the question of the spaces. Yes rewrites G and H and
            '   derives E and F again ; No keeps the codes and declares no space -
            '   in lower case, check 18 would refuse every code of any space offered
            sUpperSpace = UpperCaseCodeSpace()
            If Len(sUpperSpace) > 0 Then
                If MsgBox(GetText("MBX_USRWARNG_MSG_TEXT_CODESUPPERCASE") & vbCrLf & _
                          ThisWorkbook.Maps.MapsCodeSpacesSheet.GetCodeSpaceLabel(sUpperSpace) & " (" & sUpperSpace & ")" & _
                          vbCrLf & vbCrLf & GetText("MBX_USRWARNG_MSG_TEXT_CODESUPPERCASEASK"), _
                          vbQuestion + vbYesNo, GetText("MBX_USRWARNG_MSG_TITL_CODESUPPERCASE")) = vbYes Then
                    UpperCaseSourceCodes
                    WriteDerivedIDs
                Else
                    bAskCodeSpaces = False
                End If
            End If
            If bAskCodeSpaces Then
                Load ufSourceCodeSpaces
                Set ufSourceCodeSpaces.MapSourceSheet = Me
                ufSourceCodeSpaces.Show
            End If
        End If
    End If

'---- 1/ Checks if GroupedID column has no voids
    lEndRow = oSrcSht.Cells(ciRNG_MAPSRC_ROW_SOURCE_INIT, ciRNG_MAPSRC_COL_SOURCE_INIT).End(xlDown).Row
    lNonBlanksCount = oSrcSht.Columns(ciRNG_MAPSRC_COL_SOURCE_INIT).Rows.Count - _
        Application.WorksheetFunction.CountBlank(oSrcSht.Columns(ciRNG_MAPSRC_COL_SOURCE_INIT))
    If lEndRow <> lNonBlanksCount Then
        MsgBox GetText("PJT_EDTMXSHT_MSG_TEXT_NOBLANKSINGROUPEDID"), _
          vbCritical, GetText("PJT_EDTMXSHT_MSG_TITL_NOBLANKSINGROUPEDID")
        ControlNewMapSourceSheet = False
        Exit Function
    End If
    
    
'---- Loads ufProgressBar
    With ufProgressBar
        .SetUfAppearanceOnLoading
        .Show vbModeless
        .UpdateProgressBar 0
    End With
    
    
'---- 0/ passed - see above : said in the report, as every other check
    iControlCount = iControlCount + 1
    With ufProgressBar
        .AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_TESTINGRAWIDS")
        .FormatMessage .MessageCount, True, vbGreen
        .UpdateProgressBar iControlCount / iControlsTotalCount
    End With


'---- Initializes gpcTbl. Can not generate error unless GroupedID column contains blanks, what is impossible at the stage of procedure
    iControlCount = iControlCount + 1
    With ufProgressBar
        .AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_LOADINGDATATABLE")
        Set gpcTbl = Me.GetMapDataSectorsTable
        gpcTbl.Sort
        .FormatMessage .MessageCount, True, vbGreen
        .UpdateProgressBar iControlCount / iControlsTotalCount
    End With


'---- 2/ Checks if other columns have no voids
 
    lLocalErrorCount = 0
    bErrorInControlRaised = False
    iControlCount = iControlCount + 1
    ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_TESTINGFORBLANKS")
'---- the header row is captured, never recomputed, in every control that colors a verdict : AddMessage
'     stops counting past its display cap (clMSGS_MAX), so MessageCount minus the local error count would
'     name another row, or none, and FormatMessage raises on a row that is not there
    lHeaderMessage = ufProgressBar.MessageCount
    Dim avTmp() As Variant
    avTmp = Array(ceARR_MAPSRC_COL_SRCDATA_PARENTEDID, _
                   ceARR_MAPSRC_COL_SRCDATA_SOURCEID, _
                   ceARR_MAPSRC_COL_SRCDATA_SHORTLABEL, _
                   ceARR_MAPSRC_COL_SRCDATA_LONGLABEL, _
                   ceARR_MAPSRC_COL_SRCDATA_SECTTYPELBL, _
                   ceARR_MAPSRC_COL_SRCDATA_COORD)
    
    If Me.GetSettingsGroupsAreStatic Then
        ReDim Preserve avTmp(LBound(avTmp) To UBound(avTmp) + 2)
        avTmp(UBound(avTmp) - 1) = ceARR_MAPSRC_COL_SRCDATA_GROUPID
        avTmp(UBound(avTmp)) = ceARR_MAPSRC_COL_SRCDATA_GROUPLBL
        
    Else
        With oSrcSht.Range( _
                oSrcSht.Cells(ciRNG_MAPSRC_ROW_SOURCE_INIT, ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_GROUPID), _
                oSrcSht.Cells(lEndRow, ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_GROUPLBL))
            If Application.WorksheetFunction.CountBlank(.Cells) < .Cells.Count Then
                ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_GROUPIDLABELNONVOID")
                lLocalErrorCount = lLocalErrorCount + 1
                bErrorRaised = True
                bErrorInControlRaised = True
            End If
        End With
    End If
    
    For Each v In avTmp
        lNonBlanksCount = oSrcSht.Columns(v + ciRNG_MAPSRC_COL_SOURCE_INIT - 1).Rows.Count - _
            Application.WorksheetFunction.CountBlank(oSrcSht.Columns(v + ciRNG_MAPSRC_COL_SOURCE_INIT - 1))
            If lEndRow <> lNonBlanksCount Then
            ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_COLUMNMUSTBECOMPLETE") _
                & oSrcSht.Cells(ciRNG_MAPSRC_ROW_SOURCE_INIT - 1, v + ciRNG_MAPSRC_COL_SOURCE_INIT - 1)
            lLocalErrorCount = lLocalErrorCount + 1
            bErrorRaised = True
            bErrorInControlRaised = True
            If ControlErrorCapReached(lLocalErrorCount) Then Exit For
        End If
    Next

    With ufProgressBar
        If bErrorInControlRaised = False Then
            .FormatMessage lHeaderMessage, True, vbGreen
        Else
            .FormatMessage lHeaderMessage, False, vbRed
        End If
        .UpdateProgressBar iControlCount / iControlsTotalCount
    End With


'---- 3/ Checks if SourceIDs have the appropriate length (peIDS_SCTSHP_IDLNGTH_SOURCE_MIN to _MAX, bounds included)
    lLocalErrorCount = 0
    bErrorInControlRaised = False
    iControlCount = iControlCount + 1
    ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_TESTINGSOURCEIDLENGTH")
    lHeaderMessage = ufProgressBar.MessageCount
    
    sColumnKey = ceARR_MAPSRC_COL_SRCDATA_SOURCEID
    For i = 1 To gpcTbl.GetList(sColumnKey).Count
        v = gpcTbl.GetList(sColumnKey).GetByIndex(i)
        If Len(v) < peIDS_SCTSHP_IDLNGTH_SOURCE_MIN Or Len(v) > peIDS_SCTSHP_IDLNGTH_SOURCE_MAX Then
            ufProgressBar.AddMessage _
                GetText("UFM_UFPRGSBR_MSG_TEXT_INCORRECTSOURCEIDLENGTH") & gpcTbl.GetList(ceARR_MAPSRC_COL_SRCDATA_GROUPEDID).GetByIndex(i)
            lLocalErrorCount = lLocalErrorCount + 1
            bErrorRaised = True
            bErrorInControlRaised = True
            If ControlErrorCapReached(lLocalErrorCount) Then Exit For
        End If
    Next i

    With ufProgressBar
        If bErrorInControlRaised = False Then
            .FormatMessage lHeaderMessage, True, vbGreen
        Else
            .FormatMessage lHeaderMessage, False, vbRed
        End If
        .UpdateProgressBar iControlCount / iControlsTotalCount
    End With


'---- 4/ Checks if ParentIDs have the appropriate length & if each child has a parent
    lLocalErrorCount = 0
    bErrorInControlRaised = False
    iControlCount = iControlCount + 1
    ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_TESTINGPARENTIDLENGTH")
    lHeaderMessage = ufProgressBar.MessageCount
    
    sColumnKey = ceARR_MAPSRC_COL_SRCDATA_PARENTSECTORPARENTEDID
    For i = 1 To gpcTbl.GetList(sColumnKey).Count
        v = gpcTbl.GetList(sColumnKey).GetByIndex(i)
        If IsEmpty(v) Then
            If Len(gpcTbl.GetList(ceARR_MAPSRC_COL_SRCDATA_PARENTEDID).GetByIndex(i)) = Me.PaddedIDLength Then
            'Nothing
            Else
                ufProgressBar.AddMessage _
                    GetText("UFM_UFPRGSBR_MSG_TEXT_PARENTIDMUSTNOTBEVOID") & gpcTbl.GetList(ceARR_MAPSRC_COL_SRCDATA_GROUPEDID).GetByIndex(i)
                lLocalErrorCount = lLocalErrorCount + 1
                bErrorRaised = True
                bErrorInControlRaised = True
                If ControlErrorCapReached(lLocalErrorCount) Then Exit For
            End If
        ElseIf Len(v) < peIDS_SCTSHP_IDLNGTH_SOURCE_MIN Or Len(v) > peIDS_SCTSHP_IDLNGTH_SOURCE_MAX Then   'column H = raw parent ID
            ufProgressBar.AddMessage _
                GetText("UFM_UFPRGSBR_MSG_TEXT_INCORRECTPARENTIDLENGTH") & gpcTbl.GetList(ceARR_MAPSRC_COL_SRCDATA_GROUPEDID).GetByIndex(i)
            lLocalErrorCount = lLocalErrorCount + 1
            bErrorRaised = True
            bErrorInControlRaised = True
            If ControlErrorCapReached(lLocalErrorCount) Then Exit For
        End If
    Next i
  
    With ufProgressBar
        If bErrorInControlRaised = False Then
            .FormatMessage lHeaderMessage, True, vbGreen
        Else
            .FormatMessage lHeaderMessage, False, vbRed
        End If
        .UpdateProgressBar iControlCount / iControlsTotalCount
    End With


'---- 5/ Checks if ParentedIDs have the appropriate length
    lLocalErrorCount = 0
    bErrorInControlRaised = False
    iControlCount = iControlCount + 1
    ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_TESTINGPARENTEDIDLENGTH")
    lHeaderMessage = ufProgressBar.MessageCount
    
    sColumnKey = ceARR_MAPSRC_COL_SRCDATA_PARENTEDID
    For i = 1 To gpcTbl.GetList(sColumnKey).Count
        v = gpcTbl.GetList(sColumnKey).GetByIndex(i)
        If Len(v) > Me.MapIDsHandler.GetParentedIDMaxLength Or ((Len(v) - Me.PaddedIDLength) Mod (Me.PaddedIDLength + 1)) <> 0 Then
            ufProgressBar.AddMessage _
                GetText("UFM_UFPRGSBR_MSG_TEXT_INCORRECTPARENTEDIDLENGTH") & gpcTbl.GetList(ceARR_MAPSRC_COL_SRCDATA_GROUPEDID).GetByIndex(i)
            lLocalErrorCount = lLocalErrorCount + 1
            bErrorRaised = True
            bErrorInControlRaised = True
            If ControlErrorCapReached(lLocalErrorCount) Then Exit For
        End If
    Next i

    With ufProgressBar
        If bErrorInControlRaised = False Then
            .FormatMessage lHeaderMessage, True, vbGreen
        Else
            .FormatMessage lHeaderMessage, False, vbRed
        End If
        .UpdateProgressBar iControlCount / iControlsTotalCount
    End With


'---- 6/ Checks if GroupIDs have the appropriate length
    lLocalErrorCount = 0
    bErrorInControlRaised = False
    iControlCount = iControlCount + 1
    ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_TESTINGGROUPIDLENGTH")
    lHeaderMessage = ufProgressBar.MessageCount
    
    sColumnKey = ceARR_MAPSRC_COL_SRCDATA_GROUPID
    If Me.GetSettingsGroupsAreStatic Then
    '-- column K holds a raw group code, which WriteDerivedIDs left-pads to the group prefix width : the test
    '   is a ceiling, not an equality. Only an over-long code is a fault : PadGroupID leaves it untouched by
    '   contract, and the positional split of the GroupedID would then read the wrong characters. An empty
    '   code is reported by control 2/
        For i = 1 To gpcTbl.GetList(sColumnKey).Count
            v = gpcTbl.GetList(sColumnKey).GetByIndex(i)
            If Len(v) > Me.MapIDsHandler.GetGroupIDLength Then
                ufProgressBar.AddMessage _
                    GetText("UFM_UFPRGSBR_MSG_TEXT_INCORRECTGROUPIDLENGTH") & gpcTbl.GetList(ceARR_MAPSRC_COL_SRCDATA_GROUPEDID).GetByIndex(i)
                lLocalErrorCount = lLocalErrorCount + 1
                bErrorRaised = True
                bErrorInControlRaised = True
                If ControlErrorCapReached(lLocalErrorCount) Then Exit For
            End If
        Next i
    Else
        If gpcTbl.GetList(sColumnKey).Count <> 0 Then
            For i = 1 To gpcTbl.GetList(sColumnKey).Count
                v = gpcTbl.GetList(sColumnKey).GetByIndex(i)
                If v <> vbNullString Then
                    ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_GROUPIDNONVOID")
                    lLocalErrorCount = lLocalErrorCount + 1
                    bErrorRaised = True
                    bErrorInControlRaised = True
                    If ControlErrorCapReached(lLocalErrorCount) Then Exit For
                    Exit For
                End If
            Next
        End If
    End If

    With ufProgressBar
        If bErrorInControlRaised = False Then
            .FormatMessage lHeaderMessage, True, vbGreen
        Else
            .FormatMessage lHeaderMessage, False, vbRed
        End If
        .UpdateProgressBar iControlCount / iControlsTotalCount
    End With


'---- 7/ Checks if ParentIDs, SourceIDs and ParentedIDs are coherent
    lLocalErrorCount = 0
    bErrorInControlRaised = False
    iControlCount = iControlCount + 1
    ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_TESTINGTRIPLETSPRIDLGIDSHID")
    lHeaderMessage = ufProgressBar.MessageCount
    
    sColumnKey = ceARR_MAPSRC_COL_SRCDATA_PARENTEDID
    For i = 1 To gpcTbl.GetList(sColumnKey).Count
        v = gpcTbl.GetList(sColumnKey).GetByIndex(i) 'ParentedID, could include padding characters
        If Me.MapIDsHandler.GetIDSourceIDFromParentedID(v) <> CStr(gpcTbl.GetList(ceARR_MAPSRC_COL_SRCDATA_SOURCEID).GetByIndex(i)) _
           Or Me.MapIDsHandler.GetIDParentSourceIDFromParentedID(v) <> CStr(gpcTbl.GetList(ceARR_MAPSRC_COL_SRCDATA_PARENTSECTORPARENTEDID).GetByIndex(i)) Then
            ufProgressBar.AddMessage _
                GetText("UFM_UFPRGSBR_MSG_TEXT_ERRORTRIPLETSPRIDLGIDSHID") & gpcTbl.GetList(ceARR_MAPSRC_COL_SRCDATA_GROUPEDID).GetByIndex(i)
            lLocalErrorCount = lLocalErrorCount + 1
            bErrorRaised = True
            bErrorInControlRaised = True
            If ControlErrorCapReached(lLocalErrorCount) Then Exit For
        End If
    Next i

    With ufProgressBar
        If bErrorInControlRaised = False Then
            .FormatMessage lHeaderMessage, True, vbGreen
        Else
            .FormatMessage lHeaderMessage, False, vbRed
        End If
        .UpdateProgressBar iControlCount / iControlsTotalCount
    End With


'---- 8/ Checks if GroupedIDs, ParentedIDs and GroupIDs are coherent
    lLocalErrorCount = 0
    bErrorInControlRaised = False
    iControlCount = iControlCount + 1
    ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_TESTINGTRIPLETSGPDIDLGID")
    lHeaderMessage = ufProgressBar.MessageCount
    
    sColumnKey = ceARR_MAPSRC_COL_SRCDATA_GROUPEDID
    For i = 1 To gpcTbl.GetList(sColumnKey).Count
        v = gpcTbl.GetList(sColumnKey).GetByIndex(i)
        If Me.GetSettingsGroupsAreStatic Then
            With Me.MapIDsHandler
        '-- The prefix is rebuilt the way WriteDerivedIDs does, then compared : column K holds the raw code
        '   and column E the padded one ("G01" and "$$$$$$G01" on a 9-character source)
        '-- The three-way choice is WriteDerivedIDs' own - padded group code, else background
        '   group, else default group. Mirroring it through the same helpers is the point : this
        '   control runs after WriteDerivedIDs, so it can only ever compare two code paths, never
        '   the data. A rule restated beside the derivation drifts from it, which is what happened
                sExpectedPrefix = CStr(gpcTbl.GetList(ceARR_MAPSRC_COL_SRCDATA_GROUPID).GetByIndex(i))
                If Len(sExpectedPrefix) > 0 Then
                    sExpectedPrefix = .PadGroupID(sExpectedPrefix)
                ElseIf Len(gpcTbl.GetList(ceARR_MAPSRC_COL_SRCDATA_BACKGROUNDTYPE).GetByIndex(i)) > 0 Then
                    sExpectedPrefix = .GetIDBackgroundGroupID
                Else
                    sExpectedPrefix = .GetIDDefaultGroupID
                End If
                If v <> sExpectedPrefix & .IDsDefaultSeparator _
                        & gpcTbl.GetList(ceARR_MAPSRC_COL_SRCDATA_PARENTEDID).GetByIndex(i) Then
                    ufProgressBar.AddMessage _
                        GetText("UFM_UFPRGSBR_MSG_TEXT_ERRORTRIPLETSGPDIDLGID") & gpcTbl.GetList(ceARR_MAPSRC_COL_SRCDATA_GROUPEDID).GetByIndex(i)
                    lLocalErrorCount = lLocalErrorCount + 1
                    bErrorRaised = True
                    bErrorInControlRaised = True
                    If ControlErrorCapReached(lLocalErrorCount) Then Exit For
                End If
            End With
        Else
            With Me.MapIDsHandler
            If v <> IIf(Len(gpcTbl.GetList(ceARR_MAPSRC_COL_SRCDATA_BACKGROUNDTYPE).GetByIndex(i)) > 0, .GetIDBackgroundGroupID, .GetIDDefaultGroupID) _
                    & .IDsDefaultSeparator & gpcTbl.GetList(ceARR_MAPSRC_COL_SRCDATA_PARENTEDID).GetByIndex(i) Then
                ufProgressBar.AddMessage _
                    GetText("UFM_UFPRGSBR_MSG_TEXT_ERRORTRIPLETSGPDIDLGID") & gpcTbl.GetList(ceARR_MAPSRC_COL_SRCDATA_GROUPEDID).GetByIndex(i)
                lLocalErrorCount = lLocalErrorCount + 1
                bErrorRaised = True
                bErrorInControlRaised = True
                If ControlErrorCapReached(lLocalErrorCount) Then Exit For
            End If
            End With
        End If
    Next i

    With ufProgressBar
        If bErrorInControlRaised = False Then
            .FormatMessage lHeaderMessage, True, vbGreen
        Else
            .FormatMessage lHeaderMessage, False, vbRed
        End If
        .UpdateProgressBar iControlCount / iControlsTotalCount
    End With


'---- 9/ and 10/ : covered by 0/ (Me>RawIDsFindings), before the derivation


'---- 11/ Checks that every row of a sector carries the same GroupID (Me>SectorsWithSeveralValues)
    
    If Me.GetSettingsGroupsAreStatic Then 'only if groups are static
    
    lLocalErrorCount = 0
    bErrorInControlRaised = False
    iControlCount = iControlCount + 1
    ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_TESTINGONEGROUPPERSECTOR")
    lHeaderMessage = ufProgressBar.MessageCount

    For Each v In SectorsWithSeveralValues(gpcTbl, ceARR_MAPSRC_COL_SRCDATA_GROUPID)
        ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_ONEGROUPPERSECTOR") & " " & CStr(v)
        lLocalErrorCount = lLocalErrorCount + 1
        bErrorRaised = True
        bErrorInControlRaised = True
    Next v

    With ufProgressBar
        If bErrorInControlRaised = False Then
            .FormatMessage lHeaderMessage, True, vbGreen
        Else
            .FormatMessage lHeaderMessage, False, vbRed
        End If
        .UpdateProgressBar iControlCount / iControlsTotalCount
    End With
    ufProgressBar.UpdateProgressBar iControlCount / iControlsTotalCount
    
    End If


'---- 12/ Checks that every row of a sector carries the same LongLabel (Me>SectorsWithSeveralValues)

    lLocalErrorCount = 0
    bErrorInControlRaised = False
    iControlCount = iControlCount + 1
    ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_TESTINGONELONGLABELPERSECTOR")
    lHeaderMessage = ufProgressBar.MessageCount


    For Each v In SectorsWithSeveralValues(gpcTbl, ceARR_MAPSRC_COL_SRCDATA_LONGLABEL)
        ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_ONELONGLABELPERSECTOR") & " " & CStr(v)
        lLocalErrorCount = lLocalErrorCount + 1
        bErrorRaised = True
        bErrorInControlRaised = True
    Next v

    With ufProgressBar
        If bErrorInControlRaised = False Then
            .FormatMessage lHeaderMessage, True, vbGreen
        Else
            .FormatMessage lHeaderMessage, False, vbRed
        End If
        .UpdateProgressBar iControlCount / iControlsTotalCount
    End With


'---- 13/ Checks that every row of a sector carries the same ShortLabel (Me>SectorsWithSeveralValues)

    lLocalErrorCount = 0
    bErrorInControlRaised = False
    iControlCount = iControlCount + 1
    ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_TESTINGONESHORTLABELPERSCTR")
    lHeaderMessage = ufProgressBar.MessageCount

    For Each v In SectorsWithSeveralValues(gpcTbl, ceARR_MAPSRC_COL_SRCDATA_SHORTLABEL)
        ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_ONESHORTLABELPERSECTOR") & " " & CStr(v)
        lLocalErrorCount = lLocalErrorCount + 1
        bErrorRaised = True
        bErrorInControlRaised = True
    Next v

    With ufProgressBar
        If bErrorInControlRaised = False Then
            .FormatMessage lHeaderMessage, True, vbGreen
        Else
            .FormatMessage lHeaderMessage, False, vbRed
        End If
        .UpdateProgressBar iControlCount / iControlsTotalCount
    End With


'---- 14/ Checks if number of different types of ParentedIDs equals number of sectors levels labels
    
    lLocalErrorCount = 0
    bErrorInControlRaised = False
    iControlCount = iControlCount + 1
    ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_TESTINGLVLSLBLSAGAINSTLGIDS")
    lHeaderMessage = ufProgressBar.MessageCount
    
    iLevelCount = 0
    iLevelCount2 = 0

    Set dctTmp1 = Nothing
    Set dctTmp1 = New gpcDictionary
    Set dctTmp2 = Nothing
    Set dctTmp2 = New gpcDictionary

    sColumnKey = ceARR_MAPSRC_COL_SRCDATA_SECTTYPELBL
    For i = 1 To gpcTbl.GetList(sColumnKey).Count
        v = gpcTbl.GetList(sColumnKey).GetByIndex(i)
        If Not dctTmp1.Exists(v) Then
            If Len(gpcTbl.GetList(ceARR_MAPSRC_COL_SRCDATA_BACKGROUNDTYPE).GetByIndex(i)) = 0 Then dctTmp1.Add v, v 'N.B. : skips background shapes (O filled)
        End If
    Next i
    iLevelCount = dctTmp1.Count

    sColumnKey = ceARR_MAPSRC_COL_SRCDATA_PARENTEDID
    For i = 1 To gpcTbl.GetList(sColumnKey).Count
        v = Len(gpcTbl.GetList(sColumnKey).GetByIndex(i))
        If Not dctTmp2.Exists(v) Then
            dctTmp2.Add v, v
        End If
    Next i

    iLevelCount2 = dctTmp2.Count

    If iLevelCount <> iLevelCount2 Then
        ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_LVLSLBLSAGAINSTLGIDS")
        lLocalErrorCount = lLocalErrorCount + 1
        bErrorRaised = True
        bErrorInControlRaised = True
    End If
    
    With ufProgressBar
        If bErrorInControlRaised = False Then
            .FormatMessage lHeaderMessage, True, vbGreen
        Else
            .FormatMessage lHeaderMessage, False, vbRed
        End If
        .UpdateProgressBar iControlCount / iControlsTotalCount
    End With


'---- 15/ Checks if all ParentedIDs of the same level have the same sectors level label

    lLocalErrorCount = 0
    bErrorInControlRaised = False
    iControlCount = iControlCount + 1
    ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_TESTINGLVLLABELAGAINSTLGID")
    lHeaderMessage = ufProgressBar.MessageCount

    Set dctTmp1 = Nothing
    Set dctTmp1 = New gpcDictionary
    sColumnKey = ceARR_MAPSRC_COL_SRCDATA_SECTTYPELBL
    For i = 1 To gpcTbl.GetList(sColumnKey).Count
        If Len(gpcTbl.GetList(ceARR_MAPSRC_COL_SRCDATA_BACKGROUNDTYPE).GetByIndex(i)) = 0 Then   'skips background shapes (O filled)
            v = gpcTbl.GetList(sColumnKey).GetByIndex(i) & Len(gpcTbl.GetList(ceARR_MAPSRC_COL_SRCDATA_PARENTEDID).GetByIndex(i))
            If Not dctTmp1.Exists(v) Then
                dctTmp1(v) = Len(gpcTbl.GetList(ceARR_MAPSRC_COL_SRCDATA_PARENTEDID).GetByIndex(i))
            End If
        End If
    Next i
    iLevelCount = dctTmp1.Count
    
    If iLevelCount <> iLevelCount2 Then
        ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_LVLLABELAGAINSTLGID")
        lLocalErrorCount = lLocalErrorCount + 1
        bErrorRaised = True
        bErrorInControlRaised = True
    End If

    With ufProgressBar
        If bErrorInControlRaised = False Then
            .FormatMessage lHeaderMessage, True, vbGreen
        Else
            .FormatMessage lHeaderMessage, False, vbRed
        End If
        .UpdateProgressBar iControlCount / iControlsTotalCount
    End With


'---- 16/ Checks if number of different GroupIds equals number of different groups labels

    If Me.GetSettingsGroupsAreStatic Then 'only if groups are static

    lLocalErrorCount = 0
    bErrorInControlRaised = False
    iControlCount = iControlCount + 1
    ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_TESTINGGRPIDAGAINSTGRPLBL")
    lHeaderMessage = ufProgressBar.MessageCount

    iLevelCount = 0
    iLevelCount2 = 0
    Set dctTmp1 = Nothing
    Set dctTmp1 = New gpcDictionary
    Set dctTmp2 = Nothing
    Set dctTmp2 = New gpcDictionary

    sColumnKey = ceARR_MAPSRC_COL_SRCDATA_GROUPID
    For i = 1 To gpcTbl.GetList(sColumnKey).Count
        v = gpcTbl.GetList(sColumnKey).GetByIndex(i)
        If Not dctTmp1.Exists(v) Then
            dctTmp1.Add v, v
        End If
    Next i
    iLevelCount = dctTmp1.Count

    sColumnKey = ceARR_MAPSRC_COL_SRCDATA_GROUPLBL
    For i = 1 To gpcTbl.GetList(sColumnKey).Count
        v = gpcTbl.GetList(sColumnKey).GetByIndex(i)
        If Not dctTmp2.Exists(v) Then
            dctTmp2.Add v, v
        End If
    Next i

    iLevelCount2 = dctTmp2.Count

    If iLevelCount <> iLevelCount2 Then
        ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_GRPIDAGAINSTGRPLBL")
        lLocalErrorCount = lLocalErrorCount + 1
        bErrorRaised = True
        bErrorInControlRaised = True
    End If

    With ufProgressBar
        If bErrorInControlRaised = False Then
            .FormatMessage lHeaderMessage, True, vbGreen
        Else
            .FormatMessage lHeaderMessage, False, vbRed
        End If
        .UpdateProgressBar iControlCount / iControlsTotalCount
    End With

    End If


'---- 17/ Checks the declared code spaces against the reference data : every declared space
'     must be known, and every code of a declared level must fit the lengths of its space.
'     A source declaring nothing passes : it pairs with no groups list, and ufSourceCodeSpaces
'     has already asked for the declaration, before the checks

    lLocalErrorCount = 0
    bErrorInControlRaised = False
    iControlCount = iControlCount + 1
    ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_TESTINGCODESPACES")
'---- the header row is captured, never recomputed : the two lines added below are not errors, and
'     AddMessage stops counting past its display cap - MessageCount - lLocalErrorCount would then
'     name another row, or none, and FormatMessage raises on a row that does not exist. Control 18
'     has always done it this way, for the same reason
    lHeaderMessage = ufProgressBar.MessageCount

    sUnknownSpaces = ThisWorkbook.Maps.MapsCodeSpacesSheet.UnknownCodeSpacesOf(Me.GetSettingsLevelCodeSpaces)
    If Len(sUnknownSpaces) > 0 Then
        ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_UNKNOWNCODESPACE") & " " & sUnknownSpaces
'---- the refusal names the fault ; these two say where the catalogue is and what the way out is.
'     Both were written upstream only, on ufSourceCodeSpaces, at a moment the user had no reason
'     to read them - a wall with a door nobody points at
        ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_CODESPACECATALOG")
        ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_CODESPACENODECLARATION")
        lLocalErrorCount = lLocalErrorCount + 1
        bErrorRaised = True
        bErrorInControlRaised = True
    Else
        '-- the bounds of each declared level, read once : the scan below runs over every row
        For lLevel = peLevel1 To peLevel4
            asLevelSpace(lLevel) = Me.GetSettingsCodeSpaceOfLevel(lLevel)
            If Len(asLevelSpace(lLevel)) > 0 Then
                alLengthMin(lLevel) = ThisWorkbook.Maps.MapsCodeSpacesSheet.GetCodeLengthMin(asLevelSpace(lLevel))
                alLengthMax(lLevel) = ThisWorkbook.Maps.MapsCodeSpacesSheet.GetCodeLengthMax(asLevelSpace(lLevel))
            End If
        Next lLevel

        For i = 1 To gpcTbl.GetList(ceARR_MAPSRC_COL_SRCDATA_SOURCEID).Count
            If Len(gpcTbl.GetList(ceARR_MAPSRC_COL_SRCDATA_BACKGROUNDTYPE).GetByIndex(i)) = 0 Then   'skips background shapes
                '-- the level of a row is the depth of its ParentedID, as WriteSourceInventory reads it
                lLevel = UBound(Split(gpcTbl.GetList(ceARR_MAPSRC_COL_SRCDATA_PARENTEDID).GetByIndex(i), _
                                      ThisWorkbook.PROJECTSTRINGSPLITTER)) + 1
                If lLevel >= peLevel1 And lLevel <= peLevel4 Then
                    If Len(asLevelSpace(lLevel)) > 0 Then
                        lCodeLength = Len(gpcTbl.GetList(ceARR_MAPSRC_COL_SRCDATA_SOURCEID).GetByIndex(i))
                        If lCodeLength < alLengthMin(lLevel) Or lCodeLength > alLengthMax(lLevel) Then
                            ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_CODEOUTOFSPACELENGTH") & " " & _
                                gpcTbl.GetList(ceARR_MAPSRC_COL_SRCDATA_GROUPEDID).GetByIndex(i) & _
                                " (" & asLevelSpace(lLevel) & " : " & alLengthMin(lLevel) & "-" & alLengthMax(lLevel) & ")"
                            lLocalErrorCount = lLocalErrorCount + 1
                            bErrorRaised = True
                            bErrorInControlRaised = True
                            bCodesOutOfSpace = True
                            If ControlErrorCapReached(lLocalErrorCount) Then Exit For
                        End If
                    End If
                End If
            End If
        Next i
    End If

    With ufProgressBar
        If bErrorInControlRaised = False Then
            .FormatMessage lHeaderMessage, True, vbGreen
        Else
            .FormatMessage lHeaderMessage, False, vbRed
        End If
        .UpdateProgressBar iControlCount / iControlsTotalCount
    End With
    

'---- 18/ Checks every code of a declared level against the code list of its space, when the space has
'     one : a code the list never held is refused ; a retired code (it has an end date) is reported in orange
'     and does not block. Without a list, check 17 already vouches for the space and its lengths. The scan
'     runs to the end so that both counts are true ; only the displayed lines are capped

    lLocalErrorCount = 0
    lRetiredCount = 0
    bErrorInControlRaised = False
    iControlCount = iControlCount + 1
    ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_TESTINGCODELISTS")
    lHeaderMessage = ufProgressBar.MessageCount

    For lLevel = peLevel1 To peLevel4
        If Len(asLevelSpace(lLevel)) > 0 Then _
            abLevelListed(lLevel) = ThisWorkbook.Maps.MapsCodeListsSheet.HasCodeList(asLevelSpace(lLevel))
    Next lLevel

    Set dctSeenCodes = New gpcDictionary
    For i = 1 To gpcTbl.GetList(ceARR_MAPSRC_COL_SRCDATA_SOURCEID).Count
        If Len(gpcTbl.GetList(ceARR_MAPSRC_COL_SRCDATA_BACKGROUNDTYPE).GetByIndex(i)) = 0 Then   'skips background shapes
            lLevel = UBound(Split(gpcTbl.GetList(ceARR_MAPSRC_COL_SRCDATA_PARENTEDID).GetByIndex(i), _
                                  ThisWorkbook.PROJECTSTRINGSPLITTER)) + 1
            If lLevel >= peLevel1 And lLevel <= peLevel4 Then
                If abLevelListed(lLevel) Then
                    sCode = Trim$(CStr(gpcTbl.GetList(ceARR_MAPSRC_COL_SRCDATA_SOURCEID).GetByIndex(i)))
                    '-- a multi-part sector spans several rows : each code is judged once per level
                    If Not dctSeenCodes.Exists(lLevel & ThisWorkbook.PROJECTFIELDSPLITTER & sCode) Then
                        dctSeenCodes.Add lLevel & ThisWorkbook.PROJECTFIELDSPLITTER & sCode, vbNullString
                        Select Case ThisWorkbook.Maps.MapsCodeListsSheet.CodeStatus(asLevelSpace(lLevel), sCode)
                            Case peFCT_CDLIST_CODESTATUS_UNKNOWN
                                If Not ControlErrorCapReached(lLocalErrorCount) Then _
                                    ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_UNKNOWNCODE") & " " & _
                                        sCode & " (" & asLevelSpace(lLevel) & ")"
                                lLocalErrorCount = lLocalErrorCount + 1
                                bErrorRaised = True
                                bErrorInControlRaised = True
                                bCodesOutOfSpace = True
                            Case peFCT_CDLIST_CODESTATUS_RETIRED
                                lRetiredCount = lRetiredCount + 1
                                If lRetiredCount <= clMAX_CONTROL_ERRORS Then
                                    ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_RETIREDCODE") & " " & _
                                        sCode & " (" & asLevelSpace(lLevel) & ", " & _
                                        ThisWorkbook.Maps.MapsCodeListsSheet.GetCodeValidTo(asLevelSpace(lLevel), sCode) & ")"
                                    ufProgressBar.FormatMessage 0, True, clCOLOR_REPORTED
                                End If
                        End Select
                    End If
                End If
            End If
        End If
    Next i

    With ufProgressBar
        If lLocalErrorCount > clMAX_CONTROL_ERRORS Then _
            .AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_UNKNOWNCODESMORE") & " " & (lLocalErrorCount - clMAX_CONTROL_ERRORS)
        If lRetiredCount > clMAX_CONTROL_ERRORS Then
            .AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_RETIREDCODESMORE") & " " & (lRetiredCount - clMAX_CONTROL_ERRORS)
            .FormatMessage 0, True, clCOLOR_REPORTED
        End If
        If bErrorInControlRaised Then
            .FormatMessage lHeaderMessage, False, vbRed
        ElseIf lRetiredCount > 0 Then
            .FormatMessage lHeaderMessage, True, clCOLOR_REPORTED
        Else
            .FormatMessage lHeaderMessage, True, vbGreen
        End If
        .UpdateProgressBar iControlCount / iControlsTotalCount
    End With


'---- End procedure messages
    If bErrorRaised Then
        Me.DataTableChecked = False
        MsgBox GetText("PJT_EDTMXSHT_MSG_TEXT_NEWMAPSRCERRORS"), vbExclamation, GetText("PJT_EDTMXSHT_MSG_TITL_NEWMAPSRCERRORS")
        '-- codes outside their declared space (checks 17 and 18) : the progress window names them, this says the ways out
        If bCodesOutOfSpace Then _
            MsgBox GetText("MBX_USRWARNG_MSG_TEXT_CODESOUTOFSPACE"), vbInformation, GetText("MBX_USRWARNG_MSG_TITL_CODESOUTOFSPACE")
    Else
        Me.DataTableChecked = True
        ControlNewMapSourceSheet = True
        MsgBox GetText("PJT_EDTMXSHT_MSG_TEXT_NEWMAPSRCNOERROR"), vbInformation, GetText("PJT_EDTMXSHT_MSG_TITL_NEWMAPSRCNOERROR")
        Unload ufProgressBar
    End If


    Exit Function

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    Unload ufProgressBar
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMapSourceSheet.ControlNewMapSourceSheet", sErrDesc, lErrLine
    
End Function

'----------------------------------------------------------
'-- Purpose       : True when a check has produced enough errors to stop scanning
'-- Prerequisites : none
'-- Invoked       : Me>ControlNewMapSourceSheet, >RawIDsFindings
'-- Args          : lLocalErrorCount - the running count of the current check
'-- Returns       : True to Exit For
'----------------------------------------------------------
Private Function ControlErrorCapReached(ByVal lLocalErrorCount As Long) As Boolean
    ControlErrorCapReached = (lLocalErrorCount >= clMAX_CONTROL_ERRORS)
End Function

'----------------------------------------------------------
'-- Purpose       : The sectors whose rows disagree on one column : a SourceID met with two different
'                   values of it - a sector spans one row per chunk of its coordinates, and every row
'                   must say the same thing
'-- Prerequisites : gpcTbl loaded from the source (Me>GetMapDataSectorsTable)
'-- Invoked       : Me>ControlNewMapSourceSheet (checks 11, 12, 13)
'-- Args          : gpcTbl  - the source table
'                   eColumn - the column every row of a sector must agree on
'-- Returns       : one report line per faulty sector, "SourceID : first value / other value" ; capped
'                   at clMAX_CONTROL_ERRORS lines
'-- N.B           : the dictionary is keyed on the SourceID, which is unique map-wide : it needs neither
'                   the count nor the order of the rows. GetList takes the key as text, as FromSheet keys
'                   the lists ; a Long would be read as a position
'----------------------------------------------------------
Private Function SectorsWithSeveralValues(ByVal gpcTbl As gpcTable, _
                                          ByVal eColumn As ceARR_MAPSRC_COL_SRCDATA) As Collection

    On Error GoTo ErrH:

Dim cFindings       As Collection
Dim dctFirst        As gpcDictionary, dctReported As gpcDictionary
Dim gpcSources      As gpcSortableList, gpcValues As gpcSortableList
Dim sSource         As String, sValue As String
Dim i               As Long

    Set cFindings = New Collection
    Set SectorsWithSeveralValues = cFindings

    Set gpcSources = gpcTbl.GetList(CStr(ceARR_MAPSRC_COL_SRCDATA_SOURCEID))
    Set gpcValues = gpcTbl.GetList(CStr(eColumn))
    Set dctFirst = New gpcDictionary
    Set dctReported = New gpcDictionary

    For i = 1 To gpcSources.Count
        sSource = gpcSources.GetByIndex(i) & vbNullString       '& : a Null or Empty cell reads ""
        If Len(sSource) > 0 Then
            sValue = gpcValues.GetByIndex(i) & vbNullString
            If Not dctFirst.Exists(sSource) Then
                dctFirst.Add sSource, sValue
            ElseIf StrComp(CStr(dctFirst(sSource)), sValue, vbBinaryCompare) <> 0 And _
                   Not dctReported.Exists(sSource) Then
                dctReported.Add sSource, Empty
                cFindings.Add sSource & " : " & CStr(dctFirst(sSource)) & " / " & sValue
                If ControlErrorCapReached(cFindings.Count) Then Exit Function
            End If
        End If
    Next i

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.SectorsWithSeveralValues", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Test-draws every sector of the source on a hidden sheet, pastes the result as a
'                   picture on the source sheet, and reports the sectors that fail to draw
'-- Prerequisites : ThisWorkBook.Maps ; exits if Me>DataTableChecked = false
'-- Invoked       : mmodCustomRibbon>RCbTestMapDrawing ; xdevMapshaper>BuildSourcesFromArgSheet
'-- Args          : lMaxDrawnShps - draw only that many sectors (0 = all)
'-- Returns       : True when every sector drew
'-- N.B           : a sector that fails is a finding of the test, not an error of the add-in : it is named
'                   in the progress window with the drawer's diagnosis, and the test goes on. The picture
'                   is still pasted : it shows where the holes are. MapDrawingChecked stays False, so the
'                   next step stays shut
'-- N.B           : the bar accepts its X only at 100 % (ufProgressBar>UpdateProgressBar) : it is pushed
'                   to 1 after a failed test or a partial draw (lMaxDrawnShps)
'----------------------------------------------------------
Public Function TestMapDrawing(Optional ByVal lMaxDrawnShps As Long) As Boolean

    On Error GoTo ErrH:

Dim oTmpSht         As Worksheet
Dim mxMps           As mxMaps
Dim mxWatchedMap    As mxMap
Dim avParentedIDs()
Dim sFailure        As String
Dim i               As Long
Dim lCount          As Long
Dim lStep           As Long, lLast As Long
Dim lFailures       As Long
Dim bDrawn          As Boolean

'---- Initializations
    TestMapDrawing = False
    Set mxMps = ThisWorkbook.Maps

'---- Exits function if controls have not been made
    If Me.DataTableChecked = False Then

        MsgBox GetText("PJT_EDTMXSHT_MSG_TEXT_NEWMAPSRCCONTROLSFAILED"), vbExclamation
        Exit Function

'---- else draws test-map
    Else

    '-- Deactivates Application events manager during procedure
        Set ThisWorkbook.AppEvtMngr = Nothing

    '-- Suspends events shapes watcher
        Set mxWatchedMap = mxMps.ActiveMap
        If Not mxWatchedMap Is Nothing Then mxWatchedMap.MapShapes.MapShapesEventsWatch.SuspendWatching

    '-- Sets testing map flag
        Me.IsSourceInVisibleWorkbook = True

    '-- Initializes IDs lengths
        Me.SetPaddedIDLength

    '-- Opens new worksheet hidden
        Set oTmpSht = ThisWorkbook.Maps.MapsSheets.SetNewSheet
        With oTmpSht
            .Visible = xlSheetVeryHidden
            .Name = "TestSheet"
        End With

    '-- Draws map on hidden sheet
        ' Gets sectors ParentedIDs
        avParentedIDs = _
            fmodRangesFunctions.GetBlockAsArray( _
            Me.RequiredSourceSheet, ciRNG_MAPSRC_ROW_SOURCE_INIT, ciRNG_MAPSRC_COL_SOURCE_INIT + 1, , ciRNG_MAPSRC_COL_SOURCE_INIT + 1)
        avParentedIDs = fmodArraysFunctions.DeleteDuplicatesNCol(avParentedIDs)
        avParentedIDs = fmodArraysFunctions.GetColumnAsFlatArray(avParentedIDs)

        ' Loads ufProgressBar
        With ufProgressBar
            .SetUfAppearanceOnLoading
            .Show vbModeless
        End With

        ' Tests drawing procedure for all sectors : a failure is reported and the test goes on
        Application.ScreenUpdating = False
        Application.EnableEvents = False

        lCount = UBound(avParentedIDs)
        lStep = lCount \ 100
        If lStep < 1 Then lStep = 1
        lLast = lCount
        If lMaxDrawnShps > 0 And lMaxDrawnShps < lCount Then lLast = lMaxDrawnShps
        For i = LBound(avParentedIDs) To lLast
            bDrawn = TestDrawSector(CStr(avParentedIDs(i)), oTmpSht, sFailure)
            If Not bDrawn Then
                lFailures = lFailures + 1
                '-- the lines are capped, the count is not : the final message gives the true total
                If lFailures <= clMAX_CONTROL_ERRORS Then
                    ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_TESTFAILED") & " " & sFailure
                    ufProgressBar.FormatMessage 0, False, vbRed
                End If
            End If
            If i Mod lStep = 0 Or i = lCount Then
                ufProgressBar.UpdateProgressBar i / lCount
                If bDrawn Then ufProgressBar.AddMessage GetText("UFM_UFPRGSBR_MSG_TEXT_TESTPASSED") & avParentedIDs(i)
            End If
        Next

        Application.EnableEvents = True
        Application.ScreenUpdating = True

    '-- Imports map as an image in Activesheet - what did draw : nothing to paste when nothing drew
        If oTmpSht.Shapes.Count > 0 Then
            With oTmpSht
                .Visible = True
                .Select
                .Shapes.SelectAll
                With Selection.ShapeRange
                .Fill.Visible = msoFalse
                .Group
                End With
                .Shapes(1).Select
                Selection.Copy
                .Visible = xlSheetVeryHidden
            End With

            Me.RequiredSourceSheet.Activate           'the pinned source is not necessarily the active sheet : activate it before Select/Paste
            Me.RequiredSourceSheet.Range("E1").Select 'N.B: range constants
            Me.RequiredSourceSheet.Pictures.Paste.Select
            Selection.ShapeRange.ScaleWidth 0.75, msoFalse, msoScaleFromTopLeft
            Selection.ShapeRange.ScaleHeight 0.75, msoFalse, msoScaleFromBottomRight
        End If


    '-- Deletes temporary sheet, resets flags
        Application.DisplayAlerts = False
        With oTmpSht
            .Visible = True
            .Delete
        End With
        Application.DisplayAlerts = True
        Me.IsSourceInVisibleWorkbook = False

    '-- Reactivates watchers
        If Not mxWatchedMap Is Nothing Then mxWatchedMap.MapShapes.MapShapesEventsWatch.ResumeWatching
        If ThisWorkbook.AppEvtMngr Is Nothing Then Set ThisWorkbook.AppEvtMngr = New mxAppEventsManager

    '-- Displays final message ; the bar stays up on a failure, at 100 % so that its X closes it
        If lFailures > 0 Then
            ufProgressBar.UpdateProgressBar 1
            Me.MapDrawingChecked = False
            MsgBox GetText("PJT_EDTMXSHT_MSG_TEXT_NEWMAPSRCDRAWFAILED") & " " & lFailures, vbCritical, _
                   GetText("PJT_EDTMXSHT_MSG_TITL_NEWMAPSRCDRAWFAILED")
        Else
            MsgBox GetText("PJT_EDTMXSHT_MSG_TEXT_NEWMAPSRCCONTROLSOK"), vbInformation, GetText("PJT_EDTMXSHT_MSG_TITL_NEWMAPSRCCONTROLSOK")
            Unload ufProgressBar
            Me.MapDrawingChecked = True
            TestMapDrawing = True
        End If

    End If

    Exit Function

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    If Not mxWatchedMap Is Nothing Then mxWatchedMap.MapShapes.MapShapesEventsWatch.ResumeWatching
    If ThisWorkbook.AppEvtMngr Is Nothing Then Set ThisWorkbook.AppEvtMngr = New mxAppEventsManager
    Application.DisplayAlerts = False
    If Not oTmpSht Is Nothing Then 'the temp sheet may never have been created
        oTmpSht.Visible = True
        oTmpSht.Delete
    End If
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Unload ufProgressBar
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMapSourceSheet.TestMapDrawing", sErrDesc, lErrLine

End Function


'----------------------------------------------------------
'-- Purpose       : Test-draws one sector, and says whether it drew
'-- Prerequisites : the test sheet exists ; Me>Parent>MapShapesDrawer wired
'-- Invoked       : Me>TestMapDrawing
'-- Args          : sParentedID - the sector
'                   oSheet      - the hidden test sheet
'                   sFailure    - ByRef, out : the drawer's diagnosis when it failed, "" otherwise
'-- Returns       : True when the sector drew
'-- N.B           : the only place where a drawing error does not propagate : the test exists to find the
'                   sectors that do not draw, so a failure is its answer, handed whole to the caller who
'                   reports it. Anything that breaks outside this call - the sheet, the paste - still
'                   raises from TestMapDrawing
'----------------------------------------------------------
Private Function TestDrawSector(ByVal sParentedID As String, ByVal oSheet As Worksheet, _
                                ByRef sFailure As String) As Boolean

    On Error GoTo ErrH:

    sFailure = vbNullString
    Me.Parent.MapShapesDrawer.DrawFreeForm sParentedID, oSheet
    TestDrawSector = True

    Exit Function

ErrH:
    sFailure = "#" & Err.Number & " " & Err.Description

End Function

'----------------------------------------------------------
'-- Purpose       : Writes the built rows into the source table, in two block writes :
'                   G:J (SourceID..LongLabel) and M:Q (SectType..Coord)
'-- Prerequisites : each row of cRows is a 1-based array holding its values in
'                   ceARR_MAPSRC_COL_SRCDATA order. Columns E/F are derived afterwards by
'                   Me>WriteDerivedIDs, K/L are authored by hand
'-- Invoked       : mxMapsSvgImport>ImportSvgToMapSource
'-- Args          : oTarget - the source sheet to fill
'                   cRows   - the rows to write ; an empty collection is a no-op
'-- N.B           : write half of the parse/write boundary with mxMapsSvgImport
'----------------------------------------------------------
Public Sub WriteRows( _
    ByVal oTarget As Worksheet, _
    ByVal cRows As Collection)

    On Error GoTo ErrH:

Dim arrGJ()     As Variant
Dim avRowAsArr  As Variant
Dim lRowsCount  As Long, i As Long, j As Long
    
    lRowsCount = cRows.Count
    If lRowsCount = 0 Then Exit Sub
    '-- one contiguous block G:Q (SourceID..Coordinates), 11 values a row, GroupID and GroupLabel (K:L)
    '   included. E and F are computed
    ReDim arrGJ(1 To lRowsCount, 1 To ceARR_MAPSRC_COL_SRCDATA_COORD - ceARR_MAPSRC_COL_SRCDATA_SOURCEID + 1)
    i = 0
    For Each avRowAsArr In cRows
        i = i + 1
        For j = 1 To UBound(arrGJ, 2): arrGJ(i, j) = avRowAsArr(j): Next j
    Next avRowAsArr

    With oTarget
        'G:Q = SourceID..Coordinates
        With .Cells(ciRNG_MAPSRC_ROW_SOURCE_INIT, ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_SOURCEID).Resize(lRowsCount, UBound(arrGJ, 2))
            .NumberFormat = "@": .Value = arrGJ
        End With
    End With
    
    Exit Sub
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.WriteRows", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Adds a new valid map source to a library, or overwrites an existing one
'-- Prerequisites : ThisWorkBook.Maps ; exits if Me>DataTableChecked and Me>MapDrawingChecked are not set to true
'-- Invoked       : mmodCustomRibbon>RCbFinalizeMapSource, >RCbFinalizeMapSourceToProductLib
'-- Args          : eLibrary - target library ; 0 (default) = the current TargetLibrary
'-- N.B           : a source is overwritten in place only when it already lives in eLibrary : a product
'                   source edited by a user lands in the user library as a new source, with its own
'                   codename, and the maps built on the original keep pointing at the original. A source
'                   sitting in the add-in (LibraryOf returns 0) takes the same path
'-- N.B           : stamps the two dates the add-in owns : the adding date once, the in-add-in
'                   modification date at every finalization
'----------------------------------------------------------
Public Sub FinalizeMapSource(Optional ByVal eLibrary As peOBJ_MXTPES_LIBROLES = 0)

    On Error GoTo ErrH:

Dim oVisibleWBk     As Workbook
Dim oOriginalSheet  As Worksheet
Dim oAuthoredSrcSht As Worksheet
Dim oNewSrcSheet    As Worksheet
Dim oTargetLibrary  As mxMapsLibrary
Dim sShName         As String
Dim sNewSrcCode     As String
Dim sTargetLibName  As String
Dim sOriginalUID    As String, sOriginalFolder As String, sOriginalFile As String, sOriginalCode As String
Dim bMpSrcModified  As Boolean, bMatrixDerived As Boolean
Dim iShp            As Long

    With ThisWorkbook.Maps

    If eLibrary = 0 Then eLibrary = .MapsLibraries.TargetRole

    '-- the source is authored in the visible workbook until it is moved/replaced below : re-assert
    '   the routing flag (TestMapDrawing had reset it to False). The pin set at Control still holds on
    '   this TestingMap instance, so Me.RequiredSourceSheet resolves the right sheet by codename.
    Me.IsSourceInVisibleWorkbook = True

    Set oAuthoredSrcSht = Me.RequiredSourceSheet

    Set oVisibleWBk = ActiveWorkbook
    bMpSrcModified = Len(.BeingModifiedMapSrcKey) > 0

'---- Overwriting in place requires the original to sit in the target library. When it does not,
'     this is not an edit but a derivation : downgrading the flag routes the flow to the creation
'     path below, which mints a fresh codename and leaves the original untouched
    If bMpSrcModified Then
        '-- on the full key taken when the edit started : a codename alone answers the first homonym,
        '   user libraries first
        .MapsLibraries.GetMapSourceKeyComponents .BeingModifiedMapSrcKey, _
            sOriginalUID, sOriginalFolder, sOriginalFile, sOriginalCode
        Set oOriginalSheet = .MapsLibraries.SheetByFullKey(sOriginalUID, sOriginalFolder, sOriginalFile, sOriginalCode)
        If oOriginalSheet Is Nothing Then
            bMpSrcModified = False
        ElseIf .MapsLibraries.LibraryOf(oOriginalSheet) <> eLibrary Then
            bMpSrcModified = False
        End If
    Else
        .BeingModifiedMapSrcKey = vbNullString
    End If

'---- Checks if destination library is writable before anything is destroyed or moved
    If bMpSrcModified Then
        Set oTargetLibrary = .MapsLibraries.LibraryOfSheet(oOriginalSheet)
    Else
        Set oTargetLibrary = .MapsLibraries.WriteTargetLibrary(eLibrary, False)
    End If
'---- a product target with no product library open is refused, with a message : LibraryByRole never
'     creates one. A missing user library is tolerated here : it is created further down
    If oTargetLibrary Is Nothing And eLibrary = peOBJ_MXTPES_LIBROLE_PRODUCT Then
        MsgBox GetText("MBX_USRWARNG_MSG_TEXT_PRODUCTLIBMISSING"), vbExclamation, _
               GetText("MBX_USRWARNG_MSG_TITL_PRODUCTLIBMISSING")
        Exit Sub
    End If
    If Not oTargetLibrary Is Nothing Then
        If Not oTargetLibrary.IsWritable Then
            MsgBox GetText("MBX_USRWARNG_MSG_TEXT_LIBRARYREADONLY") & _
                   vbCrLf & vbCrLf & oTargetLibrary.FullPath, vbExclamation, _
                   GetText("MBX_USRWARNG_MSG_TITL_LIBRARYREADONLY")
            Exit Sub
        End If
    End If
    
'---- Exits function if controls have not been made
    If Me.DataTableChecked = False Or Me.MapDrawingChecked = False Then

        MsgBox GetText("PJT_EDTMXSHT_MSG_TEXT_NEWMAPMAPDRAWINFFAILED"), vbExclamation
        Exit Sub

    Else

'---- Confirmation comes before any destruction : the test drawing is wiped just below, and a
'     user who backs out must find an intact working sheet - drawing included, or the whole
'     control pass has to be run again. Cancelling here has touched nothing
        If bMpSrcModified Then
            Select Case MsgBox(GetText("MBX_USRWARNG_MSG_TEXT_REPLACEMAPSOURCE"), _
                               vbExclamation + vbYesNoCancel, _
                               GetText("MBX_USRWARNG_MSG_TITL_REPLACEMAPSOURCE"))

                Case vbYes
                    '-- replace in place : the branch below overwrites the original's content
                    '   and keeps its identity, so every existing map keeps pointing at it

                Case vbNo
                    '-- keep the original untouched and land the edited copy as a new source. Downgrading the
                    '   flag is enough : the creation branch gives a fresh codename and derives the
                    '   translation matrix, for which oOriginalSheet is kept
                    bMpSrcModified = False
                    .BeingModifiedMapSrcKey = vbNullString

                Case Else
                    If MsgBox(GetText("MBX_USRWARNG_MSG_TEXT_DELETEAFTERNONIMPORT"), vbOKCancel) = vbOK Then
                        .MapsSheets.DeleteSheet Me.RequiredSourceSheet
                    End If
                    .BeingModifiedMapSrcKey = vbNullString
                    Exit Sub

            End Select
        End If

'---- Stamps the two dates (same rule as xdevMapshaper>BuildSourceFromGeoJson) : after the replacement
'     confirmation, as a cancelled finalization must leave no stamp, and before the sheet moves, while
'     RequiredSourceSheet still resolves the authored sheet
        If Len(Me.GetSettingsMapAddInAddingDate) = 0 Then _
            Me.SetSettingsMapAddInAddingDate Format$(Date, "yyyy-mm-dd")
        Me.SetSettingsMapCreditSourceLastModifiedInAddIn Format$(Date, "yyyy-mm-dd")

'---- Deletes map test drawing and comments from sheet
        For iShp = oAuthoredSrcSht.Shapes.Count To 1 Step -1
            oAuthoredSrcSht.Shapes(iShp).Delete
        Next iShp
        Dim oCmt As Comment
        For Each oCmt In oAuthoredSrcSht.Comments
            oCmt.Delete
        Next

'---- Deletes example if visible
        Application.DisplayAlerts = False
        Dim oExampleSheet As Worksheet
        On Error Resume Next
        Set oExampleSheet = oVisibleWBk.Sheets(csMAPSOURCEEXAMPLENAME)
        Err.Clear: On Error GoTo ErrH:
        If Not oExampleSheet Is Nothing Then
            If Not oExampleSheet Is Me.RequiredSourceSheet Then
                oExampleSheet.Visible = True
                .MapsSheets.DeleteSheet oExampleSheet
            End If
        End If
        Application.DisplayAlerts = True

'---- Case a map source is being modified in its own library : the sheet survives (identity,
'     codename and every backup reference preserved) ; only its content is replaced by the
'     edited copy, then the editing sheet is dropped from the visible workbook
        If bMpSrcModified Then
            '-- already confirmed above, before anything was destroyed
            sTargetLibName = oOriginalSheet.Parent.Name
            .MapsSheets.ReplaceSheetContents oOriginalSheet, Me.RequiredSourceSheet
            .MapsSheets.DeleteSheet Me.RequiredSourceSheet
            .MapsLibraries.LibraryOfSheet(oOriginalSheet).SaveLibrary
            .BeingModifiedMapSrcKey = vbNullString

'---- Case a new map source is being added - or derived from one living elsewhere : the sheet
'     moves into the target library ; Excel assigns the final codename (root preserved,
'     renumbered on collision) ; the source is then registered
        Else
            sShName = oAuthoredSrcSht.Name
            sNewSrcCode = .MapsLibraries.MoveSheetToLibrary(sShName, eLibrary)
            '-- looked up in the library it was moved to : the same codename may sit in another one
            If Len(sNewSrcCode) > 0 Then _
                Set oNewSrcSheet = .MapsLibraries.WriteTargetLibrary(eLibrary, False).SheetByCodeName(sNewSrcCode)
            If oNewSrcSheet Is Nothing Then _
                Err.Raise peERR_ERRHDL_CODENBR_SHEETNOTFOUND, "mxMapSourceSheet.FinalizeMapSource", _
                    "Map source '" & sNewSrcCode & "' not found in its target library after the move."
            sTargetLibName = oNewSrcSheet.Parent.Name
            '-- the copy inherited the original's TRANSLATIONSHEET pointer, which names a sheet of another
            '   library : either the matrix follows, or the pointer is cleared. oOriginalSheet is still held
            '   even though bMpSrcModified was downgraded
            bMatrixDerived = .MapsTranslationAuthoring.DeriveTranslationMatrix( _
                                 oOriginalSheet, oNewSrcSheet)
        End If

'---- Success message, naming the library the source landed in
        MsgBox GetText("PJT_EDTMXSHT_MSG_TEXT_MAPSOURCEIMPORTOK") & _
                vbCrLf & vbCrLf & sTargetLibName, vbInformation, _
                GetText("PJT_EDTMXSHT_MSG_TITL_MAPSOURCEIMPORTOK")

    End If

'---- Offers to create a translation matrix
        If Not bMpSrcModified And Not bMatrixDerived Then
            If MsgBox(GetText("PJT_EDTMXSHT_MSG_TEXT_ASKTRANSMATRIX"), _
                      vbQuestion + vbYesNo, _
                      GetText("PJT_EDTMXSHT_MSG_TITL_ASKTRANSMATRIX")) = vbYes Then
                .MapsTranslationAuthoring.CreateTranslationMatrix _
                    peOBJ_MTYPES_SHTTYPE_MAPSOURCETRANSLATION, sNewSrcCode
            End If
        End If

'---- a source has just entered a library, or replaced one : the index is stale
    .MapsSourcesSearch.Invalidate
    
'---- Resets Maps>TestingMap
    Set .TestingMap = Nothing

    End With

    Exit Sub

ErrH:
    Application.DisplayAlerts = True
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.FinalizeMapSource", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Shows an existing example of source sheet
'-- Prerequisites : none
'-- Invoked       : mmodCustomRibbon>RCbShowMapSourceExample
'-- Args          : none
'----------------------------------------------------------
Public Sub ShowMapSourceExample()

    On Error GoTo ErrH:

Dim oExampleSheet As Worksheet

    With ThisWorkbook.Maps
        '-- the example is a real map source : it lives in a library
        Set oExampleSheet = .MapsLibraries.SheetByName(csMAPSOURCEEXAMPLENAME)
        If oExampleSheet Is Nothing Then _
            Err.Raise peERR_ERRHDL_CODENBR_SHEETNOTFOUND, "mxMapSourceSheet.ShowMapSourceExample", _
                "The example map source (" & csMAPSOURCEEXAMPLENAME & ") is in no open library."
        .MapsSheets.CopySheetTo oExampleSheet, ActiveWorkbook
        MsgBox .MapsLocalizer.GetText("PJT_EDTMXSHT_MSG_TEXT_IMPORTTEMPLATE"), vbInformation
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.ShowMapSourceExample", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The levels the source actually holds, each with the label it gives them
'-- Prerequisites : the source sheet resolves
'-- Invoked       : Me>ControlNewMapSourceSheet ; ufAddNewGroupsMatrix>CmbBox_SrcSlct_Change ;
'                   ufSourceCodeSpaces>UserForm_Activate ; xdevProjectObjectsTests>xdevProbeDetectCodeSpaces
'-- Args          : none
'-- Returns       : 2D array, 1-based : (level number, level label), ordered, one row per level held ;
'                   Empty when the source holds no sector
'-- N.B           : read from the rows, not from the code-space declaration : a source may hold
'                   levels it never declared, and the combo must show what exists
'----------------------------------------------------------
Public Function GetSourceLevels() As Variant

    On Error GoTo ErrH:

Dim avRaw       As Variant
Dim avOut()     As Variant
Dim avHeld()    As Variant
Dim dctSeen     As gpcDictionary
Dim sParentedID     As String
Dim iLvl        As Integer
Dim i           As Long, n As Long
Const iParentedID   As Long = 1
Const iLVLLABEL As Long = 8
Const iBGTYPE   As Long = 9

    avRaw = fmodRangesFunctions.GetBlockAsArray( _
            Me.RequiredSourceSheet, _
            ciRNG_MAPSRC_ROW_SOURCE_INIT, _
            ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_PARENTEDID, , _
            ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_BACKGROUNDTYPE)

    Set dctSeen = New gpcDictionary
    ReDim avOut(1 To 4, 1 To 2)
    For i = LBound(avRaw, 1) To UBound(avRaw, 1)
        sParentedID = Trim$(CStr(avRaw(i, iParentedID)))
        If Len(sParentedID) > 0 And Len(Trim$(CStr(avRaw(i, iBGTYPE)))) = 0 Then
            iLvl = UBound(Split(sParentedID, ThisWorkbook.PROJECTSTRINGSPLITTER)) + 1
            If Not dctSeen.Exists(CStr(iLvl)) Then
                dctSeen(CStr(iLvl)) = vbNullString
                n = n + 1
                avOut(n, 1) = iLvl
                avOut(n, 2) = Trim$(CStr(avRaw(i, iLVLLABEL)))
            End If
        End If
    Next i
    If n = 0 Then Exit Function
    
    fmodArraysFunctions.SortWithColChoice avOut, 1, n, 1

'---- sized to the levels held : the working array has a row per possible level, and a caller walking
'     the result to its UBound met empty rows
    ReDim avHeld(1 To n, 1 To 2)
    For i = 1 To n
        avHeld(i, 1) = avOut(i, 1)
        avHeld(i, 2) = avOut(i, 2)
    Next i
    GetSourceLevels = avHeld

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSourceLevels", Err.Description, Erl

End Function


'----------------------------------------------------------
'-- Purpose       : The sectors of one level, as (SourceID, LongLabel, ShortLabel) - the first two
'                   pre-fill a groups matrix, the last two the free label columns of a groups list
'-- Prerequisites : the source sheet resolves
'-- Invoked       : mxMapsGroupsListSheet>ControlGroupsMatrix, >CreateGroupsMatrixSheet,
'                   >GenerateGroupsListFromMatrix, >SectorsOfCodeSpaceLevel1 ; Me>UpperCaseCodeSpace ;
'                   ufSourceCodeSpaces>FillLevel ;
'                   xdevProjectObjectsTests>xdevProbeDetectCodeSpaces
'-- Args          : iLvl - the level
'-- Returns       : 2D array, 1-based, 3 columns, sorted by long label ; empty when the level holds nothing
'-- N.B           : the key is the SourceID column, which the source carries raw : there is no padding to
'                   strip
'----------------------------------------------------------
Public Function GetSourceSectorsAtLevel(ByVal iLvl As Integer) As Variant

    On Error GoTo ErrH:

Dim dctSeen       As gpcDictionary
Dim avRaw         As Variant
Dim avOut()       As Variant
Dim avHeld()      As Variant
Dim sParentedID   As String, sSourceID As String
Dim i             As Long, n As Long
Const iParentedID As Long = 1
Const iSOURCEID   As Long = 2
Const iSHORTLBL   As Long = 4
Const iLONGLBL    As Long = 5
Const iBGTYPE     As Long = 9

    avRaw = fmodRangesFunctions.GetBlockAsArray( _
            Me.RequiredSourceSheet, _
            ciRNG_MAPSRC_ROW_SOURCE_INIT, _
            ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_PARENTEDID, , _
            ciRNG_MAPSRC_COL_SOURCE_INIT - 1 + ceARR_MAPSRC_COL_SRCDATA_BACKGROUNDTYPE)

    Set dctSeen = New gpcDictionary
    ReDim avOut(1 To UBound(avRaw, 1) - LBound(avRaw, 1) + 1, 1 To 3)
For i = LBound(avRaw, 1) To UBound(avRaw, 1)
        sParentedID = Trim$(CStr(avRaw(i, iParentedID)))
        If Len(sParentedID) > 0 And Len(Trim$(CStr(avRaw(i, iBGTYPE)))) = 0 Then
            If UBound(Split(sParentedID, ThisWorkbook.PROJECTSTRINGSPLITTER)) + 1 = iLvl Then
                sSourceID = Trim$(CStr(avRaw(i, iSOURCEID)))
                '-- a multi-polygon sector repeats : one row per sector, not per shape
                If Len(sSourceID) > 0 And Not dctSeen.Exists(sSourceID) Then
                    dctSeen(sSourceID) = vbNullString
                    n = n + 1
                    avOut(n, 1) = sSourceID
                    avOut(n, 2) = Trim$(CStr(avRaw(i, iLONGLBL)))
                    avOut(n, 3) = Trim$(CStr(avRaw(i, iSHORTLBL)))
End If
            End If
        End If
    Next i
    If n = 0 Then Exit Function
    
'---- sized to the sectors found before sorting : avOut has a row per raw row, and its empty rows would
'     sort first
    ReDim avHeld(1 To n, 1 To 3)
    For i = 1 To n
        avHeld(i, 1) = avOut(i, 1)
        avHeld(i, 2) = avOut(i, 2)
        avHeld(i, 3) = avOut(i, 3)
    Next i

    GetSourceSectorsAtLevel = fmodArraysFunctions.SortedRowsByTextColumn(avHeld, 2)
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSourceSectorsAtLevel", Err.Description, Erl

End Function


'--------------------------
' New map methods
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Generates an array of groups containing each group main properties
'-- Prerequisites : Me>AreGroupsStatic must be defined
'-- Invoked       : ufMapChoice>CmbBox_GrpSltn_Change, >CmbBox_LGpSltn_Change ;
'                   ufMapsInfos>DisplayTree
'-- Args          : none
'-- Returns       : array of groups as Variant
'----------------------------------------------------------
Public Function GetNewMapSectorsGroupsArray() As Variant
    
Dim avMapGroups()
Dim avSectorsGroups()
Dim avTmp()
Dim avGrpDefs()
Dim dctGroups           As gpcDictionary
Dim dctPresent          As gpcDictionary
Dim vKey                As Variant
Dim sPaddedGroupID      As String
Dim bSomeOutOfGroup     As Boolean
Dim sGroupID            As String
Dim sGrpTransCode       As String
Dim oGrpTransWbk        As Workbook
Dim sLang               As String
Dim bAreGroupsDefined   As Boolean
Dim i                   As Long, n As Long
Const iGRPID            As Integer = 1
Const iGRPLABEL         As Integer = 2
Const iGRPSHORTLABEL    As Integer = 2
Const iGRPLONGLABEL     As Integer = 3


'---- Static groups
    If Me.AreGroupsStatic Then
    
        avMapGroups = Me.GetMapDataGroupsArray
    
    '-- checks if groups are defined on map source sheet
        On Error Resume Next
        i = UBound(avMapGroups)
        If Err.Number <> 0 Then
            ' if 'overflow' error is raised, it means there is no group defined on map source
            ' as i is an integer and GroupId column is empty
            bAreGroupsDefined = False
        Else
            bAreGroupsDefined = True
        End If
        Err.Clear: On Error GoTo ErrH:
        
    '-- Defined on map source sheet
        If bAreGroupsDefined Then
            'Identifies groups. Empty GroupIDs are skipped : ghost rows below the data and
            'ungrouped rows must not mint a phantom "|label" group.
            ReDim avTmp(1 To UBound(avMapGroups) - LBound(avMapGroups) + 1)
            n = 0
            For i = LBound(avMapGroups) To UBound(avMapGroups)
                If Len(Trim$(CStr(avMapGroups(i, iGRPID)))) > 0 Then
                    sGroupID = avMapGroups(i, iGRPID) & ThisWorkbook.PROJECTFIELDSPLITTER & avMapGroups(i, iGRPLABEL)
                    If Not Me.MapIDsHandler.HasIDABackgroundGroupID(sGroupID) Then
                        n = n + 1
                        avTmp(n) = sGroupID
                    End If
                End If
            Next i
            If n = 0 Then
                '-- no real group on the sheet : degenerate like an ungrouped source
                bAreGroupsDefined = False
            Else
                ReDim Preserve avTmp(1 To n)
                avTmp = fmodArraysFunctions.DeleteDuplicates1Col(avTmp)
                'implements avSectorsGroups using avTmp
                ReDim avSectorsGroups(LBound(avTmp) To UBound(avTmp), iGRPID To iGRPLONGLABEL)
                For i = LBound(avTmp) To UBound(avTmp)
                    avSectorsGroups(i, iGRPID) = Split(avTmp(i), ThisWorkbook.PROJECTFIELDSPLITTER)(iGRPID - 1)
                    avSectorsGroups(i, iGRPSHORTLABEL) = _
                        Localize(CStr(avSectorsGroups(i, iGRPID)), peOBJ_MAPSRC_TXTTYPE_SHORTGROUPLABEL, Split(avTmp(i), ThisWorkbook.PROJECTFIELDSPLITTER)(iGRPLABEL - 1))
                    avSectorsGroups(i, iGRPLONGLABEL) = _
                        Localize(CStr(avSectorsGroups(i, iGRPID)), peOBJ_MAPSRC_TXTTYPE_LONGGROUPLABEL, Split(avTmp(i), ThisWorkbook.PROJECTFIELDSPLITTER)(iGRPLABEL - 1))
                Next i
            End If
        
        End If

'---- Dynamic groups
    Else
        If Me.GroupID = Me.MapIDsHandler.GetIDDefaultGroupID Then
            bAreGroupsDefined = False

    '---- Partition : one row per group the map carries, plus an out-of-group row when some sector belongs
    '     to none. Membership comes from GetNewMapGroupsBySourceID, which the drawing reads too
    '     (mxSectorsGroups>InitDynamic), so that the tree and the map agree. An empty Me.GroupID means the
    '     whole division, a named group restricts the partition to it
    ElseIf Me.IsPartitionGrouping Then

            Set dctGroups = Me.GetNewMapGroupsBySourceID( _
                                Me.GroupsListsSheetCodeName, Me.GroupID, bSomeOutOfGroup)
            Set dctPresent = New gpcDictionary
            For Each vKey In dctGroups.Keys
                If Not dctPresent.Exists(dctGroups(vKey)) Then dctPresent(dctGroups(vKey)) = vbNullString
            Next

            If dctPresent.Count = 0 Then
                bAreGroupsDefined = False
            Else
                sGrpTransCode = ThisWorkbook.Maps.MapsGroupsListSheet.GroupsListTranslationSheetCodeName(Me.GroupsListsSheetCodeName)
                Set oGrpTransWbk = ThisWorkbook.Maps.MapsGroupsListSheet.GroupsListTranslationWorkbook(Me.GroupsListsSheetCodeName)
                sLang = DisplayLanguage
                avGrpDefs = ThisWorkbook.Maps.MapsGroupsListSheet.GetGroupsList(Me.GroupsListsSheetCodeName)

                ReDim avSectorsGroups(1 To dctPresent.Count + IIf(bSomeOutOfGroup, 1, 0), iGRPID To iGRPLONGLABEL)
                n = 0
                For i = LBound(avGrpDefs, 1) To UBound(avGrpDefs, 1)
                    sPaddedGroupID = Me.MapIDsHandler.PadGroupID(CStr(avGrpDefs(i, peFCT_GLISTS_COLINDX_SOURCEID)))
                    If dctPresent.Exists(sPaddedGroupID) Then
                        n = n + 1
                        avSectorsGroups(n, iGRPID) = sPaddedGroupID
                        avSectorsGroups(n, iGRPSHORTLABEL) = ThisWorkbook.Maps.MapsLocalizer.GetLocalizedMapItemText( _
                            oGrpTransWbk, sGrpTransCode, sLang, CStr(avGrpDefs(i, peFCT_GLISTS_COLINDX_SOURCEID)), _
                            peOBJ_MAPSRC_TXTTYPE_SHORTGROUPLABEL, CStr(avGrpDefs(i, peFCT_GLISTS_COLINDX_SHORTLABEL)))
                        avSectorsGroups(n, iGRPLONGLABEL) = ThisWorkbook.Maps.MapsLocalizer.GetLocalizedMapItemText( _
                            oGrpTransWbk, sGrpTransCode, sLang, CStr(avGrpDefs(i, peFCT_GLISTS_COLINDX_SOURCEID)), _
                            peOBJ_MAPSRC_TXTTYPE_LONGGROUPLABEL, CStr(avGrpDefs(i, peFCT_GLISTS_COLINDX_LONGLABEL)))
                    End If
                Next i

                If bSomeOutOfGroup Then
                    n = n + 1
                    avSectorsGroups(n, iGRPID) = Me.MapIDsHandler.GetIDDefaultGroupID
                    avSectorsGroups(n, iGRPSHORTLABEL) = ThisWorkbook.Maps.MapsLocalizer.GetText("PJT_SECTGRPS_OBJ_LBEL_OUTOFGROUP")
                    avSectorsGroups(n, iGRPLONGLABEL) = avSectorsGroups(n, iGRPSHORTLABEL)
                End If
            End If

    '---- TAGS : one group is picked, the rest of the map is out-of-group
        Else
            ReDim avSectorsGroups(1 To 2, iGRPID To iGRPLONGLABEL)
            
            'Group #1 (dynamic group : resolved via its GrpT, in the map language when known, interface otherwise - mirrors Localize)
            sGrpTransCode = ThisWorkbook.Maps.MapsGroupsListSheet.GroupsListTranslationSheetCodeName(Me.GroupsListsSheetCodeName)
            Set oGrpTransWbk = ThisWorkbook.Maps.MapsGroupsListSheet.GroupsListTranslationWorkbook(Me.GroupsListsSheetCodeName)
            sLang = DisplayLanguage
            avSectorsGroups(1, iGRPID) = Me.GroupID
            avSectorsGroups(1, iGRPSHORTLABEL) = ThisWorkbook.Maps.MapsLocalizer.GetLocalizedMapItemText( _
                oGrpTransWbk, sGrpTransCode, sLang, Me.MapIDsHandler.UnpadGroupID(Me.GroupID), _
                peOBJ_MAPSRC_TXTTYPE_SHORTGROUPLABEL, Me.GroupLabel)
            avSectorsGroups(1, iGRPLONGLABEL) = ThisWorkbook.Maps.MapsLocalizer.GetLocalizedMapItemText( _
                oGrpTransWbk, sGrpTransCode, sLang, Me.MapIDsHandler.UnpadGroupID(Me.GroupID), _
                peOBJ_MAPSRC_TXTTYPE_LONGGROUPLABEL, Me.GroupLabel)
            
            'Group #2
            avSectorsGroups(2, iGRPID) = Me.MapIDsHandler.GetIDDefaultGroupID
            avSectorsGroups(2, iGRPSHORTLABEL) = ThisWorkbook.Maps.MapsLocalizer.GetText("PJT_SECTGRPS_OBJ_LBEL_OUTOFGROUP")
            avSectorsGroups(2, iGRPLONGLABEL) = avSectorsGroups(2, iGRPSHORTLABEL)
        End If
    
    End If
           
    GetNewMapSectorsGroupsArray = avSectorsGroups
               
    Exit Function
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetNewMapSectorsGroupsArray", Err.Description, Erl
    
End Function

'----------------------------------------------------------
'-- Purpose       : True when the chosen grouping is a groups list read as one partition, i.e.
'                   a division used whole - as opposed to independent tags, of which one is picked
'-- Prerequisites : none - tolerant : no list chosen yet, or static groups, answer False
'-- Invoked       : Me>GetNewMapSectorsGroupsArray ; ufMapChoice>CmbBox_GrpSltn_Change,
'                   >CmbBox_LGpSltn_Change
'-- Returns       : Boolean
'-- N.B           : reads the wizard's state (AreGroupsStatic, GroupsListsSheetCodeName), so it belongs to
'                   the wizard side of the seam : never call it at drawing time, where the map's own
'                   source-sheet instance carries neither
'----------------------------------------------------------
Public Function IsPartitionGrouping() As Boolean

    On Error GoTo ErrH:

    If Me.AreGroupsStatic Then Exit Function
    If Len(Me.GroupsListsSheetCodeName) = 0 Then Exit Function

    IsPartitionGrouping = (ThisWorkbook.Maps.MapsGroupsListSheet.GroupsListMode( _
                            Me.GroupsListsSheetCodeName) = peFCT_GLISTS_MODE_PARTITION)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.IsPartitionGrouping", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The group of each top-level sector of the map, as raw SourceID -> padded GroupID.
'                   The single authority on membership : the drawing, the tree and the groups
'                   collection all read it
'-- Prerequisites : the source's identity and settings are loaded (GetSettingsCodeSpaceOfLevel)
'-- Invoked       : Me>GetNewMapGroupAndMapIntersection, >GetNewMapGroupedIDs,
'                   >GetNewMapSectorsGroupsArray ; mxSectorsGroups>InitDynamic ;
'                   xdevProjectObjectsTests>xdevProbeGroupWidth
'-- Args          : sGrpsListCodeName - the groups list
'                   sSelectedGroupID  - the group picked in the wizard (padded) ; required in tags
'                                       mode ; in partition mode, empty = the whole division,
'                                       named = the partition restricted to that group
'                   bSomeOutOfGroup   - [out] True when a top-level sector of the map belongs to
'                                       none of the retained groups
'-- Returns       : a dictionary ; a sector in no retained group is absent from it
'-- N.B           : the list and the group come as arguments, never from Me : DrawMap runs on the
'                   map's own source-sheet instance, which carries neither (only the wizard's does)
'----------------------------------------------------------
Public Function GetNewMapGroupsBySourceID( _
    ByVal sGrpsListCodeName As String, _
    ByVal sSelectedGroupID As String, _
    Optional ByRef bSomeOutOfGroup As Boolean) As gpcDictionary

    On Error GoTo ErrH:

Dim dctOut          As gpcDictionary
Dim dctMapIDs       As gpcDictionary
Dim dctGrpOfToken   As gpcDictionary
Dim avMapSourceIDs()
Dim avGroupDefs()
Dim avMatrix()
Dim asGroupOfCol()  As String
Dim sHeader         As String
Dim sKeyHeader      As String, sCodeSpace As String
Dim sSelectedToken  As String, sRawGroupID As String
Dim sSourceID       As String, sToken As String
Dim eMode           As peFCT_GLISTS_MODES
Dim iKeyCol         As Integer, iGrpCol As Integer
Dim i               As Long, j As Long

    Set dctOut = New gpcDictionary
    eMode = ThisWorkbook.Maps.MapsGroupsListSheet.GroupsListMode(sGrpsListCodeName)

'---- The map's top-level sectors, by raw SourceID
    avMapSourceIDs = Me.GetMapDataTopLevelSourceIDsArray
    Set dctMapIDs = New gpcDictionary
    For i = LBound(avMapSourceIDs) To UBound(avMapSourceIDs)
        If Not dctMapIDs.Exists(avMapSourceIDs(i)) Then dctMapIDs(avMapSourceIDs(i)) = vbNullString
    Next

'---- The list's groups, and the token of the named group, whatever the mode. A token is the text
'     naming a group in the matrix - a column header in the cross-tab form, a cell in the flat
'     form - authored in the list's native language : never match it against the translated label
    avGroupDefs = ThisWorkbook.Maps.MapsGroupsListSheet.GetGroupsList(sGrpsListCodeName)
    If Len(sSelectedGroupID) > 0 Then
        sRawGroupID = Me.MapIDsHandler.UnpadGroupID(sSelectedGroupID)
        For i = LBound(avGroupDefs, 1) To UBound(avGroupDefs, 1)
            If CStr(avGroupDefs(i, peFCT_GLISTS_COLINDX_SOURCEID)) = sRawGroupID Then
                sSelectedToken = CStr(avGroupDefs(i, peFCT_GLISTS_COLINDX_PARENTEDID))
                Exit For
            End If
        Next i
    End If


'---- The key column : the one indexing the code space of the map's top level
    sCodeSpace = Me.GetSettingsCodeSpaceOfLevel(1)
    sKeyHeader = ThisWorkbook.Maps.MapsGroupsListSheet.GroupsListKeyColumnHeader( _
                    sGrpsListCodeName, sCodeSpace)

    avMatrix = ThisWorkbook.Maps.MapsGroupsListSheet.GetSectorsByGroupList(sGrpsListCodeName)


'---- The retained groups, token -> padded GroupID : every group of a partition when none is
'     named, otherwise the named group only - a restricted partition ("world x Africa") or a tag
    Set dctGrpOfToken = New gpcDictionary
    For i = LBound(avGroupDefs, 1) To UBound(avGroupDefs, 1)
        sToken = CStr(avGroupDefs(i, peFCT_GLISTS_COLINDX_PARENTEDID))
        If Len(sToken) > 0 And Not dctGrpOfToken.Exists(sToken) Then
            If (eMode = peFCT_GLISTS_MODE_PARTITION And Len(sSelectedToken) = 0) _
               Or sToken = sSelectedToken Then _
                dctGrpOfToken(sToken) = Me.MapIDsHandler.PadGroupID( _
                                        CStr(avGroupDefs(i, peFCT_GLISTS_COLINDX_SOURCEID)))
        End If
    Next i


'---- Header pass : the key column, then the single group column (flat form) or the group each
'     column stands for (cross-tab form)
    ReDim asGroupOfCol(LBound(avMatrix, 2) To UBound(avMatrix, 2))
    For j = LBound(avMatrix, 2) To UBound(avMatrix, 2)
        sHeader = CStr(avMatrix(LBound(avMatrix, 1), j))
        If Len(sKeyHeader) > 0 Then
            If sHeader = sKeyHeader Then iKeyCol = j
        End If
        If sHeader = ThisWorkbook.Maps.MapsGroupsListSheet.GroupColumnHeader Then
            iGrpCol = j
        ElseIf dctGrpOfToken.Exists(sHeader) Then
            asGroupOfCol(j) = dctGrpOfToken(sHeader)
        End If
    Next j


'---- Guards : a request the list cannot serve raises, it never falls back silently
    '-- a tags list has no whole reading : without a group, the map would draw nothing
    If eMode = peFCT_GLISTS_MODE_TAGS And Len(sSelectedGroupID) = 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_GROUPSLISTNOTFOUND, "mxMapSourceSheet.GetNewMapGroupsBySourceID", _
            "Groups list '" & sGrpsListCodeName & "' reads as TAGS : a group must be named."
    '-- the named group has no token in the list
    If Len(sSelectedGroupID) > 0 And Len(sSelectedToken) = 0 Then
        Err.Raise peERR_ERRHDL_CODENBR_GROUPSLISTNOTFOUND, "mxMapSourceSheet.GetNewMapGroupsBySourceID", _
            "Group '" & sSelectedGroupID & "' (raw '" & sRawGroupID & _
            "') has no header token in the membership matrix of '" & sGrpsListCodeName & "'."
    End If
    '-- the list declares a key column its matrix does not have
    If Len(sKeyHeader) > 0 And iKeyCol = 0 Then
        Err.Raise peERR_ERRHDL_CODENBR_CODESPACEMALFORMED, "mxMapSourceSheet.GetNewMapGroupsBySourceID", _
            "Groups list '" & sGrpsListCodeName & "' declares code space '" & _
            sCodeSpace & "' on column '" & sKeyHeader & "', absent from its matrix header."
    End If
    '-- no key column at all : the list does not index the map's top-level code space, or one
    '   of the two declares none
    If iKeyCol = 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_CODESPACEMALFORMED, "mxMapSourceSheet.GetNewMapGroupsBySourceID", _
            "No key column resolved on groups list '" & sGrpsListCodeName & "' for code space '" & _
            sCodeSpace & "' (the source's topmost level). Check its 'Code spaces' declaration " & _
            "and that the header it names exists in the matrix."


'---- Data pass : the rows of this map's sectors only. A sector may repeat over several rows :
'     the same group twice is harmless
    For i = LBound(avMatrix, 1) + 1 To UBound(avMatrix, 1)
        sSourceID = Trim$(CStr(avMatrix(i, iKeyCol)))
        If Len(sSourceID) > 0 Then
            If dctMapIDs.Exists(sSourceID) Then
                If iGrpCol > 0 Then
                    '-- flat form : the group is one cell ; two groups for one sector are refused
                    '   upstream, by ControlGroupsMatrix and GenerateGroupsListFromMatrix
                    sToken = Trim$(CStr(avMatrix(i, iGrpCol) & vbNullString))
                    If Len(sToken) > 0 Then
                        If dctGrpOfToken.Exists(sToken) Then dctOut(sSourceID) = dctGrpOfToken(sToken)
                    End If
                Else
                    '-- cross-tab form : the only one that can flag a sector in two retained
                    '   groups this far, which breaks the partition
                    For j = LBound(avMatrix, 2) To UBound(avMatrix, 2)
                        If Len(asGroupOfCol(j)) > 0 Then
                            If avMatrix(i, j) = True Then
                                If dctOut.Exists(sSourceID) Then
                                    If dctOut(sSourceID) <> asGroupOfCol(j) Then _
                                        Err.Raise peERR_ERRHDL_CODENBR_GROUPSLISTMODEMALFORMED, _
                                            "mxMapSourceSheet.GetNewMapGroupsBySourceID", _
                                            "Groups list '" & sGrpsListCodeName & _
                                            "' is declared as a PARTITION but flags '" & sSourceID & _
                                            "' in two groups ('" & dctOut(sSourceID) & "' and '" & _
                                            asGroupOfCol(j) & "')."
                                Else
                                    dctOut(sSourceID) = asGroupOfCol(j)
                                End If
                            End If
                        End If
                    Next j
                End If
            End If
        End If
    Next i

    bSomeOutOfGroup = (dctOut.Count < dctMapIDs.Count)
    Set GetNewMapGroupsBySourceID = dctOut

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetNewMapGroupsBySourceID", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : How many of this map's sectors each group of a list holds - the non-empty
'                   groups being simply the keys of the answer
'-- Prerequisites : Me>MapIDsHandler (a mounted source : ParentMap set) ; the list is readable
'-- Invoked       : mxMapsTaxonomyCoverage>BuildSourcesGroups
'-- Args          : sGrpsListCodeName - the groups list
'-- Returns       : raw GroupID -> sector count ; empty when the pair yields nothing
'-- N.B           : one call answers every group, whatever the mode, and a sector may count in several
'                   groups (G20 and OECD) : the partition contract belongs to the drawing path. The
'                   GroupIDs are raw, for the catalogue, where the twin GetNewMapGroupsBySourceID returns
'                   padded ones, for the drawing
'----------------------------------------------------------
Public Function GetNewMapGroupSectorCounts(ByVal sGrpsListCodeName As String) As gpcDictionary

    On Error GoTo ErrH:

Dim dctOut          As gpcDictionary
Dim dctMapIDs       As gpcDictionary
Dim dctGrpOfToken   As gpcDictionary
Dim sToken          As String
Dim avMapSourceIDs()
Dim avGroupDefs()
Dim avMatrix()
Dim asGroupOfCol()  As String
Dim sHeader         As String
Dim sKeyHeader      As String, sCodeSpace As String
Dim sSourceID       As String, iGrpCol As Integer
Dim iKeyCol         As Integer
Dim i               As Long, j As Long

    Set dctOut = New gpcDictionary
    Set GetNewMapGroupSectorCounts = dctOut

'---- The map side : top-level SourceIDs as a dictionary, the matrix is scanned once against it
    avMapSourceIDs = Me.GetMapDataTopLevelSourceIDsArray
    Set dctMapIDs = New gpcDictionary
    For i = LBound(avMapSourceIDs) To UBound(avMapSourceIDs)
        If Not dctMapIDs.Exists(avMapSourceIDs(i)) Then dctMapIDs(avMapSourceIDs(i)) = vbNullString
    Next

    avGroupDefs = ThisWorkbook.Maps.MapsGroupsListSheet.GetGroupsList(sGrpsListCodeName)

'---- The KEY column : the one whose code space matches the map's topmost level
    sCodeSpace = Me.GetSettingsCodeSpaceOfLevel(1)
    sKeyHeader = ThisWorkbook.Maps.MapsGroupsListSheet.GroupsListKeyColumnHeader( _
                    sGrpsListCodeName, sCodeSpace)

    avMatrix = ThisWorkbook.Maps.MapsGroupsListSheet.GetSectorsByGroupList(sGrpsListCodeName)

'---- Which group each token stands for, for every group at once. Raw SourceID, never padded :
'     BuildSourcesGroups matches it as authored
    Set dctGrpOfToken = New gpcDictionary
    For i = LBound(avGroupDefs, 1) To UBound(avGroupDefs, 1)
        sToken = CStr(avGroupDefs(i, peFCT_GLISTS_COLINDX_PARENTEDID))
        If Len(sToken) > 0 And Not dctGrpOfToken.Exists(sToken) Then _
            dctGrpOfToken(sToken) = Trim$(CStr(avGroupDefs(i, peFCT_GLISTS_COLINDX_SOURCEID)))
    Next i

'---- Header pass : the key column, and - in the cross-tab form - the group each column stands
'     for. In the flat form there is a single group column, named by a reserved header
    ReDim asGroupOfCol(LBound(avMatrix, 2) To UBound(avMatrix, 2))
    For j = LBound(avMatrix, 2) To UBound(avMatrix, 2)
        sHeader = CStr(avMatrix(LBound(avMatrix, 1), j))
        If Len(sKeyHeader) > 0 Then
            If sHeader = sKeyHeader Then iKeyCol = j
        End If
        If sHeader = ThisWorkbook.Maps.MapsGroupsListSheet.GroupColumnHeader Then
            iGrpCol = j
        ElseIf dctGrpOfToken.Exists(sHeader) Then
            asGroupOfCol(j) = dctGrpOfToken(sHeader)
        End If
    Next j

'---- Same fail-loud contract as the twin : an unresolved key column is a data fault, and a caller
'     pre-filtering on the code space cannot reach it
    If iKeyCol = 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_CODESPACEMALFORMED, "mxMapSourceSheet.GetNewMapGroupSectorCounts", _
            "No key column resolved on groups list '" & sGrpsListCodeName & "' for code space '" & _
            sCodeSpace & "' (the source's topmost level). Check its 'Code spaces' declaration " & _
            "and that the header it names exists in the matrix."

'---- Data pass : one tally per group, over the sectors of this map only
    For i = LBound(avMatrix, 1) + 1 To UBound(avMatrix, 1)
        sSourceID = Trim$(CStr(avMatrix(i, iKeyCol)))
        If Len(sSourceID) > 0 Then
        If dctMapIDs.Exists(sSourceID) Then
            If iGrpCol > 0 Then
                sToken = Trim$(CStr(avMatrix(i, iGrpCol) & vbNullString))
                If Len(sToken) > 0 Then
                    If dctGrpOfToken.Exists(sToken) Then
                        If dctOut.Exists(dctGrpOfToken(sToken)) Then
                            dctOut(dctGrpOfToken(sToken)) = dctOut(dctGrpOfToken(sToken)) + 1
                        Else
                            dctOut(dctGrpOfToken(sToken)) = 1
                        End If
                    End If
                End If
            Else
                For j = LBound(avMatrix, 2) To UBound(avMatrix, 2)
                    If Len(asGroupOfCol(j)) > 0 Then
                        If avMatrix(i, j) = True Then
                            If dctOut.Exists(asGroupOfCol(j)) Then
                                dctOut(asGroupOfCol(j)) = dctOut(asGroupOfCol(j)) + 1
                            Else
                                dctOut(asGroupOfCol(j)) = 1
                            End If
                        End If
                    End If
                Next j
            End If
        End If
        End If
    Next i

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetNewMapGroupSectorCounts", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Identifies short IDs of the map that belong to a group of the list
'-- Prerequisites : Me.GroupsListsSheetCodeName and Me.GroupLabel must be defined
'-- Invoked       : ufMapChoice>CmbBox_GrpSltn_Change
'-- Args          : none
'-- Returns       : array of short IDs included in selected group
'----------------------------------------------------------
Public Function GetNewMapGroupAndMapIntersection() As Variant()

    On Error GoTo ErrH:

Dim dctGroups   As gpcDictionary
Dim avOut()     As Variant
Dim vKey        As Variant
Dim i           As Long

'---- The membership authority answers which group ; this fa ade keeps the historical output,
'     the flat list of the map's sectors that belong to a group of the list
    Set dctGroups = Me.GetNewMapGroupsBySourceID(Me.GroupsListsSheetCodeName, Me.GroupID)
    If dctGroups.Count = 0 Then Exit Function

    ReDim avOut(0 To dctGroups.Count - 1)
    For Each vKey In dctGroups.Keys
        avOut(i) = vKey
        i = i + 1
    Next
    GetNewMapGroupAndMapIntersection = avOut
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetNewMapGroupAndMapIntersection", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : True if every top-level sector of the map is in the selected group
'                   Top level is relative : a sector is top-level when its parent is not itself a sector of the map
'                   Lower levels inherit their parent's grouping, so they are not tested
'                   If all top-level sectors are in the group, the group discriminates nothing -> caller confirms
'-- Prerequisites : intersection already computed (passed in, not recomputed)
'-- Invoked       : ufMapChoice>CmbBox_GrpSltn_Change
'-- Args          : avIntersection - the array returned by GetNewMapGroupAndMapIntersection
'-- Returns       : True if the whole map is in the group
'----------------------------------------------------------
Public Function IsWholeMapInGroup(ByRef avIntersection) As Boolean

    On Error GoTo ErrH:

Dim dctI            As gpcDictionary
Dim dctMapSourceIDs As gpcDictionary
Dim avSectors()
Dim sParentId       As String
Dim i               As Long

    If fmodArraysFunctions.IsArrayEmpty(avIntersection) Then Exit Function

    '-- Set of intersection short IDs (I is 1D, base 0)
    Set dctI = New gpcDictionary
    For i = LBound(avIntersection) To UBound(avIntersection)
        dctI(avIntersection(i)) = vbNullString
    Next

    avSectors = Me.GetMapDataGroupedIDToBgdTypeArray

    '-- Set of the map's sector short IDs (backgrounds excluded), used to spot the top level :
    '   a sector is top-level when its parent is not itself a sector of the map.
    Set dctMapSourceIDs = New gpcDictionary
    For i = LBound(avSectors, 1) To UBound(avSectors, 1)
        If avSectors(i, ceARR_MAPSRC_COL_SRCDATA_BACKGROUNDTYPE) = vbNullString Then
            dctMapSourceIDs(avSectors(i, ceARR_MAPSRC_COL_SRCDATA_SOURCEID)) = vbNullString
        End If
    Next

    '-- Every top-level sector must be in I ; lower levels inherit and are skipped.
    IsWholeMapInGroup = True
    For i = LBound(avSectors, 1) To UBound(avSectors, 1)
        If avSectors(i, ceARR_MAPSRC_COL_SRCDATA_BACKGROUNDTYPE) = vbNullString Then
            sParentId = avSectors(i, ceARR_MAPSRC_COL_SRCDATA_PARENTSECTORPARENTEDID)
            If sParentId = vbNullString Or Not dctMapSourceIDs.Exists(sParentId) Then   ' top-level sector
                If Not dctI.Exists(avSectors(i, ceARR_MAPSRC_COL_SRCDATA_SOURCEID)) Then
                    IsWholeMapInGroup = False
                    Exit For
                End If
            End If
        End If
    Next

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.IsWholeMapInGroup", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Generates an arrays of sectors ID according to group choosed in ufMapChoice
'-- Prerequisites : Me>MapIDsHandler
'-- Invoked       : ufMapChoice>DisplayTree ; ufMapsInfos>DisplayTree
'-- Args          : none
'-- Returns       : array of sectors GroupedIDs set according to existing groups choosed for map to be drawn
'----------------------------------------------------------
Public Function GetNewMapGroupedIDs() As Variant()
    On Error GoTo ErrH:

Dim mxIDsHdlr           As mxMapIDsHandler
Dim avMapParentedIDToLongLabel()
Dim avMapGroupedID()
Dim avMapBackgroundType()
Dim avGroupAndMapIntersection()
Dim avGroupedIDs()      As Variant
Dim sParentedID         As String, sGroupedID As String, sGroupID As String, sSourceID As String
Dim sParentNodeID       As String, sGroupKeyID As String
Dim sDfltGrpID          As String
Dim sSep                As String
Dim bStatic             As Boolean
Dim bInGroup            As Boolean
Dim iLvl                As Integer
Dim i                   As Long


'---- Sets variables
    avMapParentedIDToLongLabel = Me.GetMapDataParentedIDToLongLabelArray
    avMapGroupedID = Me.GetMapDataGroupedIDToParentedIDArray
    avMapBackgroundType = Me.GetMapDataGroupedIDToBgdTypeArray

    Set mxIDsHdlr = Me.MapIDsHandler
    sDfltGrpID = mxIDsHdlr.GetIDDefaultGroupID
    sSep = mxIDsHdlr.IDsDefaultSeparator
    bStatic = Me.AreGroupsStatic Or Me.GroupID = sDfltGrpID


'---- Dictionary used to identify background shapes later in procedure
    Dim dctMapBackgroundType As Object
    Set dctMapBackgroundType = New gpcDictionary
    For i = LBound(avMapBackgroundType, 1) To UBound(avMapBackgroundType, 1)
        If Not dctMapBackgroundType.Exists(avMapBackgroundType(i, ceARR_MAPSRC_COL_SRCDATA_PARENTEDID)) Then
            If Val(avMapBackgroundType(i, UBound(avMapBackgroundType, 2))) <> 0 Then
            dctMapBackgroundType.Add avMapBackgroundType(i, ceARR_MAPSRC_COL_SRCDATA_PARENTEDID), avMapBackgroundType(i, UBound(avMapBackgroundType, 2))
            End If
        End If
    Next


'---- Sets dictionaries used to defined GroupID and GroupedID of each sector

    '-- for static groups : dictionary of pairs ParentedID/GroupID
    If bStatic Then
    
        Dim dctSectorsGroupID As Object
        Dim iGrpDID As Integer, iParentedID As Integer
        Dim sBgdGrpID   As String
        Dim sMyGroupID  As String
        Dim bGrpIsDflt  As Boolean
        iGrpDID = LBound(avMapGroupedID, 2)
        iParentedID = UBound(avMapGroupedID, 2)
        sBgdGrpID = mxIDsHdlr.GetIDBackgroundGroupID
        sMyGroupID = Me.GroupID
        bGrpIsDflt = (sMyGroupID = sDfltGrpID)
        Set dctSectorsGroupID = New gpcDictionary
        For i = LBound(avMapGroupedID, 1) To UBound(avMapGroupedID, 1)
            If bGrpIsDflt Then
                sGroupID = sMyGroupID
            Else
                sGroupID = mxIDsHdlr.GetIDGroupID(avMapGroupedID(i, iGrpDID))
            End If
            sParentedID = avMapGroupedID(i, iParentedID)
            If sGroupID <> sBgdGrpID And _
             Not dctSectorsGroupID.Exists(sParentedID) Then dctSectorsGroupID(sParentedID) = sGroupID
        Next

    '-- for dynamic groups : SourceID -> padded GroupID ; answers to the question 'which
    '   group?', so this branch is as N-ary as the static one above
    Else

        Dim dctGroupBySourceID As gpcDictionary
        Set dctGroupBySourceID = Me.GetNewMapGroupsBySourceID(Me.GroupsListsSheetCodeName, Me.GroupID)
    End If


'---- Creates an array avGroupedIDs of all sectors IDs with the wright GroupedID

    ReDim avGroupedIDs(LBound(avMapParentedIDToLongLabel, 1) To UBound(avMapParentedIDToLongLabel, 1), ceARR_MAPSRC_COL_SCTRSID_GROUPEDID To ceARR_MAPSRC_COL_SCTRSID_LONGLABEL)
    iParentedID = LBound(avMapParentedIDToLongLabel, 2)

    For i = LBound(avMapParentedIDToLongLabel, 1) To UBound(avMapParentedIDToLongLabel, 1)
            
    '-- Defines IDs associated with each given sector
        
        'ParentedID
        sParentedID = avMapParentedIDToLongLabel(i, iParentedID)
        
        If Not dctMapBackgroundType.Exists(sParentedID) Then 'excludes background shapes
        
        'SourceID
        sSourceID = mxIDsHdlr.GetIDSourceIDFromParentedID(sParentedID)
        
        'Level
        iLvl = mxIDsHdlr.GetLvlFromParentedID(sParentedID)
        
        'GroupID
        If bStatic Then
            '-- Exists first : reading an absent key would create it
            If dctSectorsGroupID.Exists(sParentedID) Then
                sGroupID = dctSectorsGroupID(sParentedID)
            Else
                sGroupID = vbNullString
            End If
        Else
            '-- Dynamic groups : membership is looked up for the top-level ancestor, and every sub-sector
            '   inherits it. A node's parent key (ParentNodeID below) is its own GroupedID minus the last
            '   segment : in another group than its parent, a sub-sector would ask for a node that does not
            '   exist, and the tree's Nodes(key) would fail with error 5
            If iLvl = 1 Then
                sGroupKeyID = sSourceID
            Else
                sGroupKeyID = mxIDsHdlr.GetIDSourceIDFromParentedID( _
                                mxIDsHdlr.GetIDLevel1ParentSectorParentedIDFromParentedID(sParentedID))
            End If
            If dctGroupBySourceID.Exists(sGroupKeyID) Then
                sGroupID = dctGroupBySourceID(sGroupKeyID)
            Else
                sGroupID = sDfltGrpID
            End If
        End If
        
        'GroupedID
        sGroupedID = sGroupID & sSep & sParentedID
                
        'ParentNodeID
        If iLvl = 1 Then
            sParentNodeID = sGroupID
        Else
            sParentNodeID = mxIDsHdlr.GetIDParentSectorParentedIDFromParentedID(sGroupedID, iLvl) 'N.B: GetIDParentSectorParentedIDFromParentedID works with GroupedId as welle as with ParentedID
        End If
            
    '-- Adds those IDs in an array
        avGroupedIDs(i, ceARR_MAPSRC_COL_SCTRSID_GROUPEDID) = sGroupedID
        avGroupedIDs(i, ceARR_MAPSRC_COL_SCTRSID_GROUPID) = sGroupID
        avGroupedIDs(i, ceARR_MAPSRC_COL_SCTRSID_PARENTNODEID) = sParentNodeID
        avGroupedIDs(i, ceARR_MAPSRC_COL_SCTRSID_LEVEL) = iLvl
        avGroupedIDs(i, ceARR_MAPSRC_COL_SCTRSID_LONGLABEL) = avMapParentedIDToLongLabel(i, UBound(avMapParentedIDToLongLabel, 2))
    
        End If
    
    Next
    
    GetNewMapGroupedIDs = avGroupedIDs

    Exit Function
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetNewMapGroupedIDs", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Generates a dictionary of pairs level/level title (GetLevelTitle), in the map's
'                   language when the map is known, else the interface's
'-- Prerequisites : Existing MapSourceSheet
'-- Invoked       : Me>LevelLabels
'-- Args          : None
'-- Returns       : dictionary of pairs level/level label
'----------------------------------------------------------
Private Function GetNewMapLevelLabels() As Object

    On Error GoTo ErrH:

Dim dctLevelLabels As gpcDictionary
Dim avMapParentedIDToCoordinates()
Dim sParentedID As String, sLang As String
Dim iLvl As Integer
Dim i As Long

'---- one rule, in DisplayLanguage : the map's, the wizard's choice, then the interface's
    sLang = DisplayLanguage

    avMapParentedIDToCoordinates = Me.GetMapDataParentedIDToCoordinatesArray
    
    Set dctLevelLabels = Nothing 'levels<->levels-labels dictionary
    Set dctLevelLabels = New gpcDictionary
    For i = LBound(avMapParentedIDToCoordinates, 1) + 1 To UBound(avMapParentedIDToCoordinates, 1)
        sParentedID = avMapParentedIDToCoordinates(i, LBound(avMapParentedIDToCoordinates, 1))
        iLvl = Me.MapIDsHandler.GetLvlFromParentedID(sParentedID)
        If Not dctLevelLabels.Exists(iLvl) Then
            dctLevelLabels(iLvl) = Me.GetLevelTitle( _
                iLvl, _
                CStr(avMapParentedIDToCoordinates(i, ceARR_MAPSRC_COL_SRCDATA_SECTTYPELBL - 1)), _
                sLang) 'N.B: -1 -> ceARR_MAPSRC_COL_SRCDATA is base-1, array is base-0
        End If
    Next
    
    Set GetNewMapLevelLabels = dctLevelLabels
    
    Exit Function
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetNewMapLevelLabels", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The title of one sector level in the target language, singular : the legend
'                   title, the formatting pages, the level combo of the map choice, and the level
'                   label of every sector of that level
'-- Prerequisites : SourceSheet
'-- Invoked       : Me>GetNewMapLevelLabels ; mxMapLabels>ResolveInto ; mxSector>GetLabel
'-- Args          : iLvl         - the sector level (1 = topmost)
'                   sNativeLabel - the native level label of a sector of that level (source column M)
'                   sLang        - target language
'-- Returns       : the first of : (1) the native label when sLang is the source's own language ;
'                   (2) the source's per-LEVEL override, matrix key "#<level>", translated into sLang ;
'                   (3) the unit label of the sectors type named by the level's code space and the
'                   source's taxonomy node ; (4) the native label
'-- N.B           : the matrix carries no LevelLabel row per sector. An override by hand is available.
'----------------------------------------------------------
Public Function GetLevelTitle( _
    ByVal iLvl As Integer, _
    ByVal sNativeLabel As String, _
    ByVal sLang As String) As String

    On Error GoTo ErrH:

Dim sSpace As String, sType As String, sText As String

'---- (1) the source's own language : the native label is the source's own word
    If sLang = ThisWorkbook.Maps.MapsLocalizer.SourceLanguageCode Or sLang = Me.GetSettingsMapLanguage Then
        GetLevelTitle = sNativeLabel
        Exit Function
    End If

'---- (2) the source's per-level override, when it translates this level into sLang : an empty
'     fallback tells a miss
    sText = CStr(ThisWorkbook.Maps.MapsLocalizer.GetLocalizedMapItemText( _
                Me.MapTranslationWorkbook, Me.MapTranslationSheetCodeName, sLang, csI18N_KEY_LEVELPREFIX & iLvl, _
                peOBJ_MAPSRC_TXTTYPE_LEVELLABEL, vbNullString))
    If Len(sText) > 0 Then
        GetLevelTitle = sText
        Exit Function
    End If

'---- (3) the sectors type the level's code space names on this source's territory
    sSpace = Me.GetSettingsCodeSpaceOfLevel(iLvl)
    If Len(sSpace) > 0 Then
        With ThisWorkbook.Maps.MapsCodeSpacesSheet
            sType = .GetSectorsTypeForTerritory(sSpace, Me.GetSettingsMapTaxonomyID)
            If Len(sType) > 0 Then
                GetLevelTitle = .GetSectorsTypeUnitLabel(sType, sLang)
                Exit Function
            End If
        End With
    End If

'---- (4) the native label
    GetLevelTitle = sNativeLabel

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetLevelTitle", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The label of one sector in the target language : what a sector shape, a data label
'                   or a legend shows, long form or short form
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMapLabels>ResolveInto ; mxSector>GetLabel
'-- Args          : sParentedID            - the sector's ParentedID, the key of the source's own matrix
'                   sSourceID              - the sector's raw code, the key of its code space's list
'                   iLvl                   - the sector level (1 = topmost)
'                   sNativeLabel           - the sector's native label, as the source sheet writes it
'                   eTxtType               - LONGLABEL or SHORTLABEL
'                   sLang                  - target language
'                   vTranslatSheetCodeName - optional : the matrix codename, already resolved through
'                                            Me>MapTranslationSheetCodeName by a caller that asks for many
'                                            sectors ; missing, it is resolved here
'-- Returns       : the first of : (1) the source's own matrix row ; (2) the code list of the space the
'                   level declares, at the sector's code, long label only ; (3) the native label
'-- N.B           : the order differs from GetLevelTitle on purpose : the matrix comes first in every
'                   language, as it carries a source's own wording and the codes no official list holds.
'                   Step (2) is skipped when the target language is the source's : there the native text
'                   is the wording the source chose
'-- N.B           : Me>MapTranslationSheetCodeName walks every sheet of the library : a caller that asks
'                   for many sectors resolves the matrix once and hands it over (mxMapLabels>ResolveInto)
'----------------------------------------------------------
Public Function GetSectorLabel( _
    ByVal sParentedID As String, _
    ByVal sSourceID As String, _
    ByVal iLvl As Integer, _
    ByVal sNativeLabel As String, _
    ByVal eTxtType As peOBJ_MAPSRC_TXTTYPES, _
    ByVal sLang As String, _
    Optional ByVal vTranslatSheetCodeName As Variant) As String

    On Error GoTo ErrH:

Dim sSpace          As String
Dim sText           As String
Dim sTransCodeName  As String

    If IsMissing(vTranslatSheetCodeName) Then
        sTransCodeName = Me.MapTranslationSheetCodeName
    Else
        sTransCodeName = CStr(vTranslatSheetCodeName)
    End If

'---- (1) the source's own matrix : an empty fallback tells a miss
    sText = CStr(ThisWorkbook.Maps.MapsLocalizer.GetLocalizedMapItemText( _
                Me.MapTranslationWorkbook, sTransCodeName, sLang, sParentedID, _
                eTxtType, vbNullString))
    If Len(sText) > 0 Then
        GetSectorLabel = sText
        Exit Function
    End If

'---- (2) the code list of the space this level declares, at the sector's own code. Long label only : a
'     list holds one name per code and language, and a short label is a display choice of the map
    If eTxtType = peOBJ_MAPSRC_TXTTYPE_LONGLABEL _
       And sLang <> ThisWorkbook.Maps.MapsLocalizer.SourceLanguageCode _
       And sLang <> Me.GetSettingsMapLanguage Then
        sSpace = Me.GetSettingsCodeSpaceOfLevel(iLvl)
        If Len(sSpace) > 0 Then
            sText = ThisWorkbook.Maps.MapsCodeListsSheet.GetLocalizedCodeLabel(sSpace, sSourceID, sLang)
            If Len(sText) > 0 Then
                GetSectorLabel = sText
                Exit Function
            End If
        End If
    End If

'---- (3) the native label
    GetSectorLabel = sNativeLabel

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetSectorLabel", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The language this source's texts are read in : its map's when it has one, the
'                   one the wizard has just chosen while it has not, the interface's otherwise
'-- Prerequisites : none
'-- Invoked       : Me>GetMapDataParentedIDToLongLabelArray, >GetNewMapLevelLabels,
'                   >GetNewMapSectorsGroupsArray (twice)
'-- Returns       : a language code
'-- N.B           : four sites decided this on their own, each falling back to the interface
'                   language. One rule, one place
'----------------------------------------------------------
Private Function DisplayLanguage() As String

    On Error GoTo ErrH:

    If Not Me.Parent Is Nothing Then
        DisplayLanguage = Me.Parent.Language
    ElseIf Len(cpWizardLanguage) > 0 Then
        DisplayLanguage = cpWizardLanguage
    Else
        DisplayLanguage = ThisWorkbook.Maps.MapsLocalizer.Language
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.DisplayLanguage", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Resets class variables when drawing a new map
'-- Prerequisites : none
'-- Invoked       : ufMapChoice>CmbBox_MapChce_Change, >UserForm_Activate, >UserForm_QueryClose ;
'                   ufMapsInfos>coMapsTrvw_NodeSelected, >UserForm_Initialize, >UserForm_QueryClose ;
'                   xdevSmokeTest>DrawMapHeadless
'-- Args          : none
'----------------------------------------------------------
Public Sub ResetNewMapVariables()

' cavSettings
    Erase cavSettings

' Data cache arrays
    Erase cavParentedIDToLongLabel
    Erase cavGroupedIDToParentedID
    Erase cavGroupedIDToBgdType

' MapSourceArray and its index
    Erase cpMapSourceArray
    Set cdctMapSourcesIndex = Nothing
    
' Parent
    Set Me.Parent = Nothing

' LevelLabels
    Set Me.LevelLabels = Nothing

' SelectedGroupedIDs and SelectedNeighbourIDs
    Me.ClearNewMapSelection

' GroupsListsSheetCodeName
    Me.GroupsListsSheetCodeName = vbNullString

' Reesta map source adding workflow flags
    Me.IsSourceInVisibleWorkbook = False
    Me.AuthoringSourceCodeName = vbNullString

' GroupID
    Me.GroupID = vbNullString

' GroupLabel
    Me.GroupLabel = vbNullString

End Sub

'----------------------------------------------------------
'-- Purpose       : Drops the new-map selection : the chosen sectors and their neighbours
'-- Prerequisites : none
'-- Invoked       : Me>ResetNewMapVariables ; mxMaps>RemoveMap
'-- Args          : none
'-- N.B           : the two arrays go together : neighbours only mean something against the selection they
'                   surround
'----------------------------------------------------------
Public Sub ClearNewMapSelection()

    On Error GoTo ErrH:

    Erase cpSelectedGroupedIDs
    Erase cpSelectedNeighbourIDs

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.ClearNewMapSelection", Err.Description, Erl

End Sub

'--------------------------
' i18n methods
'--------------------------

'----------------------------------------------------------
'-- Purpose       : native (untranslated) i18n seed rows for this source
'--                 -> array (1..n, 1..3) : KEY | KIND | native text
'--                 KIND : L LongLabel / S ShortLabel / G Group / M Meta - No LevelLabel : a level's
'--                 title comes from its sectors type, an override is a hand-set "#<level>" row
'-- Prerequisites : SourceSheet
'-- Invoked       : mxMapsTranslationAuthoring>CreateTranslationMatrix
'-- N.B           : a sector whose code its level's code list holds gets no row : GetSectorLabel reads the
'                   matrix before the list, and a filled cell would override the official name
'                   (mxMapsCodeListsSheet>GetLocalizedCodeLabel). A language with no official form falls
'                   back on the native name. A retired code is held, with its name (CodeStatus not
'                   UNKNOWN)
'-- N.B           : the other sectors are seeded : the matrix is the only place their name can be
'                   translated. So are the background rows, the groups and the textual metadata
'----------------------------------------------------------
Public Function Get18nMatrixSheetArray() As Variant

    On Error GoTo ErrH:

Dim avMapSource()   As Variant
Dim avGroups        As Variant
Dim oSeen           As gpcDictionary
Dim oRows           As Collection
Dim avOut()         As Variant
Dim vRow            As Variant
Dim oWSht           As Worksheet
Dim asLevelSpace(peLevel1 To peLevel4)  As String
Dim abLevelListed(peLevel1 To peLevel4) As Boolean
Dim sParentedID     As String, sCode As String
Dim lLevel          As Long
Dim bListed         As Boolean
Dim i               As Long

    Set oSeen = New gpcDictionary
    Set oRows = New Collection
    Set oWSht = Me.RequiredSourceSheet

'---- The code space of each level, and whether it has a list : read once, the loop runs over every row
    For lLevel = peLevel1 To peLevel4
        asLevelSpace(lLevel) = Me.GetSettingsCodeSpaceOfLevel(lLevel)
        If Len(asLevelSpace(lLevel)) > 0 Then _
            abLevelListed(lLevel) = ThisWorkbook.Maps.MapsCodeListsSheet.HasCodeList(asLevelSpace(lLevel))
    Next lLevel

'---- Sectors + background shapes (native labels, enum-aligned load like InitSourceSectors). A sector
'     whose code its level's list holds is left out : see the header
    avMapSource = _
        fmodRangesFunctions.GetBlockAsArray( _
            oWSht, ciRNG_MAPSRC_ROW_SOURCE_INIT - 1, ciRNG_MAPSRC_COL_SOURCE_INIT)
    For i = LBound(avMapSource, 1) + 1 To UBound(avMapSource, 1)
        sParentedID = CStr(avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_PARENTEDID))
        bListed = False
        If Len(CStr(avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_BACKGROUNDTYPE))) = 0 And Len(sParentedID) > 0 Then
            lLevel = UBound(Split(sParentedID, ThisWorkbook.PROJECTSTRINGSPLITTER)) + 1
            If lLevel >= peLevel1 And lLevel <= peLevel4 Then
                If abLevelListed(lLevel) Then
                    sCode = Trim$(CStr(avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_SOURCEID)))
                    bListed = (ThisWorkbook.Maps.MapsCodeListsSheet.CodeStatus(asLevelSpace(lLevel), sCode) _
                               <> peFCT_CDLIST_CODESTATUS_UNKNOWN)
                End If
            End If
        End If
        If Not bListed Then
            AddI18nMatrixRow oSeen, oRows, _
                sParentedID, peOBJ_MAPSRC_TXTTYPE_LONGLABEL, avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_LONGLABEL)
            AddI18nMatrixRow oSeen, oRows, _
                sParentedID, peOBJ_MAPSRC_TXTTYPE_SHORTLABEL, avMapSource(i, ceARR_MAPSRC_COL_SRCDATA_SHORTLABEL)
        End If
    Next i

'---- Groups (mirror GetNewMapSectorsGroupsArray so KEYs match the "GroupLabel" lookups)
    If Me.GetSettingsGroupsAreStatic Then
        avGroups = Me.GetMapDataGroupsArray
        For i = LBound(avGroups, 1) To UBound(avGroups, 1)
            AddI18nMatrixRow oSeen, oRows, CStr(avGroups(i, LBound(avGroups, 2))), peOBJ_MAPSRC_TXTTYPE_LONGGROUPLABEL, avGroups(i, UBound(avGroups, 2))
            AddI18nMatrixRow oSeen, oRows, CStr(avGroups(i, LBound(avGroups, 2))), peOBJ_MAPSRC_TXTTYPE_SHORTGROUPLABEL, avGroups(i, UBound(avGroups, 2))
        Next i
    Else
        AddI18nMatrixRow oSeen, oRows, CStr(Me.GroupID), peOBJ_MAPSRC_TXTTYPE_LONGGROUPLABEL, Me.GroupLabel
        AddI18nMatrixRow oSeen, oRows, CStr(Me.GroupID), peOBJ_MAPSRC_TXTTYPE_SHORTGROUPLABEL, Me.GroupLabel
    End If

'---- Textual metadata (raw cells, bypassing the translating getters)
    AddI18nMatrixRow oSeen, oRows, _
        "LABEL", peOBJ_MAPSRC_TXTTYPE_METADATATEXT, oWSht.Cells(ceARR_MAPSRC_ROW_DEFSTGS_MAPLABEL, ciRNG_MAPSRC_COL_DEFSTGS).Value2
    AddI18nMatrixRow oSeen, oRows, _
        "DESCRIPTION", peOBJ_MAPSRC_TXTTYPE_METADATATEXT, oWSht.Cells(ceARR_MAPSRC_ROW_DEFSTGS_MAPDESCRIPTION, ciRNG_MAPSRC_COL_DEFSTGS).Value2
    AddI18nMatrixRow oSeen, oRows, _
        "PROJECTIONTYPE", peOBJ_MAPSRC_TXTTYPE_METADATATEXT, oWSht.Cells(ceARR_MAPSRC_ROW_DEFSTGS_PROJECTIONTYPE, ciRNG_MAPSRC_COL_DEFSTGS).Value2
    AddI18nMatrixRow oSeen, oRows, _
        "LICENCE", peOBJ_MAPSRC_TXTTYPE_METADATATEXT, oWSht.Cells(ceARR_MAPSRC_ROW_DEFSTGS_MAPLICENCE, ciRNG_MAPSRC_COL_DEFSTGS).Value2

'---- Emits the collection as a (1..n, 1..3) array
    If oRows.Count = 0 Then Exit Function
    ReDim avOut(1 To oRows.Count, 1 To peFCT_TRNSMX_COLINDX_TEXT)
    i = 1
    For Each vRow In oRows
        avOut(i, peFCT_TRNSMX_COLINDX_KEY) = vRow(0)
        avOut(i, peFCT_TRNSMX_COLINDX_KIND) = vRow(1)
        avOut(i, peFCT_TRNSMX_COLINDX_TEXT) = vRow(2)
        i = i + 1
    Next vRow
    Get18nMatrixSheetArray = avOut

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.Get18nMatrixSheetArray", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Appends one deduplicated seed row (KEY|KIND unique) to the
'                   i18n matrix accumulator.
'-- Prerequisites : none
'-- Invoked       : Me>Get18nMatrixSheetArray
'-- Args          : oSeen           - dedup set of KEY|KIND
'                   oRows           - row accumulator collection
'                   sMapObjectKey   - map item key
'                   eMapSrcTextType - the text type
'                   vNative         - native (untranslated) text
'----------------------------------------------------------
Private Sub AddI18nMatrixRow( _
        ByRef oSeen As gpcDictionary, _
        ByRef oRows As Collection, _
        ByVal sMapObjectKey As String, _
        ByVal eMapSrcTextType As peOBJ_MAPSRC_TXTTYPES, _
        ByVal vNative As Variant)
        
    On Error GoTo ErrH:

Dim sKey As String
    
    sKey = sMapObjectKey & ThisWorkbook.PROJECTFIELDSPLITTER & ThisWorkbook.Maps.MapsLocalizer.GetMapSourceTextType(eMapSrcTextType)
    If Len(sMapObjectKey) = 0 Then Exit Sub
    If oSeen.Exists(sKey) Then Exit Sub
    oSeen.Add sKey, True
    oRows.Add Array(sMapObjectKey, ThisWorkbook.Maps.MapsLocalizer.GetMapSourceTextType(eMapSrcTextType), vNative)

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.AddI18nMatrixRow", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Wrapper over MapsLocalizer>GetLocalizedMapItemText for this source's MapT overlay (map language when the map is known, else the
'                   interface language).
'-- Prerequisites : none
'-- Invoked       : Me>GetNewMapSectorsGroupsArray, >GetSettingsMapCreditLicence,
'                   >GetSettingsMapDescription, >GetSettingsMapLabel
'-- Args          : sKey      - map item key
'                   eTextType - which label (long / short / level / group / meta)
'                   vNative   - native fallback text
'-- Returns       : the translated text, or vNative
'----------------------------------------------------------
Private Function Localize( _
    ByVal sKey As String, _
    ByVal eTextType As peOBJ_MAPSRC_TXTTYPES, _
    ByVal vNative As Variant) As Variant
    
    On Error GoTo ErrH:
    
Dim sLang As String

    If Not Me.Parent Is Nothing Then
        sLang = Me.Parent.Language
    Else
        sLang = ThisWorkbook.Maps.MapsLocalizer.Language
    End If
    
    Localize = ThisWorkbook.Maps.MapsLocalizer.GetLocalizedMapItemText( _
        Me.MapTranslationWorkbook, _
        Me.MapTranslationSheetCodeName, _
        sLang, _
        CStr(sKey), eTextType, _
        vNative)
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.Localize", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Wrapper over ThisWorkbook.Maps.MapsLocalizer.GetText.
'-- Prerequisites : none
'-- Invoked       : Me>ControlNewMapSourceSheet, >FinalizeMapSource, >RawIDsFindings,
'                   >RequiredSourceSheet, >TestMapDrawing
'-- Args          : sStringID - i18n key
'-- Returns       : the localized string
'----------------------------------------------------------
Private Function GetText(ByVal sStringID As String) As String

    On Error GoTo ErrH:
    
    GetText = ThisWorkbook.Maps.MapsLocalizer.GetText(sStringID)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapSourceSheet.GetText", Err.Description, Erl

End Function


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
    #If mxDEBUG Then
    plMapSourceSheetInstances = plMapSourceSheetInstances + 1
    #End If
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plMapSourceSheetInstances = plMapSourceSheetInstances - 1
    #End If
End Sub



