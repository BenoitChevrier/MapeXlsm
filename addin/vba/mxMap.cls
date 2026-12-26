VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMap"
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
' Class name    :   mxMap
' Hierarchy     :   ThisWorkbook > mxMaps > mxMap
' Purpose       :   A single drawn map : owns every model collection (sectors,
'                   groups, data, shapes, legends, layers), its sheet wrappers and
'                   ID handler, and the draw / update / relabel operations.
' Depends on    :   mxMaps, mxMapSourceSheet, mxMapDataSheet, mxMapBackupSheet, mxSector,
'                   mxSectors, mxSectorsGroups, mxSectorShapes, mxData, mxDataShapeTypes,
'                   mxDataShapes, mxMapShapes, mxGeoCodedShapes, mxBackgroundShapes, mxLegendShapes,
'                   mxLayers, mxMapLayout, mxMapFormatter, mxMapShapesDrawer, mxUForms,
'                   mxMapIDsHandler, mxMapsLocalizer, gpcDictionary
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' Parent                                mxMaps                              Read-Write  : owning mxMaps
'
' MapSourceSheet                        mxMapSourceSheet                    Read-Write  : the map's source-sheet wrapper
' MapDataSheet                          mxMapDataSheet                      Read-Write  : the map's data-sheet wrapper
' MapBackupSheet                        mxMapBackupSheet                    Read-Write  : the map's backup-sheet wrapper (the map sheet itself)
' SheetCodeName                         String                              Read-Write  : map sheet codename (identity ; stamps the backup sheet)
' DataSheetCodeName                     String                              Read-Write  : data sheet codename
' SourceSheetCodeName                   String                              Read-Write  : source sheet codename
' GrpsLstSheetCodeName                  String                              Read-Write  : groups-list sheet codename
' MapSheet                              Worksheet                           Read-Only   : the map Worksheet (resolved by codename, cached)
' DataSheet                             Worksheet                           Read-Only   : the data Worksheet (resolved by codename, cached)
'
' SourceSectors                         mxSectors                           Read-Write  : all source sectors (from the source sheet)
' Sectors                               mxSectors                           Read-Write  : sectors selected for this map
' SourceBackgroundShapes                mxSectors                           Read-Write  : source background shapes
' SectorsLayersCount                    Integer                             Read-Write  : number of sector-color layers
'
' SectorsGroups                         mxSectorsGroups                     Read-Write  : the sectors groups
' DefaultAreGroupsStatic                Boolean                             Read-Write  : source default : groups are static
' AreGroupsStatic                       Boolean                             Read-Write  : this map : groups are static
' AreGroupsDefined                      Boolean                             Read-Write  : this map has groups
' GroupsCount                           Integer                             Read-Write  : number of groups
' AreSectorLabelsDrawn                  Boolean                             Read/Write  : are sectors labels shapes drawn on map
' BackgroundChoice                      peOBJ_MTYPES_BGSMODES               Read/Write  : draw-time background mode, posed before DrawMap
'
' SourceData                            mxData                              Read-Write  : source data table
' Data                                  mxData                              Read-Write  : the map's data table
' MapLabels                             mxMapLabels                         Read-Only   : the map's label table, built in one pass
' MapLevels                             Object                              Read-Only   : level -> level title ; served by MapLabels
' Layers                                mxLayers                            Read-Write  : the map's layers
' DataShapeTypes                        mxDataShapeTypes                    Read-Write  : the data-shape types
' DataShapeTypesBackup                  mxDataShapeTypes                    Read-Write  : backup of the data-shape types (modification undo)
' SectorShapes                          mxSectorShapes                      Read-Write  : the drawn sector shapes
' DataShapes                            mxDataShapes                        Read-Write  : the drawn data shapes
' MapShapes                             mxMapShapes                         Read-Write  : all map shapes (sectors / data / background / geocoded / legends)
' GeocodedShapes                        mxGeoCodedShapes                    Read-Write  : the geocoded shapes
' BackgroundShapes                      mxBackgroundShapes                  Read-Write  : the background shapes
' AreInlandWatersDrawn                  Boolean                             Read/Write  : are the source's lakes / rivers drawn on map
' AreSourceLandsDrawn                   Boolean                             Read/Write  : are the source's land pieces (neighbouring decor) drawn on map
' LegendShapes                          mxLegendShapes                      Read-Write  : the legend shapes
' Grouped                               Boolean                             Read-Write  : the map GroupShape is grouped
' MapIDsHandler                         mxMapIDsHandler                     Read-Write  : the map's ID handler
' UForms                                mxUForms                            Read-Write  : the map's open UserForms
' MapLayout                             mxMapLayout                         Read-Write  : the map's page layout
' MapFormatter                          mxMapFormatter                      Read-Write  : physical shape ops (group / delete / z-order / scale)
' MapShapesDrawer                       mxMapShapesDrawer                   Read-Write  : shape factory (autoshape / textbox / line / chart / freeform)
' MapColoring                           mxMapColoring                       Read-Write  : the map's coloring policy
' Label                                 String                              Read-Write  : user-set map label
' DefaultLabel                          String                              Read-Write  : source default map label
' Language                              String                              Read-Write  : map language (falls back to the UI language)
' DefaultLanguage                       String                              Read-Write  : source native language
' TranslationSheetCodeName              String                              Read-Write  : translation sheet CodeName
' DefaultColorsCount                    Integer                             Read-Write  : default colors scale colors count
' IsGeocodingAvailable                  Boolean                             Read-Write  : geocoding available on this map
' ProjectionType                        String                              Read-Write  : projection type label
' ProjectionCode                        peOBJ_MAPSRC_PJNTYPES               Read-Write  : projection code
' ProjectionInfo                        String                              Read-Write  : projection info
' NorthLatitude                         Double                              Read-Write  : geocoding north bound (latitude)
' SouthLatitude                         Double                              Read-Write  : geocoding south bound (latitude)
' WestLongitude                         Double                              Read-Write  : geocoding west bound (longitude)
' EastLongitude                         Double                              Read-Write  : geocoding east bound (longitude)
' SourceCredit                          String                              Read-Write  : source credit
' Licence                               String                              Read-Write  : license
' Attribution                           String                              Read-Write  : attribution
' SourceLastModified                    String                              Read-Write  : source last modification date
' AddingDate                            String                              Read-Write  : add-in adding date
' LastModified                          String                              Read-Write  : source data last modified in add-in
' Description                           String                              Read-Write  : map description
' AddInVersion                          String                              Read-Write  : add-in version that drew the map
' LoadingInProgress                     Boolean                             Read-Write  : the map is being (re)loaded
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
'
' === Lifecycle ===
' Public  ReleaseMap                    ()                                              : tears the map's object graph down (breaks every reference cycle)
'
' === Sheet names ===
' Public  SheetName                     () As String                                    : map sheet visible name
' Public  DataSheetName                 () As String                                    : data sheet visible name
'
' === Draw, inits & updates ===
' Public  DrawMap                       ()                                              : draws the map from the chosen source + selection
' Public  InitDShpTypesDataDShapes      (ByRef mxUFrm As mxUForm)                       : inits data types + data, draws data shapes
' Public  MeasureDrawnSvgBox            () As String                                    : bounding box of the drawn sector shapes, as "x1|y1|x2|y2"
' Public  InitDefaultColorsCount        ()                                              : sets the default colors count
' Public  RollbackDShpTypesDataDShapes  ()                                              : undoes what InitDShpTypesDataDShapes built, leaving the map exactly as it was before the data
' Public  InitGCShapes                  (ByRef avSctrsIDs As Variant)                   : sets geocoding availability + bounds
' Public  BackupDTypes                  (ByRef mxUFrm As mxUForm)                       : snapshots the data-shape types
' Public  UpdateDTypesAndDShapes        (ByRef mxUFrm As mxUForm)                       : rebuilds types + redraws data shapes
' Public  UpdateDataAndDShapes          ()                                              : refreshes data from source + redraws
' Public  ApplyDataToMap                ()                                              : applies Map>Data to the whole drawn map (colors, series, scale, labels, legends)
' Private ApplyRenamedHeaders           (ByRef cRenamed As Collection)                  : takes the renamed data sheet headers over
' Private ApplyMovedColumns             (ByRef cMoved As Collection)                    : re-points the tokens whose data sheet column moved
' Public  RelabelMap                    ()                                              : re-localizes all shape texts + legends + levels
' Public  GetDrawnBounds                (ByRef dblTop As Double, ByRef dblLeft As Double, _
'                                        ByRef dblBottom As Double,
'                                        ByRef dblRight As Double)                      : bounding box of the drawn map, in points
' Private AccumulateBounds              (ByVal oShape As Shape, _
'                                        ByRef bIsFirstShape As Boolean, _
'                                        ByRef dblTop As Double, ByRef dblLeft As Double, _
'                                        ByRef dblBottom As Double, _
'                                        ByRef dblRight As Double)                      : folds one shape into a running bounding box
' Public  ProtectMapSheet               ()                                              : locks the map group and protects the sheet - the state the file is saved in
' Public  UnprotectMapSheet             ()                                              : back to the working state, when the add-in drives the session
'
' === Levels ===
' Public  GetMaxLevel                   () As Integer                                   : max sector level
' Public  GetMinLevel                   () As Integer                                   : min sector level
'
' === Settings persistence ===
' Public  SaveSettingsMapSourceSettings ()                                              : persists map settings to backup
' Public  LoadSettingsMapSourceSettings ()                                              : loads map settings from backup
' Public  SetStoredSourceIdentity       (ByVal sUID As String, ByVal sFolder As String, _
'                                        ByVal sFile As String)                         : records the identity as the backup stores it
' Public  SourceIdentityIsStale         () As Boolean                                   : stored source identity differs from the live one
'
' === Private helpers ===
' Private GetText                       (ByVal sStringID As String, _
'                                        Optional ByVal sLang As String = "") As String : localized string wrapper
'--------------------------------------


Option Explicit

'----- Class properties variables
Private cpParent                        As mxMaps

Private cpMapSourceSheet                As mxMapSourceSheet
Private cpMapDataSheet                  As mxMapDataSheet
Private cpMapBackupSheet                As mxMapBackupSheet
Private cpSheetCodeName                 As String
Private cpDataSheetCodeName             As String
Private cpSourceSheetCodeName           As String
Private cpGrpsLstSheetCodeName          As String

Private cpMapSheet                      As Worksheet
Private cpDataSheet                     As Worksheet

Private cpSourceSectors                 As mxSectors
Private cpSectors                       As mxSectors

Private cpSourceBackgroundShapes        As mxSectors
Private cpAreInlandWatersDrawn          As Boolean
Private cpAreSourceLandsDrawn           As Boolean

Private cpSectorsGroups                 As mxSectorsGroups
Private cpDefaultAreGroupsStatic        As Boolean
Private cpAreGroupsStatic               As Boolean
Private cpAreGroupsDefined              As Boolean
Private cpGroupsCount                   As Integer

Private cpAreSectorLabelsDrawn          As Boolean
Private cpBackgroundChoice              As peOBJ_MTYPES_BGSMODES

Private cpMapLabels                     As mxMapLabels
Private cpLayers                        As mxLayers
Private cpSectorsLayersCount            As Integer

Private cpSourceData                    As mxData
Private cpData                          As mxData

Private cpDataShapeTypes                As mxDataShapeTypes
Private cpDataShapeTypesBackup          As mxDataShapeTypes

Private cpSectorShapes                  As mxSectorShapes
Private cpDataShapes                    As mxDataShapes
Private cpMapShapes                     As mxMapShapes
Private cpGeocodedShapes                As mxGeoCodedShapes
Private cpBackgroundShapes              As mxBackgroundShapes
Private cpLegendShapes                  As mxLegendShapes
Private cpGrouped                       As Boolean

Private cpMapIDsHandler                 As mxMapIDsHandler

Private cpUForms                        As mxUForms

Private cpMapLayout                     As mxMapLayout
Private cpMapFormatter                  As mxMapFormatter
Private cpMapColoring                   As mxMapColoring
Private cpMapShapesDrawer               As mxMapShapesDrawer

Private cpDefaultLabel                  As String
Private cpLabel                         As String

Private cpLanguage                      As String
Private cpDefaultLanguage               As String
Private cpTranslationSheetCodeName      As String

Private cpDefaultColorsCount            As Integer

Private cpProjectionType                As String
Private cpProjectionCode                As peOBJ_MAPSRC_PJNTYPES
Private cpProjectionInfo                As String
Private cpDrawnSvgBox                   As String

Private cpIsGeocodingAvailable          As Boolean
Private cpNorthLatitude                 As Double
Private cpSouthLatitude                 As Double
Private cpWestLongitude                 As Double
Private cpEastLongitude                 As Double

Private cpLoadingInProgress             As Boolean

Private cpSourceCredit                  As String
Private cpLicence                       As String
Private cpAttribution                   As String
Private cpSourceLastModified            As String
Private cpMapAddInAddingDate            As String
Private cpLastModified                  As String
Private cpDescription                   As String
Private cpAddInVersion                  As String

'----- Class variables
'-- the source identity as the backup stores it, kept beside the live one so the two can be compared
Private csStoredLibUID                  As String
Private csStoredLibFolder               As String
Private csStoredLibFile                 As String

'----- Class constants
' N.B: constant. By default, map is drawn with only one layer of sectors. More could be added later.
Private Const ciDEFAULTSECTORSLAYERSCOUNT As Integer = 1 'TOIMPROVE(feat.): sectors layers
'-- the AllowEditRanges entry that keeps the cells usable under Contents protection
Private Const csPROTECT_EDITRANGE       As String = "WholeSheet"


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(ByVal mxParent As mxMaps)
    If (cpParent Is Nothing) Or (mxParent Is Nothing) Then Set cpParent = mxParent
End Property

Public Property Get Parent() As mxMaps
    Set Parent = cpParent
End Property

''''''''''''''
' MapSourceSheet
''''''''''''''
Public Property Set MapSourceSheet(mxMapSourceSheet As mxMapSourceSheet)
    Set cpMapSourceSheet = mxMapSourceSheet
    If Not cpMapSourceSheet Is Nothing Then
        Set cpMapSourceSheet.Parent = Me
        Set cpMapSourceSheet.ParentMap = Me
    End If
End Property

Public Property Get MapSourceSheet() As mxMapSourceSheet
    Set MapSourceSheet = cpMapSourceSheet
End Property

''''''''''''''
' MapDataSheet
''''''''''''''
Public Property Set MapDataSheet(mxMapDataSheet As mxMapDataSheet)
    Set cpMapDataSheet = mxMapDataSheet
    If Not cpMapDataSheet Is Nothing Then
        Set cpMapDataSheet.Parent = Me
        Set cpMapDataSheet.ParentMap = Me
    End If
End Property

Public Property Get MapDataSheet() As mxMapDataSheet
    Set MapDataSheet = cpMapDataSheet
End Property

''''''''''''''
' MapBackupSheet
''''''''''''''
Public Property Set MapBackupSheet(mxMapBackupSheet As mxMapBackupSheet)
    Set cpMapBackupSheet = mxMapBackupSheet
    If Not cpMapBackupSheet Is Nothing Then
        Set cpMapBackupSheet.Parent = Me
        Set cpMapBackupSheet.ParentMap = Me
    End If
End Property

Public Property Get MapBackupSheet() As mxMapBackupSheet
    Set MapBackupSheet = cpMapBackupSheet
End Property

''''''''''''''
' SheetCodeName
''''''''''''''
Public Property Let SheetCodeName(ByVal sCodeName As String)
    If sCodeName <> cpSheetCodeName Then Set cpMapSheet = Nothing
    cpSheetCodeName = sCodeName
    '-- the backup sheet is the map sheet itself : its identity follows the map identity
    Me.MapBackupSheet.BackupSheetCodeName = sCodeName
End Property

Public Property Get SheetCodeName() As String
    SheetCodeName = cpSheetCodeName
End Property

''''''''''''''
' DataSheetCodeName
''''''''''''''
Public Property Let DataSheetCodeName(ByVal sCodeName As String)
    If sCodeName <> cpDataSheetCodeName Then Set cpDataSheet = Nothing
    cpDataSheetCodeName = sCodeName
End Property

Public Property Get DataSheetCodeName() As String
    DataSheetCodeName = cpDataSheetCodeName
End Property

''''''''''''''
' SourceSheetCodeName
''''''''''''''
Public Property Let SourceSheetCodeName(sSourceSheetCodeName As String)
      cpSourceSheetCodeName = sSourceSheetCodeName
End Property

Public Property Get SourceSheetCodeName() As String
    SourceSheetCodeName = cpSourceSheetCodeName
End Property

''''''''''''''
' GrpsLstSheetCodeName
''''''''''''''
Public Property Let GrpsLstSheetCodeName(sGrpsLstSheetCodeName As String)
      cpGrpsLstSheetCodeName = sGrpsLstSheetCodeName
End Property

Public Property Get GrpsLstSheetCodeName() As String
    GrpsLstSheetCodeName = cpGrpsLstSheetCodeName
End Property

''''''''''''''
' MapSheet
''''''''''''''
Public Property Get MapSheet() As Worksheet
    On Error GoTo ErrH:
    If cpMapSheet Is Nothing Then _
        Set cpMapSheet = ThisWorkbook.Maps.MapsSheets.SetRequiredSheetByCodeName(ActiveWorkbook, Me.SheetCodeName)
    Set MapSheet = cpMapSheet
    Exit Property
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMap.MapSheet", Err.Description, Erl
End Property

''''''''''''''
' DataSheet
''''''''''''''
Public Property Get DataSheet() As Worksheet
    On Error GoTo ErrH:
    If Not cpDataSheet Is Nothing Then
        Dim sProbe As String
        On Error Resume Next
        sProbe = cpDataSheet.Name
        If Err.Number <> 0 Then Set cpDataSheet = Nothing 'avoids dead reference if DataSheet has been deleted
        Err.Clear
        On Error GoTo ErrH:
    End If
    If cpDataSheet Is Nothing Then _
        Set cpDataSheet = ThisWorkbook.Maps.MapsSheets.SetSheetByCodeName(ActiveWorkbook, Me.DataSheetCodeName)
    Set DataSheet = cpDataSheet
    Exit Property
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMap.DataSheet", Err.Description, Erl
End Property

''''''''''''''
' SourceSectors
''''''''''''''
Public Property Set SourceSectors(mxSectors As mxSectors)
    Set cpSourceSectors = mxSectors
    If Not cpSourceSectors Is Nothing Then
        Set cpSourceSectors.Parent = Me
        Set cpSourceSectors.ParentMap = Me
    End If
End Property

Public Property Get SourceSectors() As mxSectors
    Set SourceSectors = cpSourceSectors
End Property

''''''''''''''
' Sectors
''''''''''''''
Public Property Set Sectors(mxSectors As mxSectors)
    Set cpSectors = mxSectors
    If Not cpSectors Is Nothing Then
        Set cpSectors.Parent = Me
        Set cpSectors.ParentMap = Me
    End If
End Property

Public Property Get Sectors() As mxSectors
    Set Sectors = cpSectors
End Property

''''''''''''''
'SourceBackgroundShapes
''''''''''''''
Public Property Set SourceBackgroundShapes(ByVal mxSourceBackgroundShapes As mxSectors)
    Set cpSourceBackgroundShapes = mxSourceBackgroundShapes
    If Not cpSourceBackgroundShapes Is Nothing Then
        Set cpSourceBackgroundShapes.Parent = Me
        Set cpSourceBackgroundShapes.ParentMap = Me
    End If
End Property

Public Property Get SourceBackgroundShapes() As mxSectors
    Set SourceBackgroundShapes = cpSourceBackgroundShapes
End Property

''''''''''''''
' SectorsLayersCount
''''''''''''''
Public Property Let SectorsLayersCount(iSectorsLayersCount As Integer)
      cpSectorsLayersCount = iSectorsLayersCount
End Property

Public Property Get SectorsLayersCount() As Integer
    SectorsLayersCount = cpSectorsLayersCount
End Property

''''''''''''''
' SectorsGroups
''''''''''''''
Public Property Set SectorsGroups(mxSectorsGroups As mxSectorsGroups)
    Set cpSectorsGroups = mxSectorsGroups
    If Not cpSectorsGroups Is Nothing Then
        Set cpSectorsGroups.Parent = Me
        Set cpSectorsGroups.ParentMap = Me
    End If
End Property

Public Property Get SectorsGroups() As mxSectorsGroups
    Set SectorsGroups = cpSectorsGroups
End Property

''''''''''''''
' DefaultAreGroupsStatic
''''''''''''''
Public Property Let DefaultAreGroupsStatic(bDefaultAreGroupsStatic As Boolean)
      cpDefaultAreGroupsStatic = bDefaultAreGroupsStatic
End Property

Public Property Get DefaultAreGroupsStatic() As Boolean
    DefaultAreGroupsStatic = cpDefaultAreGroupsStatic
End Property

''''''''''''''
' AreGroupsStatic
''''''''''''''
Public Property Let AreGroupsStatic(bAreGroupsStatic As Boolean)
    cpAreGroupsStatic = bAreGroupsStatic
End Property

Public Property Get AreGroupsStatic() As Boolean
    AreGroupsStatic = cpAreGroupsStatic
End Property

''''''''''''''
' AreGroupsDefined
''''''''''''''
Public Property Let AreGroupsDefined(bAreGroupsDefined As Boolean)
    cpAreGroupsDefined = bAreGroupsDefined
End Property

Public Property Get AreGroupsDefined() As Boolean
    AreGroupsDefined = cpAreGroupsDefined
End Property

''''''''''''''
' GroupsCount
''''''''''''''
Public Property Let GroupsCount(iGroupsCount As Integer)
    cpGroupsCount = iGroupsCount
End Property

Public Property Get GroupsCount() As Integer
    GroupsCount = cpGroupsCount
End Property

''''''''''''''
' AreSectorLabelsDrawn
''''''''''''''
Public Property Let AreSectorLabelsDrawn(ByVal bDrawn As Boolean)
    cpAreSectorLabelsDrawn = bDrawn
End Property

Public Property Get AreSectorLabelsDrawn() As Boolean
    AreSectorLabelsDrawn = cpAreSectorLabelsDrawn
End Property

''''''''''''''
' BackgroundChoice
''''''''''''''
Public Property Let BackgroundChoice(ByVal eChoice As peOBJ_MTYPES_BGSMODES)
    cpBackgroundChoice = eChoice
End Property

Public Property Get BackgroundChoice() As peOBJ_MTYPES_BGSMODES
    BackgroundChoice = cpBackgroundChoice
End Property

''''''''''''''
' AreInlandWatersDrawn
''''''''''''''
Public Property Let AreInlandWatersDrawn(ByVal bDrawn As Boolean)
    cpAreInlandWatersDrawn = bDrawn
End Property

Public Property Get AreInlandWatersDrawn() As Boolean
    AreInlandWatersDrawn = cpAreInlandWatersDrawn
End Property

''''''''''''''
' AreSourceLandsDrawn
''''''''''''''
Public Property Let AreSourceLandsDrawn(ByVal bDrawn As Boolean)
    cpAreSourceLandsDrawn = bDrawn
End Property

Public Property Get AreSourceLandsDrawn() As Boolean
    AreSourceLandsDrawn = cpAreSourceLandsDrawn
End Property

''''''''''''''
' SourceData
''''''''''''''
Public Property Set SourceData(mxData As mxData)
    Set cpSourceData = mxData
    If Not cpSourceData Is Nothing Then
        Set cpSourceData.Parent = Me
        Set cpSourceData.ParentMap = Me
    End If
End Property

Public Property Get SourceData() As mxData
    Set SourceData = cpSourceData
End Property

''''''''''''''
' Data
''''''''''''''
Public Property Set Data(mxData As mxData)
    Set cpData = mxData
    If Not cpData Is Nothing Then
        Set cpData.Parent = Me
        Set cpData.ParentMap = Me
    End If
End Property

Public Property Get Data() As mxData
    Set Data = cpData
End Property

' MapLabels
''''''''''''''
'-- the map's label table : resolved once, read everywhere. Created on demand so that no order
'   of initialization can leave it Nothing
Public Property Get MapLabels() As mxMapLabels
    If cpMapLabels Is Nothing Then
        Set cpMapLabels = New mxMapLabels
        Set cpMapLabels.Parent = Me
    End If
    Set MapLabels = cpMapLabels
End Property

''''''''''''''
' MapLevels
''''''''''''''
Public Property Get MapLevels() As Object
    Set MapLevels = Me.MapLabels.Levels
End Property

''''''''''''''
' Layers
''''''''''''''
Public Property Set Layers(mxLayers As mxLayers)
    Set cpLayers = mxLayers
    If Not cpLayers Is Nothing Then
        Set cpLayers.Parent = Me
        Set cpLayers.ParentMap = Me
    End If
End Property

Public Property Get Layers() As mxLayers
    Set Layers = cpLayers
End Property

''''''''''''''
' DataShapeTypes
''''''''''''''
Public Property Set DataShapeTypes(mxDataShapeTypes As mxDataShapeTypes)
    Set cpDataShapeTypes = mxDataShapeTypes
    If Not cpDataShapeTypes Is Nothing Then
        Set cpDataShapeTypes.Parent = Me
        Set cpDataShapeTypes.ParentMap = Me
    End If
End Property

Public Property Get DataShapeTypes() As mxDataShapeTypes
    Set DataShapeTypes = cpDataShapeTypes
End Property

''''''''''''''
' DataShapeTypesBackup
''''''''''''''
Public Property Set DataShapeTypesBackup(mxDataShapeTypesBackup As mxDataShapeTypes)
    Set cpDataShapeTypesBackup = mxDataShapeTypesBackup
    If Not cpDataShapeTypesBackup Is Nothing Then
        Set cpDataShapeTypesBackup.Parent = Me
        Set cpDataShapeTypesBackup.ParentMap = Me
    End If
End Property

Public Property Get DataShapeTypesBackup() As mxDataShapeTypes
    Set DataShapeTypesBackup = cpDataShapeTypesBackup
End Property

''''''''''''''
' SectorShapes
''''''''''''''
Public Property Set SectorShapes(mxSectorShapes As mxSectorShapes)
    Set cpSectorShapes = mxSectorShapes
    If Not cpSectorShapes Is Nothing Then
        Set cpSectorShapes.Parent = Me
        Set cpSectorShapes.ParentMap = Me
    End If
End Property

Public Property Get SectorShapes() As mxSectorShapes
    Set SectorShapes = cpSectorShapes
End Property

''''''''''''''
' DataShapes
''''''''''''''
Public Property Set DataShapes(mxDataShapes As mxDataShapes)
    Set cpDataShapes = mxDataShapes
    If Not cpDataShapes Is Nothing Then
        Set cpDataShapes.Parent = Me
        Set cpDataShapes.ParentMap = Me
    End If
End Property

Public Property Get DataShapes() As mxDataShapes
    Set DataShapes = cpDataShapes
End Property

''''''''''''''
' MapShapes
''''''''''''''
Public Property Set MapShapes(mxMapShapes As mxMapShapes)
    Set cpMapShapes = mxMapShapes
    If Not cpMapShapes Is Nothing Then
        Set cpMapShapes.Parent = Me
        Set cpMapShapes.ParentMap = Me
    End If
End Property

Public Property Get MapShapes() As mxMapShapes
    Set MapShapes = cpMapShapes
End Property

''''''''''''''
' GeocodedShapes
''''''''''''''
Public Property Set GeocodedShapes(mxGeoCodedShapes As mxGeoCodedShapes)
    Set cpGeocodedShapes = mxGeoCodedShapes
    If Not cpGeocodedShapes Is Nothing Then
        Set cpGeocodedShapes.Parent = Me
        Set cpGeocodedShapes.ParentMap = Me
    End If
End Property

Public Property Get GeocodedShapes() As mxGeoCodedShapes
    Set GeocodedShapes = cpGeocodedShapes
End Property

''''''''''''''
' BackgroundShapes
''''''''''''''
Public Property Set BackgroundShapes(mxBackgroundShapes As mxBackgroundShapes)
    Set cpBackgroundShapes = mxBackgroundShapes
    If Not cpBackgroundShapes Is Nothing Then
        Set cpBackgroundShapes.Parent = Me
        Set cpBackgroundShapes.ParentMap = Me
    End If
End Property

Public Property Get BackgroundShapes() As mxBackgroundShapes
    Set BackgroundShapes = cpBackgroundShapes
End Property

''''''''''''''
' LegendShapes
''''''''''''''
Public Property Set LegendShapes(mxLegendShapes As mxLegendShapes)
    Set cpLegendShapes = mxLegendShapes
    If Not cpLegendShapes Is Nothing Then
        Set cpLegendShapes.Parent = Me
        Set cpLegendShapes.ParentMap = Me
    End If
End Property

Public Property Get LegendShapes() As mxLegendShapes
    Set LegendShapes = cpLegendShapes
End Property

''''''''''''''
' Grouped
''''''''''''''
Public Property Let Grouped(bGrouped As Boolean)
      cpGrouped = bGrouped
End Property

Public Property Get Grouped() As Boolean
    Grouped = cpGrouped
End Property

''''''''''''''
' MapIDsHandler
''''''''''''''
Public Property Set MapIDsHandler(mxMapIDsHandler As mxMapIDsHandler)
    Set cpMapIDsHandler = mxMapIDsHandler
'    If Not cpMapIDsHandler Is Nothing Then Set cpMapIDsHandler.Parent = Me
End Property

Public Property Get MapIDsHandler() As mxMapIDsHandler
    Set MapIDsHandler = cpMapIDsHandler
End Property

''''''''''''''
' UForms
''''''''''''''
Public Property Set UForms(mxUForms As mxUForms)
    Set cpUForms = mxUForms
    If Not cpUForms Is Nothing Then
        Set cpUForms.Parent = Me
        Set cpUForms.ParentMap = Me
    End If
End Property

Public Property Get UForms() As mxUForms
    Set UForms = cpUForms
End Property

''''''''''''''
' MapLayout
''''''''''''''
Public Property Set MapLayout(mxMapLayout As mxMapLayout)
    Set cpMapLayout = mxMapLayout
    If Not cpMapLayout Is Nothing Then
        Set cpMapLayout.Parent = Me
        Set cpMapLayout.ParentMap = Me
    End If
End Property

Public Property Get MapLayout() As mxMapLayout
    Set MapLayout = cpMapLayout
End Property

''''''''''''''
' MapFormatter
''''''''''''''
Public Property Set MapFormatter(mxMapFormatter As mxMapFormatter)
    Set cpMapFormatter = mxMapFormatter
    If Not cpMapFormatter Is Nothing Then
        Set cpMapFormatter.Parent = Me
        Set cpMapFormatter.ParentMap = Me
    End If
End Property

Public Property Get MapFormatter() As mxMapFormatter
    Set MapFormatter = cpMapFormatter
End Property

''''''''''''''
' MapColoring
''''''''''''''
Public Property Set MapColoring(mxMapColoring As mxMapColoring)
    Set cpMapColoring = mxMapColoring
    If Not cpMapColoring Is Nothing Then
        Set cpMapColoring.Parent = Me
        Set cpMapColoring.ParentMap = Me
    End If
End Property

Public Property Get MapColoring() As mxMapColoring
    Set MapColoring = cpMapColoring
End Property

''''''''''''''
' MapShapesDrawer
''''''''''''''
Public Property Set MapShapesDrawer(mxMapShapesDrawer As mxMapShapesDrawer)
    Set cpMapShapesDrawer = mxMapShapesDrawer
    If Not cpMapShapesDrawer Is Nothing Then
        Set cpMapShapesDrawer.Parent = Me
        Set cpMapShapesDrawer.ParentMap = Me
    End If
End Property

Public Property Get MapShapesDrawer() As mxMapShapesDrawer
    Set MapShapesDrawer = cpMapShapesDrawer
End Property

''''''''''''''
' Label
''''''''''''''
Public Property Let Label(sLabel As String)
      cpLabel = sLabel
End Property

Public Property Get Label() As String
    Label = cpLabel
End Property

''''''''''''''
' DefaultLabel
''''''''''''''
Public Property Let DefaultLabel(sDefaultLabel As String)
      cpDefaultLabel = sDefaultLabel
End Property

Public Property Get DefaultLabel() As String
    DefaultLabel = cpDefaultLabel
End Property

''''''''''''''
' Language
''''''''''''''
Public Property Let Language(sLanguage As String)
      cpLanguage = sLanguage
End Property

Public Property Get Language() As String
    If Len(cpLanguage) = 0 Then Language = ThisWorkbook.Maps.MapsLocalizer.Language _
      Else Language = cpLanguage
End Property

''''''''''''''
' DefaultLanguage
''''''''''''''
Public Property Let DefaultLanguage(sDefaultLanguage As String)
      cpDefaultLanguage = sDefaultLanguage
End Property

Public Property Get DefaultLanguage() As String
    DefaultLanguage = cpDefaultLanguage
End Property

''''''''''''''
'TranslationSheetCodeName
''''''''''''''
Public Property Let TranslationSheetCodeName(sTranslationSheetCodeName As String)
    cpTranslationSheetCodeName = sTranslationSheetCodeName
End Property

Public Property Get TranslationSheetCodeName() As String
    TranslationSheetCodeName = cpTranslationSheetCodeName
End Property

''''''''''''''
'DefaultColorsCount
''''''''''''''
Public Property Let DefaultColorsCount(ByVal iDefaultColorsCount As Integer)
    cpDefaultColorsCount = iDefaultColorsCount
End Property

Public Property Get DefaultColorsCount() As Integer
    DefaultColorsCount = cpDefaultColorsCount
End Property

''''''''''''''
' IsGeocodingAvailable
''''''''''''''
Public Property Let IsGeocodingAvailable(bIsGeocodingAvailable As Boolean)
    cpIsGeocodingAvailable = bIsGeocodingAvailable
End Property

Public Property Get IsGeocodingAvailable() As Boolean
    IsGeocodingAvailable = cpIsGeocodingAvailable
End Property

''''''''''''''
' ProjectionType
''''''''''''''
Public Property Let ProjectionType(sProjectionType As String)
    cpProjectionType = sProjectionType
End Property

Public Property Get ProjectionType() As String
    ProjectionType = cpProjectionType
End Property

''''''''''''''
' ProjectionCode
''''''''''''''
Public Property Let ProjectionCode(eProjectionCode As peOBJ_MAPSRC_PJNTYPES)
    cpProjectionCode = eProjectionCode
End Property

Public Property Get ProjectionCode() As peOBJ_MAPSRC_PJNTYPES
    ProjectionCode = cpProjectionCode
End Property

''''''''''''''
' ProjectionInfo
''''''''''''''
Public Property Let ProjectionInfo(sProjectionInfo As String)
    cpProjectionInfo = sProjectionInfo
End Property

Public Property Get ProjectionInfo() As String
    ProjectionInfo = cpProjectionInfo
End Property

''''''''''''''
' NorthLatitude
''''''''''''''
Public Property Let NorthLatitude(dblNorthLatitude As Double)
    cpNorthLatitude = dblNorthLatitude
End Property

Public Property Get NorthLatitude() As Double
    NorthLatitude = cpNorthLatitude
End Property

''''''''''''''
' SouthLatitude
''''''''''''''
Public Property Let SouthLatitude(dblSouthLatitude As Double)
    cpSouthLatitude = dblSouthLatitude
End Property

Public Property Get SouthLatitude() As Double
    SouthLatitude = cpSouthLatitude
End Property

''''''''''''''
' WestLongitude
''''''''''''''
Public Property Let WestLongitude(dblWestLongitude As Double)
    cpWestLongitude = dblWestLongitude
End Property

Public Property Get WestLongitude() As Double
    WestLongitude = cpWestLongitude
End Property

''''''''''''''
' EastLongitude
''''''''''''''
Public Property Let EastLongitude(dblEastLongitude As Double)
    cpEastLongitude = dblEastLongitude
End Property

Public Property Get EastLongitude() As Double
    EastLongitude = cpEastLongitude
End Property

''''''''''''''
' SourceCredit
''''''''''''''
Public Property Let SourceCredit(sSourceCredit As String)
    cpSourceCredit = sSourceCredit
End Property

Public Property Get SourceCredit() As String
    SourceCredit = cpSourceCredit
End Property

''''''''''''''
' Licence
''''''''''''''
Public Property Let Licence(sLicence As String)
    cpLicence = sLicence
End Property

Public Property Get Licence() As String
    Licence = cpLicence
End Property

''''''''''''''
' Attribution
''''''''''''''
Public Property Let Attribution(sAttribution As String)
    cpAttribution = sAttribution
End Property

Public Property Get Attribution() As String
    Attribution = cpAttribution
End Property

''''''''''''''
' SourceLastModified
''''''''''''''
Public Property Let SourceLastModified(sSourceLastModified As String)
    cpSourceLastModified = sSourceLastModified
End Property

Public Property Get SourceLastModified() As String
    SourceLastModified = cpSourceLastModified
End Property

''''''''''''''
' AddingDate
''''''''''''''
Public Property Let AddingDate(sAddingDate As String)
    cpMapAddInAddingDate = sAddingDate
End Property

Public Property Get AddingDate() As String
    AddingDate = cpMapAddInAddingDate
End Property

''''''''''''''
' LastModified
''''''''''''''
Public Property Let LastModified(sLastModified As String)
    cpLastModified = sLastModified
End Property

Public Property Get LastModified() As String
    LastModified = cpLastModified
End Property

''''''''''''''
' Description
''''''''''''''
Public Property Let Description(sDescription As String)
    cpDescription = sDescription
End Property

Public Property Get Description() As String
    Description = cpDescription
End Property

''''''''''''''
' AddInVersion
''''''''''''''
Public Property Let AddInVersion(sAddInVersion As String)
    cpAddInVersion = sAddInVersion
End Property

Public Property Get AddInVersion() As String
    AddInVersion = cpAddInVersion
End Property

''''''''''''''
' LoadingInProgress
''''''''''''''
Public Property Let LoadingInProgress(bLoadingInProgress As Boolean)
    cpLoadingInProgress = bLoadingInProgress
End Property

Public Property Get LoadingInProgress() As Boolean
    LoadingInProgress = cpLoadingInProgress
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------


'--------------------------
' Lifecycle
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Tears the map's object graph down. VBA counts references and has no cycle collector :
'                   every child holds ParentMap back, so a map dropped from the collection would stay in
'                   memory with all its shapes until Excel exits. Two passes, in this order : empty every
'                   container, which breaks the parent <-> child cycles, then null every reference
'-- Prerequisites : the map must already be out of every external holder
'                   (mxMaps>Remove clears ActiveMap / TestingMap and removes it from ciMaps)
'-- Invoked       : mxMaps>Clear, >RemoveMap, >TestingMap ; ufMapsInfos>coMapsTrvw_NodeSelected,
'                   >UserForm_Terminate ; xdevProjectObjectsTests>xdevProbeGroupWidth
'-- Args          : none
'-- N.B           : deliberately tolerant. A teardown that raised half-way would leave the
'                   graph partly detached and leak anyway ; it also runs on workbook close,
'                   where an error dialog is worse than a swallowed error. Every step is
'                   guarded by an Is Nothing test, so a raise here would be exceptional
'----------------------------------------------------------
Public Sub ReleaseMap()

'    On Error Resume Next

'---- 1. Unhooks the shape watcher first : it holds MapShapes back through its
'        WithEvents field, and a watcher left hooked keeps running its CommandBars
'        diff for the rest of the session
    If Not cpMapShapes Is Nothing Then
        If Not cpMapShapes.MapShapesEventsWatch Is Nothing Then _
            cpMapShapes.MapShapesEventsWatch.ReleaseWatching
    End If

'---- 2. Empties every container. This is the cycle breaker : each collection stops
'        holding its items, the items fall to zero references and release their own
'        Parent / ParentMap as they die.
'        N.B: the shapes are held twice - by mxMapShapes and by their typed collection -
'        so both must be emptied
    If Not cpMapShapes Is Nothing Then cpMapShapes.Clear
    If Not cpSectorShapes Is Nothing Then cpSectorShapes.Clear
    If Not cpDataShapes Is Nothing Then cpDataShapes.Clear
    If Not cpLegendShapes Is Nothing Then cpLegendShapes.Clear
    If Not cpBackgroundShapes Is Nothing Then cpBackgroundShapes.Clear
    If Not cpGeocodedShapes Is Nothing Then cpGeocodedShapes.Clear

    If Not cpSectors Is Nothing Then cpSectors.Clear
    If Not cpSourceSectors Is Nothing Then cpSourceSectors.Clear
    If Not cpSourceBackgroundShapes Is Nothing Then cpSourceBackgroundShapes.Clear
    If Not cpSectorsGroups Is Nothing Then cpSectorsGroups.Clear

    If Not cpLayers Is Nothing Then cpLayers.Clear
    If Not cpData Is Nothing Then cpData.Clear
    If Not cpSourceData Is Nothing Then cpSourceData.Clear
    If Not cpDataShapeTypes Is Nothing Then cpDataShapeTypes.Clear
    If Not cpDataShapeTypesBackup Is Nothing Then cpDataShapeTypesBackup.Clear
    If Not cpUForms Is Nothing Then cpUForms.Clear

'---- 2bis. Severs the upward links. Clearing a container only drops map -> child ; every
'        child holds the map back through Parent and/or ParentMap. Left in place, a single
'        surviving descendant keeps the entire map graph alive
    If Not cpMapShapes Is Nothing Then
        Set cpMapShapes.ParentMap = Nothing
        Set cpMapShapes.Parent = Nothing
    End If
    If Not cpSectorShapes Is Nothing Then
        Set cpSectorShapes.ParentMap = Nothing
        Set cpSectorShapes.Parent = Nothing
    End If
    If Not cpDataShapes Is Nothing Then
        Set cpDataShapes.ParentMap = Nothing
        Set cpDataShapes.Parent = Nothing
    End If
    If Not cpLegendShapes Is Nothing Then
        Set cpLegendShapes.ParentMap = Nothing
        Set cpLegendShapes.Parent = Nothing
    End If
    If Not cpBackgroundShapes Is Nothing Then
        Set cpBackgroundShapes.ParentMap = Nothing
        Set cpBackgroundShapes.Parent = Nothing
    End If
    If Not cpGeocodedShapes Is Nothing Then
        Set cpGeocodedShapes.ParentMap = Nothing
        Set cpGeocodedShapes.Parent = Nothing
    End If

    If Not cpSectors Is Nothing Then
        Set cpSectors.ParentMap = Nothing
        Set cpSectors.Parent = Nothing
    End If
    If Not cpSourceSectors Is Nothing Then
        Set cpSourceSectors.ParentMap = Nothing
        Set cpSourceSectors.Parent = Nothing
    End If
    If Not cpMapLabels Is Nothing Then
        Set cpMapLabels.ParentMap = Nothing
        Set cpMapLabels.Parent = Nothing
    End If
    If Not cpSourceBackgroundShapes Is Nothing Then
        Set cpSourceBackgroundShapes.ParentMap = Nothing
        Set cpSourceBackgroundShapes.Parent = Nothing
    End If
    If Not cpSectorsGroups Is Nothing Then
        Set cpSectorsGroups.ParentMap = Nothing
        Set cpSectorsGroups.Parent = Nothing
    End If

    If Not cpLayers Is Nothing Then
        Set cpLayers.ParentMap = Nothing
        Set cpLayers.Parent = Nothing
    End If
    If Not cpData Is Nothing Then Set cpData.ParentMap = Nothing              'mxData holds ParentMap only
    If Not cpSourceData Is Nothing Then Set cpSourceData.ParentMap = Nothing
    If Not cpDataShapeTypes Is Nothing Then
        Set cpDataShapeTypes.ParentMap = Nothing
        Set cpDataShapeTypes.Parent = Nothing
    End If
    If Not cpDataShapeTypesBackup Is Nothing Then
        Set cpDataShapeTypesBackup.ParentMap = Nothing
        Set cpDataShapeTypesBackup.Parent = Nothing
    End If
    If Not cpUForms Is Nothing Then
        Set cpUForms.ParentMap = Nothing
        Set cpUForms.Parent = Nothing
    End If

    If Not cpMapSourceSheet Is Nothing Then
        Set cpMapSourceSheet.ParentMap = Nothing
        Set cpMapSourceSheet.Parent = Nothing
    End If
    If Not cpMapDataSheet Is Nothing Then
        Set cpMapDataSheet.ParentMap = Nothing
        Set cpMapDataSheet.Parent = Nothing
    End If
    If Not cpMapBackupSheet Is Nothing Then
        Set cpMapBackupSheet.ParentMap = Nothing
        Set cpMapBackupSheet.Parent = Nothing
    End If
    If Not cpMapLayout Is Nothing Then
        Set cpMapLayout.ParentMap = Nothing
        Set cpMapLayout.Parent = Nothing
    End If
    If Not cpMapFormatter Is Nothing Then
        Set cpMapFormatter.ParentMap = Nothing
        Set cpMapFormatter.Parent = Nothing
    End If
    If Not cpMapShapesDrawer Is Nothing Then
        Set cpMapShapesDrawer.ParentMap = Nothing
        Set cpMapShapesDrawer.Parent = Nothing
    End If
    If Not cpMapColoring Is Nothing Then
        Set cpMapColoring.ParentMap = Nothing
        Set cpMapColoring.Parent = Nothing
    End If

'---- 3. Nulls every reference. The leaf helpers (sheets, handler, layout, formatter,
'        drawer) hold ParentMap back without owning a collection : dropping the
'        reference here is what lets them die
    Set cpMapShapes = Nothing
    Set cpSectorShapes = Nothing
    Set cpDataShapes = Nothing
    Set cpLegendShapes = Nothing
    Set cpBackgroundShapes = Nothing
    Set cpGeocodedShapes = Nothing

    Set cpSectors = Nothing
    Set cpSourceSectors = Nothing
    Set cpSourceBackgroundShapes = Nothing
    Set cpSectorsGroups = Nothing
    Set cpMapLabels = Nothing

    Set cpLayers = Nothing
    Set cpMapLabels = Nothing
    Set cpData = Nothing
    Set cpSourceData = Nothing
    Set cpDataShapeTypes = Nothing
    Set cpDataShapeTypesBackup = Nothing
    Set cpUForms = Nothing

    Set cpMapSourceSheet = Nothing
    Set cpMapDataSheet = Nothing
    Set cpMapBackupSheet = Nothing
    Set cpMapIDsHandler = Nothing
    Set cpMapLayout = Nothing
    Set cpMapFormatter = Nothing
    Set cpMapShapesDrawer = Nothing
    Set cpMapColoring = Nothing

'---- 4. Excel objects : no cycle, but no reason to hold them either
    Set cpMapSheet = Nothing
    Set cpDataSheet = Nothing

'---- 5. Last : the upward reference
    Set cpParent = Nothing

    On Error GoTo 0

End Sub


'--------------------------
' Sheet names
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Returns the map sheet's visible name from Me.SheetCodeName.
'-- Prerequisites : Me.SheetCodeName is not empty.
'-- Invoked       : mmodCustomMenus>RCbCustomizedDelete ; mxMaps>UnSetActiveMap
'-- Returns       : the map sheet visible name
'----------------------------------------------------------
Public Function SheetName() As String

    On Error GoTo ErrH:

    SheetName = ""
    If Me.SheetCodeName = "" Then Exit Function

    SheetName = ThisWorkbook.Maps.MapsSheets.GetSheetNameFromCodeName(ActiveWorkbook, Me.SheetCodeName)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMap.SheetName", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Returns the data sheet's visible name from Me.DataSheetCodeName
'-- Prerequisites : Me.DataSheetCodeName is not empty
'-- Invoked       : ufDataChoice>UserForm_Activate
'-- Returns       : the data sheet visible name
'----------------------------------------------------------
Public Function DataSheetName() As String

    On Error GoTo ErrH:

    DataSheetName = ThisWorkbook.Maps.MapsSheets.GetSheetNameFromCodeName(ActiveWorkbook, Me.DataSheetCodeName)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMap.DataSheetName", Err.Description, Erl

End Function


'--------------------------
' Draw, inits & updates
'--------------------------

'----------------------------------------------------------
'-- Purpose       : draws map
'-- Prerequisites : MapSourceSheet
'-- Invoked       : mxMaps>ProcessNewMap ; xdevSmokeTest>DrawMapHeadless
'-- Args          : none
'----------------------------------------------------------
Public Sub DrawMap()
    
    On Error GoTo ErrH:

Dim oDictnry     As Object
Dim oSourceSheet As Worksheet
Dim mxSrcSht     As mxMapSourceSheet
Dim mxSct        As mxSector
Dim mxSctsGrp    As mxSectorsGroup
Dim cEmptyGroups As Collection
Dim vGroupUID    As Variant
Dim avSctrsIDs()
Dim i            As Long
Const iGROUPEDID As Integer = 1 'N.B: This constant must be equal to iNODEKEY in ufMapChoice>GetSelectedIDsArray

    #If mxDEBUG = 1 Then
    Dim sngT0 As Single, sngTP As Single
    sngT0 = Timer: sngTP = sngT0
    Debug.Print String$(70, "-"): Debug.Print "DrawMap " & Format$(Now, "hh:nn:ss")
    #End If

    Dim bScreenUpd As Boolean
    bScreenUpd = Application.ScreenUpdating
    Application.ScreenUpdating = False

'---- One progress window for the whole draw : CreateAllSectorShapes and ScaleMap open none of their own,
'     two windows would clear each other's mark on Maps>OperationSheet. The bar advances by measured
'     duration, not by step count, or it would freeze on the backgrounds : init, labels and backup 5 %,
'     sector shapes 21 %, backgrounds 53 %, ScaleMap 17 %, print area, attributes and flags 4 %
    ThisWorkbook.Maps.ProgressOpen GetText("UFM_UFPRGSBR_MSG_TITL_DRAWINGMAPONSHEET") & Me.MapSheet.Name & "..."
    ThisWorkbook.Maps.ProgressScope 0, 0.05, GetText("UFM_UFPRGSBR_MSG_TEXT_BUILDINGLABELS")

'---- Initiatizes map properties and collections
        
        Set mxSrcSht = Me.Parent.SourceSheetForNewMap 'N.B. : points to MapSourceSheet defined by user while ufMapChoice was active

        Set oSourceSheet = mxSrcSht.RequiredSourceSheet

    '-- Defines Map>SourceSheetCodeName according to sheet selected
        Me.SourceSheetCodeName = oSourceSheet.CodeName
    
    With Me.MapSourceSheet
    '-- Initializes the whole source identity : library UID, codename and name
        .SetSourceSheetIdentity oSourceSheet
    '-- Initializes MapSettingsArray and IDLengths in Map>MapSourceSheet
        .LoadMapSourceSettingsArray
        .SetPaddedIDLength

    '-- Initializes ID lengthes in Map>MapIDsHandler
        Me.MapIDsHandler.DefineIDLengths Me.MapSourceSheet.PaddedIDLength

    #If mxDEBUG Then
    xdevTick "identity, settings, ID lengths", sngTP, sngT0
    #End If

    '-- Initializes Map>SourceSectors
        .InitSourceSectors

    #If mxDEBUG Then
    xdevTick "InitSourceSectors (" & Me.SourceSectors.Count & " source sectors)", sngTP, sngT0
    #End If
        
    '-- Initializes Map>SourceBackgroundShapes
        .InitSourceBackgroundShapes

    #If mxDEBUG Then
    xdevTick "InitSourceBackgroundShapes", sngTP, sngT0
    #End If
        
    '-- initializes default map settings : label, groups lists sheet (if any), AreGroupsStatic
        ' Label
        Me.DefaultLabel = .GetSettingsMapLabel
        Me.Label = Me.DefaultLabel
        ' Default language
        Me.DefaultLanguage = .GetSettingsMapLanguage
        ' AreGroupsStatic
        Me.DefaultAreGroupsStatic = .GetSettingsGroupsAreStatic
        Me.AreGroupsStatic = mxSrcSht.AreGroupsStatic
        ' GrpsLstSheetCodeName
        Me.GrpsLstSheetCodeName = mxSrcSht.GroupsListsSheetCodeName
    End With
      
    '-- initializes default page settings
    Me.MapLayout.InitMapLayout

    '-- Initializes SectorsGroups
    If Me.AreGroupsStatic Then
        Me.SectorsGroups.InitStatic
    Else
        Me.SectorsGroups.InitDynamic mxSrcSht.GroupsListsSheetCodeName, mxSrcSht.GroupID
    End If

    #If mxDEBUG Then
    xdevTick "SectorsGroups init (" & Me.SectorsGroups.Count & " groups)", sngTP, sngT0
    #End If

    '-- Initializes Map>Sectors
    avSctrsIDs = mxSrcSht.SelectedGroupedIDs 'SelectedGroupedIDs is defined in ufMapChoice.QueryClose ; array of sectors GroupedID/Level
    Me.Sectors.Init avSctrsIDs 'avSctrsIDs = array of selected sectors GroupedIDs

    #If mxDEBUG Then
    xdevTick "Sectors.Init (" & Me.Sectors.Count & " sectors on map)", sngTP, sngT0
    #End If

    '-- The selection is not empty, but none of its GroupedIDs matches a source sector : a specific error is
    '   raised here, an empty map would fail further on, in gpcTable>ToArray. Known cause, filtered upstream
    '   (ufMapChoice>FillGroupsListsCombo for lists, mxMapSourceSheet>ControlNewMapSourceSheet 6/ for static
    '   groups) : GroupIDs wider than the map's group prefix, hence the widths in the message
    If Not fmodArraysFunctions.IsArrayEmpty(avSctrsIDs) Then
        If Me.Sectors.Count = 0 Then
            Dim sFirstGrpdID As String, sFirstPrefix As String
            sFirstGrpdID = CStr(avSctrsIDs(LBound(avSctrsIDs, 1), iGROUPEDID))
            sFirstPrefix = Split(sFirstGrpdID, Me.MapIDsHandler.IDsDefaultSeparator)(0)
            Err.Raise peERR_ERRHDL_CODENBR_SELECTIONMATCHESNOSECTOR, "mxMap.DrawMap", _
                "None of the " & (UBound(avSctrsIDs, 1) - LBound(avSctrsIDs, 1) + 1) & _
                " selected sectors matches the source. First GroupedID '" & sFirstGrpdID & _
                "' carries a group prefix of " & Len(sFirstPrefix) & " character(s) ('" & _
                sFirstPrefix & "') where the map expects " & Me.MapIDsHandler.GetGroupIDLength & _
                " : the groups list is too wide for this source."
        End If
    End If

    '-- Defines GroupId and GroupedID in Map>Sectors according to group selection
    Set oDictnry = New gpcDictionary
    If Not fmodArraysFunctions.IsArrayEmpty(avSctrsIDs) Then
    For i = LBound(avSctrsIDs, 1) To UBound(avSctrsIDs, 1)
        oDictnry(Me.MapIDsHandler.GetIDSourceIDFromParentedID(avSctrsIDs(i, iGROUPEDID))) = _
          Me.MapIDsHandler.GetIDGroupID(avSctrsIDs(i, iGROUPEDID))
    Next i
    End If
    For Each mxSct In Me.Sectors
        With mxSct
            .GroupID = oDictnry(.SourceID)
            .GroupedID = .GroupID & Me.MapIDsHandler.IDsDefaultSeparator & .ParentedID
        End With
    Next
    'Changes GroupedID in SourceSectors in order to match IDs in Sectors
    For Each mxSct In Me.SourceSectors
        With mxSct
        If Me.Sectors.Exists(.InstanceUID) Then
            .GroupedID = Me.Sectors(.InstanceUID).GroupID & Me.MapIDsHandler.IDsDefaultSeparator & .ParentedID
        End If
        End With
    Next

    #If mxDEBUG Then
    xdevTick "GroupID / GroupedID wiring", sngTP, sngT0
    #End If

    '-- Initializes SectorsGroupsMembers
    Me.SectorsGroups.SetGroupsMembers

    '-- Keeps only the groups the selection inhabits, static or dynamic
    Set cEmptyGroups = New Collection
    For Each mxSctsGrp In Me.SectorsGroups
        If mxSctsGrp.Members.Count = 0 Then cEmptyGroups.Add mxSctsGrp.InstanceUID
    Next
    For Each vGroupUID In cEmptyGroups
        Me.SectorsGroups.Remove vGroupUID
    Next
    Me.GroupsCount = Me.SectorsGroups.Count

    #If mxDEBUG Then
    xdevTick "SetGroupsMembers", sngTP, sngT0
    #End If
      
    '-- Initializes the label table : every text the map displays, resolved once in its language
    Me.MapLabels.Build

    #If mxDEBUG Then
    xdevTick "*** MapLabels.Build (" & Me.MapLabels.RowsCount & " rows, " & _
             IIf(IsArray(Me.MapLabels.Languages), UBound(Me.MapLabels.Languages) - _
                 LBound(Me.MapLabels.Languages) + 1, 0) & " languages)", sngTP, sngT0
    #End If
        
    '-- Initializes SectorsLayersCount. Must be initialized before initializing SettingsForColoring
    Me.SectorsLayersCount = ciDEFAULTSECTORSLAYERSCOUNT
    
    '-- Initializes DefaultColorsCount and SettingsForColoring
    Me.InitDefaultColorsCount
    Me.MapColoring.InitSettingsForColoring
    
    '-- Initializes Projection properties
    With Me.MapSourceSheet
        Me.ProjectionType = .GetSettingsProjectionType
        Me.ProjectionCode = .GetSettingsProjectionCode
        Me.ProjectionInfo = .GetSettingsProjectionInfo

    '-- Initializes map metadata
        Me.TranslationSheetCodeName = .MapTranslationSheetCodeName   'resolved : the stored codename, or the companion sheet
        Me.SourceCredit = .GetSettingsMapCreditSourceName
        Me.Licence = .GetSettingsMapCreditLicence
        Me.Attribution = .GetSettingsMapCreditAttribution
        Me.SourceLastModified = .GetSettingsMapCreditSourceLastModified
        Me.AddingDate = .GetSettingsMapAddInAddingDate
        Me.LastModified = .GetSettingsMapCreditSourceLastModifiedInAddIn
        Me.Description = .GetSettingsMapDescription
        Me.AddInVersion = ThisWorkbook.MapeXlsmVersion()
    
    End With
                    
    '-- Initializes GeocodedShapes if geocoding is available on map
    Me.InitGCShapes

    #If mxDEBUG Then
    xdevTick "coloring, projection, metadata, geocoding", sngTP, sngT0
    #End If

        
'---- Saves to sheet : labels, SectorsGroups, MapSettings, project flags and settings. The Sectors are
'     saved after the sector shapes, which compute their anchor points
    Me.MapLabels.Save
    
    #If mxDEBUG Then
    xdevTick "*** MapLabels.Save", sngTP, sngT0
    #End If

    Me.SectorsGroups.SaveToSheet
    Me.SaveSettingsMapSourceSettings
    Me.MapBackupSheet.SaveFlagsProjectFlags

    #If mxDEBUG Then
    xdevTick "backup : groups, settings, flags", sngTP, sngT0
    #End If
    
'---- Initializes MapShape objects attributes table
    Me.MapShapes.InitMapShapesAttributesTable

    #If mxDEBUG Then
    xdevTick "InitMapShapesAttributesTable", sngTP, sngT0
    #End If


'---- Draws map shapes
    '-- Draws SectorShapes
    ThisWorkbook.Maps.ProgressScope 0.05, 0.26, GetText("UFM_UFPRGSBR_MSG_TEXT_DRAWINGINPROGRESS")
    Me.SectorShapes.CreateAllSectorShapes

    #If mxDEBUG Then
    xdevTick "*** CreateAllSectorShapes", sngTP, sngT0
    #End If

    '-- Saves the Sectors : here, once the sector shapes have computed each one's anchor point
    '   (mxSectorShapes>CreateAllSectorShapes). Nothing in between reads their backup block
    Me.Sectors.SaveToSheet

    #If mxDEBUG Then
    xdevTick "backup : sectors", sngTP, sngT0
    #End If

    '-- sets drawn map bbox
    '-- Annotates the SVG box of this drawing, before any background shape widens the picture. The source's
    '   own two annotations describe the whole source ; this one is the drawn subset, so it belongs to the
    '   map. The shapes are built 1:1 in the SVG frame : their box is their SVG box. It is frozen here because
    '   the map may later be moved or resized : the geocoding compares it to the live sheet box to recover
    '   that transformation
    Dim sFragBox As String
    sFragBox = Me.MeasureDrawnSvgBox
    If Len(sFragBox) > 0 Then
        Me.ProjectionInfo = Me.ProjectionInfo & vbCrLf & "mx-fragment-svgbox: " & sFragBox
        Me.MapBackupSheet.SaveSettingsProjectionInfo Me
    End If

    #If mxDEBUG Then
    xdevTick "MeasureDrawnSvgBox + projection info save", sngTP, sngT0
    #End If
    
    '-- Draws BackgroundShapes and background frame if necessary
    #If mxDEBUG Then
    xdevResetShapeTimers
    #End If
    ThisWorkbook.Maps.ProgressScope 0.26, 0.79, GetText("UFM_UFPRGSBR_MSG_TEXT_DRAWINGBACKGROUNDS")
    '-- The neighbours, then the backdrop, as the draw-time choice asks (ufMapChoice : water
    '   provenance and frame, whatever the partial / full state ; inland waters and lands on their
    '   own flags). Every caller poses the choice before drawing : no choice is a fault
    Me.BackgroundShapes.DrawBackdrop Me.BackgroundChoice, Me.AreInlandWatersDrawn, _
                                     Me.AreSourceLandsDrawn, mxSrcSht.SelectedNeighbourIDs
    #If mxDEBUG Then
    xdevTick "  DrawBackdrop (neighbours included)", sngTP, sngT0
    xdevPrintShapeTimers
    #End If


'---- Initializes Layers
    Me.Layers.Load

    #If mxDEBUG Then
    xdevTick "Layers.Load", sngTP, sngT0
    #End If


'---- Scales map to fit default paper size
    ThisWorkbook.Maps.ProgressScope 0.79, 0.96, GetText("UFM_UFPRGSBR_MSG_TEXT_SCALINGINPROGRESS")
    Me.MapFormatter.ScaleMap

    #If mxDEBUG Then
    xdevTick "ScaleMap", sngTP, sngT0
    #End If


'---- Calculates SectorsGroups dimensions : first calculation before DataShapes are drawn
    ThisWorkbook.Maps.ProgressScope 0.96, 1, GetText("UFM_UFPRGSBR_MSG_TEXT_FINALIZINGMAP")
    Me.SectorsGroups.SetGroupsDimensions

    #If mxDEBUG Then
    xdevTick "SetGroupsDimensions", sngTP, sngT0
    #End If


'---- Sets print area ; it also draws the credit box
    Me.MapLayout.SetPrintArea


'---- Saves MapShape objects attributes table
    Me.MapShapes.SaveMapShapesAttributesTable


'---- Initializes project flags on sheet
    Me.MapBackupSheet.InitProjectFlagsLabelsOnSheet

    #If mxDEBUG = 1 Then
    xdevTick "print area, shapes attributes, project flags", sngTP, sngT0
    Debug.Print String$(70, "-")
    #End If


    ThisWorkbook.Maps.ProgressLocal 1
    ThisWorkbook.Maps.ProgressClose
    Application.ScreenUpdating = bScreenUpd


    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    ThisWorkbook.Maps.ProgressClose
    Application.ScreenUpdating = bScreenUpd
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMap.DrawMap", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Bounding box of the drawn sector shapes, as "x1|y1|x2|y2"
'-- Prerequisites : the sector shapes are drawn
'-- Invoked       : Me>DrawMap
'-- Args          : none
'-- Returns       : the box as a locale-insensitive String ; empty when nothing is drawn
'-- N.B           : shapes are built 1:1 in the SVG frame - BuildFreeform takes the raw SVG
'                   coordinates, no scaling, no offset - so this box is the SVG box of the
'                   drawn subset, fragment or not. Frozen at drawing time because the map may
'                   later be moved or resized (grouped-map layout) : the geocoding compares
'                   it to the live sheet box to recover that transformation
'----------------------------------------------------------
Public Function MeasureDrawnSvgBox() As String

    On Error GoTo ErrH:

Dim mxSctShp    As mxSectorShape
Dim dblL        As Double, dblT As Double, dblR As Double, dblB As Double
Dim bFirst      As Boolean

    bFirst = True
    For Each mxSctShp In Me.SectorShapes
        With mxSctShp.BuiltInShapeObj
            If bFirst Then
                dblL = .Left: dblT = .top
                dblR = .Left + .Width: dblB = .top + .Height
                bFirst = False
            Else
                If .Left < dblL Then dblL = .Left
                If .top < dblT Then dblT = .top
                If .Left + .Width > dblR Then dblR = .Left + .Width
                If .top + .Height > dblB Then dblB = .top + .Height
            End If
        End With
    Next
    If bFirst Then Exit Function

    MeasureDrawnSvgBox = Trim$(Str$(dblL)) & "|" & Trim$(Str$(dblT)) & "|" & _
                         Trim$(Str$(dblR)) & "|" & Trim$(Str$(dblB))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMap.MeasureDrawnSvgBox", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : initializes Me>DataShapeTypes collection and Me>Data collection ; draws DataShapes
'-- Prerequisites : valid ufDatachoice
'-- Invoked       : ufDataChoice>UserForm_QueryClose
'-- Args          : userform as mxUForm
'----------------------------------------------------------
Public Sub InitDShpTypesDataDShapes(ByRef mxUFrm As mxUForm)

    On Error GoTo ErrH:

    With Me
    
'---- Initializes and saves Map>DataShapeTypes
        
    .DataShapeTypes.InitDTypesAndDTypeTokens mxUFrm
    .DataShapeTypes.SaveToSheet
        
'---- Initializes and saves Map>Data including groups values
    Dim oCtrl As control
    Set oCtrl = mxUFrm.UserForm.Controls(.MapIDsHandler.SetControlNameWithGenericLevelAndSuffix(peCmbBox, peDSrcSht))
    .DataSheetCodeName = oCtrl.List(oCtrl.ListIndex, peCTL_CLSTBX_COLINDX_UFDCHC_DATASOURCE)
    .Data.InitDataTable
    .Data.SaveToSheet

'---- Calculates groups dimensions
    If Me.AreGroupsDefined Then .SectorsGroups.SetGroupsDimensions
        
'---- Draws DataShapes
    .DataShapes.CreateAllDataShapes

'---- Colors sectors
    .MapColoring.ColorAllSectors

'---- Saves DataForcoloring (initialiazes table on backup sheet for future reloading)
    .MapColoring.SaveSettingsForColoring

'---- Builds legends for the new types
    .LegendShapes.UpdateAllLegendTypes

'---- Resyncs the shapes events watch caches
    .MapShapes.MapShapesEventsWatch.StopWatching
    .MapShapes.MapShapesEventsWatch.StartWatching Me.MapSheet

    End With
    
    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl

    RollbackDShpTypesDataDShapes

    fmodErrors_RaiseError lErrN, sErrSrc, "mxMap.InitDShpTypesDataDShapes", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Undoes what InitDShpTypesDataDShapes built, leaving the map exactly as it
'                   was before the data choice : drawn, without representations
'-- Prerequisites : the phase started from a map without representations - guaranteed by its
'                   only caller, which runs when DataShapeTypes.Count = 0
'-- Invoked       : Me>InitDShpTypesDataDShapes
'-- Args          : none
'-- N.B           : the representations phase runs from a modeless form's QueryClose, long
'                   after mxMaps>ProcessNewMap returned : that rollback cannot reach here.
'                   The map itself is valid and must survive - only the representations go.
'                   Deliberately tolerant : a rollback that raised half-way would leave a state
'                   worse than the one it repairs
'----------------------------------------------------------
Public Sub RollbackDShpTypesDataDShapes()

    On Error Resume Next

Dim i As Long

'---- Undone in reverse build order
    Me.LegendShapes.DeleteAllLegendShapes

    For i = Me.DataShapes.Count To 1 Step -1
        Me.DataShapes.DeleteDataShape i         'deletes the drawn shape and removes it from the collection
    Next i

    Me.DataShapes.Clear
    Me.Data.Clear
    Me.MapBackupSheet.DeleteTableData
    Me.DataShapeTypes.ClearOnSheet
    Me.DataShapeTypes.Clear
    Me.DataSheetCodeName = vbNullString

    Me.MapShapes.Update                         'the shape population changed

    Me.MapShapes.MapShapesEventsWatch.StopWatching
    Me.MapShapes.MapShapesEventsWatch.StartWatching Me.MapSheet
    
    On Error GoTo 0

End Sub


'----------------------------------------------------------
'-- Purpose       : Sets the map's default colors scale colors count
'-- Prerequisites : none
'-- Invoked       : Me>DrawMap ; mxMaps>LoadMap
'----------------------------------------------------------
Public Sub InitDefaultColorsCount()

    On Error GoTo ErrH:

    Me.DefaultColorsCount = 4 'TOIMPROVE(feat.): colors

    Exit Sub
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMap.InitDefaultColorsCount", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets geocoding availability (= the source's setting) and, if available, the geocoding
'                   bounds
'-- N.B           : a full selection is not required : a partial drawing recalibrates on the geo box of
'                   the drawn sectors (mxGeoCodedShapes>ComputeDrawnSectorsGeoBox)
'-- Prerequisites : Me>MapSourceSheet
'-- Invoked       : Me>DrawMap
'-- Args          : None
'----------------------------------------------------------
Public Sub InitGCShapes()

    On Error GoTo ErrH:

    With Me.MapSourceSheet

        Me.IsGeocodingAvailable = (.GetSettingsGeocodingIsAvailable = True)

        If Me.IsGeocodingAvailable Then
            Me.NorthLatitude = .GetSettingsGeocodingNorth
            Me.SouthLatitude = .GetSettingsGeocodingSouth
            Me.EastLongitude = .GetSettingsGeocodingEast
            Me.WestLongitude = .GetSettingsGeocodingWest
        End If

    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMap.InitGCShapes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : creates a backup of Me>DataShapeTypes
'-- Prerequisites : Me>DataShapeTypes collection has been initalized
'-- Invoked       : ufDataChoice>UserForm_Activate
'-- Args          : User form as mxUForm
'----------------------------------------------------------
Public Sub BackupDTypes(ByRef mxUFrm As mxUForm)

    On Error GoTo ErrH:

    Me.DataShapeTypesBackup.Clear
    Me.DataShapeTypesBackup.InitDTypesAndDTypeTokens mxUFrm

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMap.BackupDTypes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Updates the data types and redraws data shapes after a
'                   modification (rebuilds legends + group dimensions + UF values).
'-- Prerequisites : Me>DataShapeTypes initialized.
'-- Invoked       : ufDataChoice>UserForm_QueryClose
'-- Args          : mxUFrm - the ufDataChoice userform as mxUForm
'----------------------------------------------------------
Public Sub UpdateDTypesAndDShapes(ByRef mxUFrm As mxUForm)

    On Error GoTo ErrH:
          
    With Me

    Dim bScreenUpd As Boolean
    bScreenUpd = Application.ScreenUpdating
    Application.ScreenUpdating = False
    
'---- Saves the data column of each group weight, before Map>DataShapeTypes is reset
    Dim dctWeightColumns As gpcDictionary
    If .AreGroupsDefined Then Set dctWeightColumns = .SectorsGroups.WeightColumns

'---- Resets Map>DataShapeTypes

    '-- Clears DataShapeTypes array on sheet
    .DataShapeTypes.ClearOnSheet

    '-- Resets Map>DataShapeTypes
    .DataShapeTypes.InitDTypesAndDTypeTokens mxUFrm
    .DataShapeTypes.SaveToSheet

'---- Links each group weight to the new token of its data column (none : the average is not weighted)
    If .AreGroupsDefined Then .SectorsGroups.RepointWeights dctWeightColumns

'---- Updates Map>Data : the calc settings are synced there (mxSectorsGroups>SyncCalcSettings)
    .Data.Update

'---- Modifies DataShapes and updates Map>DataShapes and Map>MapShapes
    .DataShapes.ModifyDataShapes
    
'---- Layers that lost their colors go back to the default fill ; then the data is applied to the
'     whole map - colors, every series and its scale, value labels, legends (Me>ApplyDataToMap)
    .MapColoring.UncolorRemovedLayers
    .ApplyDataToMap
    
'---- Calculates groups dimensions
    If Not .SectorsGroups Is Nothing Then .SectorsGroups.SetGroupsDimensions

'---- Modifies ufFormatting2 controls values according to types modifications
    If .MapBackupSheet.UfFormattingSaved >= 1 Then _
      .MapBackupSheet.UpdateArrayUfFrmtngAfterDShpTypesModification
  
    End With
    
    Application.ScreenUpdating = bScreenUpd
    
    Exit Sub

ErrH:
    Application.ScreenUpdating = True
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMap.UpdateDTypesAndDShapes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Refreshes the data from the source sheet and applies it to the whole map
'                   (ribbon-triggered) ; moved columns are re-pointed, renamed headers taken over ;
'                   refused when a column in use is gone or replaced
'-- Prerequisites : none
'-- Invoked       : mmodCustomRibbon>RCbDataSetArrayUpdate ; mxMaps>CheckDataSheetAgainstMap
'-- Args          : none
'----------------------------------------------------------
Public Sub UpdateDataAndDShapes()

    On Error GoTo ErrH:
    
    If Me.DataShapeTypes.Count = 0 Then _
        MsgBox GetText("RBN_CSTRIBBN_MSG_TEXT_CHOOSEDATAFIRST"), vbExclamation: Exit Sub
    
    If Not ThisWorkbook.Maps.MapsSheets.SheetExistsByCodeName(ActiveWorkbook, Me.DataSheetCodeName) Then
        MsgBox GetText("RBN_CSTRIBBN_MSG_TEXT_DATASOURCESHEETNOTFOUND"), vbExclamation
        Exit Sub
    End If

'---- What changed in the sheet : a column in use moved or gone is beyond a refresh
    Dim cRenamed As Collection, cMoved As Collection
    Dim eChanges As peFCT_DTASHT_SHTCHGES
    eChanges = Me.MapDataSheet.CompareWithMap(cRenamed, cMoved)
    If (eChanges And peFCT_DTASHT_SHTCHGE_STRUCTURE) <> 0 Then
        MsgBox GetText("RBN_CSTRIBBN_MSG_TEXT_DATASTRUCTURECHANGED"), vbExclamation
        Exit Sub
    End If

'---- Moved columns re-pointed, renamed headers taken over, the types saved ; then the data re-read
'     and applied to the whole map
    If (eChanges And peFCT_DTASHT_SHTCHGE_MOVED) <> 0 Then ApplyMovedColumns cMoved
    If (eChanges And peFCT_DTASHT_SHTCHGE_HEADERS) <> 0 Then ApplyRenamedHeaders cRenamed
    If (eChanges And (peFCT_DTASHT_SHTCHGE_MOVED Or peFCT_DTASHT_SHTCHGE_HEADERS)) <> 0 Then Me.DataShapeTypes.SaveToSheet
    Me.Data.Update
    Me.ApplyDataToMap
    MsgBox GetText("RBN_CSTRIBBN_MSG_TEXT_DATAUPDATED"), vbInformation

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMap.UpdateDataAndDShapes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Applies Map>Data, as it now is, to the whole drawn map : the sector colors, every
'                   chart series (its values are literal in the series formula) and the common scale of
'                   its type, the value texts of the sector labels and of the standalone labels, the
'                   legends - then saves the attributes table, where texts and raw values live
'-- Prerequisites : Map>Data is up to date ; the map is drawn
'-- Invoked       : Me>UpdateDataAndDShapes, >UpdateDTypesAndDShapes ; mxSectorsGroups>FinishGroupsModification
'-- Args          : none
'-- N.B           : the shapes events watch is suspended throughout - every step writes shapes (R1)
'-- N.B           : the types' max values are computed before the series are rewritten : a bubble series
'                   carries the max of its type in its sizes array
'----------------------------------------------------------
Public Sub ApplyDataToMap()

    On Error GoTo ErrH:

Dim mxDShpType      As mxDataShapeType
Dim mxDShp          As Variant
Dim mxSrs           As mxDataSeries
Dim mxSctShp        As Variant
Dim cSeriesIDs      As Collection
Dim vSeriesID       As Variant
Dim bScreenUpd      As Boolean
Dim bOwnsWindow     As Boolean

    bScreenUpd = Application.ScreenUpdating
    Application.ScreenUpdating = False
    '-- seconds on a large map, every chart and sector rewritten : a wait window, unless the caller
    '   already owns a progress bar - both mark Maps>OperationSheet (the pattern of mxMapFormatter>ScaleMap)
    bOwnsWindow = Not ThisWorkbook.Maps.ProgressOwned
    If bOwnsWindow Then ThisWorkbook.Maps.ShowOperationMessage GetText("UFM_UFPRGSBR_MSG_TEXT_APPLYINGDATA")
    Me.MapShapes.MapShapesEventsWatch.StopWatching
'---- 1. The sector colors (nothing when no colors type)
    Me.MapColoring.ColorAllSectors
    Me.MapColoring.SaveSettingsForColoring

'---- 2. The charts : every type's max first, then every series, then the common scale ;
'        the standalone labels re-read their value
    For Each mxDShpType In Me.DataShapeTypes
        mxDShpType.CalcMaxValueForType
    Next mxDShpType
    Dim oGeoTransform As mxGeoSheetTransform
    Set oGeoTransform = New mxGeoSheetTransform
    Set oGeoTransform.Parent = Me
    For Each mxDShp In Me.DataShapes
        If TypeName(mxDShp) = "mxDataShapeLabel" Then
            If mxDShp.LabelType = peOBJ_MTYPES_LBLTYPE_STANDALONE Then mxDShp.RefreshText oGeoTransform
        Else
            '-- the series UIDs are read first : a formula is rewritten while its collection is walked
            Set cSeriesIDs = New Collection
            For Each mxSrs In mxDShp.DataChart.DataSeriesCollection
                cSeriesIDs.Add mxSrs.InstanceUID
            Next mxSrs
            For Each vSeriesID In cSeriesIDs
                mxDShp.DataChart.ModifySeriesFormula CStr(vSeriesID)
            Next vSeriesID
            mxDShp.DataChart.ApplyCommonScale
            '-- a circle chart's bubbles changed size : the group's box moved, it goes back on its anchor
            If Me.DataShapeTypes.GetDShapeTypeFromXlChartType(mxDShp.DataChart.Chart.ChartType) = _
               peOBJ_MTYPES_DSHPTYP_CCLCHART Then mxDShp.SetPosition oGeoTransform
        End If
    Next mxDShp


'---- 3. The sector labels that show a value
    For Each mxSctShp In Me.SectorShapes
        If mxSctShp.IsValueVisibleInShape Then mxSctShp.SetText        'the value part, composed with the label

    Next mxSctShp

'---- 4. The legends (class bounds, graduated range, categories, data labels)
    Me.LegendShapes.UpdateAllLegendTypes

'---- 5. The attributes table : texts and raw values live there
    Me.MapShapes.SaveMapShapesAttributesTable

    Me.MapShapes.MapShapesEventsWatch.StartWatching Me.MapSheet
    If bOwnsWindow Then ThisWorkbook.Maps.CloseOperationMessage
    Application.ScreenUpdating = bScreenUpd

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    If bOwnsWindow Then ThisWorkbook.Maps.CloseOperationMessage
    On Error GoTo 0
    Application.ScreenUpdating = True
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMap.ApplyDataToMap", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Takes the renamed headers of the data sheet over : the tokens' DataLabel (the series
'                   names, the pie categories and the legends read it), and the values the ufDataChoice
'                   data combos saved. The caller saves the types (Me>UpdateDataAndDShapes)
'-- Prerequisites : cRenamed comes from mxMapDataSheet>CompareWithMap
'-- Invoked       : Me>UpdateDataAndDShapes
'-- Args          : cRenamed - Array(TokenID, new header) items
'-- N.B           : a renamed header is taken over by the refresh
'----------------------------------------------------------
Private Sub ApplyRenamedHeaders(ByRef cRenamed As Collection)

    On Error GoTo ErrH:

Dim vItem       As Variant
Dim mxToken     As mxDataShapeTypeToken
Dim sOldLabel   As String

    For Each vItem In cRenamed
        Set mxToken = Me.DataShapeTypes(Me.DataShapeTypes.DataShapeTypeTokenTypeIDs(vItem(0))).Tokens(vItem(0))
        sOldLabel = mxToken.DataLabel
        mxToken.DataLabel = vItem(1)
        Me.MapBackupSheet.RenameUfDChoiceDataValue sOldLabel, CStr(vItem(1))
    Next vItem

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMap.ApplyRenamedHeaders", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Re-points the tokens whose column moved in the data sheet (a column inserted or
'                   deleted before it) to the column their header is now found in
'-- Prerequisites : cMoved comes from mxMapDataSheet>CompareWithMap
'-- Invoked       : Me>UpdateDataAndDShapes
'-- Args          : cMoved - Array(TokenID, new column) items
'-- N.B           : the caller saves the types. The ufDataChoice combos need nothing : they saved the
'                   header, and their lists are rebuilt from the sheet at the next opening
'----------------------------------------------------------
Private Sub ApplyMovedColumns(ByRef cMoved As Collection)

    On Error GoTo ErrH:

Dim vItem       As Variant

    For Each vItem In cMoved
        Me.DataShapeTypes(Me.DataShapeTypes.DataShapeTypeTokenTypeIDs(vItem(0))).Tokens(vItem(0)).DataColumnIndexInSource = vItem(1)
    Next vItem

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMap.ApplyMovedColumns", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : re-localizes every map shape text to Me.Language
'-- Prerequisites : Me>MapShapes
'-- Invoked       : mmodCustomRibbon>RCbMapLanguage
'----------------------------------------------------------
Public Sub RelabelMap()

    On Error GoTo ErrH:

Dim mxShp           As Variant
Dim mxDShp          As Variant
Dim oXlSrs          As Series
Dim oGeoTransform   As mxGeoSheetTransform

    Me.MapSourceSheet.InvalidateSourceArrays

'---- The label table first : everything below reads it, MapShapes included.
    Me.MapLabels.Build
    Me.MapLabels.Save

'---- Relabels MapShape objects
    For Each mxShp In Me.MapShapes
        With mxShp.MapShapeText
            .InitTextBuiltInParent    'N.B: reinits TextRange
            .InitText                 'reassignes .Text with translated text
            .DisplayText .TextVisible 'a text the user hid stays hidden
        End With
    Next mxShp

'---- Label shapes : fitted to their new text, then put back on their anchor (a refit grows from the corner)
    If Not Me.DataShapes Is Nothing Then
        Set oGeoTransform = New mxGeoSheetTransform
        Set oGeoTransform.Parent = Me
        Me.MapShapes.MapShapesEventsWatch.SuspendWatching
        For Each mxDShp In Me.DataShapes
            If TypeName(mxDShp) = "mxDataShapeLabel" Then
                mxDShp.FormatTextWrapping
                mxDShp.SetPosition oGeoTransform
            End If
        Next mxDShp
        Me.MapShapes.MapShapesEventsWatch.ResumeWatching
    End If

'---- Relabels legends
'     Their level titles come from the table rebuilt at the top
    If Not Me.LegendShapes Is Nothing Then
        If Me.LegendShapes.Count > 0 Then Me.LegendShapes.UpdateAllLegendTypes
    End If

'---- Relabels data-series labels (charts) in the new map language
    If Not Me.DataShapes Is Nothing Then
        For Each mxDShp In Me.DataShapes
            If mxDShp.BuiltInShapeObj.HasChart Then
                For Each oXlSrs In mxDShp.DataChart.Chart.FullSeriesCollection
                    If oXlSrs.HasDataLabels Then mxDShp.DataChart.RefreshSeriesDataLabelsCaption oXlSrs.Name
                Next oXlSrs
            End If
        Next mxDShp
    End If

'---- Rebuilds credits box : the loop above ran DisplayText on it, a procedure that blanks
'     any background shape's text (background shapes never display their label)
'      - which is right for an ocean and wrong for the one background shape whose text
'     is its content. Rebuilding also puts it in the new map language
    Me.BackgroundShapes.DrawCreditsBox
    
    Exit Sub

ErrH:
    '-- capture first : ResumeWatching below must not be what Err reports
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number
    sErrSrc = Err.Source
    sErrDesc = Err.Description
    lErrLine = Erl
    On Error Resume Next
    Me.MapShapes.MapShapesEventsWatch.ResumeWatching
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMap.RelabelMap", sErrDesc, lErrLine
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Bounding box of the drawn map, in points
'-- Prerequisites : the map is drawn
'-- Invoked       : mxLegendShapes>GetLegendZoneRectangle, >Layout ; mxBackgroundShapes>DrawCreditsBox ;
'                   mxGeoCodedShapes>DrawGCShape
'-- Args          : dblTop / dblLeft / dblBottom / dblRight - [out] bounds in points
'-- N.B           : the drawn bounds belong to the map : the legends and the credits box both read them
'-- N.B           : the back frame is the natural anchor but it is optional - background mode
'                   none has none, and neither does any map drawn before the backframe rework.
'                   Legend shapes are deliberately excluded from the fallback union : folding
'                   them in would move the zone at every relayout
'----------------------------------------------------------
Public Sub GetDrawnBounds( _
    ByRef dblTop As Double, ByRef dblLeft As Double, _
    ByRef dblBottom As Double, ByRef dblRight As Double)

    On Error GoTo ErrH:

Dim oFrame          As Shape
Dim mxSctShp        As mxSectorShape
Dim mxBgdShp        As mxBackgroundShape
Dim bIsFirstShape   As Boolean

'---- Nominal case : the back frame carries the bounds
    Set oFrame = Me.BackgroundShapes.BackFrameShape
    If Not oFrame Is Nothing Then
        dblTop = oFrame.top
        dblLeft = oFrame.Left
        dblBottom = dblTop + oFrame.Height
        dblRight = dblLeft + oFrame.Width
        Exit Sub
    End If

'---- Frameless map : union box of the map objects themselves
    bIsFirstShape = True

    For Each mxBgdShp In Me.BackgroundShapes
        AccumulateBounds mxBgdShp.BuiltInShapeObj, bIsFirstShape, dblTop, dblLeft, dblBottom, dblRight
    Next

    For Each mxSctShp In Me.SectorShapes
        AccumulateBounds mxSctShp.BuiltInShapeObj, bIsFirstShape, dblTop, dblLeft, dblBottom, dblRight
    Next

    If bIsFirstShape Then _
        Err.Raise peERR_ERRHDL_CODENBR_MAPBOUNDSUNAVAILABLE, "mxMap.GetDrawnBounds", _
                  "The map holds neither a back frame nor a single drawn shape : its bounds cannot be measured."

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMap.GetDrawnBounds", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Folds one shape into a running bounding box
'-- Prerequisites : none
'-- Invoked       : Me>GetMapBounds
'-- Args          : oShape        - shape to fold in (ignored when Nothing)
'                   bIsFirstShape - [in/out] True until the box is seeded
'                   dblTop / dblLeft / dblBottom / dblRight - [in/out] the running box
'----------------------------------------------------------
Private Sub AccumulateBounds( _
    ByVal oShape As Shape, ByRef bIsFirstShape As Boolean, _
    ByRef dblTop As Double, ByRef dblLeft As Double, _
    ByRef dblBottom As Double, ByRef dblRight As Double)

    If oShape Is Nothing Then Exit Sub

    If bIsFirstShape Then
        dblTop = oShape.top
        dblLeft = oShape.Left
        dblBottom = oShape.top + oShape.Height
        dblRight = oShape.Left + oShape.Width
        bIsFirstShape = False
    Else
        If oShape.top < dblTop Then dblTop = oShape.top
        If oShape.Left < dblLeft Then dblLeft = oShape.Left
        If oShape.top + oShape.Height > dblBottom Then dblBottom = oShape.top + oShape.Height
        If oShape.Left + oShape.Width > dblRight Then dblRight = oShape.Left + oShape.Width
    End If

End Sub

'----------------------------------------------------------
'-- Purpose       : Locks the map group and protects the sheet. This is the state a map file is
'                   saved in, and the only defence that survives the add-in's absence : a map
'                   opened without MapeXlsm has no watcher, no refusal and no render
'-- Prerequisites : the map is drawn
'-- Invoked       : mxMaps>SetWorkbookMapsProtection
'-- N.B           : the cells stay fully usable : a map sheet is a worksheet, and its data must
'                   be editable under protection - hence the AllowEditRanges entry over Cells
'-- N.B           : no password. One would sit in addin\vba\ on GitHub, and an Excel sheet password
'                   breaks in seconds anyway. The point is not a lock : it is that deleting the
'                   credits box stops being a keystroke and becomes a deliberate act
'-- N.B           : the credits notice goes on this map's sheet, never on ActiveSheet : a workbook may
'                   close on another one
'----------------------------------------------------------
Public Sub ProtectMapSheet()

    On Error GoTo ErrH:

Dim oSheet  As Worksheet

    If Not ThisWorkbook.Maps.MapsLicence.MapsMustBeProtected Then Exit Sub

    Set oSheet = Me.MapSheet
    If oSheet Is Nothing Then Exit Sub

    If oSheet.ProtectContents Then Exit Sub  'already in the saved state

    ThisWorkbook.Maps.MapsSheets.AddMapDisclaimer oSheet

    '-- tolerant : an entry of that name already there is the nominal case on a re-save
    On Error Resume Next
    oSheet.Protection.AllowEditRanges.Add Title:=csPROTECT_EDITRANGE, Range:=oSheet.Cells
    On Error GoTo ErrH:

    oSheet.Protect DrawingObjects:=True, Contents:=True, Scenarios:=True, _
        AllowFormattingCells:=True, AllowFormattingColumns:=True, AllowFormattingRows:=True, _
        AllowInsertingColumns:=True, AllowInsertingRows:=True, AllowInsertingHyperlinks:=True, _
        AllowDeletingColumns:=True, AllowDeletingRows:=True, AllowSorting:=True, _
        AllowFiltering:=True, AllowUsingPivotTables:=True

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMap.ProtectMapSheet", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Frees this map's sheet - the working state, when the add-in drives the session again
'-- Prerequisites : none
'-- Invoked       : mmodCustomRibbon>RCbShapesEventsWatchOnAction
'-- Args          : none
'-- N.B           : the sheet operation itself is mxMapsSheets>UnprotectSheet, which must run before
'                   any map is loaded
'----------------------------------------------------------
Public Sub UnprotectMapSheet()

    On Error GoTo ErrH:

    ThisWorkbook.Maps.MapsSheets.UnprotectSheet Me.MapSheet
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMap.UnprotectMapSheet", Err.Description, Erl

End Sub

'--------------------------
' Levels
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Returns the maximum sectors level present in MapLevels.
'-- Prerequisites : Me>MapLevels
'-- Invoked       : mmodCustomRibbon>SelectByLvlXMLBuilder ;
'                   mxDataShapesFormatter>SetDChartSeriesBubbleScale, >SetDChartSeriesGapDepth,
'                   >SetDChartSeriesGapWidth, >SetDChartSeriesOverlap ;
'                   ufFormatting2>InitOrderListBoxes
'-- Returns       : the maximum sectors level
'----------------------------------------------------------
Public Function GetMaxLevel() As Integer

Dim k As Variant
     
    GetMaxLevel = Val(Me.MapIDsHandler.SetIDLevelID(peLevel4))
    For Each k In Me.MapLevels.Keys
        If Val(k) < GetMaxLevel Then GetMaxLevel = Val(k)
    Next

End Function

'----------------------------------------------------------
'-- Purpose       : Returns the minimum sectors level present in MapLevels.
'-- Prerequisites : Me>MapLevels
'-- Invoked       : mxDataShapesFormatter>SetDChartSeriesBubbleScale, >SetDChartSeriesGapDepth,
'                   >SetDChartSeriesGapWidth, >SetDChartSeriesOverlap ;
'                   ufFormatting2>InitOrderListBoxes, >LevelPagesVisibility
'-- Returns       : the minimum sectors level
'----------------------------------------------------------
Public Function GetMinLevel() As Integer

Dim k As Variant

    GetMinLevel = Val(Me.MapIDsHandler.SetIDLevelID(peLevel1))
    For Each k In Me.MapLevels.Keys
        If Val(k) > GetMinLevel Then GetMinLevel = Val(k)
    Next

End Function


'--------------------------
' Settings persistence
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Saves the general map settings to the backup sheet.
'-- Prerequisites : Me>MapBackupSheet
'-- Invoked       : Me>DrawMap
'----------------------------------------------------------
Public Sub SaveSettingsMapSourceSettings()

    On Error GoTo ErrH:

    Me.MapBackupSheet.SaveSettingsMapSourceSettings Me
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMap.SaveSettingsMapSourceSettings", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : loads map settings from backup sheet
'-- Prerequisites : none
'-- Invoked       : -
'-- Args          : none
'----------------------------------------------------------
Public Sub LoadSettingsMapSourceSettings()

    On Error GoTo ErrH:

    Me.MapBackupSheet.LoadSettingsMapSourceSettings Me
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMap.LoadSettingsMapSourceSettings", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Records the source identity as read from the backup, for later comparison
'-- Prerequisites : none
'-- Invoked       : mxMapBackupSheet>LoadSettingsMapSourceSettings, >SaveSettingsMapSourceSettings,
'                   >SaveSourceIdentity
'-- Args          : sUID / sFolder / sFile - the three legs as stored
'----------------------------------------------------------
Public Sub SetStoredSourceIdentity(ByVal sUID As String, ByVal sFolder As String, ByVal sFile As String)
    
    On Error GoTo ErrH:
    
    csStoredLibUID = sUID
    csStoredLibFolder = sFolder
    csStoredLibFile = sFile

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMap.SetStoredSourceIdentity", Err.Description, Erl

    
End Sub

'----------------------------------------------------------
'-- Purpose       : True when the backup no longer describes where the source actually lives
'-- Prerequisites : the map is loaded
'-- Invoked       : mxMaps>NotifyStaleSourceIdentity
'-- Returns       : True when stored and live identities differ
'-- N.B           : a function, not a property : resolving the source may open a library, a cost that a
'                   property name would hide. An unresolved source is not a stale identity : there is
'                   nothing truer to write, and blanking the legs would lose the only clue about where the
'                   source was
'----------------------------------------------------------
Public Function SourceIdentityIsStale() As Boolean

    On Error GoTo ErrH:

Dim oSheet      As Worksheet
Dim oLibrary    As mxMapsLibrary

    Set oSheet = Me.MapSourceSheet.SourceSheet
    If oSheet Is Nothing Then Exit Function

    '-- the shipped library is the same for everyone, wherever it is installed : found by its UID, its folder does
    '   not matter. A user library is not so sure : a copy keeps the UID of its original, then lives its own life
    If StrComp(csStoredLibUID, Me.MapSourceSheet.SourceLibraryUID, vbTextCompare) = 0 Then
        Set oLibrary = ThisWorkbook.Maps.MapsLibraries.LibraryOfSheet(oSheet)
        If Not oLibrary Is Nothing Then
            If oLibrary.Role = peOBJ_MXTPES_LIBROLE_PRODUCT Then Exit Function
        End If
    End If

    SourceIdentityIsStale = _
        StrComp(csStoredLibUID, Me.MapSourceSheet.SourceLibraryUID, vbTextCompare) <> 0 _
        Or StrComp(csStoredLibFolder, oSheet.Parent.Path & Application.PathSeparator, vbTextCompare) <> 0 _
        Or StrComp(csStoredLibFile, oSheet.Parent.Name, vbTextCompare) <> 0

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMap.SourceIdentityIsStale", Err.Description, Erl

End Function


'--------------------------
' Private helpers
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Wrapper over MapsLocalizer.GetText.
'-- Prerequisites : none
'-- Invoked       : Me>DrawMap, >UpdateDataAndDShapes
'-- Args          : sStringID - i18n key
'                   sLang     - optional language override (default = current)
'-- Returns       : the localized string
'----------------------------------------------------------
Private Function GetText(ByVal sStringID As String, Optional ByVal sLang As String = "") As String

    On Error GoTo ErrH:
    
    GetText = Me.Parent.MapsLocalizer.GetText(sStringID, sLang)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMap.GetText", Err.Description, Erl

End Function


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()

    #If mxDEBUG Then
    plMapInstances = plMapInstances + 1
    #End If
    
    'Intented to handle any IDs of mxMap objects included in the ciMaps collection
    'set first during initialization in order to allow each component of the map to refer to it when initialized
    Set Me.MapIDsHandler = New mxMapIDsHandler

    Set Me.MapSourceSheet = New mxMapSourceSheet
    Set Me.MapDataSheet = New mxMapDataSheet
    Set Me.MapBackupSheet = New mxMapBackupSheet
    'N.B : the backup identity is not captured here, it is stamped by the SheetCodeName identity setter
 
    Set Me.MapLayout = New mxMapLayout
    Set Me.MapFormatter = New mxMapFormatter
    Set Me.MapColoring = New mxMapColoring
    Set Me.MapShapesDrawer = New mxMapShapesDrawer
 
 
    Set Me.SourceSectors = New mxSectors
    Set Me.Sectors = New mxSectors
    Set Me.SectorsGroups = New mxSectorsGroups
    
    Set Me.SourceBackgroundShapes = New mxSectors
    
    Me.MapLabels.Clear
    Set Me.SectorShapes = New mxSectorShapes
    Set Me.SourceData = New mxData
    Set Me.Data = New mxData
    Set Me.DataShapeTypes = New mxDataShapeTypes
    Set Me.DataShapeTypesBackup = New mxDataShapeTypes
    
    Set Me.DataShapes = New mxDataShapes
    Set Me.MapShapes = New mxMapShapes  'its ParentMap setter cascades to the events watch
    Set Me.GeocodedShapes = New mxGeoCodedShapes
    Set Me.BackgroundShapes = New mxBackgroundShapes
    Set Me.LegendShapes = New mxLegendShapes
    
    Set Me.Layers = New mxLayers
    
    Set Me.UForms = New mxUForms
    
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plMapInstances = plMapInstances - 1
    Debug.Print "Map terminated"
    #End If
End Sub
