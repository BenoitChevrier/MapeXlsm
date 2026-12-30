VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapBackupSheet"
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
' Class name    : mxMapBackupSheet
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxMapBackupSheet
' Purpose       : Embeds the properties and methods of a map backup sheet : the map
'                 sheet itself, whose far-off cells persist every table, flag and setting a drawn
'                 map needs to be reloaded. Three row anchors : 600 the general blocks, side by
'                 side in their own column bands ; 5000 the labels table ; 50000 the data.
'                 The row above the general blocks is a guard row, and every row from it down is
'                 reserved : the user may neither touch them nor move them (Me>IsBackupEndangered,
'                 mxAppEventsManager>coAppEvent_SheetChange) ; the code writes them events off
'                 (gpcEventsSuspension in every writer)
' Depends on    : mxMap, mxMapIDsHandler, mxMapsSheets, mxSectorsGroups, mxSectorsGroup,
'                 gpcTable, gpcSortableList, gpcEventsSuspension, fmodRangesFunctions
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Private Enum ceRNG_BACKUP_COL                                                         : columns of the backup blocks
' Private Enum ceRNG_BACKUP_ROW_PROJECT                                                 : rows of the project flags block
' Private Enum ceRNG_BACKUP_ROW_MPSETUP                                                 : rows of the map setup block
'--------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' Parent                                mxMap                               Read-Write  : write-once
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
' BackupSheet                           Worksheet                           Read-Only   : cached, resolved by codename
' BackupSheetCodeName                   String                              Read-Write  : identity ; change invalidates the cache
' UfDataChoiceSaved                     Integer                             Read-Write  : ufDataChoice save counter
' UfFormattingSaved                     Integer                             Read-Write  : ufFormatting2 save counter
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' === Backup guard ===
' Public  IsBackupEndangered            (ByVal rTarget As Range) As Boolean             : True when a change touched or moved the reserved rows
' Private WriteBackupGuardRow           ()                                              : writes the guard row above the general blocks
' Private IsBackupGuardRowInPlace       (ByRef oSheet As Worksheet) As Boolean          : the guard row still holds its marker in each cell
' Private BackupGuardWidth              (ByRef oSheet As Worksheet) As Long             : how far right the backup blocks reach
'
' === Userforms backup methods ===
' Public  HasMapBackup                  (ByRef oSheet As Object) As Boolean             : True when the sheet holds a map backup
'
' Public  SaveUfControlsTableUfFrmtng   (ByRef gpcTbl As gpcTable)                      : persists ufFormatting2 controls state
' Public  LoadUfControlsTableUfFrmtng   () As gpcTable                                  : reads ufFormatting2 controls state
' Public  SaveUfControlsTableUfDChoice  (ByRef gpcTbl As gpcTable)                      : persists ufDataChoice controls state
' Public  LoadUfControlsTableUfDChoice  () As gpcTable                                  : reads ufDataChoice controls state
' Public  UpdateUfControlsTableUfDChoice(ByVal sKey As String, _
'                                        Optional bControlValueList As Boolean, _
'                                        Optional vValue1 As Variant, _
'                                        Optional bCmbBoxListItemList As Boolean, _
'                                        Optional vValue2 As Variant)
'                                                                                       : updates one saved control row
' Public  DeleteUfControlsTableUfDChoice()                                              : clears the ufDataChoice block
' Public  RenameUfDChoiceDataValue      (ByVal sOldValue As String, _
'                                        ByVal sNewValue As String)                     : renames a renamed header in the saved ufDataChoice data combos
' Public  UpdateArrayUfFrmtngAfterDShpTypesModification _
'                                       ()                                              : drops stale type controls from saved state
' Public  RenameUfFrmtngControlsOfTokens(ByVal dctTokenRenames As gpcDictionary, _
'                                        ByVal dctKeptFunctions As gpcDictionary)       : moves kept controls' rows onto renamed tokens
'
' === Other arrays backup methods ===
' Public  SaveArrayGroupsDimensions     (ByRef mxSctsGroups As mxSectorsGroups)         : persists each group's dimensions
' Public  LoadArrayGroupsDimensionsArray() As Variant                                   : groups dimensions block as a 2D array
'
' === Top left cell getters ===
' Public  GetTopLeftCellSectorsGroupsTable _
'                                       () As Range                                     : top-left cell of the groups block
' Public  GetTopLeftCellSectorsTable    () As Range                                     : top-left cell of the sectors block
' Public  GetTopLeftCellDataShapeTypesTable _
'                                       () As Range                                     : top-left cell of the types block
' Public  GetTopLeftCellDataTable       () As Range                                     : top-left cell of the data block
' Public  GetTopLeftCellGObjectsTable   () As Range                                     : top-left cell of the geocoded block
' Public  GetTopLeftCellLegendsTable    () As Range                                     : top-left cell of the legends block
' Public  GetTopLeftCellUfFrmtngTable   () As Range                                     : top-left cell of the ufFormatting2 block
' Public  GetTopLeftCellUfDChoiceTable  () As Range                                     : top-left cell of the ufDataChoice block
' Public  GetTopLeftCellLabelsTable     () As Range                                     : top-left cell of the labels block
'
' === Tables loading and saving procedures ===
' Public  SaveTableData                 ()                                              : persists the map's data gpcTable
' Public  LoadTableData                 (ByRef gpcTbl As gpcTable)                      : fills gpcTbl from the data block
' Public  DeleteTableData               ()                                              : clears the data block
' Public  SaveTableLabels               (ByRef gpcTbl As gpcTable)                      : persists the map's label table
' Public  LoadTableLabels               () As gpcTable                                  : reads the label block
' Public  SaveTableSectors              (ByRef gpcTbl As gpcTable)                      : persists the sectors gpcTable
' Public  LoadTableSectors              () As gpcTable                                  : reads the sectors block
' Public  SaveTableSectorsGroups        (ByRef gpcTbl As gpcTable)                      : persists the groups gpcTable
' Public  LoadTableSectorsGroups        () As gpcTable                                  : reads the groups block
' Public  SaveTableDataShapeTypes       (ByRef gpcTbl As gpcTable)                      : persists the types gpcTable
' Public  LoadTableDataShapeTypes       () As gpcTable                                  : reads the types block
' Public  DeleteTableDataShapeTypes     ()                                              : clears the types block
' Public  SaveTableGeocodedShapes       (ByRef gpcTbl As gpcTable)                      : persists the geocoded gpcTable
' Public  LoadTableGeocodedShapes       () As gpcTable                                  : reads the geocoded block
' Public  DeleteTableGeocodedShapes     ()                                              : clears the geocoded block
' Public  SaveTableSettingsForColoring  ()                                              : persists the coloring data gpcTable
' Public  LoadTableSettingsForColoring  (ByRef gpcTbl As gpcTable)                      : fills gpcTbl from the coloring block
' Public  SaveTableGrpCalcSettings      ()                                              : persists the group-calc settings
' Public  LoadTableGrpCalcSettings      (ByRef gpcTbl As gpcTable)                      : fills gpcTbl from the calc block
' Public  SaveTableLegends              (ByRef gpcTbl As gpcTable)                      : persists the legends gpcTable
' Public  LoadTableLegends              () As gpcTable                                  : reads the legends block
' Public  SaveTableMapShapesAttributes  ()                                              : persists the shapes attributes table
' Public  LoadTableMapShapesAttributes  (ByRef gpcTbl As gpcTable)                      : fills gpcTbl from the attributes block
' Public  DeleteTableMapShapesAttributes()                                              : clears the attributes block
'
' === Flags and settings procedures ===
' Public  InitProjectFlagsLabelsOnSheet ()                                              : writes the project flag labels
' Public  SaveFlagsProjectFlags         ()                                              : persists the project flags
' Public  LoadFlagsProjectFlags         ()                                              : reads the project flags back
' Public  SaveFlagsSelectionPaneState   (ByVal bState As Boolean)                       : persists the selection pane state
' Public  LoadFlagsSelectionPaneState   () As Boolean                                   : reads the selection pane state
' Public  SaveFlagsGObjectsCoordinatesSheetCodeName _
'                                       ()                                              : persists the geocoding source codename
' Public  LoadFlagsGObjectsCoordinatesSheetCodeName _
'                                       (ByRef mxMp As mxMap)                           : reads it back into the map
' Public  SaveFlagsGObjectsDrawn        ()                                              : persists the geocoded-drawn flag
' Public  LoadFlagsGObjectsDrawn        (ByRef mxMp As mxMap)                           : reads it back into the map
' Public  SaveFlagsGrouped              ()                                              : persists the grouped flag alone
'
' Public  SaveSettingsMapLayout         ()                                              : persists paper / orientation / legend zone
' Public  LoadSettingsMapLayout         ()                                              : reads them back into MapLayout
' Public  SaveSettingsMapLanguage       (ByVal sLang As String)                         : persists the map language alone
' Public  SaveSettingsMapSourceSettings (ByRef mxMp As mxMap)                           : persists the general map settings
' Public  LoadSettingsMapSourceSettings (ByRef mxMp As mxMap)                           : reads them back into the map
' Public  SaveSettingsProjectionInfo    (ByRef mxMp As mxMap)                           : persists the projection info alone
'
' Public  SaveSourceIdentity            (ByRef mxMp As mxMap)                           : writes the three legs of the source identity back to the backup, from the live resolution
'--------------------------------------


Option Explicit

'---- Class properties variables
Private cpParent                        As mxMap
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler

Private cpBackupSheet                   As Worksheet
Private cpBackupSheetCodeName           As String
Private cpUfDataChoiceSaved             As Integer
Private cpUfFormattingSaved             As Integer


'---- Class constants : backup range constants

'-- Row anchors of the backup areas
Private Const ciGENERALBACKUP1STROW     As Long = 600                                   ': general backup first row
Private Const ciLABELSBACKUP1STROW      As Long = 5000                                  ': labels table first row
Private Const ciDATABACKUP1STROW        As Long = 50000                                 ': data backup first row
Private Const ciBACKUPGUARDROW          As Long = ciGENERALBACKUP1STROW - 1             ': guard row, just above the general blocks : reserved from it down
Private Const csBACKUP_MARKER           As String = "ActiveMap>GrpsLstSheetCodeName"    ': label written in the project block, which tells a drawn map (Me>HasMapBackup)
Private Const csBACKUPGUARDMARKER       As String = "MapeXlsm"                          ': what each cell of the guard row holds

' Backup columns
' Warning : see mxMapShapes>InitMapShapesAttributesTable and peTBL_LSKEYS_MSHPATTS declaration
' Each block is separated by two spear empty columns for future evolution purpose
Private Enum ceRNG_BACKUP_COL
    ceRNG_BACKUP_COL_DATATABLE_INIT = 1                                                 ': 1 First column of data set. Rows begin at 50000 see above
    ceRNG_BACKUP_COL_LABELS_KEY = 1                                                     ': 1 Labels table. Rows begin at 5000 see above
    ceRNG_BACKUP_COL_LABELS_FIRSTLANG = 2                                               '   key = <kind>|<id>|<form> ; then one column per language, the native first, width known only at read time
    ceRNG_BACKUP_COL_UFDATA_CTRLNAME = 1                                                ': 1 ufDataChoice. Rows begin at 600 see above
    ceRNG_BACKUP_COL_UFDATA_CTRLPARENTNAME
    ceRNG_BACKUP_COL_UFDATA_CTRLVALUE
    ceRNG_BACKUP_COL_UFDATA_CBOXLISTITEM
    ceRNG_BACKUP_COL_UFDATA_CTRLENABLED
    ceRNG_BACKUP_COL_UFFORMAT_CTRLNAME = 8                                              ': 8 ufFormatting2
    ceRNG_BACKUP_COL_UFFORMAT_CTRLPARENTNAME
    ceRNG_BACKUP_COL_UFFORMAT_CTRLVALUE
    ceRNG_BACKUP_COL_UFFORMAT_CTRLENABLED
    ceRNG_BACKUP_COL_UFFORMAT_CTRLVISIBLE
    ceRNG_BACKUP_COL_PROJECT_VARNAME = 15                                               ': 15 Project global variables
    ceRNG_BACKUP_COL_PROJECT_VARVALUE
    ceRNG_BACKUP_COL_MAPSETUP_VARNAME = 19                                              ': 19 Map setup global variables
    ceRNG_BACKUP_COL_MAPSETUP_VARVALUE
    ceRNG_BACKUP_COL_SECTONMAP_GROUPEDID = 23                                           ': 23 Sectors on map
    ceRNG_BACKUP_COL_SECTONMAP_LONGLABEL
    ceRNG_BACKUP_COL_SECTONMAP_SHORTLABEL
    ceRNG_BACKUP_COL_SECTONMAP_LEVEL
    ceRNG_BACKUP_COL_SECTONMAP_LEVELLABEL
    ceARR_MAPSRC_COL_SECTONMAP_LONLATREFPOINT
    ceRNG_BACKUP_COL_SECTONMAP_SVGANCHORPOINT
    ceRNG_BACKUP_COL_SECTONMAP_BBOX
    ceRNG_BACKUP_COL_GROUPS_ID = 33                                                     ': 33 Groups
    ceRNG_BACKUP_COL_GROUPS_LONGLBL
    ceRNG_BACKUP_COL_GROUPS_SHORTLBL
    ceRNG_BACKUP_COL_GROUPS_SHAPEID
    ceRNG_BACKUP_COL_GROUPS_LABELSTORE
    ceRNG_BACKUP_COL_GROUPS_DIMENSIONS
    ceRNG_BACKUP_COL_DATATYPE_SUFFIX = 41                                               ': 41 DataShapeTypes
    ceRNG_BACKUP_COL_DATATYPE_DATATYPE
    ceRNG_BACKUP_COL_DATATYPE_SRCDATALABEL
    ceRNG_BACKUP_COL_DATATYPE_SHAPETYPE
    ceRNG_BACKUP_COL_DATATYPE_SRCCOLUMNINDEX
    ceRNG_BACKUP_COL_DATAFORCOLORING_DATANAME = 48                                      ': 48 SettingsForColoring
    ceRNG_BACKUP_COL_DATAFORCOLORING_LEVEL0
    ceRNG_BACKUP_COL_DATAFORCOLORING_LEVEL1
    ceRNG_BACKUP_COL_DATAFORCOLORING_LEVEL2
    ceRNG_BACKUP_COL_DATAFORCOLORING_LEVEL3
    ceRNG_BACKUP_COL_DATAFORCOLORING_LEVEL4
    ceRNG_BACKUP_COL_GRPCALCSETTNGS_DTYPE = 56                                          ': 56 Group Calcultation Settings
    ceRNG_BACKUP_COL_GRPCALCSETTNGS_CALCMODE
    ceRNG_BACKUP_COL_GRPCALCSETTNGS_CALCLEVEL
    ceRNG_BACKUP_COL_GRPCALCSETTNGS_CALCWEIGHTTOKEN
    ceRNG_BACKUP_COL_GEOCODOBJ_ID = 62                                                  ': 62 Geocoded objects
    ceRNG_BACKUP_COL_GEOCODOBJ_LABEL
    ceRNG_BACKUP_COL_GEOCODOBJ_LATITUDE
    ceRNG_BACKUP_COL_GEOCODOBJ_LONGITUDE
    ceRNG_BACKUP_COL_GEOCODOBJ_TOP
    ceRNG_BACKUP_COL_GEOCODOBJ_LEFT
    ceRNG_BACKUP_COL_LEGENDS_INSTANCEUID = 70                                           ': 70 Legends
    ceRNG_BACKUP_COL_LEGENDS_SOURCETOKEN
    ceRNG_BACKUP_COL_LEGENDS_SOURCELEVEL
    ceRNG_BACKUP_COL_LEGENDS_SOURCEDSHPTYPEUID
    ceRNG_BACKUP_COL_LEGENDS_VISIBLE
    ceRNG_BACKUP_COL_LEGENDS_ORDERINZONE
    ceRNG_BACKUP_COL_LEGENDS_FONTSIZE
    ceRNG_BACKUP_COL_LEGENDS_DIGITSCOUNT
    ceRNG_BACKUP_COL_LEGENDS_ISNUMBERFORMATINPERCENT
    ceRNG_BACKUP_COL_LEGENDS_TITLEOVERRIDE
    ceRNG_BACKUP_COL_LEGENDS_GROUPTEXT
    ceRNG_BACKUP_COL_MSHPATTRBTS_MAPSHAPEID = 83                                        ': 83 MapShapes text attributes
    ceRNG_BACKUP_COL_MSHPATTRBTS_TEXT
    ceRNG_BACKUP_COL_MSHPATTRBTS_RAWVALUE
    ceRNG_BACKUP_COL_MSHPATTRBTS_TEXTVISIBLE
    ceRNG_BACKUP_COL_MSHPATTRBTS_ISTEXTNUMERIC
    ceRNG_BACKUP_COL_MSHPATTRBTS_DIGITSCOUNT
    ceRNG_BACKUP_COL_MSHPATTRBTS_ISNUMBERFORMATINPERCENT
    ceRNG_BACKUP_COL_MSHPATTRBTS_NUMBERFORMAT
    ceRNG_BACKUP_COL_MSHPATTRBTS_WORDWRAP
    ceRNG_BACKUP_COL_MSHPATTRBTS_FONTCOLOR
    ceRNG_BACKUP_COL_MSHPATTRBTS_FONTSIZE
    ceRNG_BACKUP_COL_MSHPATTRBTS_FILLVISIBLE
    ceRNG_BACKUP_COL_MSHPATTRBTS_FILLCOLOR
    ceRNG_BACKUP_COL_MSHPATTRBTS_LINECOLOR
    ceRNG_BACKUP_COL_MSHPATTRBTS_LINEVISIBLE
    ceRNG_BACKUP_COL_MSHPATTRBTS_POSITION
    ceRNG_BACKUP_COL_MSHPATTRBTS_SHOWBUBBLESIZE
    ceRNG_BACKUP_COL_MSHPATTRBTS_SHOWCATEGORYNAME
    ceRNG_BACKUP_COL_MSHPATTRBTS_SHOWLEGENDKEY
    ceRNG_BACKUP_COL_MSHPATTRBTS_SHOWPERCENTAGE
    ceRNG_BACKUP_COL_MSHPATTRBTS_SHOWSERIESNAME
    ceRNG_BACKUP_COL_MSHPATTRBTS_SHOWVALUE
    ceRNG_BACKUP_COL_MSHPATTRBTS_POSITNP
    ceRNG_BACKUP_COL_MSHPATTRBTS_POSITNV
    ceRNG_BACKUP_COL_MSHPATTRBTS_POSITNH
    ceRNG_BACKUP_COL_MSHPATTRBTS_OFFSETV
    ceRNG_BACKUP_COL_MSHPATTRBTS_OFFSETH
    ceRNG_BACKUP_COL_MSHPATTRBTS_ISSCTLABLVISIBLE
    ceRNG_BACKUP_COL_MSHPATTRBTS_ISSCTVLUEVISIBLE
    ceRNG_BACKUP_COL_MSHPATTRBTS_SCTLABELSETTING
    ceRNG_BACKUP_COL_MSHPATTRBTS_SCTVALUEFONTSIZE
    ceRNG_BACKUP_COL_MSHPATTRBTS_SCTVALUEFONTCOLOR
    ceRNG_BACKUP_COL_MSHPATTRBTS_FILLTRANSPARENCY
    ceRNG_BACKUP_COL_MSHPATTRBTS_LINETRANSPARENCY
    ceRNG_BACKUP_COL_LAST = ceRNG_BACKUP_COL_MSHPATTRBTS_LINETRANSPARENCY              ': last column of the general blocks - repoint it when a column is appended (Me>BackupGuardWidth)
End Enum

'Rows order for columns ceRNG_BACKUP_COL_PROJECT_VARNAME and ceRNG_BACKUP_COL_PROJECT_VARVALUE
Private Enum ceRNG_BACKUP_ROW_PROJECT
    ceRNG_BACKUP_ROW_PROJECT_UFDATA_SAVED = ciGENERALBACKUP1STROW
    ceRNG_BACKUP_ROW_PROJECT_UFFORMAT_SAVED
    ceRNG_BACKUP_ROW_PROJECT_MAPLANGUAGE
    ceRNG_BACKUP_ROW_PROJECT_PAPERSIZE
    ceRNG_BACKUP_ROW_PROJECT_ORIENTATION
    ceRNG_BACKUP_ROW_PROJECT_LEGENDZONEPOSITION
    ceRNG_BACKUP_ROW_PROJECT_BACKGROUNDCHOICE
    ceRNG_BACKUP_ROW_PROJECT_INLANDWATERSDRAWN
    ceRNG_BACKUP_ROW_PROJECT_SOURCELANDSDRAWN
    ceRNG_BACKUP_ROW_PROJECT_SECTORLABELSDRAWN
    ceRNG_BACKUP_ROW_PROJECT_GRPSTATIC
    ceRNG_BACKUP_ROW_PROJECT_GRPLISTSHTNAME
    ceRNG_BACKUP_ROW_PROJECT_GRPSDEFINED
    ceRNG_BACKUP_ROW_PROJECT_GEOCODINGSOURCE
    ceRNG_BACKUP_ROW_PROJECT_GEOCODEDOBJDRAWN
    ceRNG_BACKUP_ROW_PROJECT_MAPGROUPED
    ceRNG_BACKUP_ROW_PROJECT_SELECTPANEBEFORESHEETDEACTIVATE
End Enum

'Rows order for columns ceRNG_BACKUP_COL_MAPSETUP_VARNAME and ceRNG_BACKUP_COL_MAPSETUP_VARVALUE
Private Enum ceRNG_BACKUP_ROW_MPSETUP
    ceRNG_BACKUP_ROW_MPSETUP_MAPSRCSHCODENAME = ciGENERALBACKUP1STROW
    ceRNG_BACKUP_ROW_MPSETUP_MAPSRCLIBUID
    ceRNG_BACKUP_ROW_MPSETUP_MAPSRCLIBFOLDER
    ceRNG_BACKUP_ROW_MPSETUP_MAPSRCLIBFILE
    ceRNG_BACKUP_ROW_MPSETUP_GLOBALNAME
    ceRNG_BACKUP_ROW_MPSETUP_DESCRIPTION
    ceRNG_BACKUP_ROW_MPSETUP_SOURCECREDIT
    ceRNG_BACKUP_ROW_MPSETUP_LICENCE
    ceRNG_BACKUP_ROW_MPSETUP_ATTRIBUTION
    ceRNG_BACKUP_ROW_MPSETUP_SRCLASTMOD
    ceRNG_BACKUP_ROW_MPSETUP_MAPADDINGDATE
    ceRNG_BACKUP_ROW_MPSETUP_LASTMODIFIED
    ceRNG_BACKUP_ROW_MPSETUP_TRANSLATIONSHTCODE
    ceRNG_BACKUP_ROW_MPSETUP_PADDEDIDLENGTH
    ceRNG_BACKUP_ROW_MPSETUP_GEOCODINGAVAILABLE
    ceRNG_BACKUP_ROW_MPSETUP_GEOCODINGNORTH
    ceRNG_BACKUP_ROW_MPSETUP_GEOCODINGSOUTH
    ceRNG_BACKUP_ROW_MPSETUP_GEOCODINGWEST
    ceRNG_BACKUP_ROW_MPSETUP_GEOCODINGEAST
    ceRNG_BACKUP_ROW_MPSETUP_PROJECTIONTYPE
    ceRNG_BACKUP_ROW_MPSETUP_PROJECTIONCODE
    ceRNG_BACKUP_ROW_MPSETUP_PROJECTIONINFO
    ceRNG_BACKUP_ROW_MPSETUP_ADDINVERSION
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

''''''''''''''
' BackupSheet
''''''''''''''
Public Property Get BackupSheet() As Worksheet
    On Error GoTo ErrH:
    If cpBackupSheet Is Nothing Then _
        Set cpBackupSheet = ThisWorkbook.Maps.MapsSheets.SetRequiredSheetByCodeName(ActiveWorkbook, Me.BackupSheetCodeName)
    Set BackupSheet = cpBackupSheet
    Exit Property
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.BackupSheet", Err.Description, Erl
End Property

''''''''''''''
' BackupSheetCodeName
''''''''''''''
Public Property Let BackupSheetCodeName(ByVal sCodeName As String)
    If sCodeName <> cpBackupSheetCodeName Then Set cpBackupSheet = Nothing   'invalidates the cached sheet
    cpBackupSheetCodeName = sCodeName
End Property

Public Property Get BackupSheetCodeName() As String
    BackupSheetCodeName = cpBackupSheetCodeName
End Property

''''''''''''''
' UfDataChoiceSaved
''''''''''''''
Public Property Let UfDataChoiceSaved(iUfDataChoiceSaved As Integer)
    cpUfDataChoiceSaved = iUfDataChoiceSaved
End Property

Public Property Get UfDataChoiceSaved() As Integer
    UfDataChoiceSaved = cpUfDataChoiceSaved
End Property

''''''''''''''
' UfFormattingSaved
''''''''''''''
Public Property Let UfFormattingSaved(iUfFormattingSaved As Integer)
    cpUfFormattingSaved = iUfFormattingSaved
End Property

Public Property Get UfFormattingSaved() As Integer
    UfFormattingSaved = cpUfFormattingSaved
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'--------------------------
' Backup guard
'--------------------------

'----------------------------------------------------------
'-- Purpose       : True when a change on the map sheet touched the reserved rows - the guard row and
'                   every row below it - or moved them : rows, columns or cells inserted or deleted
'                   above, a sort, a move. Either way the backup is no longer what Me reads back
'-- Prerequisites : the map is drawn (Me>InitProjectFlagsLabelsOnSheet wrote the guard row)
'-- Invoked       : mxAppEventsManager>coAppEvent_SheetChange
'-- Args          : rTarget - the range Excel reports as changed
'-- Returns       : Boolean
'-- N.B           : reads the changed sheet only and writes nothing : the caller undoes the user's action
'                   next, which any write would make impossible. Excel reports a shift as the range
'                   inserted or deleted, the same as a typing : the guard row tells them apart, a shift
'                   above it moves it
'----------------------------------------------------------
Public Function IsBackupEndangered(ByVal rTarget As Range) As Boolean

    On Error GoTo ErrH:

Dim oSheet  As Worksheet

    Set oSheet = rTarget.Worksheet
    If oSheet.CodeName <> Me.BackupSheetCodeName Then _
        Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxMapBackupSheet.IsBackupEndangered", _
            "Change on sheet " & oSheet.CodeName & ", not on this map's sheet " & Me.BackupSheetCodeName

'---- The change touched the reserved rows : the guard row and below
    If Not Application.Intersect(rTarget, oSheet.Range(oSheet.Rows(ciBACKUPGUARDROW), _
                                                        oSheet.Rows(oSheet.Rows.Count))) Is Nothing Then
        IsBackupEndangered = True
        Exit Function
    End If

'---- The change moved them : the guard row is no longer whole where it was written
    IsBackupEndangered = Not IsBackupGuardRowInPlace(oSheet)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.IsBackupEndangered", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Writes the guard row : the marker in each of its cells, as far right as the backup
'                   blocks reach
'-- Prerequisites : Me>BackupSheet resolves ; the caller runs events off (gpcEventsSuspension)
'-- Invoked       : Me>InitProjectFlagsLabelsOnSheet, >SaveTableData, >SaveTableLabels
'-- Args          : none
'-- N.B           : rewritten by the two saves that can widen the backup (data, labels) : it always
'                   covers every column a shift above could move. Markers left right of a block that
'                   narrowed are harmless : the check reads as far as the blocks reach, no further
'----------------------------------------------------------
Private Sub WriteBackupGuardRow()

    On Error GoTo ErrH:

Dim avMarkers() As Variant
Dim lWidth      As Long
Dim i           As Long

    With Me.BackupSheet
        lWidth = BackupGuardWidth(Me.BackupSheet)
        ReDim avMarkers(1 To 1, 1 To lWidth)
        For i = 1 To lWidth
            avMarkers(1, i) = csBACKUPGUARDMARKER
        Next i
        .Range(.Cells(ciBACKUPGUARDROW, 1), .Cells(ciBACKUPGUARDROW, lWidth)).Value2 = avMarkers
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.WriteBackupGuardRow", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : True when the guard row still holds its marker in each of its cells
'-- Prerequisites : none
'-- Invoked       : Me>IsBackupEndangered
'-- Args          : oSheet - the map sheet
'-- Returns       : Boolean
'-- N.B           : a vertical shift above the guard row, in any of its columns, puts another cell in
'                   its place - an empty one from above, a backup cell from below : a marker is missing
'----------------------------------------------------------
Private Function IsBackupGuardRowInPlace(ByRef oSheet As Worksheet) As Boolean

    On Error GoTo ErrH:

Dim avRow   As Variant
Dim lWidth  As Long
Dim i       As Long

    lWidth = BackupGuardWidth(oSheet)
    avRow = oSheet.Range(oSheet.Cells(ciBACKUPGUARDROW, 1), oSheet.Cells(ciBACKUPGUARDROW, lWidth)).Value2
    For i = 1 To lWidth
        If VarType(avRow(1, i)) <> vbString Then Exit Function      'empty, a number, an error value
        If avRow(1, i) <> csBACKUPGUARDMARKER Then Exit Function
    Next i
    IsBackupGuardRowInPlace = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.IsBackupGuardRowInPlace", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : How far right the backup blocks reach : the general blocks, the labels, the data
'-- Prerequisites : none
'-- Invoked       : Me>IsBackupGuardRowInPlace, >WriteBackupGuardRow
'-- Args          : oSheet - the map sheet
'-- Returns       : the last column ; the general blocks' at least
'-- N.B           : the labels and the data hold one column per language and per data field : their
'                   width is read on their headers row, by the table rule (fmodRangesFunctions>
'                   LastRunColumn) - the same cells as Me>GetTopLeftCellLabelsTable and
'                   >GetTopLeftCellDataTable, read on the sheet passed rather than on Me>BackupSheet
'----------------------------------------------------------
Private Function BackupGuardWidth(ByRef oSheet As Worksheet) As Long

    On Error GoTo ErrH:

Dim lWidth  As Long
Dim lColumn As Long

    lWidth = ceRNG_BACKUP_COL_LAST
    lColumn = fmodRangesFunctions.LastRunColumn(oSheet.Cells(ciLABELSBACKUP1STROW - 1, ceRNG_BACKUP_COL_LABELS_KEY))
    If lColumn > lWidth Then lWidth = lColumn
    lColumn = fmodRangesFunctions.LastRunColumn(oSheet.Cells(ciDATABACKUP1STROW - 1, ceRNG_BACKUP_COL_DATATABLE_INIT))
    If lColumn > lWidth Then lWidth = lColumn
    BackupGuardWidth = lWidth

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.BackupGuardWidth", Err.Description, Erl

End Function

'--------------------------
' Userforms backup methods
'--------------------------

'----------------------------------------------------------
'-- Purpose       : True when the sheet carries a map backup block (marker = the label of the
'                   groups-list line of the project block, compared in full : a user's own data may
'                   fill that cell). A MapD-rooted sheet without it is a fresh template copy or an
'                   aborted creation - not a drawn map.
'-- Prerequisites : none (reads the passed sheet directly, never resolves Me>BackupSheet)
'-- Invoked       : mxMaps>LoadMap ; mxMapsSheets>NameCopiedMaps, >NameCopiedSheet
'-- Args          : oSheet = the sheet to probe
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function HasMapBackup(ByRef oSheet As Object) As Boolean

    On Error GoTo ErrH:

Dim vLabel As Variant

    vLabel = oSheet.Cells(ceRNG_BACKUP_ROW_PROJECT_GRPLISTSHTNAME, ceRNG_BACKUP_COL_PROJECT_VARNAME).Value2
    If VarType(vLabel) = vbString Then HasMapBackup = (vLabel = csBACKUP_MARKER)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.HasMapBackup", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Clears then persists the ufFormatting2 controls state table to its
'                   backup block, and re-saves the project flags (save counter moved)
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : Me>RenameUfFrmtngControlsOfTokens, >UpdateArrayUfFrmtngAfterDShpTypesModification ;
'                   ufFormatting2>UserForm_QueryClose
'-- Args          : gpcTbl = controls state table (name / parent / value / enabled / visible)
'----------------------------------------------------------
Public Sub SaveUfControlsTableUfFrmtng(ByRef gpcTbl As gpcTable)

    On Error GoTo ErrH:

Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    Application.ScreenUpdating = False

'---- Saves uf controls attributes to sheet : the table clears its previous block itself (gpcTable>ToSheet)
    gpcTbl.ToSheet Me.GetTopLeftCellUfFrmtngTable, True, True
    Me.UfFormattingSaved = Me.UfFormattingSaved + 1

'---- Saves project flags to sheet
    Me.SaveFlagsProjectFlags
    
    Application.ScreenUpdating = True
    
    Exit Sub

ErrH:
    Application.ScreenUpdating = True
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.SaveUfControlsTableUfFrmtng", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads the ufFormatting2 controls state block into a new gpcTable
'-- Prerequisites : Me>BackupSheet resolves ; Me>UfFormattingSaved > 0
'-- Invoked       : Me>RenameUfFrmtngControlsOfTokens, >UpdateArrayUfFrmtngAfterDShpTypesModification ;
'                   ufFormatting2>UserForm_Activate
'-- Args          : none
'-- Returns       : the controls state gpcTable
'----------------------------------------------------------
Public Function LoadUfControlsTableUfFrmtng() As gpcTable

    On Error GoTo ErrH:

Dim gpcTbl As New gpcTable
    
    gpcTbl.FromSheet Me.GetTopLeftCellUfFrmtngTable, True, True, _
        ceRNG_BACKUP_COL_UFFORMAT_CTRLVISIBLE - ceRNG_BACKUP_COL_UFFORMAT_CTRLNAME + 1
    Set LoadUfControlsTableUfFrmtng = gpcTbl
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.LoadUfControlsTableUfFrmtng", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Persists the ufDataChoice controls state table to its backup block,
'                   and re-saves the project flags (save counter moved)
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : ufDataChoice>UserForm_QueryClose
'-- Args          : gpcTbl = controls state table (name / parent / value / list item / enabled)
'----------------------------------------------------------
Public Sub SaveUfControlsTableUfDChoice(ByRef gpcTbl As gpcTable)

    On Error GoTo ErrH:

Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    Application.ScreenUpdating = False
            
'---- Saves controls attributes to sheet
    gpcTbl.ToSheet Me.GetTopLeftCellUfDChoiceTable, True, True
    Me.UfDataChoiceSaved = Me.UfDataChoiceSaved + 1
            
'---- Saves project variables to sheet
    Me.SaveFlagsProjectFlags
    
    Application.ScreenUpdating = True
    
    Exit Sub

ErrH:
    Application.ScreenUpdating = True
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.SaveUfControlsTableUfDChoice", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads the ufDataChoice controls state block into a new gpcTable
'-- Prerequisites : Me>BackupSheet resolves ; Me>UfDataChoiceSaved > 0
'-- Invoked       : Me>LoadFlagsProjectFlags, >RenameUfDChoiceDataValue, >UpdateUfControlsTableUfDChoice ;
'                   ufDataChoice>UserForm_Activate, >UserForm_QueryClose
'-- Args          : none
'-- Returns       : the controls state gpcTable
'----------------------------------------------------------
Public Function LoadUfControlsTableUfDChoice() As gpcTable

    On Error GoTo ErrH:

Dim gpcTbl As New gpcTable
    
    gpcTbl.FromSheet Me.GetTopLeftCellUfDChoiceTable, True, True, _
        ceRNG_BACKUP_COL_UFDATA_CTRLENABLED - ceRNG_BACKUP_COL_UFDATA_CTRLNAME + 1
    Set LoadUfControlsTableUfDChoice = gpcTbl
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.LoadUfControlsTableUfDChoice", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Updates one control's saved value and/or combo list item inside the
'                   ufDataChoice backup block (load, patch, delete, re-save)
'-- Prerequisites : Me>UfDataChoiceSaved > 0
'-- Invoked       : mxDataShapes>ModifyDataShapesChartType
'-- Args          : sKey = control name (row key) ; vValue1 = control value (when
'                   bControlValueList) ; vValue2 = combo list item (when bCmbBoxListItemList)
'----------------------------------------------------------
Public Sub UpdateUfControlsTableUfDChoice(ByVal sKey As String, _
    Optional bControlValueList As Boolean, Optional vValue1 As Variant, _
    Optional bCmbBoxListItemList As Boolean, Optional vValue2 As Variant)
    
    On Error GoTo ErrH:
    
Dim gpcTbl As gpcTable
Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

'---- Loads table
    Set gpcTbl = Me.LoadUfControlsTableUfDChoice

'---- Updates fields
    If bControlValueList Then gpcTbl(ceRNG_BACKUP_COL_UFDATA_CTRLVALUE - 1, sKey) = vValue1 'N.B: -1 because controlname column is not a list in gpcTbl but the collection of row keys
    If bCmbBoxListItemList Then gpcTbl(ceRNG_BACKUP_COL_UFDATA_CBOXLISTITEM - 1, sKey) = vValue2

'---- Deletes old array
    DeleteUfControlsTableUfDChoice

'---- Saves updated array
    gpcTbl.ToSheet Me.GetTopLeftCellUfDChoiceTable, True, True

    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.UpdateUfControlsTableUfDChoice", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Clears the ufDataChoice backup block
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : Me>UpdateUfControlsTableUfDChoice ; ufDataChoice>UserForm_QueryClose
'-- Args          : none
'----------------------------------------------------------
Public Sub DeleteUfControlsTableUfDChoice()

    On Error GoTo ErrH:
    
Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    With Me.BackupSheet
        .Range(.Cells(ciGENERALBACKUP1STROW, ceRNG_BACKUP_COL_UFDATA_CTRLNAME), _
               .Cells(ciGENERALBACKUP1STROW, _
                     ceRNG_BACKUP_COL_UFDATA_CTRLENABLED).End(xlDown)).ClearContents
    End With
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.DeleteUfControlsTableUfDChoice", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Renames, in the saved ufDataChoice controls state, the value of every data combobox
'                   that held a data column header renamed since : the form reopens on the new name,
'                   which its list (rebuilt from the sheet headers) holds
'-- Prerequisites : none
'-- Invoked       : mxMap>ApplyRenamedHeaders
'-- Args          : sOldValue - the header the backup knows ; sNewValue - the header now in the sheet
'----------------------------------------------------------
Public Sub RenameUfDChoiceDataValue(ByVal sOldValue As String, ByVal sNewValue As String)

    On Error GoTo ErrH:

Dim gpcTbl      As gpcTable
Dim vKey        As Variant
Dim bChanged    As Boolean
Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    Set gpcTbl = Me.LoadUfControlsTableUfDChoice
    For Each vKey In gpcTbl.RowsHeaders
        If Me.MapIDsHandler.HasControlPrefix(CStr(vKey), peCmbBox, peDChoice) Then
            If CStr(gpcTbl(ceRNG_BACKUP_COL_UFDATA_CTRLVALUE - 1, vKey)) = sOldValue Then  'N.B: -1, the control name column is the row keys
                gpcTbl(ceRNG_BACKUP_COL_UFDATA_CTRLVALUE - 1, vKey) = sNewValue
                bChanged = True
            End If
        End If
    Next vKey

    '-- the table read is the table rewritten : it clears its own block (gpcTable>ToSheet)
    If bChanged Then gpcTbl.ToSheet Me.GetTopLeftCellUfDChoiceTable, True, True

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.RenameUfDChoiceDataValue", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Reconciles the saved ufFormatting2 controls state after the data shape types changed :
'                   drops the rows of the types that are gone
'-- Prerequisites : Me>UfFormattingSaved > 0 ; Me>Parent>DataShapeTypes is loaded
'-- Invoked       : mxDataShapes>ModifyDataShapesChartType ; mxMap>UpdateDTypesAndDShapes
'-- Args          : none
'----------------------------------------------------------
Public Sub UpdateArrayUfFrmtngAfterDShpTypesModification()

    On Error GoTo ErrH:

Dim gpcTbl      As gpcTable
Dim dctToDrop   As gpcDictionary
Dim vRowKey     As Variant
Dim sSerialID   As String
Dim sCtrlType   As String

    Set gpcTbl = Me.LoadUfControlsTableUfFrmtng

'---- Collects the controls tied to a data type that is gone.
'     N.B: generic (_AAA) and template (_TMP) controls must be excluded explicitly
    Set dctToDrop = New gpcDictionary
    For Each vRowKey In gpcTbl.RowsHeaders
        sSerialID = Me.MapIDsHandler.GetIDSerialID(CStr(vRowKey))
        If sSerialID <> Me.MapIDsHandler.SetDataShapeTypeTokenSerialIDAll _
           And sSerialID <> Me.MapIDsHandler.SetDataShapeTypeTokenSerialIDTemplate Then
            sCtrlType = Me.MapIDsHandler.GetDataShapeTypeTokenID(CStr(vRowKey))
            If Len(sCtrlType) > 0 Then
                If Not Me.ParentMap.DataShapeTypes.DataShapeTypeTokenTypeIDs.Exists(sCtrlType) Then _
                    dctToDrop(vRowKey) = True
            End If
        End If
    Next

'---- Drops the stale control rows from every list in one batch, which keeps the lists aligned
'     (gpcTable>RemoveRows)
    gpcTbl.RemoveRows dctToDrop

'---- Persists the reconciled table
    Me.SaveUfControlsTableUfFrmtng gpcTbl
    Exit Sub
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.UpdateArrayUfFrmtngAfterDShpTypesModification", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Moves the saved ufFormatting2 controls state of renamed tokens onto their new token, for
'                   the controls whose function the caller keeps ; the other rows of those tokens are left
'                   to Me>UpdateArrayUfFrmtngAfterDShpTypesModification, which drops them
'-- Prerequisites : Me>UfFormattingSaved > 0
'-- Invoked       : mxDataShapes>ModifyDataShapesChartType
'-- Args          : dctTokenRenames  - old token -> new token
'                   dctKeptFunctions - the control functions kept, as lower-case keys
'                                      (mxMapIDsHandler>GetControlFunction)
'-- N.B           : by token, never by type part : two types of one family share it (the same pitfall as
'                   mxMapShapes>RemoveTokenFromMapShapesAttributesTable). The rows are collected first : a row
'                   cannot be added while the keys are enumerated ; the old ones then go in one batch
'                   (gpcTable>RemoveRows)
'----------------------------------------------------------
Public Sub RenameUfFrmtngControlsOfTokens( _
    ByVal dctTokenRenames As gpcDictionary, _
    ByVal dctKeptFunctions As gpcDictionary)

    On Error GoTo ErrH:

Dim gpcTbl      As gpcTable
Dim dctMoved    As gpcDictionary        'old row key -> new row key
Dim vRowKey     As Variant
Dim sRowKey     As String
Dim sToken      As String
Dim avRow       As Variant
Dim i           As Long

    Set gpcTbl = Me.LoadUfControlsTableUfFrmtng
    Set dctMoved = New gpcDictionary

'---- Collects the rows to move : a renamed token, a kept function
    For Each vRowKey In gpcTbl.RowsHeaders.Keys
        sRowKey = CStr(vRowKey)
        sToken = Me.MapIDsHandler.GetDataShapeTypeTokenID(sRowKey)
        If dctTokenRenames.Exists(sToken) Then
            If dctKeptFunctions.Exists(LCase$(Me.MapIDsHandler.GetControlFunction(sRowKey))) Then _
                dctMoved(sRowKey) = Left$(sRowKey, Len(sRowKey) - Len(sToken)) & dctTokenRenames(sToken)
        End If
    Next

'---- Writes each row under its new key, then drops the old keys
    For Each vRowKey In dctMoved.Keys
        avRow = gpcTbl.GetRowValues(vRowKey)
        For i = 1 To gpcTbl.Count
            gpcTbl.Item(i, dctMoved(vRowKey)) = avRow(i)
        Next
    Next
    gpcTbl.RemoveRows dctMoved

'---- Persists the table
    Me.SaveUfControlsTableUfFrmtng gpcTbl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.RenameUfFrmtngControlsOfTokens", Err.Description, Erl

End Sub


'--------------------------
' Other arrays backup methods
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Writes each group's dimensions (top / left / height / width, joined with
'                   the project splitter) on its group row of the groups block
'-- Prerequisites : the groups block is filled (SaveTableSectorsGroups ran)
'-- Invoked       : mxSectorsGroups>SaveGroupsDimensionsToSheet
'-- Args          : mxSctsGroups = the groups collection to persist
'----------------------------------------------------------
Public Sub SaveArrayGroupsDimensions(ByRef mxSctsGroups As mxSectorsGroups)

    On Error GoTo ErrH:
    
Dim mxSctGrp    As mxSectorsGroup
Dim i           As Long
Dim oEventsOff  As gpcEventsSuspension
    
    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    i = 0
    
    With Me.BackupSheet
        .Cells(ciGENERALBACKUP1STROW, ceRNG_BACKUP_COL_GROUPS_DIMENSIONS).Value = "GroupDimensions" 'N.B:constant
        For Each mxSctGrp In mxSctsGroups
            Do While .Cells(ciGENERALBACKUP1STROW + 1 + i, ceRNG_BACKUP_COL_GROUPS_ID).Value <> mxSctGrp.GroupID
                i = i + 1
            Loop
            .Cells(ciGENERALBACKUP1STROW + 1 + i, ceRNG_BACKUP_COL_GROUPS_DIMENSIONS).Value = _
            mxSctGrp.top & ThisWorkbook.PROJECTSTRINGSPLITTER & _
            mxSctGrp.Left & ThisWorkbook.PROJECTSTRINGSPLITTER & _
            mxSctGrp.Height & ThisWorkbook.PROJECTSTRINGSPLITTER & _
            mxSctGrp.Width
            i = 0
        Next
    End With
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.SaveArrayGroupsDimensions", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads the whole groups block (ID .. dimensions) as a 2D array
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : mxSectorsGroups>LoadGroupsDimensions
'-- Args          : none
'-- Returns       : 2D Variant array, one row per group
'----------------------------------------------------------
Public Function LoadArrayGroupsDimensionsArray() As Variant

    On Error GoTo ErrH:

    '-- an empty block comes back as one row of Empty, as it always did
    LoadArrayGroupsDimensionsArray = fmodRangesFunctions.GetBlockAsArray( _
        Me.BackupSheet, _
        ciGENERALBACKUP1STROW + 1, ceRNG_BACKUP_COL_GROUPS_ID, _
        0, ceRNG_BACKUP_COL_GROUPS_DIMENSIONS)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.LoadArrayGroupsDimensionsArray", Err.Description, Erl

End Function


'--------------------------
' Top left cell getters
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Top-left cell of the sectors groups backup block
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : Me>LoadTableSectorsGroups, >SaveTableSectorsGroups
'-- Args          : none
'-- Returns       : Range
'----------------------------------------------------------
Public Function GetTopLeftCellSectorsGroupsTable() As Range

    On Error GoTo ErrH:
    
        Set GetTopLeftCellSectorsGroupsTable = _
            Me.BackupSheet.Cells(ciGENERALBACKUP1STROW, ceRNG_BACKUP_COL_GROUPS_ID)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.GetTopLeftCellSectorsGroupsTable", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Top-left cell of the sectors backup block
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : Me>LoadTableSectors, >SaveTableSectors
'-- Args          : none
'-- Returns       : Range
'----------------------------------------------------------
Public Function GetTopLeftCellSectorsTable() As Range

    On Error GoTo ErrH:
    
        Set GetTopLeftCellSectorsTable = _
            Me.BackupSheet.Cells(ciGENERALBACKUP1STROW, ceRNG_BACKUP_COL_SECTONMAP_GROUPEDID)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.GetTopLeftCellSectorsTable", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Top-left cell of the DataShapeTypes backup block
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : Me>LoadTableDataShapeTypes, >SaveTableDataShapeTypes
'-- Args          : none
'-- Returns       : Range
'----------------------------------------------------------
Public Function GetTopLeftCellDataShapeTypesTable() As Range

    On Error GoTo ErrH:
    
    Set GetTopLeftCellDataShapeTypesTable = _
        Me.BackupSheet.Cells(ciGENERALBACKUP1STROW, ceRNG_BACKUP_COL_DATATYPE_SUFFIX)
   
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.GetTopLeftCellDataShapeTypesTable", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Top-left cell of the data backup block (its own far row : 50000)
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : Me>DeleteTableData, >LoadTableData, >SaveTableData
'-- Args          : none
'-- Returns       : Range
'----------------------------------------------------------
Public Function GetTopLeftCellDataTable() As Range

    On Error GoTo ErrH:
    
    Set GetTopLeftCellDataTable = _
        Me.BackupSheet.Cells(ciDATABACKUP1STROW - 1, ceRNG_BACKUP_COL_DATATABLE_INIT)
   
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.GetTopLeftCellDataTable", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Top-left cell of the geocoded objects backup block
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : Me>LoadTableGeocodedShapes, >SaveTableGeocodedShapes
'-- Args          : none
'-- Returns       : Range
'----------------------------------------------------------
Public Function GetTopLeftCellGObjectsTable() As Range

    On Error GoTo ErrH:
    
    Set GetTopLeftCellGObjectsTable = _
        Me.BackupSheet.Cells(ciGENERALBACKUP1STROW, ceRNG_BACKUP_COL_GEOCODOBJ_ID)
   
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.GetTopLeftCellGObjectsTable", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Top-left cell of the legends backup block
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : Me>SaveTableLegends
'-- Args          : none
'-- Returns       : Range
'----------------------------------------------------------
Public Function GetTopLeftCellLegendsTable() As Range

    On Error GoTo ErrH:

    Set GetTopLeftCellLegendsTable = _
        Me.BackupSheet.Cells(ciGENERALBACKUP1STROW, ceRNG_BACKUP_COL_LEGENDS_INSTANCEUID)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.GetTopLeftCellLegendsTable", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Top-left cell of the ufFormatting2 controls backup block
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : Me>LoadUfControlsTableUfFrmtng, >SaveUfControlsTableUfFrmtng
'-- Args          : none
'-- Returns       : Range
'----------------------------------------------------------
Public Function GetTopLeftCellUfFrmtngTable() As Range

    On Error GoTo ErrH:
    
    Set GetTopLeftCellUfFrmtngTable = _
        Me.BackupSheet.Cells(ciGENERALBACKUP1STROW, ceRNG_BACKUP_COL_UFFORMAT_CTRLNAME)
   
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.GetTopLeftCellUfFrmtngTable", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Top-left cell of the ufDataChoice controls backup block
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : Me>LoadUfControlsTableUfDChoice, >SaveUfControlsTableUfDChoice,
'                   >UpdateUfControlsTableUfDChoice
'-- Args          : none
'-- Returns       : Range
'----------------------------------------------------------
Public Function GetTopLeftCellUfDChoiceTable() As Range

    On Error GoTo ErrH:
    
        Set GetTopLeftCellUfDChoiceTable = _
            Me.BackupSheet.Cells(ciGENERALBACKUP1STROW, ceRNG_BACKUP_COL_UFDATA_CTRLNAME)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.GetTopLeftCellUfDChoiceTable", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Top-left cell of the labels block - what the map displays, resolved in its
'                   language : one row per sector, per group and per level
'-- Prerequisites : none
'-- Invoked       : Me>SaveTableLabels, >LoadTableLabels
'-- Args          : none
'-- Returns       : the cell above the first data row, where gpcTable writes its headers
'-- N.B           : the data block sits far below, at row 50000, because it alone grows without a bound
'----------------------------------------------------------
Public Function GetTopLeftCellLabelsTable() As Range

    On Error GoTo ErrH:

    Set GetTopLeftCellLabelsTable = _
        Me.BackupSheet.Cells(ciLABELSBACKUP1STROW - 1, ceRNG_BACKUP_COL_LABELS_KEY)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.GetTopLeftCellLabelsTable", Err.Description, Erl

End Function


'--------------------------
' Tables loading and saving procedures
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Clears then persists the map's data gpcTable (Me>ParentMap>Data)
'-- Prerequisites : Me>ParentMap>Data is loaded
'-- Invoked       : mxData>SaveToSheet
'-- Args          : none
'----------------------------------------------------------
Public Sub SaveTableData()

    On Error GoTo ErrH:

Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    Application.ScreenUpdating = False

'---- Saves to sheet. The table clears its previous block itself (gpcTable>ToSheet). Empty by choice when
'     no data is chosen (sector labels only) : the block is cleared and nothing is written, it is read
'     back empty
        With Me.ParentMap.Data
        If .Count = 0 Or .RowsHeaders.Count = 0 Then
            .ClearOnSheet Me.GetTopLeftCellDataTable
        Else
            .ToSheet Me.GetTopLeftCellDataTable, True, True
        End If
        End With

'---- The data may have widened the backup : the guard row follows (Me>WriteBackupGuardRow)
    WriteBackupGuardRow

    Application.ScreenUpdating = True

    Exit Sub

ErrH:
    Application.ScreenUpdating = True
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.SaveTableData", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Fills gpcTbl from the data backup block
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : mxData>Load
'-- Args          : gpcTbl = target table, filled in place
'----------------------------------------------------------
Public Sub LoadTableData(ByRef gpcTbl As gpcTable)

    On Error GoTo ErrH:
     
    gpcTbl.FromSheet Me.GetTopLeftCellDataTable, True, True
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.LoadTableData", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Clears the data backup block (walks headers right and row keys down to
'                   the first blank to bound the range)
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : Me>SaveTableData ; mxMap>RollbackDShpTypesDataDShapes
'-- Args          : none
'----------------------------------------------------------
Public Sub DeleteTableData()

    On Error GoTo ErrH:

Dim rTopLeft As Range
Dim lLastCol As Long, lLastRow As Long
Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    Set rTopLeft = Me.GetTopLeftCellDataTable

    With rTopLeft.Parent

        If .Cells(rTopLeft.Row, rTopLeft.Column + 1).Value2 = vbNullString Then Exit Sub

'---- Walks the headers row (right) and the row-keys column (down) to the first blank
'   in order to determine range to delete
        lLastCol = rTopLeft.Column
        Do While .Cells(rTopLeft.Row, lLastCol + 1).Value2 <> vbNullString
            lLastCol = lLastCol + 1
        Loop
        lLastRow = rTopLeft.Row
        Do While .Cells(lLastRow + 1, rTopLeft.Column).Value2 <> vbNullString
            lLastRow = lLastRow + 1
        Loop
'---- Deletes range
        .Range(.Cells(rTopLeft.Row, rTopLeft.Column), .Cells(lLastRow, lLastCol)).ClearContents

    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.DeleteTableData", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Persists the map's label table - what it displays, resolved in its language
'-- Prerequisites : none
'-- Invoked       : mxMapLabels>Save
'-- Args          : gpcTbl - the labels gpcTable
'----------------------------------------------------------
Public Sub SaveTableLabels(ByRef gpcTbl As gpcTable)

    On Error GoTo ErrH:

Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    gpcTbl.ToSheet Me.GetTopLeftCellLabelsTable, True, True

'---- One column per language : the backup may have widened, the guard row follows (Me>WriteBackupGuardRow)
    WriteBackupGuardRow

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.SaveTableLabels", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads the label table back - a drawn map reads its own labels, with no library
'                   open and no code list consulted
'-- Prerequisites : none
'-- Invoked       : mxMapLabels>Load
'-- Returns       : the gpcTable ; empty when the map carries no labels block
'----------------------------------------------------------
Public Function LoadTableLabels() As gpcTable

    On Error GoTo ErrH:

Dim gpcTbl As New gpcTable

    gpcTbl.FromSheet Me.GetTopLeftCellLabelsTable, True, True
    Set LoadTableLabels = gpcTbl

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.LoadTableLabels", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Persists the sectors gpcTable to its backup block
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : mxSectors>SaveToSheet
'-- Args          : gpcTbl = the sectors table to persist
'----------------------------------------------------------
Public Sub SaveTableSectors(ByRef gpcTbl As gpcTable)

    On Error GoTo ErrH:

Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    gpcTbl.ToSheet Me.GetTopLeftCellSectorsTable, True, True

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.SaveTableSectors", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads the sectors backup block into a new gpcTable
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : mxSectors>Load
'-- Args          : none
'-- Returns       : the sectors gpcTable
'----------------------------------------------------------
Public Function LoadTableSectors() As gpcTable

    On Error GoTo ErrH:

Dim gpcTbl As New gpcTable
    
    gpcTbl.FromSheet Me.GetTopLeftCellSectorsTable, True, True, _
        ceRNG_BACKUP_COL_SECTONMAP_BBOX - ceRNG_BACKUP_COL_SECTONMAP_GROUPEDID + 1
    Set LoadTableSectors = gpcTbl
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.LoadTableSectors", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Persists the sectors groups gpcTable to its backup block
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : mxSectorsGroups>SaveToSheet
'-- Args          : gpcTbl = the groups table to persist
'----------------------------------------------------------
Public Sub SaveTableSectorsGroups(ByRef gpcTbl As gpcTable)

    On Error GoTo ErrH:

Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    gpcTbl.ToSheet Me.GetTopLeftCellSectorsGroupsTable, True, True

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.SaveTableSectorsGroups", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads the sectors groups backup block into a new gpcTable
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : mxSectorsGroups>Load
'-- Args          : none
'-- Returns       : the groups gpcTable
'----------------------------------------------------------
Public Function LoadTableSectorsGroups() As gpcTable

    On Error GoTo ErrH:

Dim gpcTbl As New gpcTable
     
    gpcTbl.FromSheet Me.GetTopLeftCellSectorsGroupsTable, True, True, _
        ceRNG_BACKUP_COL_GROUPS_DIMENSIONS - ceRNG_BACKUP_COL_GROUPS_ID + 1
    Set LoadTableSectorsGroups = gpcTbl
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.LoadTableSectorsGroups", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Persists the DataShapeTypes gpcTable to its backup block
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : mxDataShapeTypes>SaveToSheet
'-- Args          : gpcTbl = the types table to persist
'----------------------------------------------------------
Public Sub SaveTableDataShapeTypes(ByRef gpcTbl As gpcTable)

    On Error GoTo ErrH:

Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    gpcTbl.ToSheet Me.GetTopLeftCellDataShapeTypesTable, True, True

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.SaveTableDataShapeTypes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads the DataShapeTypes backup block into a new gpcTable
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : mxDataShapeTypes>Load
'-- Args          : none
'-- Returns       : the types gpcTable
'----------------------------------------------------------
Public Function LoadTableDataShapeTypes() As gpcTable

    On Error GoTo ErrH:

Dim gpcTbl As New gpcTable
    
    gpcTbl.FromSheet Me.GetTopLeftCellDataShapeTypesTable, True, True, _
        ceRNG_BACKUP_COL_DATATYPE_SRCCOLUMNINDEX - ceRNG_BACKUP_COL_DATATYPE_SUFFIX + 1
    Set LoadTableDataShapeTypes = gpcTbl
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.LoadTableDataShapeTypes", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Clears the DataShapeTypes backup block
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : mxDataShapeTypes>ClearOnSheet
'-- Args          : none
'----------------------------------------------------------
Public Sub DeleteTableDataShapeTypes()

    On Error GoTo ErrH:
    
Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    With Me.BackupSheet
        If .Cells(ciGENERALBACKUP1STROW + 1, ceRNG_BACKUP_COL_DATATYPE_SUFFIX) = vbNullString Then
            .Range(.Cells(ciGENERALBACKUP1STROW, ceRNG_BACKUP_COL_DATATYPE_SUFFIX), _
                 .Cells(ciGENERALBACKUP1STROW, ceRNG_BACKUP_COL_DATATYPE_SRCCOLUMNINDEX)).ClearContents
        Else
           .Range(.Cells(ciGENERALBACKUP1STROW, ceRNG_BACKUP_COL_DATATYPE_SUFFIX), _
                 .Cells(ciGENERALBACKUP1STROW, ceRNG_BACKUP_COL_DATATYPE_SRCCOLUMNINDEX).End(xlDown)).ClearContents
        End If
    End With
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.DeleteTableDataShapeTypes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Clears then persists the geocoded shapes gpcTable to its backup block
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : mxGeoCodedShapes>SaveGCShapesTableToSheet
'-- Args          : gpcTbl = the geocoded shapes table to persist
'----------------------------------------------------------
Public Sub SaveTableGeocodedShapes(ByRef gpcTbl As gpcTable)

    On Error GoTo ErrH:

Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    gpcTbl.ToSheet Me.GetTopLeftCellGObjectsTable, True, True    'clears its previous block itself

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.SaveTableGeocodedShapes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads the geocoded shapes backup block into a new gpcTable
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : mxGeoCodedShapes>LoadGCShapes
'-- Args          : none
'-- Returns       : the geocoded shapes gpcTable
'----------------------------------------------------------
Public Function LoadTableGeocodedShapes() As gpcTable

    On Error GoTo ErrH:

Dim gpcTbl As New gpcTable
    
    gpcTbl.FromSheet Me.GetTopLeftCellGObjectsTable, True, True, _
        ceRNG_BACKUP_COL_GEOCODOBJ_LEFT - ceRNG_BACKUP_COL_GEOCODOBJ_ID + 1
    Set LoadTableGeocodedShapes = gpcTbl
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.LoadTableGeocodedShapes", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Clears the geocoded shapes backup block
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : Me>SaveTableGeocodedShapes ; mxGeoCodedShapes>DeleteAllObjects
'-- Args          : none
'----------------------------------------------------------
Public Sub DeleteTableGeocodedShapes()

    On Error GoTo ErrH:

Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    With Me.BackupSheet
        If .Cells(ciGENERALBACKUP1STROW + 1, ceRNG_BACKUP_COL_GEOCODOBJ_ID) = vbNullString Then
            .Range(.Cells(ciGENERALBACKUP1STROW, ceRNG_BACKUP_COL_GEOCODOBJ_ID), _
                  .Cells(ciGENERALBACKUP1STROW, ceRNG_BACKUP_COL_GEOCODOBJ_LEFT)).ClearContents
        Else
            .Range(.Cells(ciGENERALBACKUP1STROW, ceRNG_BACKUP_COL_GEOCODOBJ_ID), _
                  .Cells(ciGENERALBACKUP1STROW, ceRNG_BACKUP_COL_GEOCODOBJ_LEFT).End(xlDown)).ClearContents
        End If
    End With
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.DeleteTableGeocodedShapes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Persists the sector shapes coloring data gpcTable to its backup block
'-- Prerequisites : Me>Parent>SectorShapes>SettingsForColoring is loaded
'-- Invoked       : mxMapColoring>SaveSettingsForColoring
'-- Args          : none
'----------------------------------------------------------
Public Sub SaveTableSettingsForColoring()

    On Error GoTo ErrH:
    
Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    Me.ParentMap.MapColoring.SettingsForColoring.ToSheet _
        Me.BackupSheet.Cells(ciGENERALBACKUP1STROW, ceRNG_BACKUP_COL_DATAFORCOLORING_DATANAME), _
        True, True
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.SaveTableSettingsForColoring", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Fills gpcTbl from the coloring data backup block (width driven by the
'                   map's levels count)
'-- Prerequisites : Me>Parent>MapLevels is loaded
'-- Invoked       : mxMapColoring>LoadSettingsForColoring
'-- Args          : gpcTbl = target table, filled in place
'----------------------------------------------------------
Public Sub LoadTableSettingsForColoring(ByRef gpcTbl As gpcTable)

    On Error GoTo ErrH:
    
    gpcTbl.FromSheet _
        Me.BackupSheet.Cells(ciGENERALBACKUP1STROW, ceRNG_BACKUP_COL_DATAFORCOLORING_DATANAME), _
        True, True, _
        Me.ParentMap.MapLevels.Count + 1 'ceRNG_BACKUP_COL_DATAFORCOLORING_LEVEL4 - ceRNG_BACKUP_COL_DATAFORCOLORING_DATANAME + 1
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.LoadTableSettingsForColoring", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Persists the groups calculation settings gpcTable to its backup block
'-- Prerequisites : Me>Parent>SectorsGroups>CalcSettings is loaded
'-- Invoked       : mxDataShapes>ModifyDataShapesChartType ; mxSectorsGroups>SaveCalcSettings
'-- Args          : none
'----------------------------------------------------------
Public Sub SaveTableGrpCalcSettings()

    On Error GoTo ErrH:
    
Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    '-- empty by choice when the map has groups but no data token (sector labels only) : the block is
    '   cleared and nothing written - it is read back empty
    With Me.ParentMap.SectorsGroups.CalcSettings
    If .Count = 0 Or .RowsHeaders.Count = 0 Then
        .ClearOnSheet Me.BackupSheet.Cells(ciGENERALBACKUP1STROW, ceRNG_BACKUP_COL_GRPCALCSETTNGS_DTYPE)
    Else
        .ToSheet Me.BackupSheet.Cells(ciGENERALBACKUP1STROW, ceRNG_BACKUP_COL_GRPCALCSETTNGS_DTYPE), True, True
    End If
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.SaveTableGrpCalcSettings", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Fills gpcTbl from the groups calculation settings backup block
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : mxSectorsGroups>LoadCalcSettings
'-- Args          : gpcTbl = target table, filled in place
'----------------------------------------------------------
Public Sub LoadTableGrpCalcSettings(ByRef gpcTbl As gpcTable)

    On Error GoTo ErrH:
    
    gpcTbl.FromSheet _
        Me.BackupSheet.Cells(ciGENERALBACKUP1STROW, ceRNG_BACKUP_COL_GRPCALCSETTNGS_DTYPE), _
        True, True, _
        ceRNG_BACKUP_COL_GRPCALCSETTNGS_CALCWEIGHTTOKEN - ceRNG_BACKUP_COL_GRPCALCSETTNGS_DTYPE + 1
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.LoadTableGrpCalcSettings", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Persists the legends gpcTable to its backup block
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : mxLegendShapes>SaveTableLegends
'-- Args          : gpcTbl = the legends table to persist
'----------------------------------------------------------
Public Sub SaveTableLegends(ByRef gpcTbl As gpcTable)

    On Error GoTo ErrH:

Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    '-- empty by choice when the map shows no legend (no data) : the block is cleared and nothing
    '   written - it is read back empty
    If gpcTbl.Count = 0 Or gpcTbl.RowsHeaders.Count = 0 Then
        gpcTbl.ClearOnSheet Me.GetTopLeftCellLegendsTable
    Else
        gpcTbl.ToSheet Me.GetTopLeftCellLegendsTable, True, True
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.SaveTableLegends", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads the legends backup block into a new gpcTable
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : mxLegendShapes>LoadTableLegends
'-- Args          : none
'-- Returns       : the legends gpcTable
'----------------------------------------------------------
Public Function LoadTableLegends() As gpcTable

    On Error GoTo ErrH:

Dim gpcTbl As New gpcTable

    gpcTbl.FromSheet _
        Me.BackupSheet.Cells(ciGENERALBACKUP1STROW, ceRNG_BACKUP_COL_LEGENDS_INSTANCEUID), _
        True, True, _
        ceRNG_BACKUP_COL_LEGENDS_GROUPTEXT - ceRNG_BACKUP_COL_LEGENDS_INSTANCEUID + 1
    Set LoadTableLegends = gpcTbl

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.LoadTableLegends", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Sorts then persists the map shapes attributes gpcTable to its backup block
'-- Prerequisites : Me>ParentMap>MapShapes>MapShapesAttributesTable is not Nothing
'-- Invoked       : mxMapShapes>SaveMapShapesAttributesTable
'-- Args          : none
'----------------------------------------------------------
Public Sub SaveTableMapShapesAttributes()

    On Error GoTo ErrH:
    
Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    With Me.ParentMap.MapShapes.MapShapesAttributesTable
        
'---- Sorts table
    .Sort peFCT_SLISTS_SORTING_BYKEYS
    
'---- Saves table
    .ToSheet _
        Me.BackupSheet.Cells(ciGENERALBACKUP1STROW, ceRNG_BACKUP_COL_MSHPATTRBTS_MAPSHAPEID), _
        True, True
    
    End With
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.SaveTableMapShapesAttributes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Fills gpcTbl from the map shapes attributes backup block
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : mxMapShapes>LoadMapShapesAttributesTable
'-- Args          : gpcTbl = target table, filled in place
'----------------------------------------------------------
Public Sub LoadTableMapShapesAttributes(ByRef gpcTbl As gpcTable)

    On Error GoTo ErrH:
    
    gpcTbl.FromSheet _
        Me.BackupSheet.Cells(ciGENERALBACKUP1STROW, ceRNG_BACKUP_COL_MSHPATTRBTS_MAPSHAPEID), _
        True, True, _
        ceRNG_BACKUP_COL_MSHPATTRBTS_LINETRANSPARENCY - ceRNG_BACKUP_COL_MSHPATTRBTS_MAPSHAPEID + 1
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.LoadTableMapShapesAttributes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Clears the map shapes attributes backup block
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : mxDataShapes>ModifyDataShapesChartType
'-- Args          : none
'----------------------------------------------------------
Public Sub DeleteTableMapShapesAttributes()

    On Error GoTo ErrH:
    
Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    With Me.BackupSheet
        If .Cells(ciGENERALBACKUP1STROW + 1, ceRNG_BACKUP_COL_MSHPATTRBTS_MAPSHAPEID) = vbNullString Then
            .Range(.Cells(ciGENERALBACKUP1STROW, ceRNG_BACKUP_COL_MSHPATTRBTS_MAPSHAPEID), _
                  .Cells(ciGENERALBACKUP1STROW, ceRNG_BACKUP_COL_MSHPATTRBTS_LINETRANSPARENCY)).ClearContents
        Else
        '-- down the key column : the last column is empty on most rows, End(xlDown) would stop anywhere on it
           .Range(.Cells(ciGENERALBACKUP1STROW, ceRNG_BACKUP_COL_MSHPATTRBTS_MAPSHAPEID), _
                 .Cells(.Cells(ciGENERALBACKUP1STROW, ceRNG_BACKUP_COL_MSHPATTRBTS_MAPSHAPEID).End(xlDown).Row, _
                        ceRNG_BACKUP_COL_MSHPATTRBTS_LINETRANSPARENCY)).ClearContents
        End If
    End With
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.DeleteTableMapShapesAttributes", Err.Description, Erl

End Sub

'--------------------------
' Flags and settings procedures
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Writes the project flag labels on the backup sheet
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : mxMap>DrawMap
'-- Args          : none
'----------------------------------------------------------
Public Sub InitProjectFlagsLabelsOnSheet()

    On Error GoTo ErrH:

Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    With Me.BackupSheet
        .Cells(ceRNG_BACKUP_ROW_PROJECT_UFDATA_SAVED, _
               ceRNG_BACKUP_COL_PROJECT_VARNAME).Value = "MapBackupSheet>UfDataChoiceSaved"
        .Cells(ceRNG_BACKUP_ROW_PROJECT_UFFORMAT_SAVED, _
               ceRNG_BACKUP_COL_PROJECT_VARNAME).Value = "MapBackupSheet>UfFormattingSaved"
        .Cells(ceRNG_BACKUP_ROW_PROJECT_MAPLANGUAGE, _
               ceRNG_BACKUP_COL_PROJECT_VARNAME).Value = "ActiveMap>Language"
        .Cells(ceRNG_BACKUP_ROW_PROJECT_PAPERSIZE, _
               ceRNG_BACKUP_COL_PROJECT_VARNAME).Value = "ActiveMap>MapLayout>PaperSize"
        .Cells(ceRNG_BACKUP_ROW_PROJECT_ORIENTATION, _
               ceRNG_BACKUP_COL_PROJECT_VARNAME).Value = "ActiveMap>MapLayout>Orientation"
        .Cells(ceRNG_BACKUP_ROW_PROJECT_LEGENDZONEPOSITION, _
               ceRNG_BACKUP_COL_PROJECT_VARNAME).Value = "ActiveMap>MapLayout>LegendZonePosition"
        .Cells(ceRNG_BACKUP_ROW_PROJECT_BACKGROUNDCHOICE, _
               ceRNG_BACKUP_COL_PROJECT_VARNAME).Value = "ActiveMap>BackgroundChoice"
        .Cells(ceRNG_BACKUP_ROW_PROJECT_INLANDWATERSDRAWN, _
               ceRNG_BACKUP_COL_PROJECT_VARNAME).Value = "ActiveMap>AreInlandWatersDrawn"
        .Cells(ceRNG_BACKUP_ROW_PROJECT_SOURCELANDSDRAWN, _
               ceRNG_BACKUP_COL_PROJECT_VARNAME).Value = "ActiveMap>AreSourceLandsDrawn"
        .Cells(ceRNG_BACKUP_ROW_PROJECT_SECTORLABELSDRAWN, _
               ceRNG_BACKUP_COL_PROJECT_VARNAME).Value = "ActiveMap>AreSectorLabelsDrawn"
        .Cells(ceRNG_BACKUP_ROW_PROJECT_GRPSTATIC, _
               ceRNG_BACKUP_COL_PROJECT_VARNAME).Value = "ActiveMap>AreGroupsStatic"
        .Cells(ceRNG_BACKUP_ROW_PROJECT_GRPLISTSHTNAME, _
               ceRNG_BACKUP_COL_PROJECT_VARNAME).Value = csBACKUP_MARKER
        .Cells(ceRNG_BACKUP_ROW_PROJECT_GRPSDEFINED, _
               ceRNG_BACKUP_COL_PROJECT_VARNAME).Value = "ActiveMap>AreGroupsDefined"
        .Cells(ceRNG_BACKUP_ROW_PROJECT_GEOCODINGSOURCE, _
               ceRNG_BACKUP_COL_PROJECT_VARNAME).Value = "ActiveMap>GObjectsCoordinatesSheetCodeName"
        .Cells(ceRNG_BACKUP_ROW_PROJECT_GEOCODEDOBJDRAWN, _
               ceRNG_BACKUP_COL_PROJECT_VARNAME).Value = "GeocodedShapes>AreGeocodedShapesDrawn"
        .Cells(ceRNG_BACKUP_ROW_PROJECT_MAPGROUPED, _
               ceRNG_BACKUP_COL_PROJECT_VARNAME) = "ActiveMap>Grouped"
        .Cells(ceRNG_BACKUP_ROW_PROJECT_SELECTPANEBEFORESHEETDEACTIVATE, _
               ceRNG_BACKUP_COL_PROJECT_VARNAME).Value = "SelectionPaneVisible"
    End With

'---- The guard row, now that the sheet carries a backup (Me>IsBackupEndangered)
    WriteBackupGuardRow
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.InitProjectFlagsLabelsOnSheet", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Persists the project flags (save counters, grouped state)
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : Me>SaveUfControlsTableUfDChoice, >SaveUfControlsTableUfFrmtng ; mxMap>DrawMap ;
'                   mxMapFormatter>GroupShapes, >UnGroupShapes ;
'                   mxSectorsGroups>FinishGroupsModification
'-- Args          : none
'----------------------------------------------------------
Public Sub SaveFlagsProjectFlags()
    
    On Error GoTo ErrH:
    
Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    With Me.BackupSheet
        .Cells(ceRNG_BACKUP_ROW_PROJECT_UFDATA_SAVED, _
               ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value = Me.UfDataChoiceSaved
        .Cells(ceRNG_BACKUP_ROW_PROJECT_UFFORMAT_SAVED, _
               ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value = Me.UfFormattingSaved

        SaveSettingsMapLanguage Me.ParentMap.Language
        
        SaveSettingsMapLayout
        
        .Cells(ceRNG_BACKUP_ROW_PROJECT_BACKGROUNDCHOICE, _
               ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value = Me.ParentMap.BackgroundChoice
        .Cells(ceRNG_BACKUP_ROW_PROJECT_INLANDWATERSDRAWN, _
               ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value = Me.ParentMap.AreInlandWatersDrawn
        .Cells(ceRNG_BACKUP_ROW_PROJECT_SOURCELANDSDRAWN, _
               ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value = Me.ParentMap.AreSourceLandsDrawn
        .Cells(ceRNG_BACKUP_ROW_PROJECT_SECTORLABELSDRAWN, _
               ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value = Me.ParentMap.AreSectorLabelsDrawn
        .Cells(ceRNG_BACKUP_ROW_PROJECT_GRPSTATIC, _
               ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value = Me.ParentMap.AreGroupsStatic
        .Cells(ceRNG_BACKUP_ROW_PROJECT_GRPLISTSHTNAME, _
               ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value = Me.ParentMap.GrpsLstSheetCodeName
        .Cells(ceRNG_BACKUP_ROW_PROJECT_GRPSDEFINED, _
               ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value = Me.ParentMap.AreGroupsDefined
        
        SaveFlagsGObjectsCoordinatesSheetCodeName
        
        SaveFlagsGObjectsDrawn
        
        SaveFlagsGrouped
               
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.SaveFlagsProjectFlags", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Persists the grouped flag alone
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : Me>SaveFlagsProjectFlags ; mxMaps>LoadMap
'-- Args          : none
'----------------------------------------------------------
Public Sub SaveFlagsGrouped()
    
    On Error GoTo ErrH:

Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    Me.BackupSheet.Cells(ceRNG_BACKUP_ROW_PROJECT_MAPGROUPED, _
                         ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value = Me.ParentMap.Grouped

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.SaveFlagsGrouped", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads the project flags back (save counters, grouped state)
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : mxMaps>LoadMap
'-- Args          : none
'----------------------------------------------------------
Public Sub LoadFlagsProjectFlags(ByRef mxMp As mxMap)
    
    On Error GoTo ErrH:
    
Dim sh As Worksheet

    Set sh = Me.BackupSheet

    
    Me.UfDataChoiceSaved = sh.Cells(ceRNG_BACKUP_ROW_PROJECT_UFDATA_SAVED, _
                                      ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value
    Me.UfFormattingSaved = sh.Cells(ceRNG_BACKUP_ROW_PROJECT_UFFORMAT_SAVED, _
                                      ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value

    With mxMp
    

'---- Loads map default language
    .Language = sh.Cells(ceRNG_BACKUP_ROW_PROJECT_MAPLANGUAGE, ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value
    
    LoadSettingsMapLayout
        
    '-- Val reads 0 on the empty cell of a map saved before the choice existed = legacy policy
    .BackgroundChoice = Val(CStr(sh.Cells(ceRNG_BACKUP_ROW_PROJECT_BACKGROUNDCHOICE, ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value))
    
    '-- maps saved before the flag existed : empty cell -> True (legacy drew everything)
    Dim vInlandWaters As Variant
    vInlandWaters = sh.Cells(ceRNG_BACKUP_ROW_PROJECT_INLANDWATERSDRAWN, ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value
    If Len(CStr(vInlandWaters)) = 0 Then vInlandWaters = True
    .AreInlandWatersDrawn = CBool(vInlandWaters)

    '-- same legacy reading : in a map saved before this flag existed, the lands follow the backdrop
    Dim vSourceLands As Variant
    vSourceLands = sh.Cells(ceRNG_BACKUP_ROW_PROJECT_SOURCELANDSDRAWN, ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value
    If Len(CStr(vSourceLands)) = 0 Then vSourceLands = True
    .AreSourceLandsDrawn = CBool(vSourceLands)
    
    '-- maps saved before the flag existed have an empty cell : they were all drawn with labels
    Dim vLabelsDrawn As Variant
    vLabelsDrawn = sh.Cells(ceRNG_BACKUP_ROW_PROJECT_SECTORLABELSDRAWN, ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value
    If Len(CStr(vLabelsDrawn)) = 0 Then vLabelsDrawn = True
    .AreSectorLabelsDrawn = CBool(vLabelsDrawn)
    
    .AreGroupsStatic = CBool(sh.Cells(ceRNG_BACKUP_ROW_PROJECT_GRPSTATIC, ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value)
    
    .GrpsLstSheetCodeName = sh.Cells(ceRNG_BACKUP_ROW_PROJECT_GRPLISTSHTNAME, ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value
    
    .AreGroupsDefined = CBool(sh.Cells(ceRNG_BACKUP_ROW_PROJECT_GRPSDEFINED, ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value)
   
    LoadFlagsGObjectsCoordinatesSheetCodeName mxMp
    
    LoadFlagsGObjectsDrawn mxMp
   
    .Grouped = sh.Cells(ceRNG_BACKUP_ROW_PROJECT_MAPGROUPED, _
                                   ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value
    
    ' Loads Map>DataSheetCodeName
    Dim avufDataChoiceCtrls  As Variant, i As Long
    If Me.UfDataChoiceSaved >= 1 Then
        avufDataChoiceCtrls = Me.LoadUfControlsTableUfDChoice.ToArray(True, True)
        For i = LBound(avufDataChoiceCtrls, 2) + 1 To UBound(avufDataChoiceCtrls, 2) 'N.B: +1 -> skips headers row
            If Me.MapIDsHandler.HasControlPrefix(avufDataChoiceCtrls(1, i), peCmbBox, peDSrcSht) Then
                .DataSheetCodeName = avufDataChoiceCtrls(ceRNG_BACKUP_COL_UFDATA_CBOXLISTITEM - ceRNG_BACKUP_COL_UFDATA_CTRLNAME + 1, i)
                Exit For
            End If
        Next i
    End If

    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.LoadFlagsProjectFlags", Err.Description, Erl

End Sub


'----------------------------------------------------------
'-- Purpose       : Persists the selection pane visibility state
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : mxMaps>NoteSelectionPaneState, >RememberAndHideSelectionPane
'-- Args          : bState = pane visibility to remember
'----------------------------------------------------------
Public Sub SaveFlagsSelectionPaneState(ByVal bState As Boolean)
    
    On Error GoTo ErrH:

Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    Me.BackupSheet.Cells(ceRNG_BACKUP_ROW_PROJECT_SELECTPANEBEFORESHEETDEACTIVATE, _
                            ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value = bState

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.SaveFlagsSelectionPaneState", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads the remembered selection pane visibility state
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : mxMaps>RestoreSelectionPane
'-- Args          : none
'-- Returns       : the remembered visibility
'----------------------------------------------------------
Public Function LoadFlagsSelectionPaneState() As Boolean
    
    On Error GoTo ErrH:

    LoadFlagsSelectionPaneState = _
        Me.BackupSheet.Cells(ceRNG_BACKUP_ROW_PROJECT_SELECTPANEBEFORESHEETDEACTIVATE, _
                            ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.LoadFlagsSelectionPaneState", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Persists the geocoding coordinates sheet codename
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : Me>SaveFlagsProjectFlags ; mxUfCtrlEventsHFormatting2>GObjSrc
'-- Args          : none
'----------------------------------------------------------
Public Sub SaveFlagsGObjectsCoordinatesSheetCodeName()
    
    On Error GoTo ErrH:

Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    With Me.BackupSheet
        .Cells(ceRNG_BACKUP_ROW_PROJECT_GEOCODINGSOURCE, _
                ceRNG_BACKUP_COL_PROJECT_VARNAME).Value = "GeocodedShapes>ObjectsCoordinatesSheetCodeName"
        .Cells(ceRNG_BACKUP_ROW_PROJECT_GEOCODINGSOURCE, _
                ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value = Me.ParentMap.GeocodedShapes.ObjectsCoordinatesSheetCodeName
    End With
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.SaveFlagsGObjectsCoordinatesSheetCodeName", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads the geocoding coordinates sheet codename back into the map
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : Me>LoadFlagsProjectFlags
'-- Args          : mxMp = the map being loaded
'----------------------------------------------------------
Public Sub LoadFlagsGObjectsCoordinatesSheetCodeName(ByRef mxMp As mxMap)
    
    On Error GoTo ErrH:

    mxMp.GeocodedShapes.ObjectsCoordinatesSheetCodeName = _
            Me.BackupSheet.Cells( _
            ceRNG_BACKUP_ROW_PROJECT_GEOCODINGSOURCE, ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.LoadFlagsGObjectsCoordinatesSheetCodeName", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Persists the geocoded-shapes-drawn flag
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : Me>SaveFlagsProjectFlags ; mxGeoCodedShapes>DeleteAllObjects, >DrawAllGCShapes
'-- Args          : none
'----------------------------------------------------------
Public Sub SaveFlagsGObjectsDrawn()
    
    On Error GoTo ErrH:

Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    With Me.BackupSheet
        .Cells(ceRNG_BACKUP_ROW_PROJECT_GEOCODEDOBJDRAWN, _
                ceRNG_BACKUP_COL_PROJECT_VARNAME).Value = "GeocodedShapes>AreGeocodedShapesDrawn"
        .Cells(ceRNG_BACKUP_ROW_PROJECT_GEOCODEDOBJDRAWN, _
                ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value = Me.ParentMap.GeocodedShapes.AreGeocodedShapesDrawn
    End With
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.SaveFlagsGObjectsDrawn", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads the geocoded-shapes-drawn flag back into the map
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : Me>LoadFlagsProjectFlags
'-- Args          : mxMp = the map being loaded
'----------------------------------------------------------
Public Sub LoadFlagsGObjectsDrawn(ByRef mxMp As mxMap)
    
    On Error GoTo ErrH:

    mxMp.GeocodedShapes.AreGeocodedShapesDrawn = _
            Me.BackupSheet.Cells( _
            ceRNG_BACKUP_ROW_PROJECT_GEOCODEDOBJDRAWN, ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.LoadFlagsGObjectsDrawn", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Persists the layout settings (paper size, orientation, legend zone)
'-- Prerequisites : Me>Parent>MapLayout is initialized
'-- Invoked       : Me>SaveFlagsProjectFlags ; mxMapLayout>SaveSettingsMapLayout
'-- Args          : none
'----------------------------------------------------------
Public Sub SaveSettingsMapLayout()

    On Error GoTo ErrH:
    
Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    With Me.BackupSheet

        'Me.PaperSize = Me.DefaultPaperSize > defined previously
        .Cells(ceRNG_BACKUP_ROW_PROJECT_PAPERSIZE, _
                ceRNG_BACKUP_COL_PROJECT_VARNAME).Value = "ActiveMap>MapLayout>PaperSize"
        .Cells(ceRNG_BACKUP_ROW_PROJECT_PAPERSIZE, _
                ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value = Me.ParentMap.MapLayout.PaperSize
        
        'Me.Orientation = Me.DefaultOrientation > defined previously
        .Cells(ceRNG_BACKUP_ROW_PROJECT_ORIENTATION, _
                ceRNG_BACKUP_COL_PROJECT_VARNAME).Value = "ActiveMap>MapLayout>Orientation"
        .Cells(ceRNG_BACKUP_ROW_PROJECT_ORIENTATION, _
                ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value = Me.ParentMap.MapLayout.Orientation
 
        'Legend zone position
        .Cells(ceRNG_BACKUP_ROW_PROJECT_LEGENDZONEPOSITION, _
                ceRNG_BACKUP_COL_PROJECT_VARNAME).Value = "ActiveMap>MapLayout>LegendZonePosition"
        .Cells(ceRNG_BACKUP_ROW_PROJECT_LEGENDZONEPOSITION, _
                ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value = Me.ParentMap.MapLayout.LegendZonePosition
                               
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.SaveSettingsMapLayout", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads the layout settings back into MapLayout (defaults re-read from
'                   the map source settings first)
'-- Prerequisites : Me>Parent>MapSourceSheet is bound
'-- Invoked       : Me>LoadFlagsProjectFlags
'-- Args          : none
'----------------------------------------------------------
Public Sub LoadSettingsMapLayout()

    On Error GoTo ErrH:
    
Dim sh As Worksheet

    Set sh = Me.BackupSheet
    
    With Me.Parent
        
        If Not .MapSourceSheet.SourceSheetName = "" Then
        .MapLayout.DefaultPaperSize = .MapSourceSheet.GetSettingsDefaultPaperFormat
        .MapLayout.DefaultOrientation = .MapSourceSheet.GetSettingsDefaultOrientation
        End If
        
        .MapLayout.PaperSize = sh.Cells(ceRNG_BACKUP_ROW_PROJECT_PAPERSIZE, ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value
        .MapLayout.Orientation = sh.Cells(ceRNG_BACKUP_ROW_PROJECT_ORIENTATION, ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value

        .MapLayout.LegendZonePosition = sh.Cells(ceRNG_BACKUP_ROW_PROJECT_LEGENDZONEPOSITION, ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value

    End With
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.LoadSettingsMapLayout", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Persists the map language alone (hot language switch from the ribbon,
'                   without a full settings save)
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : Me>SaveFlagsProjectFlags ; mmodCustomRibbon>RCbMapLanguage
'-- Args          : sLang = the LCID string to remember
'----------------------------------------------------------
Public Sub SaveSettingsMapLanguage(ByVal sLang As String)
    
    On Error GoTo ErrH:

Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    With Me.BackupSheet
        .Cells(ceRNG_BACKUP_ROW_PROJECT_MAPLANGUAGE, ceRNG_BACKUP_COL_PROJECT_VARNAME).Value = "ActiveMap>Language"
        .Cells(ceRNG_BACKUP_ROW_PROJECT_MAPLANGUAGE, ceRNG_BACKUP_COL_PROJECT_VARVALUE).Value = sLang
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.SaveSettingsMapLanguage", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Persists the general map settings at map drawing (source codename, label,
'                   language, IDs length, groups, projection, geocoding bounds, add-in version)
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : mxMap>SaveSettingsMapSourceSettings
'-- Args          : mxMp = the map whose settings are saved
'----------------------------------------------------------
Public Sub SaveSettingsMapSourceSettings(ByRef mxMp As mxMap)

    On Error GoTo ErrH:
    
Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    With Me.BackupSheet
    
        ' mxMp>SourceSheetCodeName > defined previously
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_MAPSRCSHCODENAME, _
                ceRNG_BACKUP_COL_MAPSETUP_VARNAME).Value = "ActiveMap>SourceSheetCodeName"
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_MAPSRCSHCODENAME, _
                ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value = mxMp.SourceSheetCodeName

        '-- the two other legs of the identity : which library, and where it was
        Dim oSrcLib As Workbook
        On Error Resume Next
        Set oSrcLib = mxMp.MapSourceSheet.SourceSheet.Parent
        On Error GoTo ErrH:

        .Cells(ceRNG_BACKUP_ROW_MPSETUP_MAPSRCLIBUID, _
                ceRNG_BACKUP_COL_MAPSETUP_VARNAME).Value = "ActiveMap>SourceLibraryUID"
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_MAPSRCLIBUID, _
                ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value = mxMp.MapSourceSheet.SourceLibraryUID

        .Cells(ceRNG_BACKUP_ROW_MPSETUP_MAPSRCLIBFOLDER, _
                ceRNG_BACKUP_COL_MAPSETUP_VARNAME).Value = "ActiveMap>SourceLibraryFolder"
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_MAPSRCLIBFOLDER, _
                ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value = _
                IIf(oSrcLib Is Nothing, vbNullString, oSrcLib.Path & Application.PathSeparator)

        .Cells(ceRNG_BACKUP_ROW_MPSETUP_MAPSRCLIBFILE, _
                ceRNG_BACKUP_COL_MAPSETUP_VARNAME).Value = "ActiveMap>SourceLibraryFile"
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_MAPSRCLIBFILE, _
                ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value = _
                IIf(oSrcLib Is Nothing, vbNullString, oSrcLib.Name)

        '-- the witness follows what was just written, or a map freshly drawn would report
        '   itself stale : the witness is only ever filled by LoadSettingsMapSourceSettings, and a
        '   new map never goes through a load
        mxMp.SetStoredSourceIdentity mxMp.MapSourceSheet.SourceLibraryUID, _
                IIf(oSrcLib Is Nothing, vbNullString, oSrcLib.Path & Application.PathSeparator), _
                IIf(oSrcLib Is Nothing, vbNullString, oSrcLib.Name)

        'mxMp>Label = mxMp>DefaultLabel > defined previously
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_GLOBALNAME, _
                ceRNG_BACKUP_COL_MAPSETUP_VARNAME).Value = "ActiveMap>Label"
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_GLOBALNAME, _
                ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value = mxMp.Label
        
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_PADDEDIDLENGTH, _
                ceRNG_BACKUP_COL_MAPSETUP_VARNAME).Value = "ActiveMap>MapSourceSheet>PaddedIDLength"
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_PADDEDIDLENGTH, _
                ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value = mxMp.MapSourceSheet.PaddedIDLength
                
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_PROJECTIONTYPE, _
                ceRNG_BACKUP_COL_MAPSETUP_VARNAME).Value = "ActiveMap>ProjectionType"
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_PROJECTIONTYPE, _
                ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value = mxMp.ProjectionType
        
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_PROJECTIONCODE, _
                ceRNG_BACKUP_COL_MAPSETUP_VARNAME).Value = "ActiveMap>ProjectionCode"
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_PROJECTIONCODE, _
                ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value = mxMp.ProjectionCode
        
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_GEOCODINGAVAILABLE, _
                ceRNG_BACKUP_COL_MAPSETUP_VARNAME).Value = "ActiveMap>IsGeocodingAvailable"
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_GEOCODINGAVAILABLE, _
                ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value = mxMp.IsGeocodingAvailable

        .Cells(ceRNG_BACKUP_ROW_MPSETUP_GEOCODINGNORTH, _
                ceRNG_BACKUP_COL_MAPSETUP_VARNAME).Value = "ActiveMap>NorthLatitude"
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_GEOCODINGNORTH, _
                ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value = mxMp.NorthLatitude

        .Cells(ceRNG_BACKUP_ROW_MPSETUP_GEOCODINGSOUTH, _
                ceRNG_BACKUP_COL_MAPSETUP_VARNAME).Value = "ActiveMap>SouthLatitude"
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_GEOCODINGSOUTH, _
                ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value = mxMp.SouthLatitude

        .Cells(ceRNG_BACKUP_ROW_MPSETUP_GEOCODINGWEST, _
                ceRNG_BACKUP_COL_MAPSETUP_VARNAME).Value = "ActiveMap>WestLongitude"
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_GEOCODINGWEST, _
                ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value = mxMp.WestLongitude

        .Cells(ceRNG_BACKUP_ROW_MPSETUP_GEOCODINGEAST, _
                ceRNG_BACKUP_COL_MAPSETUP_VARNAME).Value = "ActiveMap>EastLongitude"
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_GEOCODINGEAST, _
                ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value = mxMp.EastLongitude

        SaveSettingsProjectionInfo mxMp

        .Cells(ceRNG_BACKUP_ROW_MPSETUP_TRANSLATIONSHTCODE, _
                ceRNG_BACKUP_COL_MAPSETUP_VARNAME).Value = "ActiveMap>TranslationSheetCodeName"
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_TRANSLATIONSHTCODE, _
                ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value = mxMp.TranslationSheetCodeName
        
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_SOURCECREDIT, _
                ceRNG_BACKUP_COL_MAPSETUP_VARNAME).Value = "ActiveMap>SourceCredit"
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_SOURCECREDIT, _
                ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value = mxMp.SourceCredit
        
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_LICENCE, _
                ceRNG_BACKUP_COL_MAPSETUP_VARNAME).Value = "ActiveMap>Licence"
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_LICENCE, _
                ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value = mxMp.Licence
        
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_ATTRIBUTION, _
                ceRNG_BACKUP_COL_MAPSETUP_VARNAME).Value = "ActiveMap>Attribution"
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_ATTRIBUTION, _
                ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value = mxMp.Attribution
        
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_SRCLASTMOD, _
                ceRNG_BACKUP_COL_MAPSETUP_VARNAME).Value = "ActiveMap>SourceLastModified"
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_SRCLASTMOD, _
                ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).NumberFormat = "@"
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_SRCLASTMOD, _
                ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value = mxMp.SourceLastModified

        .Cells(ceRNG_BACKUP_ROW_MPSETUP_MAPADDINGDATE, _
                ceRNG_BACKUP_COL_MAPSETUP_VARNAME).Value = "ActiveMap>MapAddInAddingDate"
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_MAPADDINGDATE, _
                ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).NumberFormat = "@"
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_MAPADDINGDATE, _
                ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value = mxMp.AddingDate

        .Cells(ceRNG_BACKUP_ROW_MPSETUP_LASTMODIFIED, _
                ceRNG_BACKUP_COL_MAPSETUP_VARNAME).Value = "ActiveMap>LastModified"
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_LASTMODIFIED, _
                ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).NumberFormat = "@"
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_LASTMODIFIED, _
                ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value = mxMp.LastModified
        
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_DESCRIPTION, _
                ceRNG_BACKUP_COL_MAPSETUP_VARNAME).Value = "ActiveMap>Description"
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_DESCRIPTION, _
                ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value = mxMp.Description
                
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_ADDINVERSION, _
                ceRNG_BACKUP_COL_MAPSETUP_VARNAME).Value = "ActiveMap>AddInVersion"
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_ADDINVERSION, _
                ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).NumberFormat = "@"
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_ADDINVERSION, _
                ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value = mxMp.AddInVersion
                
    End With
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.SaveSettingsMapSourceSettings", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Persists the projection info alone
'-- Prerequisites : Me>BackupSheet resolves
'-- Invoked       : Me>SaveSettingsMapSourceSettings ; mxMap>DrawMap
'-- Args          : mxMp = the map whose projection info is saved
'----------------------------------------------------------
Public Sub SaveSettingsProjectionInfo(ByRef mxMp As mxMap)

    On Error GoTo ErrH:

Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    With Me.BackupSheet
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_PROJECTIONINFO, _
                ceRNG_BACKUP_COL_MAPSETUP_VARNAME).Value = "ActiveMap>ProjectionInfo"
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_PROJECTIONINFO, _
                ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value = mxMp.ProjectionInfo
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.SaveSettingsProjectionInfo", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads the general map settings back into the map, rebinding its source
'                   and data sheet objects on the way
'-- Prerequisites : Me>BackupSheet resolves ; the source sheet still exists in the add-in
'-- Invoked       : mxMap>LoadSettingsMapSourceSettings ; mxMaps>LoadMap
'-- Args          : mxMp = the map being loaded
'----------------------------------------------------------
Public Sub LoadSettingsMapSourceSettings(ByRef mxMp As mxMap)

    On Error GoTo ErrH:
    
Dim sh                   As Worksheet, oSrcSh  As Worksheet
Dim sLibUID              As String, sLibFolder As String, sLibFile As String
    
    Set sh = Me.BackupSheet
        
    'N.B : MapSourceSheet and MapDataSheet are not rebuilt here
    '      mxMap>Class_Initialize already constructed and wired them
    
'---- Loads the source identity : codename, library UID, and where that library was
    

    mxMp.SourceSheetCodeName = sh.Cells(ceRNG_BACKUP_ROW_MPSETUP_MAPSRCSHCODENAME, ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value
    sLibUID = CStr(sh.Cells(ceRNG_BACKUP_ROW_MPSETUP_MAPSRCLIBUID, ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value)
    sLibFolder = CStr(sh.Cells(ceRNG_BACKUP_ROW_MPSETUP_MAPSRCLIBFOLDER, ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value)
    sLibFile = CStr(sh.Cells(ceRNG_BACKUP_ROW_MPSETUP_MAPSRCLIBFILE, ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value)
    'Remembered, not acted upon : comparing belongs to the caller, writing to SaveSourceIdentity. A load reads and rebinds
    mxMp.SetStoredSourceIdentity sLibUID, sLibFolder, sLibFile

'---- Loads default map settings
    With mxMp.MapSourceSheet
        .SourceLibraryUID = sLibUID
        .SourceSheetCodeName = mxMp.SourceSheetCodeName

        '-- resolution is tolerant throughout : the source may be gone (deleted, library
        '   missing) and a map remains perfectly displayable without it.
        '   SheetByFullKey is tried first because it alone can use the stored folder and file,
        '   the precise leg the wrapper's own cascade knows nothing about.
        Set oSrcSh = ThisWorkbook.Maps.MapsLibraries.SheetByFullKey(sLibUID, sLibFolder, sLibFile, mxMp.SourceSheetCodeName)
        If oSrcSh Is Nothing Then Set oSrcSh = .SourceSheet

        '-- rebinding the model on the sheet actually found is this procedure's job, and
        '   SetSourceSheetIdentity derives the three legs from that sheet so they cannot diverge.
        '   Nothing is written back to the backup : the stored identity keeps describing the
        '   map as it was drawn, and mxMaps>NotifyStaleSourceIdentity offers to refresh it
        If Not oSrcSh Is Nothing Then .SetSourceSheetIdentity oSrcSh

        If Len(.SourceSheetName) > 0 Then
            .LoadMapSourceSettingsArray
            mxMp.DefaultLabel = .GetSettingsMapLabel
            mxMp.DefaultLanguage = .GetSettingsMapLanguage
            mxMp.DefaultAreGroupsStatic = .GetSettingsGroupsAreStatic
        End If
    
    End With
    
    With mxMp

'---- Loads map settings
    .Label = sh.Cells(ceRNG_BACKUP_ROW_MPSETUP_GLOBALNAME, ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value
    
'---- Initializes IDs lengths
    .MapSourceSheet.PaddedIDLength = sh.Cells(ceRNG_BACKUP_ROW_MPSETUP_PADDEDIDLENGTH, ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value
    .MapIDsHandler.DefineIDLengths .MapSourceSheet.PaddedIDLength

    End With

'---- Load map geocoding settings
    With sh
        mxMp.ProjectionCode = _
            .Cells(ceRNG_BACKUP_ROW_MPSETUP_PROJECTIONCODE, ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value
        mxMp.IsGeocodingAvailable = _
            .Cells(ceRNG_BACKUP_ROW_MPSETUP_GEOCODINGAVAILABLE, ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value
        mxMp.NorthLatitude = _
            .Cells(ceRNG_BACKUP_ROW_MPSETUP_GEOCODINGNORTH, ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value
        mxMp.SouthLatitude = _
            .Cells(ceRNG_BACKUP_ROW_MPSETUP_GEOCODINGSOUTH, ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value
        mxMp.WestLongitude = _
            .Cells(ceRNG_BACKUP_ROW_MPSETUP_GEOCODINGWEST, ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value
        mxMp.EastLongitude = _
            .Cells(ceRNG_BACKUP_ROW_MPSETUP_GEOCODINGEAST, ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value
        mxMp.ProjectionType = _
            .Cells(ceRNG_BACKUP_ROW_MPSETUP_PROJECTIONTYPE, ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value
        mxMp.ProjectionInfo = _
            .Cells(ceRNG_BACKUP_ROW_MPSETUP_PROJECTIONINFO, ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value

        mxMp.TranslationSheetCodeName = _
            .Cells(ceRNG_BACKUP_ROW_MPSETUP_TRANSLATIONSHTCODE, ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value
        
        mxMp.SourceCredit = _
            .Cells(ceRNG_BACKUP_ROW_MPSETUP_SOURCECREDIT, ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value
        mxMp.Licence = _
            .Cells(ceRNG_BACKUP_ROW_MPSETUP_LICENCE, ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value
        mxMp.Attribution = _
            .Cells(ceRNG_BACKUP_ROW_MPSETUP_ATTRIBUTION, ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value
        
        mxMp.SourceLastModified = fmodRangesFunctions.CellValueAsText( _
            .Cells(ceRNG_BACKUP_ROW_MPSETUP_SRCLASTMOD, ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value)
        mxMp.AddingDate = fmodRangesFunctions.CellValueAsText( _
            .Cells(ceRNG_BACKUP_ROW_MPSETUP_MAPADDINGDATE, ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value)
        mxMp.LastModified = fmodRangesFunctions.CellValueAsText( _
            .Cells(ceRNG_BACKUP_ROW_MPSETUP_LASTMODIFIED, ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value)
        
        mxMp.Description = _
            .Cells(ceRNG_BACKUP_ROW_MPSETUP_DESCRIPTION, ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value
        
        mxMp.AddInVersion = _
            .Cells(ceRNG_BACKUP_ROW_MPSETUP_ADDINVERSION, ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value

    End With


    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.LoadSettingsMapSourceSettings", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Writes the three legs of the source identity back to the backup, from the
'                   live resolution
'-- Prerequisites : the map is loaded and its source resolves
'-- Invoked       : mxMaps>NotifyStaleSourceIdentity
'-- Args          : mxMp - the map whose identity is refreshed
'-- N.B           : the only place this identity is written outside SaveSettingsMapSourceSettings,
'                   and it is called on an explicit user decision - never as a side effect of
'                   loading a map
'----------------------------------------------------------
Public Sub SaveSourceIdentity(ByRef mxMp As mxMap)

    On Error GoTo ErrH:

Dim oSrcLib As Workbook
Dim sFolder As String, sFile As String
Dim oEventsOff  As gpcEventsSuspension

    Set oEventsOff = New gpcEventsSuspension     'events off until the procedure ends : the backup guard watches the user only (Me>IsBackupEndangered)

    On Error Resume Next
    Set oSrcLib = mxMp.MapSourceSheet.SourceSheet.Parent
    Err.Clear: On Error GoTo ErrH:
    If oSrcLib Is Nothing Then Exit Sub

    sFolder = oSrcLib.Path & Application.PathSeparator
    sFile = oSrcLib.Name

    With Me.BackupSheet
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_MAPSRCLIBUID, ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value = _
            mxMp.MapSourceSheet.SourceLibraryUID
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_MAPSRCLIBFOLDER, ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value = sFolder
        .Cells(ceRNG_BACKUP_ROW_MPSETUP_MAPSRCLIBFILE, ceRNG_BACKUP_COL_MAPSETUP_VARVALUE).Value = sFile
    End With

    '-- the witness follows, or the map would report itself stale again on the next check
    mxMp.SetStoredSourceIdentity mxMp.MapSourceSheet.SourceLibraryUID, sFolder, sFile

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapBackupSheet.SaveSourceIdentity", Err.Description, Erl

End Sub




