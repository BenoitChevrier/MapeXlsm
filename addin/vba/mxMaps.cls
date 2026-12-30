VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMaps"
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
' Class name    :   mxMaps
' Hierarchy     :   ThisWorkbook > mxMaps
' Purpose       :   Top level MapeXlsm class ; handles a collection of mxMap objects
' Depends on    :   mxMap, mxMapsSheets, mxMapsLocalizer, mxMapsTranslationAuthoring, mxMapsChartTypes, mxMapsPaperFormats,
'                   mxMapsDisplayUtils, mxMapsNumbersUtils, mxMapsGroupsListSheet, mxMapsLicence, mxMapsInstallation, mxMapsSvgPaths,
'                   mxMapSourceSheet, ufProgressBar
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Private Enum ceFCT_ALLUFS_SWTCHMDS                                                     : what a window becomes when the user leaves the sheet
' Public  Enum peOBJ_MTYPES_DSHPTYPS                                                    : Map DataShapeType objects
' Public  Enum peOBJ_MTYPES_BGSMODES                                                    : Map draw-time background modes
' Public  Enum peOBJ_MTYPES_BGSTYPES                                                    : Map BackgroundShape objects types
' Public  Enum peOBJ_MTYPES_BGSGEOMS                                                    : Map BackgroundShape geometries
' Public  Enum peOBJ_MTYPES_LGDTYPES                                                    : Map LegendShape objects types
' Public  Enum peOBJ_MTYPES_LBLTYPES                                                    : Map Labels types (sector label or standalone value)
' Public  Enum peFCT_UFFRMT_LBLSETGS                                                    : Map Labels settings
' Public  Enum peFCT_MAPSHT_ACTTYPES                                                    : Map pending actions types
'--------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' Count                                 Long                                Read-Only   : maps count
' NewEnum                               IUnknown                            Read-Only   : enumerator for For Each (hidden member)
' Item                                  mxMap                               Read-Only   : by index or sheet codename (default member)
' Parent                                Workbook                            Read-Write  : the owning workbook (ThisWorkbook)
'
' ActiveMap                             mxMap                               Read-Write  : the currently active map (or Nothing)
' IsSheetSwitchByCodeHoldActive         Boolean                             Read-Only   : True while a sheet-switch-by-code hold is alive
' PreviousSheetName                     String                              Read-Write  : sheet name before the last activation
' PreviousSheetCodeName                 String                              Read-Write  : sheet codename before the last activation
' OperationSheet                        Worksheet                           Read-Write  : sheet the running long operation belongs to (Nothing = none)
'
' MapSheetToAddType                     Integer                             Read-Write  : type of the next sheet to add (event-driven naming)
' MapDrawingInProgress                  Boolean                             Read-Write  : a map-drawing window is open
' MapDrawingCanceled                    Boolean                             Read-Write  : the map-drawing wizard was canceled
' IsOperationRunning                    Boolean                             Read-Only   : True while a long operation is running
' OperationCancelRequested              Boolean                             Read-Write  : the user asked to interrupt the running operation
'
' MapSourcePendingAction                peFCT_MAPSHT_ACTTYPES               Read-Write  : pending map-source action (add / activate / modify)
' SourceSheetForNewMap                  mxMapSourceSheet                    Read-Write  : scratch source wrapper for the new-map wizard
' TestingMap                            mxMap                               Read-Write  : scratch map for source authoring (test-draw)
'
' BeingModifiedMapSrcKey                String                              Read-Write  : full key (MakeMapSourceKey) of the source being modified
'
' MatrixBeingEditedCodeName             String                              Read-Write  : codename of the matrix being edited ; "" while a new matrix is drafted
' MatrixBeingEditedCopyCodeName         String                              Read-Write  : codename of the draft (editing copy or new draft), in its own workbook
' MatrixBeingEditedCopyWorkbook         Workbook                            Read-Write  : the workbook the draft was placed in
' MatrixBeingEditedOwnerCodeName        String                              Read-Write  : owner of a new matrix being drafted ; "" when editing an existing one
' MatrixBeingEditedIsNew                Boolean                             Read-Write  : True if edited translation matrix is new
' MatrixBeingEditedWorkbook             Workbook                            Read-Write  : the owner's workbook (library) : where the matrix lives, or will be created
'
' PreArmedGroupsListCodeName            String                              Read-Write  : groups list pre-armed by the catalogue for the wizard
' PreArmedGroupID                       String                              Read-Write  : group pre-armed by the catalogue for the wizard
'
' MapsGroupsListSheet                   mxMapsGroupsListSheet               Read-Write  : the groups-list sheet service
' MapsMaxGroupsCountForModifctn         Integer                             Read-Only   : max groups count for modification
' MapsMaxSectorsCountForGroupAssignment Integer                             Read-Only   : max top-level sectors count for the assignment form
' GroupedMapID                          String                              Read-Only   : default map group ID
'
' DefaultNumberFormat                   String                              Read-Only   : default number format
'
' BackgroundGroupID                     String                              Read-Only   : background group ID prefix
' LegendGroupID                         String                              Read-Only   : legend group ID prefix
'
' MapsChartTypes                        mxMapsChartTypes                    Read-Only   : the chart-types registry service
' MapsLocalizer                         mxMapsLocalizer                     Read-Write  : the i18n service
' MapsTranslationAuthoring              mxMapsTranslationAuthoring          Read-Write  : the maps translation authoring service
' MapsTaxonomySheet                     mxMapsTaxonomySheet                 Read-Write  : the maps taxonomy service
' MapsCodeSpacesSheet                   mxMapsCodeSpacesSheet               Read-Write  : the reference data service
' MapsCodeListsSheet                    mxMapsCodeListsSheet                Read-Write  : the code lists service
'
' MapsSheets                            mxMapsSheets                        Read-Write  : the sheet identity / lifecycle service
' MapsPaperFormats                      mxMapsPaperFormats                  Read-Only   : the paper-formats registry service
' MapsProjections                       mxMapsProjections                   Read-Write  : projections service
' MapsSvgImport                         mxMapsSvgImport                     Read-Write  : svg import service
' MapsSvgPaths                          mxMapsSvgPaths                      Read-Only   : the sources' paths service (merge, tokens, interpretation)
' MapsDisplayUtils                      mxMapsDisplayUtils                  Read-Write  : screen / DPI utilities service
' MapsNumbersUtils                      mxMapsNumbersUtils                  Read-Write  : number-formatting utilities service
' MapsLibraries                         mxMapsLibraries                     Read-Write  : the map libraries (product, user)
' MapsSourcesSearch                     mxMapsSourcesSearch                 Read-Write  : the catalogue search index and its filter
' MapsTaxonomyCoverage                  mxMapsTaxonomyCoverage              Read-Write  : which sources serve a taxonomy node
' MapsLicence                           mxMapsLicence                       Read-Only   : the licence regime service - the seam, nothing else reads the licence
' MapsInstallation                      mxMapsInstallation                  Read-Only   : the installation service - is the install sound, and what to tell the user
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
'
' === Collection handling ===
' Public  AddMap                        (ByVal sMapSheetCodeName As String) As mxMap    : adds a map, keyed by sheet codename
' Public  MapForSheet                   (ByRef sh As Worksheet) As mxMap                : the loaded map of a sheet (Nothing if none)
' Public  RemoveMap                     (ByVal mxMapToRemove As mxMap)                  : removes a map, detaching it and its shapes watch
' Public  RemoveOrphanMaps              ()                                              : removes every map whose sheet died
' Public  RemoveAllWorkBookMaps         (ByRef oWorkBook As Workbook)                   : removes all maps of a given workbook
' Public  Clear                         ()                                              : empties the collection
' Public  ShutDown                      ()                                              : end-of-session teardown : libraries, then the model
'
' === Loading ===
' Public  LoadMap                       (ByRef sh As Worksheet) As mxMap                : loads / returns the map on a sheet
' Private NotifyStaleSourceIdentity     (ByRef mxMp As mxMap)                           : warns of a stale stored source identity, offers to refresh it
'
' === Sources & new-map wizard ===
' Public  GetAvailableMapSources        (Optional ByVal bOnlyAvailableMaps As Boolean, _
'                                        Optional ByRef dctFilter As gpcDictionary)     : (label, key, library) array of the sources matching a filter
' Public  GetAvailableMapSourceGroups   (Optional ByVal sTaxonomyNodeID As String = vbNullString, _
'                                        Optional ByVal bOnlyAvailableMaps As Boolean = True, _
'                                        Optional ByRef dctFilter As gpcDictionary)     : the sources groups sitting on a taxonomy node
' Public  GetAvailableMapSourcesTaxonomyIDs _
'                                       (Optional ByVal bOnlyAvailableMaps As Boolean, _
'                                        Optional ByRef dctFilter As gpcDictionary, _
'                                        Optional ByVal bWithSourcesGroups As Boolean = True) _
'                                                                         As Collection : display node of each matching source, and of its couples on demand - feeds the tree counts
' Public  AddNewMapSheet                ()                                              : starts the new-map flow on the added blank sheet
' Public  AddNewMapSourceSheet          ()                                              : starts the add-map-source flow
' Public  ProcessMapSources             ()                                              : sources authoring : the objects form, then the step it chose
' Public  ProcessNewMap                 (ByRef oMapSheet As Worksheet)                  : runs the new-map wizard (choice + data)
' Public  SetActiveMap                  ()                                              : sets ActiveMap + starts shapes watching
' Public  UnSetActiveMap                (ByRef sh As Worksheet)                         : saves attributes + stops watching
' Public  LeaveActiveMap                ()                                              : UnSetActiveMap + no active map
' Public  GuardSheetSwitch              (Optional ByVal bWorkbookLevel As Boolean = False) _
'                                                                            As Boolean : the decision at a sheet / workbook change : code, operation, open windows
' Private GuardOperationInProgress      (Optional ByVal bWorkbookLevel As Boolean = False) _
'                                                                            As Boolean : keeps the user on the sheet of a running operation, or lets it be interrupted
' Public  CloseUFormsBeforeLeaving      () As Boolean                                   : warns, then closes the visible concerned windows ; False = the user stays
' Private VisibleConcernedUForms        () As Collection                                : the visible windows the leave of a sheet concerns
' Private UFormSwitchPolicy             (ByVal oForm As Object) As ceFCT_ALLUFS_SWTCHMDS : what a window becomes when the user leaves the sheet
' Public  BeginSheetSwitchByCodeHold    () As mxMapsSheetSwitchByCodeHold                   : takes a sheet-switch-by-code hold (released with its variable)
' Friend  EndSheetSwitchByCodeHold      ()                                              : lowers the count by one hold ; mxMapsSheetSwitchByCodeHold>Class_Terminate only
' Private CheckDataSheetAgainstMap      ()                                              : says the data sheet changed since the map read it, offers the update
'
' === Map sheets protection ===
' Public  ProtectOpenWorkbooks          ()                                              : protects the maps of every open workbook - the add-in is leaving, they stay
' Public  SetWorkbookMapsProtection     (ByRef oWorkbook As Workbook, _
'                                        ByVal bProtected As Boolean, _
'                                        Optional ByRef cNewlyProtected As Collection)   : protects / unprotects every map sheet of a workbook ; lists what it protected
'
' === Operation message form handling ===
' Public  ShowOperationMessage          (ByVal sMessage As String, _
'                                        Optional ByVal sCaption As String _
'                                           = vbNullString)                             : shows the wait window, or updates its message
' Public  CloseOperationMessage         ()                                              : closes the wait window (idempotent)
' Public  ProgressOpen                  (ByVal sTitle As String)                        : opens the run's single progress window (idempotent)
' Public  ProgressScope                 (ByVal dblFrom As Double, ByVal dblTo As Double, _
'                                        Optional ByVal sMessage As String)             : declares the segment the next step fills
' Public  ProgressLocal                 (ByVal dblLocal As Double, _
'                                        Optional ByVal sMessage As String, _
'                                        Optional ByVal bNewLine As Boolean) As Boolean : reports a step's own 0..1 ; True when it yielded
' Public  ProgressClose                 ()                                              : closes it (idempotent)
' Public  ProgressOwned                 () As Boolean                        Read-Only  : whether a caller already owns the window
'
' === Handles selection pane ===
' Public  SelectionPaneCommandBar       () As CommandBar                                : the pane bar, whatever this Excel calls it
' Public  IsSelectionPaneVisible        () As Boolean                                   : pane visibility
' Public  RememberAndHideSelectionPane  (ByVal sh As Object)                            : remembers the leaving sheet's state, then closes
' Public  RestoreSelectionPane          (ByVal sh As Object)                            : applies the entered sheet's remembered state
' Public  NoteSelectionPaneState        (ByVal sh As Object, ByVal bVisible As Boolean) : records a user-made state
' Public  SuspendSelectionPaneTracking / ResumeSelectionPaneTracking                    : brackets our own pane moves
' Private SelectionPaneKey              (ByVal sh As Object) As String                  : "<workbook>|<codename>"
'--------------------------------------

Option Explicit

'----- Class instance
Private ciMaps As Collection

'----- Class properties variables
Private cpParent                        As Workbook

Private cpActiveMap                     As mxMap

Private cpSheetSwitchOrigin             As Object       'the sheet the user is leaving : where the guard sends them back
Private cpPreviousSheetName             As String
Private cpPreviousSheetCodeName         As String
Private cpOperationSheet                As Worksheet

Private cpMapSheetToAddType             As Integer
Private cpMapDrawingCanceled            As Boolean
Private cpMapDrawingInProgress          As Boolean
Private cpMapSourcePendingAction        As peFCT_MAPSHT_ACTTYPES

Private cpMapsGroupsListSheet           As mxMapsGroupsListSheet
Private cpSourceSheetForNewMap          As mxMapSourceSheet
Private cpTestingMap                    As mxMap
Private cpBeingModifiedMapSrcKey        As String
Private cpMatrixBeingEditedCodeName     As String
Private cpMatrixBeingEditedCopyCodeName As String
Private cpMatrixBeingEditedIsNew        As Boolean
Private cpMatrixBeingEditedWorkbook     As Workbook
Private cpMatrixBeingEditedCopyWorkbook As Workbook
Private cpMatrixBeingEditedOwnerCodeName As String

Private cpPreArmedGroupsListCodeName    As String
Private cpPreArmedGroupID               As String

Private cpMapsChartTypes                As mxMapsChartTypes

Private cpMapsLocalizer                 As mxMapsLocalizer
Private cpMapsTranslationAuthoring      As mxMapsTranslationAuthoring

Private cpMapsTaxonomySheet             As mxMapsTaxonomySheet
Private cpMapsCodeSpacesSheet           As mxMapsCodeSpacesSheet
Private cpMapsCodeListsSheet            As mxMapsCodeListsSheet

Private cpMapsSheets                    As mxMapsSheets

Private cpMapsPaperFormats              As mxMapsPaperFormats

Private cpMapsProjections               As mxMapsProjections
Private cpMapsSvgImport                 As mxMapsSvgImport
Private cpMapsSvgPaths                  As mxMapsSvgPaths

Private cpMapsDisplayUtils              As mxMapsDisplayUtils
Private cpMapsNumbersUtils              As mxMapsNumbersUtils

Private cpMapsLibraries                 As mxMapsLibraries
Private cpMapsSourcesSearch             As mxMapsSourcesSearch
Private cpMapsTaxonomyCoverage          As mxMapsTaxonomyCoverage

Private cpMapsLicence                   As mxMapsLicence

Private cpMapsInstallation              As mxMapsInstallation

'----- Class variables
'-- Selection pane : volatile per-sheet memory, key "<workbook>|<codename>", session-lived.
'   Covers non-map sheets too, which the per-map K/L cell cannot. Map sheets are remembered
'   in both stores : here for the session, in the backup to survive the workbook closing
Private cdctSelectionPaneStates         As gpcDictionary
Private clSelectionPaneSuspendCount     As Long

Private cbOperationCancelRequested      As Boolean

'-- the one progress window an operation owns for its whole run
Private cbProgressOwned                 As Boolean
Private cdblProgressFrom                As Double
Private cdblProgressSpan                As Double
Private clProgressLastPercent           As Long
Private clSheetSwitchByCodeHoldCount    As Long

Private cdctDeclinedDataStates          As gpcDictionary    'by map (workbook|codename) : the data sheet state the user declined to update - not asked again

'----- Class constants
Private Const csPREFIX_SHAPEUID_BACKGROUNDGROUPID   As String = "BKGRNDSHPES" 'N.B: at least peIDS_SCTSHP_IDLNGTH_SOURCE_MAX - 2 characters : MakePaddedID keeps the first (pad width - 2)
Private Const csPREFIX_SHAPEUID_LEGENDGROUPID       As String = "LEGENDSHPES" 'N.B: at least peIDS_SCTSHP_IDLNGTH_SOURCE_MAX - 2 characters : MakePaddedID keeps the first (pad width - 2)

Private Const csOBJ_MPGROUPG_MAPGROUPDFLTID         As String = "Map"

'-- Number of group slots physically present in ufGroupsModification (4 pairs of controls in the .frx)
'   It is a capability of that editor, not a limit on groups : the model, the drawing, the
'   backup, the treeview and the coloring hold any number. Raising it = adding control pairs at
'   the designer and widening the form ; no code changes, the three sites read this constant
'   TOIMPROVE(feat.) : consider raising this max limit
Private Const ciOBJ_GROUPS_MAXCOUNTFORMODIFCTN      As Integer = 4
Private Const ciOBJ_SECTORS_MAXCOUNTFORGRPASSIGNMNT As Integer = 300

Private Const csOBJ_MPSHPTXT_DEFAULTNUMBERFORMAT    As String = "0"

'- What a window becomes when the user leaves the sheet (Me>UFormSwitchPolicy)
Private Enum ceFCT_ALLUFS_SWTCHMDS
    ceFCT_ALLUFS_SWTCHMD_CONCERNED = 1        'closed, after the warning ; the default
    ceFCT_ALLUFS_SWTCHMD_IGNORED              'stays open : documentation
    ceFCT_ALLUFS_SWTCHMD_OPERATION            'marks a running operation : GuardOperationInProgress decides
End Enum


'----------------------------------------------------------
' Public enumerations
'----------------------------------------------------------

'- Map DataShapeType objects

'  N.B: addding a new DataShapeType means modifying all those procedure :
'        mxMapsChartTypes>Class_Initialize
'        mxDataChart>AddSeriesToNewChart
'        mxDataChart>AddSeriesToModifiedChart
'        mxDataChart>ModifySeriesFormula
'        mxDataChart>SetChartDefaultFormatting
'        mxDataSeriesLabel>DefaultLabelFormatting
'        mxDataShapes>CreateNewDataShape
'        mxDataShapeTypes>GetMapShapeTypeFromXlShapeType
'        Public Enum peOBJ_MTYPES_DSHPTYPS
'       and, potentialy :
'        adding a new mxDataShape class implementer
'        modifying peOBJ_MTYPES_LGDTYPES
'        modifying mxLegendShapes:
'         >DrawLegend
'         >ComputeItemsForLegendType
'         >LegendTypeToMapExlType
'        adding mxLegendShapes.ComputeXXXItems

Public Enum peOBJ_MTYPES_DSHPTYPS
    peOBJ_MTYPES_DSHPTYP_TYPENOTSUPPORTED
    peOBJ_MTYPES_DSHPTYP_LABEL
    peOBJ_MTYPES_DSHPTYP_CCLCHART
    peOBJ_MTYPES_DSHPTYP_BARCHART
    peOBJ_MTYPES_DSHPTYP_PIECHART
    'peOBJ_MTYPES_DSHPTYP_LNECHART 'TOIMPROVE(feat.): add line charts
    'peOBJ_MTYPES_DSHPTYP_RDRCHART 'TOIMPROVE(feat.): add radar charts
    'etc.
End Enum

'- Map default-background composition modes
Public Enum peOBJ_MTYPES_BGSMODES
    peOBJ_MTYPES_BGSMODE_NONE = 1
    peOBJ_MTYPES_BGSMODE_OCEAN
    peOBJ_MTYPES_BGSMODE_FRAME
    peOBJ_MTYPES_BGSMODE_OCEANFRAME
    peOBJ_MTYPES_BGSMODE_SRCOCEAN           'water drawn from the source background lines
    peOBJ_MTYPES_BGSMODE_SRCOCEANFRAME      'source water + frame
End Enum

'- Map BackgroundShape objects types
Public Enum peOBJ_MTYPES_BGSTYPES
    peOBJ_MTYPES_BGSTYPE_FRAME = 1
    peOBJ_MTYPES_BGSTYPE_OCEAN
    peOBJ_MTYPES_BGSTYPE_LAKE
    peOBJ_MTYPES_BGSTYPE_RIVER
    peOBJ_MTYPES_BGSTYPE_LAND
    peOBJ_MTYPES_BGSTYPE_CREDITS 'Credits are considered a backgroundshape
End Enum

'- Map BackgroundShape geometries
Public Enum peOBJ_MTYPES_BGSGEOMS
    peOBJ_MTYPES_BGSFRAMEGEOM_RECTANGLE = 1     ' msoShapeRectangle (default)
    peOBJ_MTYPES_BGSFRAMEGEOM_ELLIPSE           ' msoShapeOval
End Enum

'- Map LegendShape objects types
Public Enum peOBJ_MTYPES_LGDTYPES
    peOBJ_MTYPES_LGDTYPE_CLASSBOUNDS = 1
    peOBJ_MTYPES_LGDTYPE_GRADUATED           ' bars, bubbles  (value-scale mini-chart)
    peOBJ_MTYPES_LGDTYPE_COMPOSITION         ' pie, doughnut  (parts mini-chart)
    peOBJ_MTYPES_LGDTYPE_SERIESKEY           ' line, radar    (series color/style key)
    peOBJ_MTYPES_LGDTYPE_DISTRIBUTION        ' box & whisker  (bespoke swatch)
    peOBJ_MTYPES_LGDTYPE_CATEGORICAL         ' autonomous labels
    peOBJ_MTYPES_LGDTYPE_GEOCODED
End Enum

'- Map Labels types
Public Enum peOBJ_MTYPES_LBLTYPES
    peOBJ_MTYPES_LBLTYPE_SECTOR
    peOBJ_MTYPES_LBLTYPE_STANDALONE
End Enum

'- Map Labels settings
Public Enum peFCT_UFFRMT_LBLSETGS
    peFCT_UFFRMT_LBLSETG_LONGLBL
    peFCT_UFFRMT_LBLSETG_SHORTLBL
    peFCT_UFFRMT_LBLSETG_LEVELLABEL
    peFCT_UFFRMT_LBLSETG_NUMERIC
End Enum

'- Map pending actions types
Public Enum peFCT_MAPSHT_ACTTYPES
    peFCT_MAPSHT_ACTTYPE_NONE
    peFCT_MAPSHT_ACTTYPE_SOURCESAUTHORING
    peFCT_MAPSHT_ACTTYPE_GROUPSLISTSAUTHORING
    peFCT_MAPSHT_ACTTYPE_ADDMAPSOURCE
    peFCT_MAPSHT_ACTTYPE_ADDMAP
    peFCT_MAPSHT_ACTTYPE_ADDGROUPSLIST
    peFCT_MAPSHT_ACTTYPE_ACTIVATEMAPSOURCE
    peFCT_MAPSHT_ACTTYPE_MODIFYMAPSOURCE
    peFCT_MAPSHT_ACTTYPE_MODIFYGROUPSLIST
    peFCT_MAPSHT_ACTTYPE_EDITTRANSMATRIX
    peFCT_MAPSHT_ACTTYPE_ADDTRANSMATRIX
End Enum


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get Count() As Long
    Count = ciMaps.Count
End Property

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
   Set NewEnum = ciMaps.[_NewEnum]
End Property

Public Property Get Item(ByVal vIndexOrInstanceUID As Variant) As mxMap
Attribute Item.VB_UserMemId = 0
   Set Item = ciMaps.Item(vIndexOrInstanceUID)
End Property

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(ByVal oParent As Workbook)
    If (cpParent Is Nothing) Or (oParent Is Nothing) Then Set cpParent = oParent
End Property

Public Property Get Parent() As Workbook
    Set Parent = cpParent
End Property

''''''''''''''
' ActiveMap
''''''''''''''
'N.B: the outgoing map's shape watcher must be unhooked here. Map <-> MapShapes <-> Watch
'     form a reference cycle, so a watcher left hooked keeps running its CommandBars diff
'     for the rest of the session. This is a safety net for the paths that null ActiveMap
'     directly : it does not replace UnSetActiveMap, which also saves the attributes table.
Public Property Set ActiveMap(ByVal mxActiveMap As mxMap)

    If Not cpActiveMap Is Nothing Then
        If Not cpActiveMap Is mxActiveMap Then
            If Not cpActiveMap.MapShapes Is Nothing Then
                If Not cpActiveMap.MapShapes.MapShapesEventsWatch Is Nothing Then _
                    cpActiveMap.MapShapes.MapShapesEventsWatch.StopWatching
            End If
        End If
    End If

    Set cpActiveMap = mxActiveMap

End Property

Public Property Get ActiveMap() As mxMap
    Set ActiveMap = cpActiveMap
End Property

''''''''''''''
' IsSheetSwitchByCodeHoldActive
''''''''''''''
'----------------------------------------------------------
'-- Purpose       : True while at least one mxMapsSheetSwitchByCodeHold is alive - which the events read as
'                   "the change of active sheet or workbook is the program's own"
'-- Prerequisites : none
'-- Invoked       : Me>GuardSheetSwitch - the sheet and workbook events read it there
'-- N.B           : it states what it measures, a hold, not what is concluded from it : the conclusion
'                   holds as long as the holders keep the invariant of mxMapsSheetSwitchByCodeHold
'----------------------------------------------------------
Public Property Get IsSheetSwitchByCodeHoldActive() As Boolean
    IsSheetSwitchByCodeHoldActive = (clSheetSwitchByCodeHoldCount > 0)
End Property

''''''''''''''
' SheetSwitchOrigin
''''''''''''''
'----------------------------------------------------------
'-- Purpose       : The sheet the user is leaving, noted by the deactivation events : where
'                   Me>GuardSheetSwitch sends him back if he stays
'-- Prerequisites : none
'-- Invoked       : (Set) mxAppEventsManager>coAppEvent_SheetDeactivate, >coAppEvent_WorkbookDeactivate ;
'                   (Get) -
'----------------------------------------------------------
Public Property Set SheetSwitchOrigin(ByVal oSheet As Object)
    Set cpSheetSwitchOrigin = oSheet
End Property

Public Property Get SheetSwitchOrigin() As Object
    Set SheetSwitchOrigin = cpSheetSwitchOrigin
End Property

''''''''''''''
' PreviousSheetName
''''''''''''''
Public Property Let PreviousSheetName(ByVal sPreviousSheetName As String)
    cpPreviousSheetName = sPreviousSheetName
End Property

Public Property Get PreviousSheetName() As String
    PreviousSheetName = cpPreviousSheetName
End Property

''''''''''''''
' PreviousSheetCodeName
''''''''''''''
Public Property Let PreviousSheetCodeName(ByVal sPreviousSheetCodeName As String)
    cpPreviousSheetCodeName = sPreviousSheetCodeName
End Property

Public Property Get PreviousSheetCodeName() As String
    PreviousSheetCodeName = cpPreviousSheetCodeName
End Property

''''''''''''''
' OperationSheet
''''''''''''''
Public Property Set OperationSheet(ByVal oOperationSheet As Worksheet)
    Set cpOperationSheet = oOperationSheet
    cbOperationCancelRequested = False 'a new operation starts uncancelled
End Property

Public Property Get OperationSheet() As Worksheet
    Set OperationSheet = cpOperationSheet
End Property

''''''''''''''
' MapSheetToAddType
''''''''''''''
Public Property Let MapSheetToAddType(ByVal iMapSheetToAddType As Integer)
    cpMapSheetToAddType = iMapSheetToAddType
End Property

Public Property Get MapSheetToAddType() As Integer
    MapSheetToAddType = cpMapSheetToAddType
End Property

''''''''''''''
' MapDrawingInProgress
''''''''''''''
Public Property Let MapDrawingInProgress(ByVal bMapDrawingInProgress As Boolean)
    cpMapDrawingInProgress = bMapDrawingInProgress
End Property

Public Property Get MapDrawingInProgress() As Boolean
    MapDrawingInProgress = cpMapDrawingInProgress
End Property

''''''''''''''
' MapDrawingCanceled
''''''''''''''
Public Property Let MapDrawingCanceled(ByVal bMapDrawingCanceled As Boolean)
    cpMapDrawingCanceled = bMapDrawingCanceled
End Property

Public Property Get MapDrawingCanceled() As Boolean
    MapDrawingCanceled = cpMapDrawingCanceled
End Property

''''''''''''''
' IsOperationRunning
''''''''''''''
Public Property Get IsOperationRunning() As Boolean
    IsOperationRunning = Not cpOperationSheet Is Nothing
End Property

''''''''''''''
' OperationCancelRequested
''''''''''''''
Public Property Let OperationCancelRequested(ByVal bOperationCancelRequested As Boolean)
    cbOperationCancelRequested = bOperationCancelRequested
End Property

Public Property Get OperationCancelRequested() As Boolean
    OperationCancelRequested = cbOperationCancelRequested
End Property

''''''''''''''
' MapSourcePendingAction
''''''''''''''
Public Property Let MapSourcePendingAction(ByVal emxMapSourcePendingAction As peFCT_MAPSHT_ACTTYPES)
    cpMapSourcePendingAction = emxMapSourcePendingAction
End Property

Public Property Get MapSourcePendingAction() As peFCT_MAPSHT_ACTTYPES
    MapSourcePendingAction = cpMapSourcePendingAction
End Property

''''''''''''''
' SourceSheetForNewMap
''''''''''''''
Public Property Set SourceSheetForNewMap(ByVal mxSourceSheetForNewMap As mxMapSourceSheet)
    Set cpSourceSheetForNewMap = mxSourceSheetForNewMap
End Property

Public Property Get SourceSheetForNewMap() As mxMapSourceSheet
    Set SourceSheetForNewMap = cpSourceSheetForNewMap
End Property

''''''''''''''
'TestingMap
''''''''''''''
Public Property Set TestingMap(ByVal mxTestingMap As mxMap)
    If Not cpTestingMap Is Nothing Then
        If Not cpTestingMap Is mxTestingMap Then cpTestingMap.ReleaseMap
    End If
    Set cpTestingMap = mxTestingMap
    If Not cpTestingMap Is Nothing Then
        Set cpTestingMap.Parent = Me
        Set cpTestingMap.MapSourceSheet = New mxMapSourceSheet
        Set cpTestingMap.MapSourceSheet.Parent = cpTestingMap
    End If
End Property

Public Property Get TestingMap() As mxMap
    Set TestingMap = cpTestingMap
End Property

''''''''''''''
' BeingModifiedMapSrcKey
''''''''''''''
'-- the full key, not the codename : a codename is unique within one library only, two libraries may both hold
'   a MapS0000
Public Property Let BeingModifiedMapSrcKey(ByVal sBeingModifiedMapSrcKey As String)
    cpBeingModifiedMapSrcKey = sBeingModifiedMapSrcKey
End Property

Public Property Get BeingModifiedMapSrcKey() As String
    BeingModifiedMapSrcKey = cpBeingModifiedMapSrcKey
End Property

''''''''''''''
' MatrixBeingEditedCodeName
''''''''''''''
Public Property Let MatrixBeingEditedCodeName(ByVal sCode As String)
    cpMatrixBeingEditedCodeName = sCode
End Property

Public Property Get MatrixBeingEditedCodeName() As String
    MatrixBeingEditedCodeName = cpMatrixBeingEditedCodeName
End Property

''''''''''''''
' MatrixBeingEditedCopyCodeName
''''''''''''''
'-- the codename of the working copy, which is not the matrix's : Excel keeps a copied sheet's
'   codename only when it is free in the destination workbook, otherwise it keeps the root and
'   takes the first free serial. Reading the copy under the matrix's codename therefore finds
'   the wrong sheet, or none - and both the import and the discard delete what they find
Public Property Let MatrixBeingEditedCopyCodeName(ByVal sCode As String)
    cpMatrixBeingEditedCopyCodeName = sCode
End Property

Public Property Get MatrixBeingEditedCopyCodeName() As String
    MatrixBeingEditedCopyCodeName = cpMatrixBeingEditedCopyCodeName
End Property

''''''''''''''
' MatrixBeingEditedIsNew
''''''''''''''
Public Property Let MatrixBeingEditedIsNew(ByVal bBeingEditedNew As Boolean)
    cpMatrixBeingEditedIsNew = bBeingEditedNew
End Property

Public Property Get MatrixBeingEditedIsNew() As Boolean
    MatrixBeingEditedIsNew = cpMatrixBeingEditedIsNew
End Property

''''''''''''''
' MatrixBeingEditedWorkbook
''''''''''''''
'-- a matrix codename is unique within its workbook only : the edit session keeps both
Public Property Set MatrixBeingEditedWorkbook(ByVal oWbk As Workbook)
    Set cpMatrixBeingEditedWorkbook = oWbk
End Property

Public Property Get MatrixBeingEditedWorkbook() As Workbook
    Set MatrixBeingEditedWorkbook = cpMatrixBeingEditedWorkbook
End Property

''''''''''''''
' MatrixBeingEditedOwnerCodeName
''''''''''''''
'-- the owner - source or groups list - of a new matrix being drafted : the matrix does not exist yet,
'   so its codename is empty, and the import creates it next to this owner (in MatrixBeingEditedWorkbook).
'   Empty while an existing matrix is edited
Public Property Let MatrixBeingEditedOwnerCodeName(ByVal sCode As String)
    cpMatrixBeingEditedOwnerCodeName = sCode
End Property

Public Property Get MatrixBeingEditedOwnerCodeName() As String
    MatrixBeingEditedOwnerCodeName = cpMatrixBeingEditedOwnerCodeName
End Property

''''''''''''''
' MatrixBeingEditedCopyWorkbook
''''''''''''''
'-- the workbook the draft was placed in : the check, the import, the discard and the close guard look
'   for the draft there, not in whichever workbook is active when they run
Public Property Set MatrixBeingEditedCopyWorkbook(ByVal oWbk As Workbook)
    Set cpMatrixBeingEditedCopyWorkbook = oWbk
End Property

Public Property Get MatrixBeingEditedCopyWorkbook() As Workbook
    Set MatrixBeingEditedCopyWorkbook = cpMatrixBeingEditedCopyWorkbook
End Property

''''''''''''''
' PreArmedGroupsListCodeName / PreArmedGroupID
''''''''''''''
'   The groups list and group of the sources group clicked in the catalogue (ufMapsInfos), handed
'   to the drawing wizard (ufMapChoice), which opens on them. Written on every click - empty for
'   a plain source -, read and cleared once by ufMapChoice>PreArmGroupsFromCatalogue
'   Kept here, not on SourceSheetForNewMap : ufMapChoice>UserForm_Activate resets that object's
'   groups list, group and label before reading them
Public Property Let PreArmedGroupsListCodeName(ByVal sCode As String)
    cpPreArmedGroupsListCodeName = sCode
End Property

Public Property Get PreArmedGroupsListCodeName() As String
    PreArmedGroupsListCodeName = cpPreArmedGroupsListCodeName
End Property

''''''''''''''
' PreArmedGroupID
''''''''''''''
Public Property Let PreArmedGroupID(ByVal sGroupID As String)
    cpPreArmedGroupID = sGroupID
End Property

Public Property Get PreArmedGroupID() As String
    PreArmedGroupID = cpPreArmedGroupID
End Property

''''''''''''''
' MapsGroupsListSheet
''''''''''''''
Public Property Set MapsGroupsListSheet(ByVal mxMapsGroupsListSheet As mxMapsGroupsListSheet)
    If (cpMapsGroupsListSheet Is Nothing) Or (mxMapsGroupsListSheet Is Nothing) Then Set cpMapsGroupsListSheet = mxMapsGroupsListSheet
End Property

Public Property Get MapsGroupsListSheet() As mxMapsGroupsListSheet
    Set MapsGroupsListSheet = cpMapsGroupsListSheet
End Property

''''''''''''''
'MapsMaxGroupsCount
''''''''''''''
Public Property Get MapsMaxGroupsCountForModifctn() As Integer
    MapsMaxGroupsCountForModifctn = ciOBJ_GROUPS_MAXCOUNTFORMODIFCTN
End Property

''''''''''''''
' MapsMaxSectorsCountForGroupAssignment
''''''''''''''
Public Property Get MapsMaxSectorsCountForGroupAssignment() As Integer
    MapsMaxSectorsCountForGroupAssignment = ciOBJ_SECTORS_MAXCOUNTFORGRPASSIGNMNT
End Property

''''''''''''''
' GroupedMapID
''''''''''''''
Public Property Get GroupedMapID() As String
    GroupedMapID = csOBJ_MPGROUPG_MAPGROUPDFLTID
End Property

''''''''''''''
'DefaultNumberFormat
''''''''''''''
Public Property Get DefaultNumberFormat() As String
    DefaultNumberFormat = csOBJ_MPSHPTXT_DEFAULTNUMBERFORMAT
End Property

''''''''''''''
'BackgroundGroupID
''''''''''''''
Public Property Get BackgroundGroupID() As String
    BackgroundGroupID = csPREFIX_SHAPEUID_BACKGROUNDGROUPID
End Property

''''''''''''''
'LegendGroupID
''''''''''''''
Public Property Get LegendGroupID() As String
    LegendGroupID = csPREFIX_SHAPEUID_LEGENDGROUPID
End Property

''''''''''''''
'MapsChartTypes
''''''''''''''
Public Property Get MapsChartTypes() As mxMapsChartTypes
    Set MapsChartTypes = cpMapsChartTypes
End Property

''''''''''''''
' MapsLocalizer
''''''''''''''
Public Property Set MapsLocalizer(mxMapsLocalizer As mxMapsLocalizer)
    Set cpMapsLocalizer = mxMapsLocalizer
End Property

Public Property Get MapsLocalizer() As mxMapsLocalizer
    Set MapsLocalizer = cpMapsLocalizer
End Property

''''''''''''''
' MapsTranslationAuthoring
''''''''''''''
Public Property Set MapsTranslationAuthoring(mxMapsTranslationAuthoring As mxMapsTranslationAuthoring)
    Set cpMapsTranslationAuthoring = mxMapsTranslationAuthoring
End Property

Public Property Get MapsTranslationAuthoring() As mxMapsTranslationAuthoring
    Set MapsTranslationAuthoring = cpMapsTranslationAuthoring
End Property

''''''''''''''
' MapsTaxonomySheet
''''''''''''''
Public Property Set MapsTaxonomySheet(ByVal mxMapsTaxonomySheet As mxMapsTaxonomySheet)
    If (cpMapsTaxonomySheet Is Nothing) Or (mxMapsTaxonomySheet Is Nothing) Then Set cpMapsTaxonomySheet = mxMapsTaxonomySheet
End Property

Public Property Get MapsTaxonomySheet() As mxMapsTaxonomySheet
    Set MapsTaxonomySheet = cpMapsTaxonomySheet
End Property

''''''''''''''
' MapsCodeSpacesSheet
''''''''''''''
Public Property Set MapsCodeSpacesSheet(ByVal mxMapsCodeSpacesSheet As mxMapsCodeSpacesSheet)
    If (cpMapsCodeSpacesSheet Is Nothing) Or (mxMapsCodeSpacesSheet Is Nothing) Then Set cpMapsCodeSpacesSheet = mxMapsCodeSpacesSheet
End Property

Public Property Get MapsCodeSpacesSheet() As mxMapsCodeSpacesSheet
    Set MapsCodeSpacesSheet = cpMapsCodeSpacesSheet
End Property

''''''''''''''
' MapsCodeListsSheet
''''''''''''''
Public Property Set MapsCodeListsSheet(ByVal mxMapsCodeListsSheet As mxMapsCodeListsSheet)
    If (cpMapsCodeListsSheet Is Nothing) Or (mxMapsCodeListsSheet Is Nothing) Then Set cpMapsCodeListsSheet = mxMapsCodeListsSheet
End Property

Public Property Get MapsCodeListsSheet() As mxMapsCodeListsSheet
    Set MapsCodeListsSheet = cpMapsCodeListsSheet
End Property

''''''''''''''
' MapsSheets
''''''''''''''
Public Property Set MapsSheets(mxMapsSheets As mxMapsSheets)
    Set cpMapsSheets = mxMapsSheets
End Property

Public Property Get MapsSheets() As mxMapsSheets
    Set MapsSheets = cpMapsSheets
End Property

''''''''''''''
' MapsPaperFormats
''''''''''''''
Public Property Get MapsPaperFormats() As mxMapsPaperFormats
    Set MapsPaperFormats = cpMapsPaperFormats
End Property

''''''''''''''
' MapsProjections
''''''''''''''
Public Property Set MapsProjections(ByVal mxMapsProjections As mxMapsProjections)
    Set cpMapsProjections = mxMapsProjections
End Property
Public Property Get MapsProjections() As mxMapsProjections
    Set MapsProjections = cpMapsProjections
End Property

''''''''''''''
' MapsSvgImport
''''''''''''''
Public Property Set MapsSvgImport(ByVal mxMapsSvgImport As mxMapsSvgImport)
    Set cpMapsSvgImport = mxMapsSvgImport
End Property
Public Property Get MapsSvgImport() As mxMapsSvgImport
    Set MapsSvgImport = cpMapsSvgImport
End Property

''''''''''''''
' MapsSvgPaths
''''''''''''''
Public Property Get MapsSvgPaths() As mxMapsSvgPaths
    Set MapsSvgPaths = cpMapsSvgPaths
End Property

''''''''''''''
' MapsDisplayUtils
''''''''''''''
Public Property Set MapsDisplayUtils(ByRef mxMapsDisplayUtils As mxMapsDisplayUtils)
    Set cpMapsDisplayUtils = mxMapsDisplayUtils
End Property

Public Property Get MapsDisplayUtils() As mxMapsDisplayUtils
    Set MapsDisplayUtils = cpMapsDisplayUtils
End Property

''''''''''''''
' MapsNumbersUtils
''''''''''''''
Public Property Set MapsNumbersUtils(ByRef mxMapsNumbersUtils As mxMapsNumbersUtils)
    Set cpMapsNumbersUtils = mxMapsNumbersUtils
End Property

Public Property Get MapsNumbersUtils() As mxMapsNumbersUtils
    Set MapsNumbersUtils = cpMapsNumbersUtils
End Property

''''''''''''''
' MapsLibraries
''''''''''''''
Public Property Set MapsLibraries(ByVal mxMapsLib As mxMapsLibraries)
    If (cpMapsLibraries Is Nothing) Or (mxMapsLib Is Nothing) Then Set cpMapsLibraries = mxMapsLib
End Property

Public Property Get MapsLibraries() As mxMapsLibraries
    Set MapsLibraries = cpMapsLibraries
End Property

''''''''''''''
' MapsSourcesSearch
''''''''''''''
Public Property Set MapsSourcesSearch(ByVal mxMapsSourcesSearch As mxMapsSourcesSearch)
    If (cpMapsSourcesSearch Is Nothing) Or (mxMapsSourcesSearch Is Nothing) Then Set cpMapsSourcesSearch = mxMapsSourcesSearch
End Property

Public Property Get MapsSourcesSearch() As mxMapsSourcesSearch
    Set MapsSourcesSearch = cpMapsSourcesSearch
End Property

''''''''''''''
' MapsTaxonomyCoverage
''''''''''''''
Public Property Set MapsTaxonomyCoverage(ByVal mxMapsTaxonomyCoverage As mxMapsTaxonomyCoverage)
    If (cpMapsTaxonomyCoverage Is Nothing) Or (mxMapsTaxonomyCoverage Is Nothing) Then Set cpMapsTaxonomyCoverage = mxMapsTaxonomyCoverage
End Property

Public Property Get MapsTaxonomyCoverage() As mxMapsTaxonomyCoverage
    Set MapsTaxonomyCoverage = cpMapsTaxonomyCoverage
End Property

''''''''''''''
' MapsLicence
''''''''''''''
'     Read-only, unlike most companions : the licence seam is the single answer to "what does
'     the regime allow", and letting a caller replace it would defeat the point
Public Property Get MapsLicence() As mxMapsLicence
    Set MapsLicence = cpMapsLicence
End Property

''''''''''''''
' MapsInstallation
''''''''''''''
'     Read-only, like MapsLicence : the single answer to "is this installation sound"
Public Property Get MapsInstallation() As mxMapsInstallation
    Set MapsInstallation = cpMapsInstallation
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'--------------------------
' Collection handling
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Adds a new mxMap to the collection, keyed by its sheet codename.
'-- Prerequisites : none
'-- Invoked       : Me>LoadMap ; ufMapChoice>CmbBox_MapChce_Change ; xdevSmokeTest>DrawMapHeadless
'-- Args          : sMapSheetCodeName - codename of the sheet hosting the new map
'-- Returns       : the new mxMap
'----------------------------------------------------------
Public Function AddMap(ByVal sMapSheetCodeName As String) As mxMap
   
    On Error GoTo ErrH:
   
Dim mxMap As mxMap

    Set mxMap = New mxMap
    With mxMap
        Set .Parent = Me
        .SheetCodeName = sMapSheetCodeName
    End With
    ciMaps.Add mxMap
    
    Set AddMap = mxMap

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.AddMap", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Resolves the loaded map of a given sheet. Identity is the pair
'                   (workbook object, sheet codename) : object identity survives
'                   Save As, and codenames are only unique within one workbook
'                   Tolerant by contract : returns Nothing when the sheet carries no loaded map.
'                   A map whose cached sheet died is skipped (its cleanup belongs to RemoveOrphanMaps)
'-- Invoked       : Me>LoadMap, >NoteSelectionPaneState, >ProcessNewMap,
'                   >RememberAndHideSelectionPane, >RemoveAllWorkBookMaps, >RestoreSelectionPane ;
'                   mxAppEventsManager>coAppEvent_SheetBeforeDelete, >coAppEvent_WorkbookNewSheet ;
'                   ufMapChoice>CmbBox_MapChce_Change
'-- Args          : sh - the worksheet to resolve
'-- Returns       : the mxMap, or Nothing
'----------------------------------------------------------
Public Function MapForSheet(ByRef sh As Worksheet) As mxMap

    On Error GoTo ErrH:

Dim mxMp            As mxMap
Dim oOwnerWorkbook  As Workbook

    For Each mxMp In ciMaps
        If mxMp.SheetCodeName = sh.CodeName Then
            Set oOwnerWorkbook = Nothing
            On Error Resume Next
            Set oOwnerWorkbook = mxMp.MapSheet.Parent
            Err.Clear: On Error GoTo ErrH:
            If oOwnerWorkbook Is sh.Parent Then
                Set MapForSheet = mxMp
                Exit Function
            End If
        End If
    Next

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.MapForSheet", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Removes a map from the collection by index or codename. Clears
'                   ActiveMap if it was the removed one ; detaches the map and destroys
'                   its MapShapes event watch first.
'-- Prerequisites : none
'-- Invoked       : Me>LoadMap, >ProcessNewMap, >RemoveAllWorkBookMaps, >RemoveOrphanMaps ;
'                   mxAppEventsManager>coAppEvent_SheetBeforeDelete, >coAppEvent_WorkbookNewSheet ;
'                   xdevSmokeTest>SmokeDrawMapEndToEnd, >SmokeDrawMapWithRepresentation
'-- Args          : vIndexOrInstanceUID - collection index or map sheet codename
'----------------------------------------------------------
Public Sub RemoveMap(ByVal mxMapToRemove As mxMap)
    
    On Error GoTo ErrH:

Dim i As Long

    If mxMapToRemove Is Nothing Then Exit Sub

'---- Drops every reference this collection holds on the map, ActiveMap and TestingMap
'     included : Release below only breaks the map's internal cycles, it cannot free an
'     object still held from the outside
    If mxMapToRemove Is Me.ActiveMap Then Set Me.ActiveMap = Nothing
    If mxMapToRemove Is cpTestingMap Then Set cpTestingMap = Nothing
    
    If Not cpSourceSheetForNewMap Is Nothing Then
        If cpSourceSheetForNewMap.Parent Is mxMapToRemove Then Set cpSourceSheetForNewMap.Parent = Nothing
        If cpSourceSheetForNewMap.ParentMap Is mxMapToRemove Then Set cpSourceSheetForNewMap.ParentMap = Nothing
        cpSourceSheetForNewMap.ClearNewMapSelection
    End If
    
    '-- The collection is unkeyed (cross-workbook homonyms are legal) : removal by object identity
    For i = 1 To ciMaps.Count
        If ciMaps(i) Is mxMapToRemove Then
            ciMaps.Remove i
            Exit For
        End If
    Next

'---- Tears the map's graph down
    mxMapToRemove.ReleaseMap

    Set mxMapToRemove = Nothing
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.RemoveMap", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Removes every map whose sheet died (deleted, or moved to another workbook).
'                   The cached sheet reference fails on access. Iterates a snapshot because RemoveMap mutates the collection
'-- Prerequisites : none
'-- Invoked       : mmodCustomMenus>RCbCustomizedDelete ; xdevSmokeTest>SmokeFullCycle
'-- Args          : none
'----------------------------------------------------------
Public Sub RemoveOrphanMaps()

    On Error GoTo ErrH:

Dim mxMp        As mxMap
Dim cSnapshot   As Collection
Dim sProbe      As String

    Set cSnapshot = New Collection
    For Each mxMp In ciMaps
        cSnapshot.Add mxMp
    Next

    For Each mxMp In cSnapshot
        '-- Liveness by property read (a dead reference is not Nothing)
        sProbe = vbNullString
        On Error Resume Next
        sProbe = mxMp.MapSheet.Name
        Err.Clear: On Error GoTo ErrH:
        If sProbe = vbNullString Then Me.RemoveMap mxMp
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.RemoveOrphanMaps", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Removes every map of a given workbook from the collection and
'                   clears ActiveMap.
'-- Prerequisites : none
'-- Invoked       : mxAppEventsManager>coAppEvent_WorkbookBeforeClose
'-- Args          : oWorkBook - the workbook whose maps to remove
'----------------------------------------------------------
Public Sub RemoveAllWorkBookMaps(ByRef oWorkbook As Workbook)
    
    On Error GoTo ErrH:

Dim oSheet As Worksheet

    For Each oSheet In oWorkbook.Worksheets
        If Me.MapsSheets.IsAMapSheet(oSheet.CodeName) Then
            Me.RemoveMap Me.MapForSheet(oSheet)
        End If
    Next
    
    Set Me.ActiveMap = Nothing
    Set Me.TestingMap = Nothing

    Exit Sub
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.RemoveAllWorkBookMaps", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Empties the collection (detaches each map's Parent, fresh
'                   backing Collection).
'-- Prerequisites : none
'-- Invoked       : Me>ShutDown ; xdevUtils>ResetMapsAndAppEvents
'-- Args          : none
'----------------------------------------------------------
Public Sub Clear()

    On Error GoTo ErrH:

Dim mxMapToRelease As mxMap

    Set Me.ActiveMap = Nothing
    Set Me.TestingMap = Nothing

    For Each mxMapToRelease In ciMaps
        mxMapToRelease.ReleaseMap
    Next
    Set ciMaps = New Collection
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.Clear", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : End-of-session teardown : closes the libraries, then releases the model
'-- Prerequisites : none
'-- Invoked       : ThisWorkbook>Workbook_BeforeClose
'-- Args          : none
'-- N.B           : libraries first - closing them needs the service, which Clear does not
'                   destroy but whose owner the caller nils right after. Ordered here rather
'                   than left to the event sequence, which is not guaranteed between
'                   Workbook_BeforeClose and App>WorkbookBeforeClose
'----------------------------------------------------------
Public Sub ShutDown()

    On Error GoTo ErrH:

    Set Me.MatrixBeingEditedWorkbook = Nothing      '-- no reference kept on a library about to close
    Set Me.MatrixBeingEditedCopyWorkbook = Nothing  '-- nor on the workbook of a draft
    Me.MapsLibraries.CloseLibraries
    Me.Clear

    Exit Sub

ErrH:
    '-- never block Excel from closing : a teardown failure is reported, not raised
    fmodErrors_DisplayError Err.Number, Err.Source, "mxMaps.ShutDown", Err.Description, Erl

End Sub


'--------------------------
' Loading
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Loads (or returns the already-loaded) map on a sheet. Skips
'                   add-in templates and MapD sheets without a backup (fresh / aborted).
'                   Loads the full map model (settings, shapes, data, legends, ...) behind
'                   a progress bar. On error, removes the half-loaded map from the collection.
'-- Prerequisites : Me>MapsSheets
'-- Invoked       : Me>SetActiveMap
'-- Args          : sh - the sheet to load the map from
'-- Returns       : the loaded mxMap, or Nothing (template / no backup)
'----------------------------------------------------------
Public Function LoadMap(ByRef sh As Worksheet) As mxMap

    On Error GoTo ErrH:

Dim mxMp       As mxMap
Dim bScreenUpd As Boolean
        
        
'---- ScreenUpdating off
    bScreenUpd = Application.ScreenUpdating
    Application.ScreenUpdating = False

'---- Add-in templates are inert models, never live maps
    If Me.MapsSheets.IsATemplateSheet(sh) Then Exit Function


'---- Only sets LoadMap if map was already loaded (e.g. mxAppEventsManager triggering the function on workbook opening after all maps were loaded)
'     Resolution by pair <workbook, codename> : cross-workbook homonyms each get their own map
    Set mxMp = Me.MapForSheet(sh)
    
    If Not mxMp Is Nothing Then
        'already loaded : nothing to do
    Else
        
        
'---- Loads mxMp
        Set mxMp = Me.AddMap(sh.CodeName)
        '-- A MapD-rooted sheet without a backup is not a drawn map but a fresh template copy, creation in progress, or aborted creation)
        '   It does not need loading
        If Not mxMp.MapBackupSheet.HasMapBackup(sh) Then
            Me.RemoveMap mxMp
            Exit Function
        End If

'---- Loads ufProgressBar
        With ufProgressBar
            .SetUfAppearanceOnLoading False, True, _
                Me.MapsLocalizer.GetText("UFM_UFPRGSBR_MSG_TITL_LOADINGMAPONSHEET") & sh.Name & "..."
            .Show vbModeless
        End With
        ufProgressBar.UpdateProgressBar 0
        
        With mxMp
        
        .LoadingInProgress = True
        
        With .MapBackupSheet
        ufProgressBar.UpdateProgressBar 1 / 10
        .LoadSettingsMapSourceSettings mxMp           '-- Loads map source settings
        ufProgressBar.UpdateProgressBar 2 / 10
        .LoadFlagsProjectFlags mxMp                   '-- Loads project settings variables
        End With
        If .Grouped Then
            .MapFormatter.UnGroupShapes
            .Grouped = False
            .MapBackupSheet.SaveFlagsGrouped
        End If
        ufProgressBar.UpdateProgressBar 3 / 10
        .MapShapes.LoadMapShapesAttributesTable       '-- Loads table of saved MapShape objects attributes
        ufProgressBar.UpdateProgressBar 4 / 10
        .MapSourceSheet.InitSourceSectors             '-- Loads Map>SourceSectors from ThisWorbook
        .Sectors.Load                                 '-- Loads Map>Sectors from ActiveSheet (collection of sectors selected for map drawing)
        ufProgressBar.UpdateProgressBar 5 / 10
        If .AreGroupsDefined Then .SectorsGroups.Load '-- Loads Map>SectorsGroups from ActiveSheet (collection of SectorsGroups)
        .MapLabels.Load                               '-- Reads the label table back : no library is needed to display a drawn map
        .SectorShapes.Load                            '-- Loads Map>SectorShapes from ActiveSheet (collection of SectorShapes)
        .SectorShapes.LoadSectorsLayersCount          '-- Loads sectors layers count
        .MapSourceSheet.InitSourceBackgroundShapes    '-- Loads background shapes
        .BackgroundShapes.Load
        ufProgressBar.UpdateProgressBar 6 / 10
                                                    '-- if DataShapes are drawn ...
        If .MapBackupSheet.UfDataChoiceSaved > 0 Then
            .DataShapeTypes.Load                      '-- Loads Map>DataShapeTypes (collection of DataShapeTypes)
            .Data.Load                                '-- Loads Map>Data (gpcTable of data represented by DataShapes on map)
            
            #If mxDEBUG Then
            If pbInjectLoadMapCrash Then Err.Raise vbObjectError + 9999, "TEST", "Injected LoadMap crash"
            #End If
            
            If .AreGroupsDefined Then
              .SectorsGroups.CalculateAllValues       '-- Loads data values in Me.Parent.Data
            End If
            ufProgressBar.UpdateProgressBar 7 / 10
            .DataShapes.Load                          '-- Loads Map>DataShapes (collection of DataShapes)
            ufProgressBar.UpdateProgressBar 8 / 10
            .InitDefaultColorsCount                   '-- Initializes default colors count
            .MapColoring.LoadSettingsForColoring      '-- Loads SectorShapes colors data gpcTable
            If .GeocodedShapes.AreGeocodedShapesDrawn Then _
              .GeocodedShapes.LoadGCShapes            '-- Loads Map>GeocodedShapes if available
            .LegendShapes.LoadTableLegends            '-- Enriches LegendShapes wrappers with persisted metadata
            ufProgressBar.UpdateProgressBar 9 / 10
                                                    '-- if not DataShapes are drawn
        Else
            .InitDefaultColorsCount                   '-- Initializes default colors count
            .MapColoring.InitSettingsForColoring          '-- Loads SectorShapes colors data gpcTable
            ufProgressBar.UpdateProgressBar 9 / 10
        End If
                                                    '-- all cases
        .MapShapes.Populate                           '-- Loads collection of all SectorShapes, DataShapes, BackgroundShapes, GeocodedObejcts and LegendShapes
        .Layers.Load                                  '-- Loads collection of mxLayer objects
        ufProgressBar.UpdateProgressBar 10 / 10
                
        .LoadingInProgress = False
        
        End With
            
'---- Unloads ufProgressBar
        Unload ufProgressBar

    End If

'---- ScreenUpdating back to previous value
    Application.ScreenUpdating = bScreenUpd


'---- The stored identity may be stale (library renamed, moved or replaced) : reading rebound the model,
'     but the backup still names the old file, and the user decides whether to bring it up to date. Done
'     here, once the progress bar is gone and screen updating restored, so that the dialog is not hidden
'     behind them
    NotifyStaleSourceIdentity mxMp


'---- Sets LoadMap and exits
    Set LoadMap = mxMp


    Exit Function

ErrH:
    '-- Removes half-loaded map in order not to poison ciMaps
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    If Not mxMp Is Nothing Then Me.RemoveMap mxMp
    Unload ufProgressBar
    On Error GoTo 0
    Application.ScreenUpdating = True
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMaps.LoadMap > " & sh.Name, sErrDesc, lErrLine
    
End Function

'----------------------------------------------------------
'-- Purpose       : Warns that the map's stored source identity is out of date, and offers to refresh it
'-- Prerequisites : mxMp is loaded
'-- Invoked       : Me>LoadMap
'-- Args          : mxMp - the map just loaded
'-- N.B           : silent when nothing changed, which is the normal case. The workbook is
'                   only saved when it already has a path : calling Save on a never-saved
'                   workbook pops a Save As dialog the user did not ask for
'----------------------------------------------------------
Private Sub NotifyStaleSourceIdentity(ByRef mxMp As mxMap)

    On Error GoTo ErrH:

Dim oWorkbook   As Workbook
Dim oSourceSht  As Worksheet

    If mxMp Is Nothing Then Exit Sub
    If Not mxMp.SourceIdentityIsStale Then Exit Sub

    Set oSourceSht = mxMp.MapSourceSheet.SourceSheet
    If oSourceSht Is Nothing Then Exit Sub

    If MsgBox(Me.MapsLocalizer.GetText("MBX_USRWARNG_MSG_TEXT_LIBRARYMOVED") & vbCrLf & vbCrLf & _
              oSourceSht.Parent.Name, _
              vbYesNo + vbQuestion, _
              Me.MapsLocalizer.GetText("MBX_USRWARNG_MSG_TITL_LIBRARYMOVED")) <> vbYes Then Exit Sub

    mxMp.MapBackupSheet.SaveSourceIdentity mxMp

    Set oWorkbook = mxMp.MapBackupSheet.BackupSheet.Parent
    If Len(oWorkbook.Path) > 0 Then oWorkbook.Save

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.NotifyStaleSourceIdentity", Err.Description, Erl

End Sub


'--------------------------
' Sources & new-map wizard
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Builds a (label, composite key, library) array of the map sources matching a catalogue filter, sorted by label
'-- Prerequisites : none - MapsSourcesSearch builds itself on first read
'-- Invoked       : ufAddNewGroupsMatrix>UserForm_Activate ; ufMapChoice>UserForm_Activate ;
'                   ufMapsInfos>RefreshSourcesList
'-- Args          : bOnlyAvailableMaps - True (def.) = only drawable sources
'                   dctFilter          - the catalogue filter ; Nothing = no other constraint
'-- Returns       : a (label, composite key, holder library) array. Always an array : with no match its single row is empty
'-- N.B           : reads the index, never the sources themselves
'-- N.B           : the empty row of the no-match case is the contract, not an accident :
'                   ufMapChoice assigns the result to a combo with no guard at all, and
'                   ufAddNewGroupsMatrix only tests IsArrayEmpty - which a one-row array is not
'-- N.B           : the holder library has its own column, not a parenthesis after the label : two
'                   libraries may hold sources of the same name, and the user has to tell them apart at a
'                   glance
'----------------------------------------------------------
Public Function GetAvailableMapSources( _
    Optional ByVal bOnlyAvailableMaps As Boolean = True, _
    Optional ByRef dctFilter As gpcDictionary)

    On Error GoTo ErrH:

Dim cKeys         As Collection
Dim avMapSheetName()
Dim sKey            As String
Dim vKey            As Variant
Dim n               As Long

    Set cKeys = Me.MapsSourcesSearch.SourceKeysMatchingFilter(dctFilter, , bOnlyAvailableMaps)

    ReDim avMapSheetName(0 To IIf(cKeys.Count = 0, 0, cKeys.Count - 1), _
                         0 To peCTL_CLSTBX_COLINDX_UFMINF_LIBRARY)

    n = 0
    For Each vKey In cKeys
        sKey = CStr(vKey)
        avMapSheetName(n, 0) = Me.MapsSourcesSearch.ValueOf(sKey, peFCT_MSINDX_ATTRIBT_LABEL)
        avMapSheetName(n, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = sKey
        avMapSheetName(n, peCTL_CLSTBX_COLINDX_UFMINF_LIBRARY) = _
            Me.MapsSourcesSearch.ValueOf(sKey, peFCT_MSINDX_ATTRIBT_LIBRARY)
        n = n + 1
    Next

    'N.B: 0 = map label column - a label, so the accent-folding order, not the binary one
    avMapSheetName = fmodArraysFunctions.SortedRowsByTextColumn(avMapSheetName, 0)
    
    GetAvailableMapSources = avMapSheetName

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.GetAvailableMapSources", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The sources groups (source x group) sitting on one taxonomy node, in the same
'                   (label, key, library) shape as GetAvailableMapSources
'-- Prerequisites : none - MapsSourcesSearch builds its sources groups table on first read
'-- Invoked       : ufMapsInfos>RefreshSourcesList
'-- Args          : sTaxonomyNodeID    - the node ; "" = every sources group that carries one
'                   bOnlyAvailableMaps - True (def.) = only drawable sources
'                   dctFilter          - the catalogue filter, applied to the sources group's source
'-- Returns       : a (label, 6-leg sources group key, holder library) array.
'                   Always an array : with no match its single row is empty, exactly like its twin
'-- N.B           : the display-node attribute is dropped from the source filter, always. A sources
'                   group answers for its group's node, not its source's : the world map's display
'                   node is the root, and its AFR sources group belongs under Africa. Keeping the
'                   attribute would silently empty every node but the root
'-- N.B           : every other attribute does apply - a sources group whose source carries the
'                   wrong code space or the wrong projection has no business being offered
'----------------------------------------------------------
Public Function GetAvailableMapSourceGroups( _
    Optional ByVal sTaxonomyNodeID As String = vbNullString, _
    Optional ByVal bOnlyAvailableMaps As Boolean = True, _
    Optional ByRef dctFilter As gpcDictionary)

    On Error GoTo ErrH:

Dim dctSources  As gpcDictionary
Dim cSourcesGroups  As Collection
Dim avSourcesGroups()
Dim vKey        As Variant
Dim sSourcesGroupKey  As String
Dim n           As Long

'---- the sources the filter accepts, minus the display-node constraint (see N.B.)
    Set dctSources = New gpcDictionary
    For Each vKey In Me.MapsSourcesSearch.SourceKeysMatchingFilter(dctFilter, peFCT_MSINDX_ATTRIBT_DISPLAYNODE, bOnlyAvailableMaps)
        dctSources(CStr(vKey)) = vbNullString
    Next

    Set cSourcesGroups = Me.MapsTaxonomyCoverage.SourcesGroupsOfNode(sTaxonomyNodeID)

    ReDim avSourcesGroups(0 To 0, 0 To peCTL_CLSTBX_COLINDX_UFMINF_LIBRARY)
    n = -1
    For Each vKey In cSourcesGroups
        sSourcesGroupKey = CStr(vKey)
        If dctSources.Exists(Me.MapsTaxonomyCoverage.SourcesGroupValue(sSourcesGroupKey, peFCT_MSINDX_GSRCATT_SOURCEKEY)) Then
            n = n + 1
            If n > 0 Then fmodArraysFunctions.Redim2DDim1 avSourcesGroups, 1
            avSourcesGroups(n, 0) = Me.MapsTaxonomyCoverage.SourcesGroupValue(sSourcesGroupKey, peFCT_MSINDX_GSRCATT_LABEL)
            avSourcesGroups(n, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = sSourcesGroupKey
            avSourcesGroups(n, peCTL_CLSTBX_COLINDX_UFMINF_LIBRARY) = _
                Me.MapsTaxonomyCoverage.SourcesGroupValue(sSourcesGroupKey, peFCT_MSINDX_GSRCATT_LIBRARY)
        End If
    Next

    'N.B: 0 = sources group label column
    If n >= 0 Then avSourcesGroups = fmodArraysFunctions.SortedRowsByTextColumn(avSourcesGroups, 0)

    GetAvailableMapSourceGroups = avSourcesGroups

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.GetAvailableMapSourceGroups", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The display node of every map source matching a filter, one entry per source
'                   (repeats kept : the counts depend on them) - and, on demand, the node of each of
'                   their sources groups
'-- Prerequisites : none - MapsSourcesSearch builds itself on first read
'-- Invoked       : mxMapsTaxonomySheet>GetNodeCounts
'-- Args          : bOnlyAvailableMaps - True (def.) = only drawable sources
'                   dctFilter          - the catalogue filter ; Nothing = no other constraint
'                   bWithSourcesGroups - True (def.) = the sources groups count too ; False = the
'                                        sources alone, for a panel that does not offer couples
'-- Returns       : a Collection of display node IDs
'-- N.B           : the nodes are display nodes, not raw taxonomy IDs : the fold (untagged -> "other
'                   maps", country -> sub-region) happens once, when the index is built. GetNodeCounts
'                   also applies GetDisplayNodeID, which returns a display node unchanged
'-- N.B           : the display-node attribute is always dropped from the filter : a node must announce
'                   what it holds, not what the selected node holds. Same rule as ReachableValues, applied
'                   to the tree
'-- N.B           : two producers feed one collection : the sources by their display node, the sources
'                   groups by their group's node. The second one runs only when the caller offers couples
'                   (bWithSourcesGroups) : counting what the list does not show would make the tree lie
'----------------------------------------------------------
Public Function GetAvailableMapSourcesTaxonomyIDs( _
    Optional ByVal bOnlyAvailableMaps As Boolean = True, _
    Optional ByRef dctFilter As gpcDictionary, _
    Optional ByVal bWithSourcesGroups As Boolean = True) As Collection

    On Error GoTo ErrH:

Dim dctSources As gpcDictionary
Dim vKey       As Variant
Dim sNode      As String

    Set GetAvailableMapSourcesTaxonomyIDs = New Collection
    Set dctSources = New gpcDictionary

    For Each vKey In Me.MapsSourcesSearch.SourceKeysMatchingFilter(dctFilter, peFCT_MSINDX_ATTRIBT_DISPLAYNODE, bOnlyAvailableMaps)
        dctSources(CStr(vKey)) = vbNullString
        GetAvailableMapSourcesTaxonomyIDs.Add Me.MapsSourcesSearch.ValueOf(CStr(vKey), peFCT_MSINDX_ATTRIBT_DISPLAYNODE)
    Next

    If Not bWithSourcesGroups Then Exit Function

'---- Second producer : a sources group counts on its group's node. Without this a node holding no source
'     of its own but three sources groups would announce zero and read as a dead end - which is exactly
'     the "Africa is empty" the whole line set out to fix
    For Each vKey In Me.MapsTaxonomyCoverage.SourcesGroupsOfNode()
        If dctSources.Exists(Me.MapsTaxonomyCoverage.SourcesGroupValue(CStr(vKey), peFCT_MSINDX_GSRCATT_SOURCEKEY)) Then
            sNode = Me.MapsTaxonomyCoverage.SourcesGroupValue(CStr(vKey), peFCT_MSINDX_GSRCATT_NODE)
            If Len(sNode) > 0 Then GetAvailableMapSourcesTaxonomyIDs.Add sNode
        End If
    Next

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.GetAvailableMapSourcesTaxonomyIDs", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Starts the new-map flow : swaps the just-added blank sheet for a copy of
'                   the map template, keeping its name, then runs the drawing wizard.
'-- Prerequisites : the caller has just added a blank sheet (MapsSheets>SetNewSheet)
'-- Invoked       : mmodCustomMenus>RCbCustomizedInsert ; mmodCustomRibbon>RCbNewMapSheet ;
'                   mxAppEventsManager>coAppEvent_WorkbookNewSheet
'-- Args          : none
'-- N.B           : the type is not routed through MapSheetToAddType : SetNewSheet neutralizes
'                   coAppEvent_WorkbookNewSheet for its own Add, so the event would never see it
'----------------------------------------------------------
Public Sub AddNewMapSheet()

    On Error GoTo ErrH:

Dim wsBlank    As Worksheet
Dim wsMap      As Worksheet
Dim sBlankName As String

    With Me

'---- The blank sheet added by the caller : its name is the one the user sees, and it is
'     handed over to the template copy
    Set wsBlank = ActiveWorkbook.Sheets(ActiveWorkbook.Sheets.Count)
    sBlankName = wsBlank.Name

'---- Closes the previous real map before opening the drawing window : saves its attributes
'     and stops its watch (the window would skip the save), and leaves ActiveMap = Nothing for
'     the whole wizard -> every transverse reader (events, ribbon callbacks) sees a coherent
'     state. ufMapChoice registers the new map.
    .LeaveActiveMap

'---- Opens the map-drawing procedure
'     MapDrawingInProgress stays True for the whole drawing procedure (template swap,
'     ufMapsInfos, ufMapChoice, DrawMap, ufDataChoice), closed at ProcessNewMap exit.
    .MapDrawingInProgress = True
    .MapSourcePendingAction = peFCT_MAPSHT_ACTTYPE_ADDMAP

    Application.ScreenUpdating = False
    .MapsSheets.DeleteSheet wsBlank
    Set wsMap = .MapsSheets.SetNewSheet(ActiveWorkbook, , peOBJ_MTYPES_SHTTYPE_MAP)
    wsMap.Name = sBlankName
    Application.ScreenUpdating = True

    .ProcessNewMap wsMap
    DisplayMapeXlsmTab

    End With

    Exit Sub

ErrH:
'---- Captures the error first : the two resets below reset Err
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    Application.ScreenUpdating = True
    Me.MapDrawingInProgress = False
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMaps.AddNewMapSheet", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Map sources authoring, from the ribbon : the objects form in sources mode, then the
'                   step it chose - a new source, a source deactivated / activated or modified, a
'                   translation matrix created or opened
'-- Prerequisites : an active workbook (the ribbon callback checks it)
'-- Invoked       : mmodCustomRibbon>RCbHandleMapSources
'-- Args          : none
'-- N.B           : forms never open forms : each one is shown, returns, and the next is shown from here -
'                   the pattern of Me>ProcessNewMap. Twin : mxMapsGroupsListSheet>ProcessGroupsLists
'-- N.B           : ufMapsInfos reads the action from Me>MapSourcePendingAction, where ProcessNewMap posts
'                   ADDMAP : it is posted for the form's life and cleared after it, error included
'----------------------------------------------------------
Public Sub ProcessMapSources()

    On Error GoTo ErrH:

Dim ufObjects   As ufMapeXlsmObjects
Dim oSource     As Worksheet
Dim eAction     As peFCT_MAPSHT_ACTTYPES
Dim sKey        As String
Dim sPendingKey As String
Dim sUID        As String, sFolder As String, sFile As String, sCode As String

'---- The modification already in progress, if any : given back when this one is given up
    sPendingKey = Me.BeingModifiedMapSrcKey

'---- 1. The objects form : what to do, and on what. It hides when the choice is made ; it is unloaded
'        here, before anything else is shown
    Set ufObjects = New ufMapeXlsmObjects
    ufObjects.AuthoringMode = peFCT_MAPSHT_ACTTYPE_SOURCESAUTHORING
    ufObjects.Show
    eAction = ufObjects.ChosenAction
    sKey = ufObjects.ChosenKey
    Unload ufObjects
    Set ufObjects = Nothing

'---- Every step below leaves the current sheet : the windows open on it are closed first, with the
'     user's leave - the guard lets a switch by code through
    If eAction <> peFCT_MAPSHT_ACTTYPE_NONE Then
        If Not Me.CloseUFormsBeforeLeaving Then Exit Sub
    End If

'---- 2. The chosen step
    Select Case eAction

        Case peFCT_MAPSHT_ACTTYPE_ADDMAPSOURCE
            Me.AddNewMapSourceSheet

        Case peFCT_MAPSHT_ACTTYPE_ACTIVATEMAPSOURCE, peFCT_MAPSHT_ACTTYPE_MODIFYMAPSOURCE
        '-- ufMapsInfos reads its action here for its whole life, QueryClose included
            Me.MapSourcePendingAction = eAction
            Me.BeingModifiedMapSrcKey = vbNullString
            Load ufMapsInfos
            ufMapsInfos.Show
            Me.MapSourcePendingAction = peFCT_MAPSHT_ACTTYPE_NONE
        '-- the working copy is made here, the form gone : naming it may open the VBA editor, which a modal
        '   form forbids
            If Len(Me.BeingModifiedMapSrcKey) = 0 Then
                Me.BeingModifiedMapSrcKey = sPendingKey
            Else
                Me.MapsLibraries.GetMapSourceKeyComponents Me.BeingModifiedMapSrcKey, sUID, sFolder, sFile, sCode
                Set oSource = Me.MapsLibraries.SheetByFullKey(sUID, sFolder, sFile, sCode)
                If oSource Is Nothing Then _
                    Err.Raise peERR_ERRHDL_CODENBR_SHEETNOTFOUND, "mxMaps.ProcessMapSources", _
                        "Map source '" & sCode & "' not found in " & sFolder & sFile & "."
                Me.MapsLibraries.CopySheetToActiveWorkbook oSource
                mmodCustomRibbon.DisplayMapeXlsmTab
            End If

        Case peFCT_MAPSHT_ACTTYPE_EDITTRANSMATRIX
            Me.MapsTranslationAuthoring.EditTranslationMatrixByKey sKey

        Case peFCT_MAPSHT_ACTTYPE_ADDTRANSMATRIX
            Me.MapsTranslationAuthoring.CreateTranslationMatrix peOBJ_MTYPES_SHTTYPE_MAPSOURCETRANSLATION, sKey

        Case peFCT_MAPSHT_ACTTYPE_NONE
        '-- closed by the cross : nothing to do

        Case Else
            Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxMaps.ProcessMapSources", _
                "Action " & eAction & " is not a map sources action."

    End Select

    Exit Sub

ErrH:
'---- Captures the error first, then never leaks the action posted for ufMapsInfos
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    Me.MapSourcePendingAction = peFCT_MAPSHT_ACTTYPE_NONE
    Me.BeingModifiedMapSrcKey = sPendingKey
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMaps.ProcessMapSources", sErrDesc, lErrLine

End Sub

'------------------------------------------------
'-- Purpose       : Initiliazes a new map, opening successively ufMapChoice and ufDataChoice
'-- Prerequisites : Me>MapDrawingCanceled, ThisWorkbook>Maps>ActiveMap, Me>MapDrawingInProgress
'-- Invoked       : Me>AddNewMapSheet
'-- Args          : oMapSheet - the sheet just created for the map : the only one a cancellation or an
'                               error deletes
'------------------------------------------------
Public Sub ProcessNewMap(ByRef oMapSheet As Worksheet)

    On Error GoTo ErrH:

'---- Displays map custom ribbon tab
    mmodCustomRibbon.DisplayMapeXlsmTab
    
    With Me

    .MapDrawingCanceled = False 'reinitializes canceled flag

'---- The index is built here and not lazily from inside ufMapsInfos : the build is framed by the
'     modeless wait window, and MSForms refuses a modeless form while a modal one is displayed
'     (#401). ProcessNewMap runs from an application event, with nothing shown : the only point
'     of this path where the window can legally appear
    .MapsSourcesSearch.EnsureIndexBuilt .MapsLocalizer.GetText("UFM_UFPRGSBR_MSG_TEXT_INDEXINGSOURCES")

'---- Opens UForm for map choice and draws map if not aborted
    Load ufMapsInfos
    ufMapsInfos.Show
    
    If Not .MapDrawingCanceled Then
        Load ufMapChoice
        ufMapChoice.Show
    End If
        
    '-- Handles drawing cancelation ...
    If .MapDrawingCanceled Then
        ' Removes added mxMap from Me
        .RemoveMap .MapForSheet(oMapSheet)
        ' Deletes new worksheet
        Me.MapsSheets.DeleteSheet oMapSheet
        'NB : .MapDrawingCanceled is handled in Me.coAppEvent_SheetDeactivate : see comment at the begining of procedure
        GoTo ExitSub:
    '-- ... else draws new map
    Else
        .ActiveMap.DrawMap
        .SetActiveMap
    End If

'---- Opens UForm for data choice
    If Not .ActiveMap.UForms Is Nothing Then
        Dim uf As ufDataChoice
        Set uf = New ufDataChoice
        uf.Show
    Else
        MsgBox .MapsLocalizer.GetText("UFM_UFDCHOIC_MSG_TEXT_LOADINGERROR"), vbExclamation
    End If
       
    End With
       
ExitSub:
    '-- closes the map-drawing window opened at coAppEvent_WorkbookNewSheet (map case) whether the wizard completed or was canceled
    Me.MapDrawingInProgress = False
    Me.MapSourcePendingAction = peFCT_MAPSHT_ACTTYPE_NONE
    Exit Sub

ErrH:
'---- Captures the error first : the rollback below resets Err
    Dim sErrSrc As String, sErrDesc As String, lErrN   As Long, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl

    Me.MapDrawingInProgress = False    'never leak an open drawing window on error
    Me.MapSourcePendingAction = peFCT_MAPSHT_ACTTYPE_NONE

'---- Rolls the half-built map back, same pattern as Me>LoadMap. A draw that raised leaves a
'     map with no backup - which LoadMap would refuse to reload anyway - and its whole object
'     graph alive for the rest of the session. Remove also severs SourceSheetForNewMap
    On Error Resume Next
    If Not Me.ActiveMap Is Nothing Then
        '-- Pass the object we hold : resolving through ActiveSheet is fragile in an
        '   error state (and pointless - RemoveMap also nulls ActiveMap when identical)
        Me.RemoveMap Me.ActiveMap
    End If
    Set Me.ActiveMap = Nothing
    Unload ufProgressBar

    #If mxDEBUG Then
    '---- Debug build : the half-drawn sheet is kept so the failure can be inspected
    #Else
    '---- Release build : a half-drawn map has no backup, LoadMap refuses to reload it, and it
    '     raises on every SheetActivate. Removing the sheet is the only clean end state.
    '     Debug builds keep it so the failure can be inspected
    '     The sheet created for this map, never the one its model answers : that one may be the user's
        If Not oMapSheet Is Nothing Then Me.MapsSheets.DeleteSheet oMapSheet
    #End If

    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMaps.ProcessNewMap", sErrDesc, lErrLine

End Sub

'------------------------------------------------
'-- Purpose       : Sets ThisWorkbook>Maps>ActiveMap and selection pane visibility ; starts shapes events watching
'-- Invoked       : Me>ProcessNewMap ; mmodCustomRibbon>RCbRibbonOnLoad ;
'                   mxAppEventsManager>coAppEvent_SheetActivate, >coAppEvent_WorkbookActivate ;
'                   xdevSmokeTest>DrawMapHeadless
'-- Args          : none
'------------------------------------------------
Public Sub SetActiveMap()

    On Error GoTo ErrH:

'---- PreviousSheetName is needed when a new sheet is added
    Me.PreviousSheetName = ActiveSheet.Name
    
'---- Add-in templates are inert models, never live maps
    If Me.MapsSheets.IsATemplateSheet(ActiveSheet) Then
        Set Me.ActiveMap = Nothing
        Exit Sub
    End If
                                                                
'---- Initializes Me>ActiveMap
    Set Me.ActiveMap = Me.LoadMap(ActiveSheet)
    
    If Me.ActiveMap Is Nothing Then Exit Sub   'not loadable (template / no backup yet)

'---- Sets selection pane visibility
    RestoreSelectionPane ActiveSheet

'---- Disables chart screentips
    Application.ShowChartTipNames = False
    Application.ShowChartTipValues = False
  
'---- Initalizes shape events monitoring
    Me.ActiveMap.MapShapes.MapShapesEventsWatch.StartWatching Me.ActiveMap.MapSheet

'---- The data sheet changed since the map read it ? Said, and the update offered (Me>CheckDataSheetAgainstMap)
    CheckDataSheetAgainstMap
                                 
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.SetActiveMap", Err.Description, Erl

End Sub

'------------------------------------------------
'-- Purpose       : Saves mapshapes attributes ; stops shapes events watching
'-- Prerequisites : Me>ActiveMap
'-- Invoked       : Me>LeaveActiveMap ; mxAppEventsManager>coAppEvent_SheetDeactivate ;
'                   xdevSmokeTest>DrawMapHeadless
'-- Args          : sh - the sheet of the map being deactivated
'------------------------------------------------
Public Sub UnSetActiveMap(ByRef sh As Worksheet)

    On Error GoTo ErrH:


'---- Enables chart screentips
    Application.ShowChartTipNames = True
    Application.ShowChartTipValues = True


    With Me.ActiveMap
    If Not .MapShapes Is Nothing Then

'---- Saves MapShapesAttributes table to sheet
    
    If .SheetCodeName = sh.CodeName Then
        If Not Me.MapDrawingInProgress Then
            .MapShapes.SaveMapShapesAttributesTable
        End If
    End If

'---- Stops shape events monitoring
    With .MapShapes.MapShapesEventsWatch
        .StopWatching
    End With
    
    End If
    End With
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.UnSetActiveMap", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Starts the add-map-source authoring flow : copies the source template into the active
'                   workbook, refreshes the ribbon, and opens ufAddNewMapSource.
'-- Prerequisites : none
'-- Invoked       : Me>ProcessMapSources
'-- Args          : none
'----------------------------------------------------------
Public Sub AddNewMapSourceSheet()

    On Error GoTo ErrH:

'---- Copies source template sheet to ActiveWorkbook
    Me.MapsLibraries.CopySheetToActiveWorkbook Me.MapsSheets.TemplateSheet(peOBJ_MTYPES_SHTTYPE_MAPSOURCE)

'---- Refreshes ribbon
    mmodCustomRibbon.DisplayMapeXlsmTab

'---- Opens ufAddNewMapSource for firsts inputs and controls
    Load ufAddNewMapSource
    ufAddNewMapSource.Show

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.AddNewMapSourceSheet", Err.Description, Erl

End Sub


'--------------------------
' Map sheet protection
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Protects the maps of every open workbook, with their credits notice : the add-in is being
'                   unloaded, and a save made after that would write them free
'-- Prerequisites : the application events sink is released
'-- Invoked       : ThisWorkbook>Workbook_BeforeClose
'-- Args          : none
'-- N.B           : the active map is left first : its attributes are written while the model is still there, and
'                   its watcher must not see the notice as a new shape
'-- N.B           : a workbook without unsaved change keeps its Saved state : its file already holds the
'                   protected maps, and Excel would otherwise ask to save a workbook the user did not touch
'----------------------------------------------------------
Public Sub ProtectOpenWorkbooks()

    On Error GoTo ErrH:

Dim oWorkbook   As Workbook
Dim bWasSaved   As Boolean

    For Each oWorkbook In Application.Workbooks
        bWasSaved = oWorkbook.Saved

        If Not Me.ActiveMap Is Nothing Then
            If Not Me.ActiveMap.MapSheet Is Nothing Then
                If Me.ActiveMap.MapSheet.Parent Is oWorkbook Then Me.LeaveActiveMap
            End If
        End If

        '-- a map the user copied and never activated since has no codename, and would be missed
        Me.MapsSheets.NameCopiedMaps oWorkbook
        Me.SetWorkbookMapsProtection oWorkbook, True

        If bWasSaved Then oWorkbook.Saved = True
    Next oWorkbook

    Exit Sub

ErrH:
    '-- never block the unloading : a failure is reported, not raised
    fmodErrors_DisplayError Err.Number, Err.Source, "mxMaps.ProtectOpenWorkbooks", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Protects or unprotects every map sheet of a workbook, in one pass
'-- Prerequisites : none
'-- Invoked       : Me>ProtectOpenWorkbooks ;
'                   mxAppEventsManager>coAppEvent_WorkbookActivate, >coAppEvent_WorkbookBeforeClose,
'                   >BeginSaveProtection ; mmodCustomRibbon>RCbRibbonOnLoad
'-- Args          : oWorkbook        - the workbook to walk
'                   bProtected       - True to write the saved state, False for the working state
'                   cNewlyProtected  - [out, optional] when protecting : receives the sheets this call
'                                      protected - not those already protected - so that a save frees
'                                      exactly what it locked
'-- N.B           : walks the sheets, never the map collection : a map of another workbook must not be
'                   touched, and a map never activated in the session has no model at all
'----------------------------------------------------------
Public Sub SetWorkbookMapsProtection( _
    ByRef oWorkbook As Workbook, _
    ByVal bProtected As Boolean, _
    Optional ByRef cNewlyProtected As Collection)

    On Error GoTo ErrH:

Dim oSheet  As Worksheet

    For Each oSheet In oWorkbook.Worksheets
        If Me.MapsSheets.IsAMapSheet(oSheet.CodeName) Then
            If bProtected Then
                If Me.MapsSheets.ProtectMapSheet(oSheet) Then
                    If Not cNewlyProtected Is Nothing Then cNewlyProtected.Add oSheet
                End If
            Else
                Me.MapsSheets.UnprotectSheet oSheet
            End If
        End If
    Next oSheet

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.SetWorkbookMapsProtection", Err.Description, Erl

End Sub


'--------------------------
' Operation message form handling
'--------------------------


'----------------------------------------------------------
'-- Purpose       : Raises the "sheet switch by code" signal : the changes of active sheet or workbook made
'                   until the returned hold is released are the program's, not the user's
'-- Prerequisites : none
'-- Invoked       : mxMapDataSheet>AddNewDataSheet ; mxMapsGroupsListSheet>StartGroupsListModification ;
'                   mxMapsLibraries>CopySheetToActiveWorkbook, >CreateLibrary, >ShowLibraryForEditing ;
'                   mxMapsLibrary>CloseLibrary, >Visible ; mxMapsLocalizer>ShowLocalizedStringsForEditing ;
'                   mxMapsSheets>CopySheetTo, >DeleteSheet, >SetNewSheet ;
'                   mxMapsTranslationAuthoring>DiscardTranslationMatrix, >ImportTranslationMatrixToAddIn
'-- Args          : none
'-- Returns       : the hold, to keep in a local variable : its release lowers the signal
'-- N.B           : the count is raised before the hold gets its parent - a hold without a parent lowers
'                   nothing, so a failure in between cannot lower a count it never raised
'-- N.B           : a count, not a flag : the holds nest (CopySheetToActiveWorkbook > CopySheetTo)
'----------------------------------------------------------
Public Function BeginSheetSwitchByCodeHold() As mxMapsSheetSwitchByCodeHold

    On Error GoTo ErrH:

Dim oHold As mxMapsSheetSwitchByCodeHold

    Set oHold = New mxMapsSheetSwitchByCodeHold
    clSheetSwitchByCodeHoldCount = clSheetSwitchByCodeHoldCount + 1
    Set oHold.Parent = Me
    Set BeginSheetSwitchByCodeHold = oHold

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.BeginSheetSwitchByCodeHold", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Lowers the "sheet switch by code" count by one hold
'-- Prerequisites : a hold is alive
'-- Invoked       : mxMapsSheetSwitchByCodeHold>Class_Terminate - and nothing else : a hold releases itself
'-- Args          : none
'-- N.B           : Friend, so that no late-bound caller lowers a count it did not raise. An unbalanced
'                   release cannot happen by construction (one hold, one Terminate) : if it does, it
'                   raises
'----------------------------------------------------------
Friend Sub EndSheetSwitchByCodeHold()

    If clSheetSwitchByCodeHoldCount <= 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_SWITCHBYCODEHOLDUNBALANCED, "mxMaps.EndSheetSwitchByCodeHold", _
            "A sheet-switch-by-code hold was released while none was held."
    clSheetSwitchByCodeHoldCount = clSheetSwitchByCodeHoldCount - 1

End Sub

'----------------------------------------------------------
'-- Purpose       : While a long operation runs, either keeps the user on its sheet or lets
'                   him interrupt it. Neither SheetActivate nor WorkbookActivate carries a
'                   Cancel argument, so the change has already happened : we undo it or accept it
'-- Prerequisites : none
'-- Invoked       : mxAppEventsManager>coAppEvent_SheetActivate, >coAppEvent_WorkbookActivate
'-- Args          : none
'-- Returns       : True when the caller must stop there - an operation is in flight
'----------------------------------------------------------
Private Function GuardOperationInProgress(Optional ByVal bWorkbookLevel As Boolean = False) As Boolean

    On Error GoTo ErrH:

    If Not Me.IsOperationRunning Then Exit Function

    GuardOperationInProgress = True

'---- WorkbookActivate fires before ActiveSheet has switched : at that level the question is
'     "did we leave the operation's WORKBOOK", not "did we leave its sheet"
    If bWorkbookLevel Then
        If ActiveWorkbook Is cpOperationSheet.Parent Then Exit Function
    Else
        If ActiveSheet Is cpOperationSheet Then Exit Function
    End If

    If MsgBox(Me.MapsLocalizer.GetText("MBX_USRWARNG_MSG_TEXT_OPERATIONINPROGRESSPART1") _
              & cpOperationSheet.Name _
              & Me.MapsLocalizer.GetText("MBX_USRWARNG_MSG_TEXT_OPERATIONINPROGRESSPART2"), _
              vbYesNo + vbExclamation) = vbYes Then
        Me.OperationCancelRequested = True      'the drawing loops stop at their next checkpoint
    Else
'---- Activating a sheet of another workbook activates that workbook too, so this covers the
'     workbook case as well. EnableEvents off : .Activate would re-enter this very guard
        Application.EnableEvents = False
        cpOperationSheet.Activate
        Application.EnableEvents = True
    End If

    Exit Function

ErrH:
    Application.EnableEvents = True             'never leave the application event-deaf
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.GuardOperationInProgress", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The decision taken when the user changes sheet or workbook, in this order :
'                   1. the change is the program's own (Me>IsSheetSwitchByCodeHoldActive) : it goes on ;
'                   2. a long operation runs : Me>GuardOperationInProgress decides ;
'                   3. windows are open : the user is warned, and either closes them and goes on, or
'                      stays, sent back to the sheet they left (Me>SheetSwitchOrigin) ;
'                   4. nothing is open : it goes on
'-- Prerequisites : the deactivation events have noted the sheet left (Me>SheetSwitchOrigin)
'-- Invoked       : mxAppEventsManager>coAppEvent_SheetActivate, >coAppEvent_WorkbookActivate
'-- Args          : bWorkbookLevel - True from WorkbookActivate (handed to the operation branch)
'-- Returns       : True when the caller must stop there : an operation holds the user, or they were
'                   sent back
'-- N.B           : the decision is taken at activation, the sheet left being noted at deactivation :
'                   neither event carries a Cancel, the change has already happened, and a workbook switch
'                   runs no sheet event at all
'-- N.B           : the return is made under a mxMapsSheetSwitchByCodeHold : the events it raises go
'                   through branch 1, and the map left is set active again by the usual path
'                   (coAppEvent_SheetActivate > Me>SetActiveMap)
'----------------------------------------------------------
Public Function GuardSheetSwitch(Optional ByVal bWorkbookLevel As Boolean = False) As Boolean

    On Error GoTo ErrH:

Dim oSwitchHold As mxMapsSheetSwitchByCodeHold
Dim oOrigin     As Object

'---- 1. The program's own change
    If Me.IsSheetSwitchByCodeHoldActive Then Exit Function

'---- 2. A long operation runs
    If Me.IsOperationRunning Then
        GuardSheetSwitch = GuardOperationInProgress(bWorkbookLevel)
        Exit Function
    End If

'---- 3. and 4. Windows open : closed with the user's leave, or the user stays
    If Me.CloseUFormsBeforeLeaving() Then Exit Function

    GuardSheetSwitch = True
    If cpSheetSwitchOrigin Is Nothing Then _
        Err.Raise peERR_ERRHDL_CODENBR_SHEETNOTFOUND, "mxMaps.GuardSheetSwitch", _
            "The sheet left was not noted : the user cannot be sent back to it."
    Set oOrigin = cpSheetSwitchOrigin
    Set oSwitchHold = Me.BeginSheetSwitchByCodeHold
    oOrigin.Parent.Activate
    oOrigin.Activate

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.GuardSheetSwitch", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Closes the windows open on the sheet being left, with the user's leave
'-- Prerequisites : none
'-- Invoked       : Me>GuardSheetSwitch, >ProcessMapSources ; mmodCustomMenus>RCbCustomizedDelete,
'                   >RCbCustomizedInsert ; mmodCustomRibbon>RCbNewMapSheet, >RCbOpenLibrary,
'                   >RCbShowLocalizedStrings ; mxMapsGroupsListSheet>ProcessGroupsLists
'-- Args          : none
'-- Returns       : True when the user may go on : nothing was open, or he closed it. False when he
'                   chose to stay - the caller then stays (guard) or gives its command up
'-- N.B           : only visible windows count : a form loaded and never shown (a phantom
'                   ufProgressBar loaded by a mere method call) must not raise a warning about nothing
'-- N.B           : the commands that leave the sheet by code (a new map, a library shown, the steps of
'                   the objects form) call it first, before any change : the guard lets a switch by code
'                   through, and their windows would stay open on a map that is not active
'----------------------------------------------------------
Public Function CloseUFormsBeforeLeaving() As Boolean

    On Error GoTo ErrH:

Dim cForms  As Collection
Dim oForm   As Object
Dim sList   As String

    Set cForms = VisibleConcernedUForms()
    If cForms.Count = 0 Then
        CloseUFormsBeforeLeaving = True
        Exit Function
    End If

    For Each oForm In cForms
        sList = sList & vbCrLf & "- " & oForm.Caption
    Next oForm

    With Me.MapsLocalizer
        If MsgBox(.GetText("MBX_USRWARNG_MSG_TEXT_FORMSCLOSEONLEAVE") & vbCrLf & sList & vbCrLf & vbCrLf & _
                  .GetText("MBX_USRWARNG_MSG_TEXT_FORMSCLOSEONLEAVECHOICE"), _
                  vbYesNo + vbExclamation, .GetText("MBX_USRWARNG_MSG_TITL_FORMSCLOSEONLEAVE")) = vbNo Then Exit Function
    End With

    For Each oForm In cForms
    '-- ufDataChoice must know it is closed by a sheet change : its QueryClose would otherwise take
    '   the command-button branch, and build the representations
        If TypeName(oForm) = "ufDataChoice" Then oForm.ClosingOnSheetChange = True
        Unload oForm
    Next oForm

    CloseUFormsBeforeLeaving = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.CloseUFormsBeforeLeaving", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The loaded windows that are visible and concerned by the leave of a sheet
'-- Prerequisites : none
'-- Invoked       : Me>CloseUFormsBeforeLeaving
'-- Args          : none
'-- Returns       : a collection of UserForm objects (empty when there is none)
'----------------------------------------------------------
Private Function VisibleConcernedUForms() As Collection

    On Error GoTo ErrH:

Dim cForms  As Collection
Dim i       As Long

    Set cForms = New Collection
    For i = 0 To VBA.UserForms.Count - 1
        If VBA.UserForms(i).Visible Then
            If UFormSwitchPolicy(VBA.UserForms(i)) = ceFCT_ALLUFS_SWTCHMD_CONCERNED Then cForms.Add VBA.UserForms(i)
        End If
    Next i
    Set VisibleConcernedUForms = cForms

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.VisibleConcernedUForms", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : What a window becomes when the user leaves the sheet
'-- Prerequisites : none
'-- Invoked       : Me>VisibleConcernedUForms
'-- Args          : oForm - a loaded UserForm
'-- Returns       : its policy
'-- N.B           : concerned is the default : a window added later is closed until it is classified
'                   here - visibly, which is how a missed classification shows
'----------------------------------------------------------
Private Function UFormSwitchPolicy(ByVal oForm As Object) As ceFCT_ALLUFS_SWTCHMDS

    Select Case TypeName(oForm)
        Case "ufUserDocumentation", "xdevUfDocumentation"
        '-- made to stay open beside the work
            UFormSwitchPolicy = ceFCT_ALLUFS_SWTCHMD_IGNORED
        Case "ufProgressBar", "ufWaitMessage"
        '-- they mark a running operation : Me>GuardOperationInProgress decides
            UFormSwitchPolicy = ceFCT_ALLUFS_SWTCHMD_OPERATION
        Case Else
            UFormSwitchPolicy = ceFCT_ALLUFS_SWTCHMD_CONCERNED
    End Select

End Function

'----------------------------------------------------------
'-- Purpose       : Leaves the active map properly : attributes saved, watch stopped (Me>UnSetActiveMap),
'                   then no active map
'-- Prerequisites : none
'-- Invoked       : Me>AddNewMapSheet, >ProtectOpenWorkbooks ; mxAppEventsManager>coAppEvent_WorkbookActivate
'-- Args          : none
'----------------------------------------------------------
Public Sub LeaveActiveMap()

    On Error GoTo ErrH:

    If Me.ActiveMap Is Nothing Then Exit Sub
    Me.UnSetActiveMap Me.ActiveMap.MapSheet
    Set Me.ActiveMap = Nothing

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.LeaveActiveMap", Err.Description, Erl

End Sub

'------------------------------------------------
'-- Purpose       : When a map becomes active, tells the user that its data sheet changed since the map
'                   read it, and offers the update : values, renamed headers or moved columns -> "update
'                   now ?" (Yes runs mxMap>UpdateDataAndDShapes) ; a column in use gone or replaced -> sent
'                   to "Data types and data", a refresh being not enough
'-- Prerequisites : Me>ActiveMap is loaded
'-- Invoked       : Me>SetActiveMap
'-- Args          : none
'-- N.B           : the data is read only at drawing, at modification and by the refresh : without this
'                   check, a changed sheet would leave the map out of date with no signal at all
'-- N.B           : a declined state is not asked again : the state the user said No to is kept for the
'                   session, by map, and the question comes back only when the sheet changes again
'------------------------------------------------
Private Sub CheckDataSheetAgainstMap()

    On Error GoTo ErrH:

Dim cRenamed    As Collection
Dim cMoved      As Collection
Dim eChanges    As peFCT_DTASHT_SHTCHGES
Dim sMapKey     As String
Dim sState      As String

    With Me.ActiveMap

    If .DataShapeTypes.Count = 0 Then Exit Sub                                          'no data chosen yet
    If Not Me.MapsSheets.SheetExistsByCodeName(ActiveWorkbook, .DataSheetCodeName) Then Exit Sub   'the deleted sheet has its own message

    eChanges = .MapDataSheet.CompareWithMap(cRenamed, cMoved)
    If eChanges = peFCT_DTASHT_SHTCHGE_NONE Then Exit Sub

'---- the state already declined is not asked again
    If cdctDeclinedDataStates Is Nothing Then Set cdctDeclinedDataStates = New gpcDictionary
    sMapKey = SelectionPaneKey(.MapSheet)
    sState = .MapDataSheet.UsedDataState
    If cdctDeclinedDataStates.Exists(sMapKey) Then
        If cdctDeclinedDataStates(sMapKey) = sState Then Exit Sub
    End If

    If (eChanges And peFCT_DTASHT_SHTCHGE_STRUCTURE) <> 0 Then
        MsgBox Me.MapsLocalizer.GetTextWith("MBX_USRWARNG_MSG_TEXT_DATASHEETSTRUCTURECHANGED", .DataSheet.Name), vbExclamation
        cdctDeclinedDataStates(sMapKey) = sState
    ElseIf MsgBox(Me.MapsLocalizer.GetTextWith("MBX_USRWARNG_MSG_TEXT_DATASHEETCHANGED", .DataSheet.Name), _
                  vbYesNo + vbQuestion) = vbYes Then
        .UpdateDataAndDShapes
        If cdctDeclinedDataStates.Exists(sMapKey) Then cdctDeclinedDataStates.Remove sMapKey
    Else
        cdctDeclinedDataStates(sMapKey) = sState
    End If

    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.CheckDataSheetAgainstMap", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Shows the wait window, or updates the message of the one already open.
'-- Prerequisites : none
'-- Invoked       : mxDataShapes>DeleteDataShapesBatch ; mxGeoCodedShapes>DeleteAllObjects ; mxMap>ApplyDataToMap ;
'                   mxMapFormatter>GroupShapes, >ScaleMap ; mxMapsInstallation>VerifyInstallation ;
'                   mxMapsSourcesSearch>EnsureIndexBuilt
'-- Args          : sMessage - the text to display
'                   sCaption - optional window caption ; the generic "in progress" otherwise
'-- N.B           : vbModeless is what makes it a wait window and not a dialog : the caller
'                   goes on running. Calling it again only rewrites the message, so a long
'                   operation can narrate its phases through the same window
'----------------------------------------------------------
Public Sub ShowOperationMessage(ByVal sMessage As String, _
                                Optional ByVal sCaption As String = vbNullString)

    On Error GoTo ErrH:

    If Len(sCaption) = 0 Then _
        sCaption = Me.MapsLocalizer.GetText("UFM_UFPRGSBR_MSG_TITL_INPROGRESS")

    '-- reading a member loads the default instance : Activate, and the OperationSheet mark
    '   that goes with it, only fire on Show
    ufWaitMessage.SetMessage sMessage, sCaption
    If Not ufWaitMessage.Visible Then ufWaitMessage.Show vbModeless

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.ShowOperationMessage", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Closes the wait window. Idempotent : closing one that was never shown
'                   is a no-op, so an error handler can call it without testing anything.
'-- Prerequisites : none
'-- Invoked       : mxDataShapes>DeleteDataShapesBatch ; mxGeoCodedShapes>DeleteAllObjects ; mxMap>ApplyDataToMap ;
'                   mxMapFormatter>GroupShapes, >ScaleMap ; mxMapsInstallation>VerifyInstallation ;
'                   mxMapsSourcesSearch>EnsureIndexBuilt
'-- Args          : none
'----------------------------------------------------------
Public Sub CloseOperationMessage()

    On Error GoTo ErrH:

    Unload ufWaitMessage

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.CloseOperationMessage", Err.Description, Erl

End Sub

''''''''''''''
' ProgressOwned
''''''''''''''
Public Property Get ProgressOwned() As Boolean
    ProgressOwned = cbProgressOwned
End Property

'----------------------------------------------------------
'-- Purpose       : Opens the one progress window an operation owns for its whole run
'-- Prerequisites : no modal form displayed - MSForms refuses a modeless form under a modal one
'-- Invoked       : mxGeoCodedShapes>DrawAllGCShapes ; mxMap>DrawMap ; mxSectorShapes>CreateAllSectorShapes
'-- Args          : sTitle - the window's caption
'-- N.B           : Idempotent, and that is the point : a sub-step opens its own window when it
'                   runs alone and inherits the caller's when it does not, by testing
'                   Me>ProgressOwned before calling this
'-- N.B           : ufProgressBar and ufWaitMessage both set Me>OperationSheet on Activate and
'                   clear it on Terminate, so they must never be shown at once - whichever
'                   terminated first would clear the other's mark
'----------------------------------------------------------
Public Sub ProgressOpen(ByVal sTitle As String)

    On Error GoTo ErrH:

    If cbProgressOwned Then Exit Sub

    With ufProgressBar
        .SetUfAppearanceOnLoading bDisplayMessagesList:=True, sFormCaption:=sTitle
        .Show vbModeless
        .UpdateProgressBar 0
    End With
    cbProgressOwned = True
    cdblProgressFrom = 0: cdblProgressSpan = 1
    clProgressLastPercent = -1

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.ProgressOpen", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Declares the segment of the whole run that the next step fills, so that step
'                   can keep reporting its own 0..1 without knowing what it weighs
'-- Prerequisites : Me>ProgressOpen
'-- Invoked       : mxGeoCodedShapes>DrawAllGCShapes ; mxMap>DrawMap ; mxSectorShapes>CreateAllSectorShapes
'-- Args          : dblFrom, dblTo - the segment bounds, 0..1
'                   sMessage       - optional line appended to the messages list
'-- N.B           : the weights are the measured durations of mxMap>DrawMap, not a count of its steps
'----------------------------------------------------------
Public Sub ProgressScope(ByVal dblFrom As Double, ByVal dblTo As Double, _
                         Optional ByVal sMessage As String)

    On Error GoTo ErrH:

    If Not cbProgressOwned Then Exit Sub

    cdblProgressFrom = dblFrom
    cdblProgressSpan = dblTo - dblFrom
    clProgressLastPercent = -1
    If sMessage <> vbNullString Then ufProgressBar.AddMessage sMessage
    ufProgressBar.UpdateProgressBar CSng(dblFrom)

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.ProgressScope", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Reports a step's own progress, 0..1, mapped into the segment ProgressScope
'                   declared. Throttled to whole percents of the whole run
'-- Prerequisites : Me>ProgressOpen, Me>ProgressScope
'-- Invoked       : mxSectorShapes>CreateAllSectorShapes ; mxBackgroundShapes>DrawFromMapSource,
'                   >DrawBackFrame ; mxGeoCodedShapes>DrawGCShape ; mxMapFormatter>ScaleMap ; mxMap>DrawMap
'-- Args          : dblLocal - the step's own fraction, 0 to 1
'                   sMessage - optional text for the messages list
'                   bNewLine - True appends a line that stays (a named step of the operation),
'                              False replaces the last one (a live counter). A new line must
'                              appear whatever the percentage does, so it bypasses the throttle
'-- Returns       : True when the window was actually refreshed, and therefore when DoEvents
'                   yielded. A cancellation flag can only have changed then, so the caller tests
'                   Me>OperationCancelRequested under this return and nowhere else - that is what
'                   keeps the checkpoint inside the throttle
'-- N.B           : silently inert when no window is owned, so a call site needs no guard
'----------------------------------------------------------
Public Function ProgressLocal(ByVal dblLocal As Double, _
                              Optional ByVal sMessage As String, _
                              Optional ByVal bNewLine As Boolean = False) As Boolean

    On Error GoTo ErrH:

Dim dblGlobal   As Double
Dim lPercent    As Long

    If Not cbProgressOwned Then Exit Function

    dblGlobal = cdblProgressFrom + cdblProgressSpan * dblLocal
    lPercent = Int(100 * dblGlobal)
    If lPercent = clProgressLastPercent And Not bNewLine Then Exit Function

    clProgressLastPercent = lPercent
    If sMessage <> vbNullString Then
        If bNewLine Then
            ufProgressBar.AddMessage sMessage
        Else
            ufProgressBar.UpdateLastMessage sMessage
        End If
    End If
    ufProgressBar.UpdateProgressBar CSng(dblGlobal)
    ProgressLocal = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.ProgressLocal", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Closes the run's progress window
'-- Prerequisites : none - idempotent, so it can sit in an error handler
'-- Invoked       : mxGeoCodedShapes>DrawAllGCShapes ; mxMap>DrawMap ; mxSectorShapes>CreateAllSectorShapes
'----------------------------------------------------------
Public Sub ProgressClose()

    On Error GoTo ErrH:

    If Not cbProgressOwned Then Exit Sub
    cbProgressOwned = False
    Unload ufProgressBar

    Exit Sub

ErrH:
    cbProgressOwned = False
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.ProgressClose", Err.Description, Erl

End Sub


'--------------------------
' Selection pane handling
'--------------------------

'------------------------------------------------
'-- Purpose       : The selection pane command bar, under whichever name this Excel uses
'-- Prerequisites : none
'-- Invoked       : Me>IsSelectionPaneVisible, >RememberAndHideSelectionPane, >RestoreSelectionPane
'-- Returns       : the command bar
'-- N.B           : the only place the bar is named. Excel 2016+ calls it "Selection", older versions "Selection and Visibility"
'------------------------------------------------
Public Function SelectionPaneCommandBar() As CommandBar

    On Error GoTo ErrH:

    If Val(Application.Version) >= 16 Then
        Set SelectionPaneCommandBar = Application.CommandBars("Selection")
    Else
        Set SelectionPaneCommandBar = Application.CommandBars("Selection and Visibility")
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.SelectionPaneCommandBar", Err.Description, Erl

End Function

'------------------------------------------------
'-- Purpose       : True when the selection pane is open
'-- Prerequisites : none
'-- Invoked       : Me>RememberAndHideSelectionPane, >RestoreSelectionPane
'-- Returns       : the pane visibility
'------------------------------------------------
Public Function IsSelectionPaneVisible() As Boolean

    On Error GoTo ErrH:

    IsSelectionPaneVisible = Me.SelectionPaneCommandBar.Visible

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.IsSelectionPaneVisible", Err.Description, Erl

End Function

'------------------------------------------------
'-- Purpose       : The volatile store key for a sheet
'-- Prerequisites : none
'-- Invoked       : Me>NoteSelectionPaneState, >RememberAndHideSelectionPane, >RestoreSelectionPane, >CheckDataSheetAgainstMap
'-- Args          : sh - the sheet
'-- Returns       : "<workbook name>|<codename>" ; empty string if sh is not a worksheet
'-- N.B           : the pair, not the codename alone : two workbooks may hold homonym codenames
'------------------------------------------------
Private Function SelectionPaneKey(ByVal sh As Object) As String

    On Error GoTo ErrH:

    If sh Is Nothing Then Exit Function
    If TypeName(sh) <> "Worksheet" Then Exit Function

    SelectionPaneKey = sh.Parent.Name & "|" & sh.CodeName

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.SelectionPaneKey", Err.Description, Erl

End Function

'------------------------------------------------
'-- Purpose       : Remembers the pane state for the sheet being left, then closes the pane
'-- Prerequisites : none - tolerates a Nothing or a deleted sheet
'-- Invoked       : mxAppEventsManager>coAppEvent_SheetDeactivate, >coAppEvent_WorkbookBeforeClose,
'                   >coAppEvent_WorkbookDeactivate, >coAppEvent_WorkbookNewSheet
'-- Args          : sh - the sheet being deactivated
'-- N.B           : the pane belongs to the application, not to a workbook : leaving a sheet
'                   without closing it would leave it hanging over whatever comes next
'------------------------------------------------
Public Sub RememberAndHideSelectionPane(ByVal sh As Object)

    On Error GoTo ErrH:

Dim sKey        As String
Dim bVisible    As Boolean
Dim mxPaneMap   As mxMap

    sKey = SelectionPaneKey(sh)
    bVisible = Me.IsSelectionPaneVisible

'---- Remembers, in both stores
    If Len(sKey) > 0 Then
        If cdctSelectionPaneStates Is Nothing Then Set cdctSelectionPaneStates = New gpcDictionary
        cdctSelectionPaneStates(sKey) = bVisible

        '-- map sheets also write to the backup : that is the leg which survives the closing
        If Me.MapsSheets.IsAMapSheet(sh.CodeName) Then
            Set mxPaneMap = Me.MapForSheet(sh)
            If Not mxPaneMap Is Nothing Then mxPaneMap.MapBackupSheet.SaveFlagsSelectionPaneState bVisible
        End If
    End If

'---- Closes
    If bVisible Then
        Me.SuspendSelectionPaneTracking
        Me.SelectionPaneCommandBar.Visible = False
        Me.ResumeSelectionPaneTracking
    End If

    Exit Sub

ErrH:
    '-- a sheet deleted under us, or a pane the host refuses : never break a deactivation
    If Err.Number = 9 Or Err.Number < -2 * 10 ^ 9 Then
        Me.ResumeSelectionPaneTracking
        Exit Sub
    Else
        fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.RememberAndHideSelectionPane", Err.Description, Erl
    End If

End Sub

'------------------------------------------------
'-- Purpose       : Applies to the pane the state remembered for the sheet being entered
'-- Prerequisites : none - tolerates a Nothing sheet
'-- Invoked       : Me>SetActiveMap ; mxAppEventsManager>coAppEvent_SheetDeactivate
'-- Args          : sh - the sheet being activated
'-- N.B           : volatile store first, backup as a fallback : after a workbook reopening the
'                   volatile store is empty and the K/L cell is the only memory left.
'                   Nothing remembered = closed : a freshly drawn map opens without the pane
'------------------------------------------------
Public Sub RestoreSelectionPane(ByVal sh As Object)

    On Error GoTo ErrH:

Dim sKey        As String
Dim bWanted     As Boolean
Dim mxPaneMap   As mxMap

    sKey = SelectionPaneKey(sh)
    If Len(sKey) = 0 Then Exit Sub

    If Not cdctSelectionPaneStates Is Nothing Then
        If cdctSelectionPaneStates.Exists(sKey) Then bWanted = cdctSelectionPaneStates(sKey)
    End If

    If Not bWanted Then
        If Me.MapsSheets.IsAMapSheet(sh.CodeName) Then
            Set mxPaneMap = Me.MapForSheet(sh)
            If Not mxPaneMap Is Nothing Then bWanted = mxPaneMap.MapBackupSheet.LoadFlagsSelectionPaneState
        End If
    End If

    If bWanted <> Me.IsSelectionPaneVisible Then
        Me.SuspendSelectionPaneTracking
        Me.SelectionPaneCommandBar.Visible = bWanted
        Me.ResumeSelectionPaneTracking
        mmodCustomRibbon.InvalidateSelectionPaneControl    'the pane button follows the pane
    End If

    Exit Sub

ErrH:
    If Err.Number = 9 Or Err.Number < -2 * 10 ^ 9 Then
        Me.ResumeSelectionPaneTracking
        Exit Sub
    Else
        fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.RestoreSelectionPane", Err.Description, Erl
    End If

End Sub

'------------------------------------------------
'-- Purpose       : Records a pane state the user produced, on the sheet currently active
'-- Prerequisites : none
'-- Invoked       : mxMapShapesEventsWatch>coCmdBrs_OnUpdate
'-- Args          : sh       - the active sheet
'                   bVisible - the state just observed
'-- N.B           : this is what makes a pane opened by hand from the Excel ribbon known to the
'                   stores - on a non-map sheet included, which no map watcher can see.
'                   No-op while tracking is suspended : our own open/close must not be read
'                   back as a user gesture
'------------------------------------------------
Public Sub NoteSelectionPaneState(ByVal sh As Object, ByVal bVisible As Boolean)

    On Error GoTo ErrH:

Dim sKey        As String
Dim mxPaneMap   As mxMap

    If clSelectionPaneSuspendCount > 0 Then Exit Sub

    sKey = SelectionPaneKey(sh)
    If Len(sKey) = 0 Then Exit Sub

    If cdctSelectionPaneStates Is Nothing Then Set cdctSelectionPaneStates = New gpcDictionary
    cdctSelectionPaneStates(sKey) = bVisible

    If Me.MapsSheets.IsAMapSheet(sh.CodeName) Then
        Set mxPaneMap = Me.MapForSheet(sh)
        If Not mxPaneMap Is Nothing Then mxPaneMap.MapBackupSheet.SaveFlagsSelectionPaneState bVisible
    End If

    mmodCustomRibbon.InvalidateSelectionPaneControl    'the pane button follows the pane

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMaps.NoteSelectionPaneState", Err.Description, Erl

End Sub

'------------------------------------------------
'-- Purpose       : Suspends / resumes user-gesture tracking of the pane
'-- Prerequisites : none
'-- Invoked       : Me>RememberAndHideSelectionPane, >RestoreSelectionPane
'-- N.B           : a counter, not a flag : nested suspensions must not un-suspend early.
'                   Same pattern as mxMapShapesEventsWatch>clSuspendCount
'------------------------------------------------
Public Sub SuspendSelectionPaneTracking()
    clSelectionPaneSuspendCount = clSelectionPaneSuspendCount + 1
End Sub

Public Sub ResumeSelectionPaneTracking()
    If clSelectionPaneSuspendCount > 0 Then clSelectionPaneSuspendCount = clSelectionPaneSuspendCount - 1
End Sub


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
   
'-- Sets ciMaps as collection (of mxMap objects)
    Set ciMaps = New Collection
       
'-- Sets Me.parent : sets it to ThisWorkbook in order to allow multiple workbooks with map sheets
    Set Me.Parent = ThisWorkbook

'-- Sets Me>MapsSheets
    Set cpMapsSheets = New mxMapsSheets
    
'-- Sets Me>Localizer
    Set cpMapsLocalizer = New mxMapsLocalizer

'----- Sets Me>MapsTranslationAuthoring
    Set Me.MapsTranslationAuthoring = New mxMapsTranslationAuthoring

'---- Sets Me>MapsTaxonomySheet
    Set Me.MapsTaxonomySheet = New mxMapsTaxonomySheet

'---- Sets Me>MapsCodeSpacesSheet
    Set Me.MapsCodeSpacesSheet = New mxMapsCodeSpacesSheet

'---- Sets Me>MapsCodeListsSheet
    Set Me.MapsCodeListsSheet = New mxMapsCodeListsSheet

'---- Sets Me>MapsChartTypes
    Set cpMapsChartTypes = New mxMapsChartTypes

'-- Sets Me>MapsPaperFormats
    Set cpMapsPaperFormats = New mxMapsPaperFormats

'-- Sets Me>MapsDisplayUtils
    Set Me.MapsDisplayUtils = New mxMapsDisplayUtils

'-- Sets Me>MapsProjections
    Set cpMapsProjections = New mxMapsProjections

'-- Sets Me>MapsSvgImport
    Set cpMapsSvgImport = New mxMapsSvgImport

'-- Sets Me>MapsSvgPaths
    Set cpMapsSvgPaths = New mxMapsSvgPaths

'-- Sets Me>MapsNumbersUtils
    Set Me.MapsNumbersUtils = New mxMapsNumbersUtils
    
'-- Sets Me>MapsLibraries
    Set Me.MapsLibraries = New mxMapsLibraries

'---- Sets Me>MapsSourcesSearch and Me>MapsTaxonomyCoverage
    Set Me.MapsSourcesSearch = New mxMapsSourcesSearch
    Set Me.MapsTaxonomyCoverage = New mxMapsTaxonomyCoverage

'-- Initializes MapsGroupsListSheet and SourceSheetForNewMap
    Set Me.MapsGroupsListSheet = New mxMapsGroupsListSheet
    Set Me.SourceSheetForNewMap = New mxMapSourceSheet
    
'---- Sets Me>MapsLicence
    Set cpMapsLicence = New mxMapsLicence

'---- Sets Me>MapsInstallation
    Set cpMapsInstallation = New mxMapsInstallation
    
'-- Sets ActiveMap to Nothing
    Set Me.ActiveMap = Nothing
   
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    Debug.Print "Maps>Terminate"
    #End If
End Sub


