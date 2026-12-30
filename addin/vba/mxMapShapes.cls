VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapShapes"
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
' Class name    : mxMapShapes
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxMapShapes
' Purpose       : Class handling a collection of all objects implementing mxMapShape, i.e.
'                    mxSectorShape, mxDataShape, mxGeoCodedShape, mxBackgroundShape and mxLegendShape objects
' Depends on    : mxMapShape (interface), mxMap, mxMapIDsHandler, mxMapShapesEventsWatch,
'                 mxSectorShape, mxDataShape, mxBackgroundShape, mxGeoCodedShape, mxLegendShape,
'                 gpcTable, gpcDictionary
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Private Enum ceARR_MAPSHP_COL_ATTRIBTS                                                : columns of the attributes array
' Public  Enum peTBL_LSKEYS_MSHPATTS                                                    : 1-based lists keys of the attributes gpcTable
' Public  Enum peFCT_UFRLDA_CATGRIES_OPTIONS                                            : bitmask of formatting categories (reload UF)
'--------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' Count                                 Long                                Read-Only   : shapes count
' NewEnum                               IUnknown                            Read-Only   : enumerator for For Each (hidden member)
' Item                                  mxMapShape implementer              Read-Only   : by index or InstanceUID (default member)
' Parent                                mxMap                               Read-Write  : write-once
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
' MapShapesAttributesTable              gpcTable                            Read-Only   : persisted formatting attributes
' ByLevelAndTypeTokenID                 Variant()                           Read-Only   : shapes of one level and one type token
' MapShapesEventsWatch                  mxMapShapesEventsWatch              Read-Write  : sheet-level shapes watch
' HasFormattingSnapshot                 Boolean                             Read-Only   : True when a snapshot is held
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  Populate                      ()                                              : rebuilds the collection + level/type index
' Public  AddMapShape                   (ByRef vMapShape)                               : adds one mxMapShape implementer
' Public  Update                        ()                                              : drops and rebuilds the collection
' Private PopulateIfNeeded              ()                                              : rebuilds the index if a prior Update marked it stale
' Public  Clear                         ()                                              : clears collection
' Public  InitMapShapesAttributesTable  ()                                              : creates the attributes gpcTable
' Public  SaveMapShapesAttributesTable  ()                                              : persists attributes to the backup sheet
' Public  LoadMapShapesAttributesTable  ()                                              : loads attributes from the backup sheet
' Public  RemoveTokenFromMapShapesAttributesTable _
'                                       (ByVal sTokenID As String)                      : drops the rows of one token : its shapes and its series labels
' Public  SaveFormattingSnapshot        ()                                              : in-memory snapshot for selective undo
' Public  RestoreFormattingSnapshot     (ByVal dctSelection As gpcDictionary)           : selective undo by category bitmask
' Public  ClearFormattingSnapshot       ()                                              : drops the snapshot
' Public  ReloadableCategories          (ByVal sRowKey As String) _
'                                        As peFCT_UFRLDA_CATGRIES_OPTIONS               : the categories a family of the reload form can reload
' Public  CategoryBitOfFunction         (ByVal sFunction As String) _
'                                        As peFCT_UFRLDA_CATGRIES_OPTIONS               : the category of a reload-form control function ; 0 if none
' Public  RefreshGeometryCaches         ()                                              : reseeds the size/position caches
' Private FamilyMask                    (ByVal dctSelection As gpcDictionary, _
'                                        ByVal sTypePart As String, _
'                                        ByVal sSerial As String) As Long               : the categories ticked for a family
' Private MergeSnapshotAttributes       (ByVal sUID As String, _
'                                        ByVal eCategories As peFCT_UFRLDA_CATGRIES_OPTIONS)
'                                                                                       : merges chosen categories into live table
' Private CopyAttrFromSnapshot          (ByVal eAttr As peTBL_LSKEYS_MSHPATTS, _
'                                        ByVal sUID As String)                          : copies one attribute for one shape
' Private GeometryLocked                (ByVal o As Object) As Boolean                  : geometry-lock policy for the watch
' Private GetSize                       (ByVal oShp As Object) As String                : "Width|Height" serialization for the caches
' Private GetPosition                   (ByVal oShp As Object) As String                : "Top|Left" serialization for the caches
' Private GetText                       (ByVal sText As String)                         : localizer wrapper
'--------------------------------------

'--------------------------------------
' Events (Class objects)
'--------------------------------------
' Private cpMpShpsEventsWatch_Created   (ByRef o As Object)                             : geometry caches upkeep on shape creation
' Private cpMpShpsEventsWatch_Deleted   (ByVal sObjctName As String)                    : cancels map-object deletion ; caches upkeep
' Private cpMpShpsEventsWatch_Duplicated _
'                                       (o As Object)                                   : renames or cancels a duplicated map object
' Private cpMpShpsEventsWatch_Renamed   (ByRef oShp As Shape, ByVal sOldName As String) : cancels map-object renaming ; caches upkeep
' Private cpMpShpsEventsWatch_Selected  (ByRef o As Object)                             : placeholder
' Private cpMpShpsEventsWatch_Deselected _
'                                       (ByRef o As Object)                             : placeholder
' Private cpMpShpsEventsWatch_ZOrderPositionChanged _
'                                       (ByRef o As Object)                             : updates the shape's layer ; guarded while the formatting UF is open
' Private cpMpShpsEventsWatch_VisibilityChanged _
'                                       (ByRef o As Object)                             : mirrors shape visibility into the mxMapShape
' Private cpMpShpsEventsWatch_ShapeOnAction _
'                                       (ByRef o As Object)                             : user move/resize detection (Undo on map objects)
' Private cpMpShpsEventsWatch_ShapeItemOnAction _
'                                       (ByRef o As Object, ByVal eITEM As peFCT_SHPEVT_MODFITMS, _
'                                        ByRef vOldArg As Variant, ByRef vNewArg As Variant)
'                                                                                       : chart-item scale/gap/overlap apply-to-all
' Private cpMpShpsEventsWatch_PageSetupChanged _
'                                       (ByVal lOldPaperSize As Long, ByVal lNewPaperSize As Long, _
'                                        ByVal lOldOrientation As Long, ByVal lNewOrientation As Long)
'                                                                                       : paper size / orientation sync to MapLayout
'--------------------------------------


Option Explicit

'----- Class instance variable
Private ciMapShapes                     As Collection

'----- Class properties variables
Private cpParent                        As mxMap
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler
Private cpMapShapesAttributesTable      As gpcTable
Private cpByLevelAndTypeTokenID         As gpcDictionary
Private cpFormattingSnapshot            As gpcTable
Private cpColoringSnapshot              As gpcTable     'the coloring settings at the same moment : sector colors are theirs

'----- Class variables
Private coSizeDct                       As gpcDictionary
Private coPositionDct                   As gpcDictionary
Private cbIndexIsUpToDate               As Boolean

'----- Class variables with events
Private WithEvents cpMpShpsEventsWatch  As mxMapShapesEventsWatch
Attribute cpMpShpsEventsWatch.VB_VarHelpID = -1

'----- Class enumerations
Private Enum ceARR_MAPSHP_COL_ATTRIBTS
    ceARR_MAPSHP_COL_ATTRIBTS_NAME = 0
    ceARR_MAPSHP_COL_ATTRIBTS_TOP
    ceARR_MAPSHP_COL_ATTRIBTS_LEFT
    ceARR_MAPSHP_COL_ATTRIBTS_HEIGHT
    ceARR_MAPSHP_COL_ATTRIBTS_WIDTH
    ceARR_MAPSHP_COL_ATTRIBTS_FILLCOLOR
    ceARR_MAPSHP_COL_ATTRIBTS_FILLVISIBLE
    ceARR_MAPSHP_COL_ATTRIBTS_LINECOLOR
    ceARR_MAPSHP_COL_ATTRIBTS_LINEVISIBLE
    ceARR_MAPSHP_COL_ATTRIBTS_FONTSIZE
    ceARR_MAPSHP_COL_ATTRIBTS_FONTCOLOR
End Enum


'----------------------------------------------------------
' Public enumerations
'----------------------------------------------------------

'Warning: order of enumeration must match order of strings in mxMapShapes>InitMapShapesAttributesTable
'Warning: ceRNG_BACKUP_COL enumeration must match this one
'N.B:     enum is 1-based as lists index in gpcTable is 1-based
Public Enum peTBL_LSKEYS_MSHPATTS
    peTBL_MSHPATTS_TEXT = 1
    peTBL_MSHPATTS_RAWVALUE
    peTBL_MSHPATTS_TEXTVISIBLE
    peTBL_MSHPATTS_ISTEXTNUMERIC
    peTBL_MSHPATTS_DIGITSCOUNT
    peTBL_MSHPATTS_ISNUMBERFORMATINPERCENT
    peTBL_MSHPATTS_NUMBERFORMAT
    peTBL_MSHPATTS_WORDWRAP
    peTBL_MSHPATTS_FONTCOLOR
    peTBL_MSHPATTS_FONTSIZE
    peTBL_MSHPATTS_FILLVISIBLE
    peTBL_MSHPATTS_FILLCOLOR
    peTBL_MSHPATTS_LINECOLOR
    peTBL_MSHPATTS_LINEVISIBLE
    peTBL_MSHPATTS_POSITION
    peTBL_MSHPATTS_SHOWBUBBLESIZE
    peTBL_MSHPATTS_SHOWCATEGORYNAME
    peTBL_MSHPATTS_SHOWLEGENDKEY
    peTBL_MSHPATTS_SHOWPERCENTAGE
    peTBL_MSHPATTS_SHOWSERIESNAME
    peTBL_MSHPATTS_SHOWVALUE
    peTBL_MSHPATTS_POSITNP
    peTBL_MSHPATTS_POSITNV
    peTBL_MSHPATTS_POSITNH
    peTBL_MSHPATTS_OFFSETV
    peTBL_MSHPATTS_OFFSETH
    peTBL_MSHPATTS_ISSCTLABLVISIBLE
    peTBL_MSHPATTS_ISSCTVLUEVISIBLE
    peTBL_MSHPATTS_SCTLABELSETTING          'sector shapes : long / short label
    peTBL_MSHPATTS_SCTVALUEFONTSIZE         'sector shapes : font of the value paragraph - FONTSIZE / FONTCOLOR are the label's
    peTBL_MSHPATTS_SCTVALUEFONTCOLOR
    peTBL_MSHPATTS_FILLTRANSPARENCY         'data labels only : they are destroyed when hidden. Shapes, points, titles keep theirs in Excel
    peTBL_MSHPATTS_LINETRANSPARENCY
End Enum

'-- Formatting categories for shapes attributes reload
'   Bitmask : combine with Or, test with And
'   text, RAWVALUE and ISTEXTNUMERIC are data : never reloaded. Every other attribute maps to one category
'   Each of the 33 peTBL_MSHPATTS_* attributes maps to exactly one
Public Enum peFCT_UFRLDA_CATGRIES_OPTIONS
    peFCT_UFRLDA_CATGRIE_FONT = 1           '-- FONTCOLOR, FONTSIZE, SCTVALUEFONTSIZE, SCTVALUEFONTCOLOR
    peFCT_UFRLDA_CATGRIE_TEXT = 2           '-- the text format : DIGITSCOUNT, ISNUMBERFORMATINPERCENT, NUMBERFORMAT, WORDWRAP, SCTLABELSETTING
    peFCT_UFRLDA_CATGRIE_FILL = 4           '-- FILLVISIBLE, FILLCOLOR, FILLTRANSPARENCY
    peFCT_UFRLDA_CATGRIE_LINE = 8           '-- LINEVISIBLE, LINECOLOR, LINETRANSPARENCY
    peFCT_UFRLDA_CATGRIE_POSITION = 16      '-- POSITNP/V/H, OFFSETV/H, POSITION (label)
    peFCT_UFRLDA_CATGRIE_VISIBILITY = 32    '-- TEXTVISIBLE, ISSCTLABLVISIBLE, ISSCTVLUEVISIBLE
    peFCT_UFRLDA_CATGRIE_LABELCONTENT = 64  '-- show* (Value, Percentage, SeriesName, CategoryName, LegendKey, BubbleSize)
End Enum


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get Count()
    PopulateIfNeeded
    Count = ciMapShapes.Count
End Property

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
    PopulateIfNeeded
    Set NewEnum = ciMapShapes.[_NewEnum]
End Property

Public Property Get Item(ByVal vIndexOrInstanceUID As Variant) As Variant
Attribute Item.VB_UserMemId = 0
    PopulateIfNeeded
    Set Item = ciMapShapes.Item(vIndexOrInstanceUID)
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
    'cascade to the events watch (built in Class_Initialize)
    If Not Me.MapShapesEventsWatch Is Nothing Then Set Me.MapShapesEventsWatch.ParentMap = mxParentMap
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
'MapShapesAttributesTable
''''''''''''''
Public Property Get MapShapesAttributesTable() As gpcTable
    Set MapShapesAttributesTable = cpMapShapesAttributesTable
End Property

''''''''''''''
'ByLevelAndTypeTokenID
''''''''''''''
'   Set-like query : returns the shapes of one level and one type token, as a possibly empty
'   set (Array()). An absent level or token is a legitimate state since partial drawings is possible : iterators just do nothing.
'   This is a selection query - identity lookups (item) stay fail-loud.
''''''''''''''
Public Property Get ByLevelAndTypeTokenID(ByVal sLvl As String, ByVal sTypeTokenID As String) As Variant()

    On Error GoTo ErrH:

    PopulateIfNeeded

    If Not cpByLevelAndTypeTokenID.Exists(sLvl) Then
        ByLevelAndTypeTokenID = Array()
    ElseIf Not cpByLevelAndTypeTokenID.Item(sLvl).Exists(sTypeTokenID) Then
        ByLevelAndTypeTokenID = Array()
    Else
        ByLevelAndTypeTokenID = cpByLevelAndTypeTokenID.Item(sLvl).Item(sTypeTokenID).Items
    End If

    Exit Property
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapes.ByLevelAndTypeTokenID(Get)", Err.Description, Erl

End Property

''''''''''''''
' MapShapesEventsWatch
''''''''''''''
Public Property Set MapShapesEventsWatch(ByVal mxMapShapesEventsWatch As mxMapShapesEventsWatch)
    Set cpMpShpsEventsWatch = mxMapShapesEventsWatch
End Property

Public Property Get MapShapesEventsWatch() As mxMapShapesEventsWatch
    Set MapShapesEventsWatch = cpMpShpsEventsWatch
End Property

''''''''''''''
' HasFormattingSnapshot
''''''''''''''
Public Property Get HasFormattingSnapshot() As Boolean
    HasFormattingSnapshot = Not cpFormattingSnapshot Is Nothing
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Rebuilds the MapShapes flat collection from every shape family of the
'                   parent map, then rebuilds the by-level/by-type index dictionary
'-- Prerequisites : Me>Parent's shape collections are loaded (SectorShapes, DataShapes,
'                   BackgroundShapes, GeocodedShapes, LegendShapes)
'-- Invoked       : Me>PopulateIfNeeded ; mxMaps>LoadMap
'-- Args          : none
'----------------------------------------------------------
Public Sub Populate()

    On Error GoTo ErrH:

Dim mxSctShp    As mxSectorShape
Dim mxDShp      As Object 'mxDataShape
Dim mxBgdShp    As mxBackgroundShape
Dim mxGcdObjShp As mxGeoCodedShape
Dim mxLgdShp    As mxLegendShape
    
    Set ciMapShapes = New Collection
    
    With Me.Parent
    
'---- SectorShape objects
    For Each mxSctShp In .SectorShapes
        Me.AddMapShape mxSctShp
    Next

'---- DataShape objects
    If .DataShapes.Count > 0 Then
        For Each mxDShp In .DataShapes
            Me.AddMapShape mxDShp
        Next
    End If

'---- BackgroundShape objects
    If .BackgroundShapes.Count > 0 Then
        For Each mxBgdShp In .BackgroundShapes
            Me.AddMapShape mxBgdShp
        Next
    End If

'---- GeocodedObject objects
    If .GeocodedShapes.AreGeocodedShapesDrawn Then
        For Each mxGcdObjShp In .GeocodedShapes
            Me.AddMapShape mxGcdObjShp
        Next
    End If

'---- LegendShape objects
    If .LegendShapes.Count > 0 Then
        For Each mxLgdShp In .LegendShapes
            Me.AddMapShape mxLgdShp
        Next
    End If


    End With
    
'---- Sets ByLevelAndTypeTokenID dictionary
    Dim vItem As Variant
    Dim sTypeTokenID As String

    Set cpByLevelAndTypeTokenID = Nothing
    Set cpByLevelAndTypeTokenID = New gpcDictionary

    For Each vItem In ciMapShapes
        sTypeTokenID = Me.MapIDsHandler.GetDataShapeTypeTokenID(vItem.InstanceUID)
        
        If Not cpByLevelAndTypeTokenID.Exists(vItem.Level) Then _
            cpByLevelAndTypeTokenID.Add vItem.Level, New gpcDictionary
        
        If Not cpByLevelAndTypeTokenID.Item(vItem.Level).Exists(sTypeTokenID) Then _
            cpByLevelAndTypeTokenID.Item(vItem.Level).Add sTypeTokenID, New gpcDictionary
        
        If Not cpByLevelAndTypeTokenID.Item(vItem.Level).Item(sTypeTokenID).Exists(vItem.InstanceUID) Then _
            cpByLevelAndTypeTokenID.Item(vItem.Level).Item(sTypeTokenID).Add vItem.InstanceUID, vItem
    Next

'---- Resets collection index flag
    cbIndexIsUpToDate = True

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapes.Populate", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Adds one mxMapShape implementer to the collection, keyed by its InstanceUID
'-- Prerequisites : none
'-- Invoked       : Me>Populate
'-- Args          : vMapShape = any object implementing mxMapShape
'----------------------------------------------------------
Public Sub AddMapShape(ByRef vMapShape)

    On Error GoTo ErrH:

    ciMapShapes.Add vMapShape, vMapShape.InstanceUID

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapes.AddMapShape", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Marks the collection and every layer list stale. Both rebuild lazily, each at its next read
'-- Prerequisites : none
'-- Invoked       : mxBackgroundShapes (4 procedures) ; mxDataShapes (5 procedures) ;
'                   mxGeoCodedShapes>DeleteAllObjects, >DrawAllGCShapes ; mxLegendShapes (4 procedures) ;
'                   mxMap>RollbackDShpTypesDataDShapes ; mxSectorsGroups>DeleteGroupsDataShapes,
'                   >RenameSectorLevelObjects ; mxSectorShapes>CreateAllSectorShapes
'-- N.B           : a layer's list is derived from this collection (mxLayer>Update scans it) : a rebuild
'                   here leaves the layers with stale keys, and their own staleness flag covers the manual
'                   z-order moves only
'----------------------------------------------------------
Public Sub Update()

    On Error GoTo ErrH:

Dim mxL As mxLayer

    cbIndexIsUpToDate = False

    If Not Me.ParentMap Is Nothing Then
        If Not Me.ParentMap.Layers Is Nothing Then
            For Each mxL In Me.ParentMap.Layers
                mxL.Invalidate
            Next
        End If
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapes.Update", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Rebuilds the index if a prior Update marked it stale
'-- Prerequisites : none
'-- Invoked       : Me>ByLevelAndTypeTokenID, >Count, >Item, >NewEnum
'-- Args          : none
'----------------------------------------------------------
Private Sub PopulateIfNeeded()
    If Not cbIndexIsUpToDate Then Populate
End Sub

'----------------------------------------------------------
'-- Purpose       : Empties the collection and the derived caches. The instance stays usable (fresh empty stores, not Nothing)
'-- Prerequisites : none
'-- Invoked       : mxMap>ReleaseMap
'-- Args          : none
'----------------------------------------------------------
Public Sub Clear()

    On Error GoTo ErrH:

    Set ciMapShapes = New Collection

    Set cpByLevelAndTypeTokenID = New gpcDictionary
    Set coSizeDct = New gpcDictionary
    Set coPositionDct = New gpcDictionary
    
    cbIndexIsUpToDate = False

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapes.Clear", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Creates table for storing MapShape objects attributes
'-- Prerequisites : none
'-- Invoked       : mxMap>DrawMap
'-- Args          : none
'----------------------------------------------------------
Public Sub InitMapShapesAttributesTable()

    On Error GoTo ErrH:
    
Dim avTmp()
Dim vItem As Variant

    '-- the same table is emptied, never replaced : it knows the backup block it was read from or written to,
    '   which gpcTable>ToSheet clears at the next save
    If cpMapShapesAttributesTable Is Nothing Then Set cpMapShapesAttributesTable = New gpcTable Else cpMapShapesAttributesTable.Clear

    With cpMapShapesAttributesTable
    
    'Warning: order of items in array must match order in peTBL_LSKEYS_MSHPATTS. See class declarations.
    avTmp = Array( _
        "Text", "RawValue", "TextVisible", _
        "IsTextNumeric", "DigitsCount", "IsNumberFormatInPercent", "NumberFormat", _
        "WordWrap", _
        "FontColor", "FontSize", _
        "FillVisible", "FillColor", _
        "LineColor", "LineVisible", _
        "Position", _
        "ShowBubbleSize", _
        "ShowCategoryName", _
        "ShowLegendKey", _
        "ShowPercentage", _
        "ShowSeriesName", _
        "ShowValue", _
        "PositnP", "PositnV", "PositnH", _
        "OffsetV", "OffsetH", _
        "IsSctLablVisible", "IsSctLablVlueVisible", _
        "SctLabelSetting", "SctValueFontSize", "SctValueFontColor", _
        "FillTransparency", "LineTransparency")
    
    For Each vItem In avTmp
        .AddNewList vItem
    Next
    
    End With
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapes.InitMapShapesAttributesTable", Err.Description, Erl

End Sub


'----------------------------------------------------------
'-- Purpose       : saves MapShape objects attributes to backup sheet
'-- Prerequisites : none
'-- Invoked       : mxAppEventsManager>coAppEvent_WorkbookBeforeClose ; mxDataShapes (4 procedures)
'                   ; mxGeoCodedShapes>DrawAllGCShapes, >ShowLabels ; mxMap>DrawMap, >ApplyDataToMap ; mxMaps>UnSetActiveMap ;
'                   mxUfCtrlEventsHReloadShpAttribs>ApplyReload ; ufFormatting2>UserForm_QueryClose ;
'                   mxSectorsGroups>RecalculateGroupValuesOfType
'-- Args          : none
'----------------------------------------------------------
Public Sub SaveMapShapesAttributesTable()

    On Error GoTo ErrH:
    
    Me.ParentMap.MapBackupSheet.SaveTableMapShapesAttributes
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapes.SaveMapShapesAttributesTable", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Loads MapShape objects attributes from backup sheet
'-- Prerequisites : Backup on sheet
'-- Invoked       : mxMaps>LoadMap
'-- Args          : none
'----------------------------------------------------------
Public Sub LoadMapShapesAttributesTable()

    On Error GoTo ErrH:

    If cpMapShapesAttributesTable Is Nothing Then Set cpMapShapesAttributesTable = New gpcTable
    Me.ParentMap.MapBackupSheet.LoadTableMapShapesAttributes cpMapShapesAttributesTable
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapes.LoadMapShapesAttributesTable", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Removes from the attributes table every row of one token : the shapes whose UID
'                   ends with it, and the series labels of the series it names
'-- Prerequisites : Me>MapShapesAttributesTable is not Nothing
'-- Invoked       : mxDataShapes>DeleteSectorLabelDataShapes, >ModifyDataShapes, >ModifyDataShapesChartType
'-- Args          : sTokenID - a DataShapeTypeToken ID, fixed-width (e.g. _barCht_C02, _sctLbl_D00)
'-- N.B           : the two key forms, as their writers build them : a data shape row is keyed by its
'                   ShapeUID, which ends with its token (mxDataShape) ; a series label row by the series
'                   UID & "_" & the point index (mxDataSeriesLabels, mxDataChart), the series UID ending
'                   with its token. Tokens are fixed-width : neither form can match a neighbouring token
'-- N.B           : by token, never by type part (e.g. _barCht) : every series of one chart family shares
'                   it, a purge by type part would empty the other series
'----------------------------------------------------------
Public Sub RemoveTokenFromMapShapesAttributesTable(ByVal sTokenID As String)

    On Error GoTo ErrH:

Dim vKey        As Variant
Dim sKey        As String
Dim dctToDrop   As gpcDictionary

    '-- Collects the matching row keys first : a row cannot be removed while the keys are enumerated
    Set dctToDrop = New gpcDictionary
    For Each vKey In Me.MapShapesAttributesTable.RowsHeaders.Keys
        sKey = CStr(vKey)
        If Right$(sKey, Len(sTokenID)) = sTokenID _
           Or sKey Like "*" & sTokenID & "_#*" Then dctToDrop(vKey) = True
    Next vKey
    '-- then one batch removal : row by row, thousands of sector labels would freeze Excel
    Me.MapShapesAttributesTable.RemoveRows dctToDrop

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapes.RemoveTokenFromMapShapesAttributesTable", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Takes an in-memory snapshot of the current formatting attributes, to undo later
'                   formatting changes (the "Restore" ribbon action). Overwrites the previous snapshot ; dropped
'                   when the map is left (ClearFormattingSnapshot).
'-- Prerequisites : Me>MapShapesAttributesTable is not Nothing (map drawn or loaded)
'-- Invoked       : mmodCustomRibbon>RCbSaveShapesAttributes
'-- Args          : none
'----------------------------------------------------------
Public Sub SaveFormattingSnapshot()
    
    On Error GoTo ErrH:
    
    Set cpFormattingSnapshot = cpMapShapesAttributesTable.Clone
    Set cpColoringSnapshot = Me.ParentMap.MapColoring.SettingsForColoring.Clone
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapes.SaveFormattingSnapshot", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Selective undo. For each shape, merges the chosen categories from the
'                   snapshot into the live table (attribute by attribute), then re-applies
'                   them to the shape. Non-chosen categories keep their modified state in
'                   both table and shape. Persist with SaveMapShapesAttributesTable on close.
'-- Prerequisites : Me>HasFormattingSnapshot = True (exits silently otherwise)
'-- Invoked       : mxUfCtrlEventsHReloadShpAttribs>ApplyReload
'-- Args          : dctSelection = key = a row of the reload form (a family : type part + serial),
'                   value = Long bitmask of its ticked categories
'-- N.B           : a shape belongs to a row by its type part and serial, whatever its object-type
'                   letter (Me>FamilyMask). The sector shapes answer two rows : colors and sector labels.
'                   Sector colors come back through the coloring (mxMapColoring>RestoreSettingsForColoring) :
'                   the coloring paints the shapes directly, the attributes table never holds them
'----------------------------------------------------------
Public Sub RestoreFormattingSnapshot(ByVal dctSelection As gpcDictionary)

    On Error GoTo ErrH:

Dim mxIDsH          As mxMapIDsHandler
Dim mxSctShp        As mxSectorShape
Dim mxDShp          As mxDataShape
Dim mxDSLbl         As mxDataSeriesLabel
Dim mxBgdShp        As mxBackgroundShape
Dim mxGcdShp        As mxGeoCodedShape
Dim vKey            As Variant
Dim sTokenID        As String
Dim sLblTokenID     As String
Dim lMask           As Long
Dim lLblMask        As Long
Dim bRecolor        As Boolean

    If cpFormattingSnapshot Is Nothing Then Exit Sub

    Set mxIDsH = Me.ParentMap.MapIDsHandler

    '-- a row asks only what its family can reload
    For Each vKey In dctSelection.Keys
        If (dctSelection(vKey) And Not ReloadableCategories(CStr(vKey))) <> 0 Then _
            Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxMapShapes.RestoreFormattingSnapshot", _
                      "Row " & vKey & " asks the categories " & dctSelection(vKey) & _
                      ", its family reloads " & ReloadableCategories(CStr(vKey))
    Next vKey

    Me.ParentMap.LoadingInProgress = True

    '-- Sectors : the colors row, and the sector labels row but its position (a label shape's). Their fill
    '   belongs to the coloring : repainted below from its restored settings, never read in the attributes table
    lMask = FamilyMask(dctSelection, mxIDsH.SetMapShapeType(peSector, peColor), vbNullString) _
         Or (FamilyMask(dctSelection, mxIDsH.SetMapShapeType(peSector, peLabel), vbNullString) _
             And Not peFCT_UFRLDA_CATGRIE_POSITION)
    bRecolor = (lMask And peFCT_UFRLDA_CATGRIE_FILL) <> 0
    lMask = lMask And Not peFCT_UFRLDA_CATGRIE_FILL
    If lMask <> 0 Then
        For Each mxSctShp In Me.ParentMap.SectorShapes
            MergeSnapshotAttributes mxSctShp.InstanceUID, lMask
            mxSctShp.ReloadFormatting lMask
        Next mxSctShp
    End If

    '-- Data shapes (charts, sector labels, autonomous labels) and the series labels of the charts
    For Each mxDShp In Me.ParentMap.DataShapes
        sTokenID = mxDShp.DataShapeTypeTokenID
        lMask = FamilyMask(dctSelection, mxIDsH.GetDataShapeTypeFromID(sTokenID), mxIDsH.GetIDSerialNumber(sTokenID))
        If lMask <> 0 Then
            MergeSnapshotAttributes mxDShp.InstanceUID, lMask
            mxDShp.ReloadFormatting lMask
        End If
        sLblTokenID = mxIDsH.GetChartLabelTokenID(sTokenID)
        If Len(sLblTokenID) > 0 Then
            lLblMask = FamilyMask(dctSelection, mxIDsH.GetDataShapeTypeFromID(sLblTokenID), mxIDsH.GetIDSerialNumber(sLblTokenID))
            If lLblMask <> 0 Then
                If Not mxDShp.DataChart Is Nothing Then
                    For Each mxDSLbl In mxDShp.DataChart.DataSeriesLabels
                        MergeSnapshotAttributes mxDSLbl.InstanceUID, lLblMask
                        mxDSLbl.ReloadFormatting lLblMask
                    Next mxDSLbl
                End If
            End If
        End If
    Next mxDShp

    '-- Backgrounds
    lMask = FamilyMask(dctSelection, mxIDsH.SetMapShapeType(peBackground, peShape), vbNullString)
    If lMask <> 0 Then
        For Each mxBgdShp In Me.ParentMap.BackgroundShapes
            MergeSnapshotAttributes mxBgdShp.InstanceUID, lMask
            mxBgdShp.ReloadFormatting lMask
        Next mxBgdShp
    End If

    '-- Geocoded objects
    lMask = FamilyMask(dctSelection, mxIDsH.SetMapShapeType(peGeocodedObject, peShape), vbNullString)
    If lMask <> 0 Then
        For Each mxGcdShp In Me.ParentMap.GeocodedShapes
            MergeSnapshotAttributes mxGcdShp.InstanceUID, lMask
            mxGcdShp.ReloadFormatting lMask
        Next mxGcdShp
    End If

    Me.ParentMap.LoadingInProgress = False

    '-- Sector colors : the snapshot's coloring settings, then every layer repainted on them - map and
    '   legends agree ; no new classification, the thresholds are the snapshot's
    If bRecolor Then
        With Me.ParentMap.MapColoring
            .RestoreSettingsForColoring cpColoringSnapshot
            .ColorAllSectors False
        End With
    End If

    Exit Sub

ErrH:
    Me.ParentMap.LoadingInProgress = False
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapes.RestoreFormattingSnapshot", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Drops the formatting snapshot (called when leaving the map)
'-- Prerequisites : none
'-- Invoked       : mxAppEventsManager>coAppEvent_SheetActivate
'-- Args          : none
'----------------------------------------------------------
Public Sub ClearFormattingSnapshot()
    
    On Error GoTo ErrH:
    Set cpFormattingSnapshot = Nothing
    Set cpColoringSnapshot = Nothing
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapes.ClearFormattingSnapshot", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : The categories a family of the reload form can reload : what the ReloadFormatting
'                   of its shapes applies
'-- Prerequisites : none
'-- Invoked       : Me>RestoreFormattingSnapshot ; ufReloadShapesAttributes>AddGridRow
'-- Args          : sRowKey - a row of the reload form (a type, a chart-label token, the background or
'                   geocoded suffix)
'-- Returns       : the bitmask of the reloadable categories ; raises on an unknown family
'----------------------------------------------------------
Public Function ReloadableCategories(ByVal sRowKey As String) As peFCT_UFRLDA_CATGRIES_OPTIONS

    On Error GoTo ErrH:

    With Me.MapIDsHandler
        Select Case .GetDataShapeTypeFromID(sRowKey)

            Case .SetMapShapeType(peSector, peColor)
                ReloadableCategories = peFCT_UFRLDA_CATGRIE_FILL Or peFCT_UFRLDA_CATGRIE_LINE

            Case .SetMapShapeType(peSector, peLabel)
                ReloadableCategories = peFCT_UFRLDA_CATGRIE_FONT Or peFCT_UFRLDA_CATGRIE_TEXT _
                                    Or peFCT_UFRLDA_CATGRIE_POSITION Or peFCT_UFRLDA_CATGRIE_VISIBILITY

            Case .SetMapShapeType(peBar, peChart), .SetMapShapeType(peCircle, peChart), _
                 .SetMapShapeType(pePie, peChart), .SetMapShapeType(peLabelShape, peLabel)
                ReloadableCategories = peFCT_UFRLDA_CATGRIE_FONT Or peFCT_UFRLDA_CATGRIE_TEXT _
                                    Or peFCT_UFRLDA_CATGRIE_FILL Or peFCT_UFRLDA_CATGRIE_LINE _
                                    Or peFCT_UFRLDA_CATGRIE_POSITION Or peFCT_UFRLDA_CATGRIE_VISIBILITY

            Case .SetMapShapeType(peBar, peLabel), .SetMapShapeType(peCircle, peLabel), _
                 .SetMapShapeType(pePie, peLabel)
                ReloadableCategories = peFCT_UFRLDA_CATGRIE_FONT Or peFCT_UFRLDA_CATGRIE_TEXT _
                                    Or peFCT_UFRLDA_CATGRIE_FILL Or peFCT_UFRLDA_CATGRIE_LINE _
                                    Or peFCT_UFRLDA_CATGRIE_POSITION Or peFCT_UFRLDA_CATGRIE_LABELCONTENT

            Case .SetMapShapeType(peBackground, peShape)
                ReloadableCategories = peFCT_UFRLDA_CATGRIE_FILL Or peFCT_UFRLDA_CATGRIE_LINE

            Case .SetMapShapeType(peGeocodedObject, peShape)
                ReloadableCategories = peFCT_UFRLDA_CATGRIE_FONT Or peFCT_UFRLDA_CATGRIE_TEXT _
                                    Or peFCT_UFRLDA_CATGRIE_FILL Or peFCT_UFRLDA_CATGRIE_LINE _
                                    Or peFCT_UFRLDA_CATGRIE_VISIBILITY

            Case Else
                Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxMapShapes.ReloadableCategories", _
                          "No reload family for the row " & sRowKey

        End Select
    End With

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapes.ReloadableCategories", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The category of a reload-form control function (a column of the grid)
'-- Prerequisites : none
'-- Invoked       : mxUfCtrlEventsHReloadShpAttribs>ApplyReload, >RouteCmdBtnClick ;
'                   ufReloadShapesAttributes>AddGridRow
'-- Args          : sFunction - a control function (mxMapIDsHandler>GetControlFunction)
'-- Returns       : the category bit ; 0 when the function is no category
'----------------------------------------------------------
Public Function CategoryBitOfFunction(ByVal sFunction As String) As peFCT_UFRLDA_CATGRIES_OPTIONS

    On Error GoTo ErrH:

    With Me.MapIDsHandler
        Select Case sFunction
            Case .SetControlFunction(peCatFont): CategoryBitOfFunction = peFCT_UFRLDA_CATGRIE_FONT
            Case .SetControlFunction(peCatText): CategoryBitOfFunction = peFCT_UFRLDA_CATGRIE_TEXT
            Case .SetControlFunction(peCatFill): CategoryBitOfFunction = peFCT_UFRLDA_CATGRIE_FILL
            Case .SetControlFunction(peCatLine): CategoryBitOfFunction = peFCT_UFRLDA_CATGRIE_LINE
            Case .SetControlFunction(peCatPosn): CategoryBitOfFunction = peFCT_UFRLDA_CATGRIE_POSITION
            Case .SetControlFunction(peCatVisb): CategoryBitOfFunction = peFCT_UFRLDA_CATGRIE_VISIBILITY
            Case .SetControlFunction(peCatLblC): CategoryBitOfFunction = peFCT_UFRLDA_CATGRIE_LABELCONTENT
        End Select
    End With

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapes.CategoryBitOfFunction", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The categories ticked for a family : the rows of the same type part and serial
'-- Prerequisites : none
'-- Invoked       : Me>RestoreFormattingSnapshot
'-- Args          : dctSelection - the form's selection : row key -> bitmask
'                   sTypePart    - the family's type part (e.g. _barCht)
'                   sSerial      - its serial ; "" for a family that has one row (sectors, backgrounds,
'                                  geocoded objects)
'-- Returns       : the Long bitmask, 0 when nothing is ticked for the family
'----------------------------------------------------------
Private Function FamilyMask( _
    ByVal dctSelection As gpcDictionary, _
    ByVal sTypePart As String, _
    ByVal sSerial As String) As Long

    On Error GoTo ErrH:

Dim vKey    As Variant

    If dctSelection Is Nothing Then Exit Function
    If Len(sTypePart) = 0 Then Exit Function

    With Me.MapIDsHandler
        For Each vKey In dctSelection.Keys
            If .GetDataShapeTypeFromID(CStr(vKey)) = sTypePart Then
                If Len(sSerial) = 0 Then
                    FamilyMask = FamilyMask Or dctSelection(vKey)
                ElseIf .GetIDSerialNumber(CStr(vKey)) = sSerial Then
                    FamilyMask = FamilyMask Or dctSelection(vKey)
                End If
            End If
        Next vKey
    End With

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapes.FamilyMask", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Merges from the snapshot into the live table only the attributes of the chosen categories
'-- Prerequisites : Me>MapShapesAttributesTable and the snapshot are not Nothing
'-- Invoked       : Me>RestoreFormattingSnapshot
'-- Args          : sUID = shape InstanceUID ; eCategories = bitmask of categories to merge
'----------------------------------------------------------
Private Sub MergeSnapshotAttributes(ByVal sUID As String, ByVal eCategories As peFCT_UFRLDA_CATGRIES_OPTIONS)

    On Error GoTo ErrH:

    If (eCategories And peFCT_UFRLDA_CATGRIE_FONT) <> 0 Then
        CopyAttrFromSnapshot peTBL_MSHPATTS_FONTCOLOR, sUID
        CopyAttrFromSnapshot peTBL_MSHPATTS_FONTSIZE, sUID
        CopyAttrFromSnapshot peTBL_MSHPATTS_SCTVALUEFONTSIZE, sUID
        CopyAttrFromSnapshot peTBL_MSHPATTS_SCTVALUEFONTCOLOR, sUID
    End If
    If (eCategories And peFCT_UFRLDA_CATGRIE_TEXT) <> 0 Then     'the format only : the text is data
        CopyAttrFromSnapshot peTBL_MSHPATTS_DIGITSCOUNT, sUID
        CopyAttrFromSnapshot peTBL_MSHPATTS_ISNUMBERFORMATINPERCENT, sUID
        CopyAttrFromSnapshot peTBL_MSHPATTS_NUMBERFORMAT, sUID
        CopyAttrFromSnapshot peTBL_MSHPATTS_WORDWRAP, sUID
        CopyAttrFromSnapshot peTBL_MSHPATTS_SCTLABELSETTING, sUID
    End If
    If (eCategories And peFCT_UFRLDA_CATGRIE_FILL) <> 0 Then
        CopyAttrFromSnapshot peTBL_MSHPATTS_FILLVISIBLE, sUID
        CopyAttrFromSnapshot peTBL_MSHPATTS_FILLCOLOR, sUID
        CopyAttrFromSnapshot peTBL_MSHPATTS_FILLTRANSPARENCY, sUID
    End If
    If (eCategories And peFCT_UFRLDA_CATGRIE_LINE) <> 0 Then
        CopyAttrFromSnapshot peTBL_MSHPATTS_LINEVISIBLE, sUID
        CopyAttrFromSnapshot peTBL_MSHPATTS_LINECOLOR, sUID
        CopyAttrFromSnapshot peTBL_MSHPATTS_LINETRANSPARENCY, sUID
    End If
    If (eCategories And peFCT_UFRLDA_CATGRIE_POSITION) <> 0 Then
        CopyAttrFromSnapshot peTBL_MSHPATTS_POSITION, sUID
        CopyAttrFromSnapshot peTBL_MSHPATTS_POSITNP, sUID
        CopyAttrFromSnapshot peTBL_MSHPATTS_POSITNV, sUID
        CopyAttrFromSnapshot peTBL_MSHPATTS_POSITNH, sUID
        CopyAttrFromSnapshot peTBL_MSHPATTS_OFFSETV, sUID
        CopyAttrFromSnapshot peTBL_MSHPATTS_OFFSETH, sUID
    End If
    If (eCategories And peFCT_UFRLDA_CATGRIE_VISIBILITY) <> 0 Then
        CopyAttrFromSnapshot peTBL_MSHPATTS_TEXTVISIBLE, sUID
        CopyAttrFromSnapshot peTBL_MSHPATTS_ISSCTLABLVISIBLE, sUID
        CopyAttrFromSnapshot peTBL_MSHPATTS_ISSCTVLUEVISIBLE, sUID
    End If
    If (eCategories And peFCT_UFRLDA_CATGRIE_LABELCONTENT) <> 0 Then
        CopyAttrFromSnapshot peTBL_MSHPATTS_SHOWBUBBLESIZE, sUID
        CopyAttrFromSnapshot peTBL_MSHPATTS_SHOWCATEGORYNAME, sUID
        CopyAttrFromSnapshot peTBL_MSHPATTS_SHOWLEGENDKEY, sUID
        CopyAttrFromSnapshot peTBL_MSHPATTS_SHOWPERCENTAGE, sUID
        CopyAttrFromSnapshot peTBL_MSHPATTS_SHOWSERIESNAME, sUID
        CopyAttrFromSnapshot peTBL_MSHPATTS_SHOWVALUE, sUID
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapes.MergeSnapshotAttributes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Copies one attribute of one shape from the snapshot into the live table
'-- Prerequisites : Me>MapShapesAttributesTable and the snapshot are not Nothing
'-- Invoked       : Me>MergeSnapshotAttributes
'-- Args          : eAttr = attribute list key ; sUID = shape InstanceUID
'----------------------------------------------------------
Private Sub CopyAttrFromSnapshot(ByVal eAttr As peTBL_LSKEYS_MSHPATTS, ByVal sUID As String)
    
    On Error GoTo ErrH:
    cpMapShapesAttributesTable.Item(eAttr, sUID) = cpFormattingSnapshot.Item(eAttr, sUID)
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapes.CopyAttrFromSnapshot", Err.Description, Erl
End Sub


'----------------------------------------------------------
' Events (Class objects)
'----------------------------------------------------------

Private Sub cpMpShpsEventsWatch_Created(ByRef o As Object)
    
    On Error GoTo ErrH:
    
Dim oShp As Object 'Shape

    Set oShp = o
    coSizeDct(o.Name) = GetSize(oShp)
    coPositionDct(o.Name) = GetPosition(oShp)

    '-- Updates layers
    Me.Parent.Layers.ReAnchorLayers

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxMapShapes.cpMpShpsEventsWatch_Created", Err.Description, Erl

End Sub

Private Sub cpMpShpsEventsWatch_Deleted(ByVal sObjctName As String)
    
    On Error GoTo ErrH:
    
    Select Case True

    '-- the credits box while the product mention is due : refused, and with a message of its
    '   own. The refusal is the moment to say why the box is there and what removes the mention
    Case Me.MapIDsHandler.IsShapeACreditsBox(sObjctName) _
         And ThisWorkbook.Maps.MapsLicence.ProductMentionIsMandatory
        MsgBox GetText("MBX_USRWARNG_MSG_TEXT_CANCELCREDITSDELETION"), vbExclamation
        Application.Undo

    '-- any other map object : refused as before
    Case Me.MapIDsHandler.HasIDAMapObjectPrefix(sObjctName) _
         And Not Me.MapIDsHandler.IsShapeACreditsBox(sObjctName)
        MsgBox GetText("MBX_USRWARNG_MSG_TEXT_CANCELSHAPEDELETION"), vbExclamation
        Application.Undo

    Case Else
        '-- the credits box under a licence covering this release lands here : we do not police a paying customer's own map.
        '   The data attribution stays owed whatever the regime, and the message says so
        If Me.MapIDsHandler.IsShapeACreditsBox(sObjctName) Then _
            MsgBox GetText("MBX_USRWARNG_MSG_TEXT_CREDITSDELETEDLICENSED"), vbInformation

        '-- Geometry caches hold first-level shapes only : a deleted group member is
        '   legitimately absent from them
        If coSizeDct.Exists(sObjctName) Then coSizeDct.Remove sObjctName
        If coPositionDct.Exists(sObjctName) Then coPositionDct.Remove sObjctName

        '-- Updates layers
        Me.Parent.Layers.ReAnchorLayers

    End Select
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxMapShapes.cpMpShpsEventsWatch_Deleted", Err.Description, Erl

End Sub

Private Sub cpMpShpsEventsWatch_Duplicated(o As Object)

    On Error GoTo ErrH:

Dim oShp     As Object
Dim sShpName As String

    Set oShp = o
    sShpName = oShp.Name
    
    If Me.MapIDsHandler.HasIDAMapObjectPrefix(sShpName) Then
        If MsgBox(sShpName & vbCrLf & GetText("MBX_USRWARNG_MSG_TEXT_RENAMEDUPLICATEDITEM"), vbOKCancel) = vbOK Then
            oShp.Name = oShp.Name & "_" & Int(Rnd() * 1000)
            coSizeDct(oShp.Name) = GetSize(oShp)
            coPositionDct(oShp.Name) = GetPosition(oShp)
        Else
            Application.Undo
        End If
    End If

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxMapShapes.cpMpShpsEventsWatch_Duplicated", Err.Description, Erl

End Sub

Private Sub cpMpShpsEventsWatch_Renamed(ByRef oShp As Shape, ByVal sOldName As String)
    
    On Error GoTo ErrH:
    
    If Me.MapIDsHandler.HasIDAMapObjectPrefix(sOldName) Or sOldName = ThisWorkbook.Maps.GroupedMapID Then
        MsgBox GetText("MBX_USRWARNG_MSG_TEXT_CANCELSHAPERENAMING"), vbExclamation
        Application.Undo
    Else
        '-- Geometry caches hold first-level shapes only (RefreshGeometryCaches) :
        '   a renamed group member is legitimately absent -> transfer tracked entries only
        If coSizeDct.Exists(sOldName) Then
            coSizeDct.Remove sOldName
            coSizeDct(oShp.Name) = GetSize(oShp)
        End If
        If coPositionDct.Exists(sOldName) Then
            coPositionDct.Remove sOldName
            coPositionDct(oShp.Name) = GetPosition(oShp)
        End If
    End If

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxMapShapes.cpMpShpsEventsWatch_Renamed", Err.Description, Erl

End Sub

Private Sub cpMpShpsEventsWatch_Selected(ByRef o As Object)
    
    On Error GoTo ErrH:
    
    'nothing
    
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxMapShapes.cpMpShpsEventsWatch_Selected", Err.Description, Erl

End Sub

Private Sub cpMpShpsEventsWatch_Deselected(ByRef o As Object)
    
    On Error GoTo ErrH:
    
    'nothing

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxMapShapes.cpMpShpsEventsWatch_Deselected", Err.Description, Erl

End Sub

Private Sub cpMpShpsEventsWatch_ZOrderPositionChanged(ByRef o As Object)
    
    On Error GoTo ErrH:
    
Dim sShpUID As String
Dim sLayerID As String
    
    If TypeName(ThisWorkbook.Maps.ActiveMap.UForms.ActiveUForm) = "ufFormatting2" Then
        MsgBox GetText("MBX_USRWARNG_MSG_TEXT_CANCELZORDERPOSITION"), vbExclamation
        Application.Undo
    Else
        sShpUID = o.Name
        sLayerID = Me.ParentMap.MapShapes(sShpUID).LayerID
        Me.ParentMap.Layers(sLayerID).Update
    End If

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxMapShapes.cpMpShpsEventsWatch_ZOrderPositionChanged", Err.Description, Erl

End Sub

Private Sub cpMpShpsEventsWatch_VisibilityChanged(ByRef o As Object)
        
    On Error GoTo ErrH:
    
    If Not Me.MapIDsHandler.IsShapeAMapObject(o.Name) Then Exit Sub

    '-- hiding the credits box is the cheapest way round it, and the selection pane offers it in
    '   one click. Refused - but targeted : this handler mirrors visibility for every other map
    '   shape, because hiding one is a feature (ufShapesVisibility). Twin refusal for the ribbon's
    '   hide button, which suspends the watch : mmodCustomRibbon>SetMapItemVisible
    If Me.MapIDsHandler.IsShapeACreditsBox(o.Name) _
       And Not o.Visible _
       And ThisWorkbook.Maps.MapsLicence.ProductMentionIsMandatory Then
       '-- put back under a suspended watch : setting Visible from inside a watch handler would
        '   otherwise be diffed as a new change on the next tick
        Me.MapShapesEventsWatch.SuspendWatching
        o.Visible = msoTrue
        Me.MapShapesEventsWatch.ResumeWatching
        MsgBox GetText("MBX_USRWARNG_MSG_TEXT_CANCELCREDITSHIDING"), vbExclamation
        Exit Sub
    End If

    Me.Item(o.Name).Visible = o.Visible
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxMapShapes.cpMpShpsEventsWatch_VisibilityChanged", Err.Description, Erl

End Sub

Private Sub cpMpShpsEventsWatch_ShapeOnAction(ByRef o As Object)
    
    On Error GoTo ErrH:
    
Dim oMember                 As Object
Dim vShape                  As Variant
Dim sShapeName              As String
Dim bLockedMemberMoved      As Boolean
Dim bLocationOrSizeChanged  As Boolean
Dim sOldPosition            As String
Dim sOldSize                As String

    If TypeName(o) = "ChartArea" Then Set o = o.Parent.Parent

    '-- Case multi-selection: one locked member whose geometry moved vetoes the whole action ; every tracked
    '   member's caches are then re-synced (idempotent refusal, as the single path)
    If TypeName(o) = "DrawingObjects" Then
        '-- Mass-selection carve-out : see mxMapShapesEventsWatch.MassSelectionSkipCount
        If o.ShapeRange.Count > Me.MapShapesEventsWatch.MassSelectionSkipCount Then Exit Sub
        For Each oMember In o.ShapeRange
            If coSizeDct.Exists(oMember.Name) Then
                If GetSize(oMember) <> coSizeDct(oMember.Name) _
                Or GetPosition(oMember) <> coPositionDct(oMember.Name) Then
                    If GeometryLocked(oMember) Then
                        bLockedMemberMoved = True
                        Exit For
                    End If
                End If
            End If
        Next
        If bLockedMemberMoved Then
            MsgBox GetText("MBX_USRWARNG_MSG_TEXT_CANCELMAPSHAPEMODFCTN"), vbExclamation
            On Error Resume Next
            Application.Undo
            Err.Clear: On Error GoTo ErrH:
        End If
        For Each oMember In o.ShapeRange
            If coSizeDct.Exists(oMember.Name) Then
                coSizeDct(oMember.Name) = GetSize(oMember)
                coPositionDct(oMember.Name) = GetPosition(oMember)
            End If
        Next
        Exit Sub
    End If

    '-- Liveness guard : a detached object (its shape was just deleted ; the refusal
    '   undo has not run yet) fails on .Name - there is nothing to watch on it, and
    '   erroring here would interleave with the deletion refusal's own undo
    On Error Resume Next
    sShapeName = o.Name
    Err.Clear: On Error GoTo ErrH:
    If sShapeName = vbNullString Then Exit Sub

'---- The whole map's geometry before the action : the group boxes follow it (Me>FollowMapGroupBoxes)
    If sShapeName = ThisWorkbook.Maps.GroupedMapID Then
        If coPositionDct.Exists(sShapeName) Then sOldPosition = coPositionDct(sShapeName)
        If coSizeDct.Exists(sShapeName) Then sOldSize = coSizeDct(sShapeName)
    End If

'---- Handles the case of a shape being selected and modified in just one mouse click    '-- Case of size modification
    If coSizeDct.Exists(o.Name) Then
        If GetSize(o) <> coSizeDct(o.Name) Then
            If GeometryLocked(o) Then
                MsgBox GetText("MBX_USRWARNG_MSG_TEXT_CANCELMAPSHAPEMODFCTN"), vbExclamation
                '-- Undo may legitimately have nothing left to undo (programmatic ops clear the stack) :
                '   failing loud here would loop an error dialog on every CommandBars_OnUpdate tick
                On Error Resume Next
                Application.Undo
                Err.Clear: On Error GoTo ErrH:
                '-- Idempotent refusal : re-sync this shape's caches on the post-undo geometry.
                '   If undo could not restore, the next tick must compare equal - else MsgBox + Undo re-fire forever (locked UI)
                coSizeDct(o.Name) = GetSize(o)
                coPositionDct(o.Name) = GetPosition(o)
                Exit Sub
            Else
                coSizeDct(o.Name) = GetSize(o)
                bLocationOrSizeChanged = True
                If TypeName(o) = "GroupObject" Then
                    For Each vShape In o.ShapeRange.GroupItems
                        coSizeDct(vShape.Name) = GetSize(vShape)
                    Next
                End If
            End If
        End If
    End If
    
    '-- Case of position modification
    If coPositionDct.Exists(o.Name) Then
        If GetPosition(o) <> coPositionDct(o.Name) Then
            If GeometryLocked(o) Then
                MsgBox GetText("MBX_USRWARNG_MSG_TEXT_CANCELMAPSHAPEMODFCTN"), vbExclamation
                '-- Same pair as the size branch : tolerant undo + idempotent refusal
                On Error Resume Next
                Application.Undo
                Err.Clear: On Error GoTo ErrH:
                coSizeDct(o.Name) = GetSize(o)
                coPositionDct(o.Name) = GetPosition(o)
            Else
                coPositionDct(o.Name) = GetPosition(o)
                bLocationOrSizeChanged = True
                If TypeName(o) = "GroupObject" Then
                    For Each vShape In o.ShapeRange.GroupItems
                        coPositionDct(vShape.Name) = GetPosition(vShape)
                    Next
                End If
            End If
        End If
    End If
   
'---- The whole map moved or resized : the group boxes follow it
    If bLocationOrSizeChanged And sShapeName = ThisWorkbook.Maps.GroupedMapID Then
        If Me.ParentMap.AreGroupsDefined Then FollowMapGroupBoxes o, sOldPosition, sOldSize
    End If
    
'---- Handles default case
    If Not bLocationOrSizeChanged Then
        'nothing
    End If
    
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxMapShapes.cpMpShpsEventsWatch_ShapeOnAction", Err.Description, Erl

End Sub
    
Private Sub cpMpShpsEventsWatch_ShapeItemOnAction( _
    ByRef o As Object, _
    ByVal eITEM As peFCT_SHPEVT_MODFITMS, _
    ByRef vOldArg As Variant, ByRef vNewArg As Variant)

    On Error GoTo ErrH:

Dim sWarningMessage  As String

    sWarningMessage = GetText("MBX_USRWARNG_MSG_TEXT_APPLYTOALL")

    Select Case eITEM

        Case peFCT_SHPEVT_MODFITM_NONE

        Case peFCT_SHPEVT_MODFITM_BBLSCALE
            If MsgBox(sWarningMessage, vbOKCancel) = vbOK Then
                Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartSeriesBubbleScale o, vNewArg
            Else
            'Resets bubble scale to previous value
                ActiveChart.ChartGroups(1).BubbleScale = vOldArg
            End If

        Case peFCT_SHPEVT_MODFITM_GAPWIDTH
            If MsgBox(sWarningMessage, vbOKCancel) = vbOK Then
                Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartSeriesGapWidth o, vNewArg
            Else
            'Resets gap width to previous value
                ActiveChart.ChartGroups(1).GapWidth = vOldArg
            End If

        Case peFCT_SHPEVT_MODFITM_GAPDEPTH
            If MsgBox(sWarningMessage, vbOKCancel) = vbOK Then
                Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartSeriesGapDepth o, vNewArg
            Else
            'Resets gap depth to previous value
                ActiveChart.GapDepth = vOldArg
            End If

        Case peFCT_SHPEVT_MODFITM_OVERLAP
            If MsgBox(sWarningMessage, vbOKCancel) = vbOK Then
                Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartSeriesOverlap o, vNewArg
            Else
            'Resets overlap to previous value
                ActiveChart.ChartGroups(1).Overlap = vOldArg
            End If

    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxMapShapes.cpMpShpsEventsWatch_ShapeItemOnAction", Err.Description, Erl

End Sub

Private Sub cpMpShpsEventsWatch_PageSetupChanged( _
    ByVal lOldPaperSize As Long, ByVal lNewPaperSize As Long, _
    ByVal lOldOrientation As Long, ByVal lNewOrientation As Long)

    On Error GoTo ErrH:
    
    With Me.ParentMap.MapLayout

        '---- Paper size
        If lOldPaperSize <> lNewPaperSize Then
            If Me.ParentMap.Parent.MapsPaperFormats.IsSupported(lNewPaperSize) Then
                .PaperSize = lNewPaperSize
            Else
                ActiveSheet.PageSetup.PaperSize = CLng(.PaperSize)
                MsgBox GetText("MBX_USRWARNG_MSG_TEXT_PAPERSIZENOTSUPPORTED") & " : " & _
                       Me.ParentMap.Parent.MapsPaperFormats.GetLabel(CLng(.PaperSize)), vbExclamation
            End If
        End If

        '---- Orientation
        If lOldOrientation <> lNewOrientation Then
            .Orientation = lNewOrientation
        End If

    End With

    '---- Invalidates the map layout ribbon controls
    mmodCustomRibbon.InvalidateMapLayoutControls

    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxMapShapes.cpMpShpsEventsWatch_PageSetupChanged", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Rebuilds the size/position caches for every shape of the map's own sheet
'                   (the watch handlers compare against them to detect user moves/resizes)
'-- Prerequisites : Me>Parent>MapSheet resolves (the map sheet exists)
'-- Invoked       : mxMapShapesEventsWatch>ResumeWatching, >StartWatching
'-- Args          : none
'----------------------------------------------------------
Public Sub RefreshGeometryCaches()

    On Error GoTo ErrH:

Dim shp As Shape
Dim oGroupItem As Shape

    Set coSizeDct = New gpcDictionary
    Set coPositionDct = New gpcDictionary
    For Each shp In Me.Parent.MapSheet.Shapes
        coSizeDct(shp.Name) = GetSize(shp)
        coPositionDct(shp.Name) = GetPosition(shp)
        '-- Members of map-object groups (legend groups : bare-UID names) are tracked too,
        '   so moving / resizing them inside the group is watched. The whole-map group
        '   (special name) and foreign groups stay first-level only : tracking every
        '   sector of a grouped map would cost thousands of COM reads per resync
        If shp.Type = msoGroup Then
            If Me.MapIDsHandler.HasIDAMapObjectPrefix(shp.Name) Then
                For Each oGroupItem In shp.GroupItems
                    coSizeDct(oGroupItem.Name) = GetSize(oGroupItem)
                    coPositionDct(oGroupItem.Name) = GetPosition(oGroupItem)
                Next
            End If
        End If
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapes.RefreshGeometryCaches", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Geometry-lock policy for the watch : which shapes the user may move / resize.
'                   Locked = structural map shapes (sectors, backgrounds, shape datashapes) and every legend child (suffixed names).
'                   Free = foreign shapes, label shapes (sector labels and standalone label datashapes) and chart datashapes outside legends.
'-- Invoked       : Me>cpMpShpsEventsWatch_ShapeOnAction
'-- Args          : o - the object the geometry event is about (shape proxy or ChartObject)
'-- Returns       : True if the shape's geometry is locked
'----------------------------------------------------------
Private Function GeometryLocked(ByVal o As Object) As Boolean

    With Me.MapIDsHandler
        If Not .HasIDAMapObjectPrefix(o.Name) Then Exit Function            'foreign : free
        
        If Not .IsShapeAMapObject(o.Name) Then                              'suffixed = legend child : locked
            GeometryLocked = True
            Exit Function
        End If
        
        If .HasIDALabelType(o.Name) Then Exit Function                      'label shapes : free
        
        If TypeName(o) = "ChartObject" Then Exit Function                   'chart datashape : free
        
        If TypeName(o) = "Shape" Then
            If o.HasChart Then Exit Function                                'chart datashape in a multi-selection : free
        End If
        
        GeometryLocked = True                                               'structural map shape
    
    End With

End Function

'----------------------------------------------------------
'-- Purpose       : Serializes a shape's size for the geometry caches
'-- Prerequisites : none
'-- Invoked       : Me>cpMpShpsEventsWatch_Created, >cpMpShpsEventsWatch_Duplicated,
'                   >cpMpShpsEventsWatch_Renamed, >cpMpShpsEventsWatch_ShapeOnAction,
'                   >RefreshGeometryCaches
'-- Args          : oShp = the shape (or chart object)
'-- Returns       : "Width<splitter>Height" string
'----------------------------------------------------------
Private Function GetSize(ByVal oShp As Object) As String
        
    On Error GoTo ErrH:
    
    With oShp
    GetSize = CStr(Round(CDbl(.Width), 2)) & ThisWorkbook.PROJECTFIELDSPLITTER & CStr(Round(CDbl(.Height), 2))
    End With
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapes.GetSize", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Serializes a shape's position for the geometry caches
'-- Prerequisites : none
'-- Invoked       : Me>cpMpShpsEventsWatch_Created, >cpMpShpsEventsWatch_Duplicated,
'                   >cpMpShpsEventsWatch_Renamed, >cpMpShpsEventsWatch_ShapeOnAction,
'                   >RefreshGeometryCaches
'-- Args          : oShp = the shape (or chart object)
'-- Returns       : "Top<splitter>Left" string
'----------------------------------------------------------
Private Function GetPosition(ByVal oShp As Object) As String
        
    On Error GoTo ErrH:
    
    With oShp
    GetPosition = CStr(Round(CDbl(.top), 2)) & ThisWorkbook.PROJECTFIELDSPLITTER & CStr(Round(CDbl(.Left), 2))
    End With
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapes.GetPosition", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Carries the group boxes along a move or a resize of the whole grouped map
'-- Prerequisites : the map's groups are defined ; the two strings are the caches before the action
'-- Invoked       : Me>cpMpShpsEventsWatch_ShapeOnAction
'-- Args          : oMapGroup - the grouped map ; sOldPosition - "Top|Left" ; sOldSize - "Width|Height"
'----------------------------------------------------------
Private Sub FollowMapGroupBoxes( _
    ByVal oMapGroup As Object, _
    ByVal sOldPosition As String, _
    ByVal sOldSize As String)

    On Error GoTo ErrH:

Dim asOldPosition() As String
Dim asOldSize()     As String

    asOldPosition = Split(sOldPosition, ThisWorkbook.PROJECTFIELDSPLITTER)
    asOldSize = Split(sOldSize, ThisWorkbook.PROJECTFIELDSPLITTER)

    Me.ParentMap.SectorsGroups.FollowMapGeometry _
        CDbl(asOldPosition(0)), CDbl(asOldPosition(1)), CDbl(asOldSize(0)), CDbl(asOldSize(1)), _
        oMapGroup.top, oMapGroup.Left, oMapGroup.Width, oMapGroup.Height

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapes.FollowMapGroupBoxes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Wrapper for ThisWorkbook.Maps.MapsLocalizer.GetText function
'-- Prerequisites : None
'-- Invoked       : Me>cpMpShpsEventsWatch_Deleted, >cpMpShpsEventsWatch_Duplicated,
'                   >cpMpShpsEventsWatch_PageSetupChanged, >cpMpShpsEventsWatch_Renamed,
'                   >cpMpShpsEventsWatch_ShapeItemOnAction, >cpMpShpsEventsWatch_ShapeOnAction,
'                   >cpMpShpsEventsWatch_ZOrderPositionChanged
'-- Args          : text ID
'-- Returns       : localized text
'----------------------------------------------------------

Private Function GetText(ByVal sText As String) As String
    
    GetText = ThisWorkbook.Maps.MapsLocalizer.GetText(sText)
    
End Function


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()

    #If mxDEBUG Then
    plMapShapesInstances = plMapShapesInstances + 1
    #End If

    Set ciMapShapes = New Collection
    Set cpMpShpsEventsWatch = New mxMapShapesEventsWatch
    Set cpMpShpsEventsWatch.Parent = Me
    
    Set cpByLevelAndTypeTokenID = New gpcDictionary
    
    Set coSizeDct = New gpcDictionary
    Set coPositionDct = New gpcDictionary
    
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plMapShapesInstances = plMapShapesInstances - 1
    #End If
End Sub
