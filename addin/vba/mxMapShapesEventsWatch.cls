VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapShapesEventsWatch"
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
' Class name    :   mxMapShapesEventsWatch
' Hierarchy     :   ThisWorkbook > mxMaps > mxMap > mxMapShapes > mxMapShapesEventsWatch
' Purpose       :   Watches the active map sheet (via the CommandBars OnUpdate event)
'                   and raises typed shape events (created / deleted / renamed / selected /
'                   moved / z-order / visibility / page-setup). Suspendable for programmatic ops.
' Depends on    :   mxMaps, mxMap, mxMapShapes, mxMapIDsHandler, gpcDictionary, user32 (Win32 API)
'
'------------------------------------------------------------------------------


'--------------------------------------
' Events (Raised)
'--------------------------------------
' Public  Selected                      (ByRef o As Object)                             : a shape or a group was selected
' Public  Deselected                    (ByRef o As Object)                             : the previous selection was left
' Public  Created                       (ByRef o As Object)                             : a shape appeared on the watched sheet
' Public  Duplicated                    (ByRef o As Object)                             : a shape was duplicated (same name, new id)
' Public  ShapeOnAction                 (ByRef o As Object)                             : the selected shape or group was acted on
' Public  ShapeItemOnAction             (ByRef o As Object, _
'                                        ByVal eITEM As peFCT_SHPEVT_MODFITMS, _
'                                        ByRef vOldArg As Variant, _
'                                        ByRef vNewArg As Variant)                      : a chart item was modified (bubble scale / gap width / gap depth / overlap)
' Public  ZOrderPositionChanged         (ByRef o As Object)                             : a shape's z-order position changed
' Public  VisibilityChanged             (ByRef o As Object)                             : a shape was shown or hidden
' Public  Deleted                       (ByVal sObjctName As String)                    : a shape was deleted (its name)
' Public  Renamed                       (oShp As Shape, ByVal sOldName As String)       : a shape was renamed (with its old name)
' Public  PageSetupChanged              (ByVal lOldPaperSize As Long, _
'                                        ByVal lNewPaperSize As Long, _
'                                        ByVal lOldOrientation As Long, _
'                                        ByVal lNewOrientation As Long)                 : paper size or orientation changed
'--------------------------------------

'--------------------------------------
' Enumerations
'--------------------------------------
' Public  Enum peFCT_SHPEVT_MODFITMS                                                    : chart item modified, carried by the ShapeItemOnAction event (bubble scale / gap width / gap depth / overlap)
' Private Type ctPointAPI                                                                 : the Win32 point the cursor position is read into
'--------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' Parent                                mxMapShapes                         Read-Write  : owning mxMapShapes
' ParentMap                             mxMap                               Read-Write  : parent map
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : for handling map strings (set via ParentMap)
' IsWatching                            Boolean                             Read-Only   : True while a watch is active (StartWatching ran, StopWatching has not) - the precondition for registry resyncs from outside
' MassSelectionSkipCount                Long                                Read-Only   : member count above which the per-member tick machinery stands down
'--------------------------------------

'--------------------------------------
' Events (Class objects)
'--------------------------------------
' Private coCmdBrs_OnUpdate             ()                                              : CommandBars OnUpdate handler ; dispatches every event
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
'
' === Watcher methods ===
' Public  StartWatching                 (ByVal oSht As Worksheet)                       : starts watching (hooks CommandBars, snapshots shapes)
' Public  StopWatching                  ()                                              : stops watching, empties the caches
' Public  SuspendWatching               ()                                              : increments the suspend counter (programmatic op)
' Public  ResumeWatching                ()                                              : decrements it ; refreshes geometry when it hits 0
' Public  ReleaseWatching               ()                                              : unhooks and releases the back-references (breaks the cycle)
' Public  ResyncLegendShapes            ()                                              : re-syncs the registry on the legend shapes alone (code-made legend changes)
'
' === Pseudo-events handlers methods ===
' Private RaiseGroupSelectionEvents     (ByRef oSelctn As Object)                       : group create / rename / delete / select events
' Private GroupDeletionRefused          () As Boolean                                   : True when the just-deleted/ungrouped group carried at least one MapeXlsm object
' Private RaiseMultipleSelectionEvents  (ByRef oSelctn As Object)                       : multi-shape create / delete / rename / select events
' Private RaiseChartEvents              (ByRef oSelctn As Object)                       : chart-item modification events (bubble / gap / overlap)
' Private RaiseShapeEvents              (ByRef oSelctn As Object)                       : single-shape create / delete / rename / select / zorder / visibility
'
' === Class private helpers ===
' Private GetName                       (ByVal obj As Object) As String                 : object name if any
' Private IdentifyRenamedFromSelection  (ByVal oSelectionObject As Object, _
'                                        ByRef oRenamedShape As Shape, _
'                                        ByRef sNewName As String)                      : identifies a renamed shape through a selection object
' Private RaiseDeletedConverging        (ByVal vShpName As Variant)                     : raises 'Deleted' with confirmation and convergence
' Private IsEnumerableByWatch           (ByVal oShp As Shape) As Boolean                : True when a shape belongs to the sets this watch enumerates
' Private ReRegisterShape               (ByVal vShpName As Variant, _
'                                        ByVal oShp As Shape)                           : re-registers a restored shape on reality
' Private GetNonGroupShapesCount        (ByVal sSheetCodeName As String) As Long        : shapes count (grouped items counted individually)
' Private StructureUnchanged            () As Boolean                                   : cheap structural probe
' Private RefreshStructureCounters      ()                                              : recaches the structural counters read by StructureUnchanged
' Private ForgetLegendEntries           (ByRef dct As gpcDictionary)                    : removes a registry's legend entries
' Private SeedChartItemsBaseline        ()                                              : (Re)seeds the chart-items baseline from the active chart and arms the watch for it
' Private ShapeGeometryString           (ByVal oShp As Object) As String                : Sets geometry signature of a shape/chart selection
' Private IsShape                       (ByVal obj As Object) As Boolean                : True if obj is a drawing shape
' Private IsChartElement                (ByVal obj As Object) As Boolean                : True if obj is a chart element
' Private IsSelectionPaneVisible        () As Boolean                                   : True if the Selection pane is open
' Private WatchContext                  () As String                                    : what Excel answers when the watch fails, for the error detail
' Public  CheckPageSetupChange          ()                                              : raises PageSetupChanged on a paper-size / orientation change
'--------------------------------------


Option Explicit


'----- Class properties variabls
Private cpParent                        As mxMapShapes
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler


'----- Class variables
#If Not Mac Then
Private WithEvents coCmdBrs             As CommandBars
Attribute coCmdBrs.VB_VarHelpID = -1
#End If
Private coWatchedSheet                  As Worksheet
Private coOldSelection                  As Object
Private cdctShapesBySheet               As gpcDictionary
Private cdctGroupedItemsBySheet         As gpcDictionary
Private cdctShapesVisibility            As gpcDictionary
Private cdctGroupsBySheet               As gpcDictionary
Private csOldSelectionName              As String
Private csOldSelectionGeometry          As String
Private csCurrentWindowTitle            As String

Private clCmdBarsCount                  As Long

Private clKnownTopLevelCount            As Long
Private clKnownGroupedItemsCount        As Long

Private clLastKnownPaperSize            As Long
Private clLastKnownOrientation          As Long

Private clSuspendCount                  As Long
Private clFailuresInARow                As Long         'errors of coCmdBrs_OnUpdate since its last complete run

'-- Chart-items watch baseline (RaiseChartEvents), armed per chart
Private clChartBubbleScale              As Long
Private clChartGapWidth                 As Long
Private clChartGapDepth                 As Long
Private clChartBarOverlap               As Long
Private cbChartBaselineArmed            As Boolean
Private csChartBaselineName             As String


'----- Class events
Public Event Selected(ByRef o As Object)
Public Event Deselected(ByRef o As Object)
Public Event Created(ByRef o As Object)
Public Event Duplicated(ByRef o As Object)
Public Event ShapeOnAction(ByRef o As Object)
Public Event ShapeItemOnAction(ByRef o As Object, _
                ByVal eITEM As peFCT_SHPEVT_MODFITMS, ByRef vOldArg As Variant, ByRef vNewArg As Variant)
Public Event ZOrderPositionChanged(ByRef o As Object)
Public Event VisibilityChanged(ByRef o As Object)
Public Event Deleted(ByVal sObjctName As String)
Public Event Renamed(oShp As Shape, ByVal sOldName As String)
Public Event PageSetupChanged( _
                ByVal lOldPaperSize As Long, ByVal lNewPaperSize As Long, _
                ByVal lOldOrientation As Long, ByVal lNewOrientation As Long)
    

#If Not Mac Then

'----- Class types
Private Type ctPointAPI
    x As Long
    y As Long
End Type

'----- External functions
#If VBA7 Then
    Private Declare PtrSafe Function GetCursorPos Lib "user32" (lpPoint As ctPointAPI) As Long
#Else
    Private Declare Function GetCursorPos Lib "user32" (lpPoint As ctPointAPI) As Long
#End If

#End If

'----------------------------------------------------------
' Public enumerations
'----------------------------------------------------------

' Enumeration of modified item during a shape chart event
Public Enum peFCT_SHPEVT_MODFITMS
    peFCT_SHPEVT_MODFITM_NONE = 0
    peFCT_SHPEVT_MODFITM_BBLSCALE
    peFCT_SHPEVT_MODFITM_GAPWIDTH
    peFCT_SHPEVT_MODFITM_GAPDEPTH
    peFCT_SHPEVT_MODFITM_OVERLAP
End Enum
 
 
'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(ByVal mxParent As mxMapShapes)
    If (cpParent Is Nothing) Or (mxParent Is Nothing) Then Set cpParent = mxParent
End Property

Public Property Get Parent() As mxMapShapes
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
' IsWatching
''''''''''''''
Public Property Get IsWatching() As Boolean
    IsWatching = Not coWatchedSheet Is Nothing
End Property

''''''''''''''
' MassSelectionSkipCount
''''''''''''''
'-- Above this member count, the per-member tick machinery stands down :
'   holding a huge multi-selection made every idle tick pay the full per-member sweeps.
'   A mass selection is a transient manipulation state - watched again as soon as it is dropped.
Public Property Get MassSelectionSkipCount() As Long
    MassSelectionSkipCount = 250
End Property


#If Not Mac Then

'----------------------------------------------------------
' Events (Class objects)
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : CommandBars OnUpdate handler
'                   Filters out no-effect cases, then detects page-setup / window / sheet /
'                   commandbar / visibility / selection changes and dispatches to the Raise* routines ; no-op while suspended
'-- Prerequisites : ThisWorkbook>Maps>PreviousSheetCodeName
'-- Invoked       : Excel Application>CommandBars_OnUpdate event
'----------------------------------------------------------
Private Sub coCmdBrs_OnUpdate()

    On Error GoTo ErrH:
            
'---- Skips all handling while a programmatic shape operation is running,
'     or while the user suspended the watch from the ribbon (that flag survives the
'     Stop/StartWatching cycles which legitimately zero the counter)
    If clSuspendCount > 0 Then Exit Sub
    If mmodCustomRibbon.UserWatchSuspended Then Exit Sub
'---- Guards by identity : never diff a foreign sheet against this map's caches.
    If Not ActiveSheet Is coWatchedSheet Then Exit Sub

'---- Handles sheet swap
    If ThisWorkbook.Maps.PreviousSheetCodeName <> ActiveWorkbook.ActiveSheet.CodeName Then
        ThisWorkbook.Maps.PreviousSheetCodeName = ActiveWorkbook.ActiveSheet.CodeName
        Exit Sub
    End If

'---- Handles commandbars opening and closing
    If ThisWorkbook.Maps.MapsSheets.IsAMapSheet(ActiveSheet.CodeName) Then
        Dim i As Long
        Dim oCmdBr As CommandBar
        For Each oCmdBr In Application.CommandBars
        If oCmdBr.Visible Then i = i + 1
        Next
        If clCmdBarsCount = 0 Then clCmdBarsCount = i
        If i <> clCmdBarsCount Then
            clCmdBarsCount = i
        '-- a bar just opened or closed. If it was the selection pane, the user did it by hand, and mxMaps
        '   keeps that state per sheet ; it ignores the moves made by our own code
            ThisWorkbook.Maps.NoteSelectionPaneState ActiveSheet, IsSelectionPaneVisible
            Exit Sub
        End If
    End If


'---- As coCmdBrs_OnUpdate event is triggered when one clicks in selection pane, checks if visibility of any MapShape has changed
    If IsSelectionPaneVisible Then
        Dim oShp As Shape
        For Each oShp In ActiveSheet.Shapes
            If cdctShapesVisibility.Exists(oShp.Name) Then
                If oShp.Visible <> cdctShapesVisibility(oShp.Name) Then
                    cdctShapesVisibility(oShp.Name) = oShp.Visible
                    RaiseEvent VisibilityChanged(oShp)
                End If
            End If
        Next
    End If

'---- Raises events according to type of Selection or to coOldSelection
    '-- each one is read on its own line : an error then tells which of the two could not be read
    Dim sSelectionType As String, sOldSelectionType As String
    sSelectionType = TypeName(Selection)
    sOldSelectionType = TypeName(coOldSelection)
    '-- Case of GroupObject selection
    If sSelectionType = "GroupObject" Or sOldSelectionType = "GroupObject" Then
        RaiseGroupSelectionEvents Selection
        GoTo EndSub:
    End If
    '-- Case of multiple shapes selection
    If sSelectionType = "DrawingObjects" Or sOldSelectionType = "DrawingObjects" Then
        RaiseMultipleSelectionEvents Selection
        GoTo EndSub:
    End If
    '-- Case of shape selection
    If IsShape(Selection) Or IsShape(coOldSelection) Then RaiseShapeEvents Selection
    '-- Case of chart element selection
    If IsChartElement(Selection) Or IsChartElement(coOldSelection) Then RaiseChartEvents Selection
        
'---- Keeps track of old selection
EndSub:
    Set coOldSelection = Selection
    If TypeName(Selection) <> "Range" And TypeName(Selection) <> "DrawingObjects" Then csOldSelectionName = GetName(Selection)
    clFailuresInARow = 0
    
    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    Dim oFailedSheet As Worksheet
    Dim sContext As String
    lErrN = Err.Number
    sErrSrc = Err.Source
    sErrDesc = Err.Description
    lErrLine = Erl
    clFailuresInARow = clFailuresInARow + 1
    sContext = WatchContext()

'---- Stops the watch and forgets the old selection, which may be an object that is gone
    On Error Resume Next
    Set oFailedSheet = coWatchedSheet
    StopWatching
    Set coOldSelection = Nothing
    csOldSelectionName = vbNullString
    csOldSelectionGeometry = vbNullString
    On Error GoTo 0

    fmodErrors_DisplayError lErrN, sErrSrc, "mxMapShapesEventsWatch.coCmdBrs_OnUpdate" & vbNewLine & sContext, sErrDesc, lErrLine

'---- Starts it again once. This event fires at every idle tick : an error that comes straight back would show its
'     message for ever, so the watch then stays off until the next activation of the sheet (mxMaps>SetActiveMap)
    On Error Resume Next
    If clFailuresInARow = 1 And Not oFailedSheet Is Nothing Then StartWatching oFailedSheet
    On Error GoTo 0

End Sub

#End If

'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Starts shape-events watching
'                   Hooks the CommandBars OnUpdate event and snapshots the sheet's shapes / groups / visibility.
'-- Prerequisites : none
'-- Invoked       : Me>coCmdBrs_OnUpdate, >RaiseGroupSelectionEvents ;
'                   mxDataShapes>ModifyDataShapes, >ModifyDataShapesChartType ;
'                   mxMap>InitDShpTypesDataDShapes, >RollbackDShpTypesDataDShapes ;
'                   mxMapFormatter>GroupShapes, >UnGroupShapes ; mxMaps>SetActiveMap ;
'                   mxSectorsGroups>ModifyGroups ; xdevUtils>ResetWatch
'-- Args          : oSht - the sheet to watch
'----------------------------------------------------------
Public Sub StartWatching(ByVal oSht As Worksheet)

    On Error GoTo ErrH:
    
    #If Not Mac Then
    Set coCmdBrs = Application.CommandBars
    #End If

    Set coWatchedSheet = oSht
    clSuspendCount = 0

'---- Creates dictionaries for shapes and shapes visibility
    If cdctShapesBySheet Is Nothing Then Set cdctShapesBySheet = New gpcDictionary
    If cdctGroupsBySheet Is Nothing Then Set cdctGroupsBySheet = New gpcDictionary
    If cdctGroupedItemsBySheet Is Nothing Then Set cdctGroupedItemsBySheet = New gpcDictionary
    If cdctShapesVisibility Is Nothing Then Set cdctShapesVisibility = New gpcDictionary

Dim oShp    As Shape
Dim vItem   As Variant

'---- Populates dictionaries for hooked sheet
'     The whole-map group is registered as one first-level item : its members are not
'     tracked - same design as the geometry caches (the grouped map is a layout state ;
'     seeding thousands of members cost seconds at every (re)group and every grouped-map load)
    For Each oShp In oSht.Shapes
        cdctShapesVisibility(oShp.Name) = oShp.Visible
        If oShp.Type = msoGroup Then
            Set cdctGroupsBySheet(oShp.Name) = oShp
            If oShp.Name <> ThisWorkbook.Maps.GroupedMapID Then
                For Each vItem In oShp.GroupItems
                    Set cdctGroupedItemsBySheet(vItem.Name) = vItem
                    Set cdctShapesBySheet(vItem.Name) = vItem
                Next
            End If
        Else
            Set cdctShapesBySheet(oShp.Name) = oShp
        End If
    Next
        
    clLastKnownPaperSize = oSht.PageSetup.PaperSize
    clLastKnownOrientation = oSht.PageSetup.Orientation
    If Not Me.Parent Is Nothing Then Me.Parent.RefreshGeometryCaches

    RefreshStructureCounters

    Exit Sub
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapesEventsWatch.StartWatching", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Stops event watching (unhooks CommandBars) and empties the caches
'-- Prerequisites : none
'-- Invoked       : Me>RaiseGroupSelectionEvents, >ReleaseWatching ; mxDataShapes>ModifyDataShapes,
'                   >ModifyDataShapesChartType ; mxMap>InitDShpTypesDataDShapes, >RollbackDShpTypesDataDShapes ;
'                   mxMapFormatter>GroupShapes, >UnGroupShapes ; mxMaps>ActiveMap, >UnSetActiveMap ;
'                   mxSectorsGroups>ModifyGroups ; xdevUtils>ResetWatch
'----------------------------------------------------------
Public Sub StopWatching()

    On Error GoTo ErrH:

    #If Not Mac Then
    Set coCmdBrs = Nothing
    #End If

    Set coWatchedSheet = Nothing

'---- Empties dictionaries
    Set cdctShapesBySheet = Nothing
    Set cdctGroupsBySheet = Nothing
    Set cdctGroupedItemsBySheet = Nothing
    Set cdctShapesVisibility = Nothing

'---- Empties other class variables
    cbChartBaselineArmed = False
    csChartBaselineName = vbNullString

Exit Sub
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapesEventsWatch.StopWatching", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Increments the suspension counter
'                   While non-zero, coCmdBrs_OnUpdate is no-ops (programmatic shape ops).
'-- Prerequisites : none
'-- Invoked       : mmodCustomRibbon (4 procedures) ; mxDataChart>RescaleChartsPlotArea ;
'                   mxDataShapesFormatter>SetDShapesPosition, >SetDShapesSize ;
'                   mxGeoCodedShapes>DeleteGCShapesFromSheet, >DrawAllGCShapes, >ReplaceAllGCShapes, >ShowLabels ;
'                   mxLegendShapes>Layout, >ReconcileLegendItems ; mxMapFormatter>SuspendWatch ;
'                   mxMapSourceSheet>TestMapDrawing
'----------------------------------------------------------
Public Sub SuspendWatching()
    
    clSuspendCount = clSuspendCount + 1

End Sub

'----------------------------------------------------------
'-- Purpose       : Decrements the suspension counter ; refreshes the geometry caches once when the outermost op ends (counter -> 0).
'-- Prerequisites : none
'-- Invoked       : mmodCustomRibbon (4 procedures) ; mxDataChart>RescaleChartsPlotArea ;
'                   mxDataShapesFormatter>SetDShapesPosition, >SetDShapesSize ;
'                   mxLegendShapes>Layout, >ReconcileLegendItems ; mxMapFormatter>ResumeWatch ;
'                   mxMapSourceSheet>TestMapDrawing
'----------------------------------------------------------
Public Sub ResumeWatching(Optional ByVal bRefreshGeometryCaches As Boolean = True)

    On Error GoTo ErrH:

    If clSuspendCount > 0 Then clSuspendCount = clSuspendCount - 1
    '-- refresh the geometry caches once, when the outermost op ends
    If clSuspendCount = 0 Then
        '-- Refresh the geometry caches once, when the outermost op ends - and only if a watch is active (skipped on map drawing)
        '-- bRefreshGeometryCaches:=False is for read-only ops (selection) and ops immediately followed
        '   by a full StopWatching/StartWatching reseed : the refresh costs ~4 COM reads per shape
        If bRefreshGeometryCaches Then
            If Not coWatchedSheet Is Nothing Then
                If Not Me.Parent Is Nothing Then Me.Parent.RefreshGeometryCaches
            End If
        End If
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapesEventsWatch.ResumeWatching", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Unhooks, then releases the back-references. StopWatching alone is not
'                   enough : Parent (mxMapShapes) holds this instance through its WithEvents
'                   field, so the pair keeps itself alive - VBA refcounts and has no cycle
'                   collector. Call this when the map is discarded for good, never between
'                   two StartWatching on the same instance
'-- Prerequisites : none
'-- Invoked       : mxMap>ReleaseMap
'-- Args          : none
'----------------------------------------------------------
Public Sub ReleaseWatching()

    On Error GoTo ErrH:

    StopWatching

    Set cpParent = Nothing
    Set cpParentMap = Nothing
    Set cpMapIDsHandler = Nothing

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapesEventsWatch.ReleaseWatching", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Re-syncs the registry on the legend shapes alone : every registered legend shape (a
'                   legend group, its members, a lone legend shape) is forgotten, then the legend shapes
'                   now on the sheet are registered the way Me>StartWatching registers every shape
'-- Prerequisites : none ; a watch not started is left alone
'-- Invoked       : mxLegendShapes>Layout
'-- Args          : none
'-- N.B           : the code creates, deletes and redraws the legends under suspension, and
'                   Me>ResumeWatching refreshes the geometry caches, not the registry : without this step,
'                   the next tick would take each vanished member for a deletion by the user. A full
'                   reseed (Me>StopWatching then >StartWatching) would read every shape and reset the
'                   suspension counter
'----------------------------------------------------------
Public Sub ResyncLegendShapes()

    On Error GoTo ErrH:

Dim oShp    As Shape
Dim vItem   As Variant
Dim sName   As String

    If coWatchedSheet Is Nothing Then Exit Sub

'---- Forgets the legend entries of each registry
    ForgetLegendEntries cdctShapesBySheet
    ForgetLegendEntries cdctGroupsBySheet
    ForgetLegendEntries cdctGroupedItemsBySheet
    ForgetLegendEntries cdctShapesVisibility

'---- Registers the legend shapes on the sheet (mirror of the Me>StartWatching seeding)
    For Each oShp In coWatchedSheet.Shapes
        sName = oShp.Name
        If Me.MapIDsHandler.HasIDALegendShapePrefix(sName) Then
            cdctShapesVisibility(sName) = oShp.Visible
            If oShp.Type = msoGroup Then
                Set cdctGroupsBySheet(sName) = oShp
                For Each vItem In oShp.GroupItems
                    Set cdctGroupedItemsBySheet(vItem.Name) = vItem
                    Set cdctShapesBySheet(vItem.Name) = vItem
                Next
            Else
                Set cdctShapesBySheet(sName) = oShp
            End If
        End If
    Next

    RefreshStructureCounters

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapesEventsWatch.ResyncLegendShapes", Err.Description, Erl

End Sub




'----------------------------------------------------------
' Pseudo-events handlers methods
'----------------------------------------------------------

'--------------------------
' Handler & private raisers
'--------------------------

#If Not Mac Then
'----------------------------------------------------------
'-- Purpose       : Raises group events (Created / Renamed / Deleted / Selected / Deselected / ShapeOnAction) by diffing the group caches
'                   blocks actions on MapeXlsm group objects
'-- Prerequisites : watching started (caches populated)
'-- Invoked       : Me>coCmdBrs_OnUpdate
'-- Args          : oSelctn - the current selection
'----------------------------------------------------------
Private Sub RaiseGroupSelectionEvents(ByRef oSelctn As Object)

    On Error GoTo ErrH:

Dim oShp            As Shape
Dim vItem           As Variant
Dim vShpName        As Variant
Dim sShtCodeName    As String
Dim lGrpsCount      As Long, lGrpdShpsCount As Long, lShpCount As Long
Dim bGroupHasMpShp  As Boolean
Dim bStructureUnchanged As Boolean

    bStructureUnchanged = StructureUnchanged()
    If bStructureUnchanged Then
        '-- quiet tick : live = known, no O(n) sheet sweeps
        lShpCount = UBound(cdctShapesBySheet.Keys) + 1
        lGrpsCount = UBound(cdctGroupsBySheet.Keys) + 1
        lGrpdShpsCount = clKnownGroupedItemsCount
    Else
        sShtCodeName = ActiveSheet.CodeName
        lShpCount = GetNonGroupShapesCount(sShtCodeName)
        For Each oShp In ActiveSheet.Shapes
            If oShp.Type = msoGroup Then
                lGrpsCount = lGrpsCount + 1
                '-- whole-map group members are untracked (mirror of the StartWatching seeding)
                If oShp.Name <> ThisWorkbook.Maps.GroupedMapID Then _
                    lGrpdShpsCount = lGrpdShpsCount + oShp.GroupItems.Count
            End If
        Next
    End If

'---- Shapes groups count is superior to items count in cdctGroupsBySheet
'     or grouped items count has increased but not group count
'     : a group has been created
    If _
       UBound(cdctGroupsBySheet.Keys) + 1 < lGrpsCount _
       Or (UBound(cdctGroupsBySheet.Keys) + 1 = lGrpsCount _
           And UBound(cdctGroupedItemsBySheet.Keys) + 1 < lGrpdShpsCount) _
       Then
        
        If oSelctn.Name <> ThisWorkbook.Maps.GroupedMapID Then
            For Each vItem In oSelctn.ShapeRange.GroupItems
                If Me.MapIDsHandler.HasIDAMapObjectPrefix(vItem.Name) Then
                    bGroupHasMpShp = True
                    Exit For
                End If
            Next
            If bGroupHasMpShp Then
                MsgBox ThisWorkbook.Maps.MapsLocalizer.GetText("MBX_USRWARNG_MSG_TEXT_ACTIONNOTPOSSIBLE"), vbExclamation
                Application.Undo
                Exit Sub
            
            Else
    '-------> Raises 'Created' event
                If Not cdctGroupsBySheet.Exists(oSelctn.Name) Then
                    Set cdctGroupsBySheet(oSelctn.Name) = oSelctn
                End If
                RaiseEvent Created(oSelctn)
                For Each vItem In oSelctn.ShapeRange.GroupItems
                    If Not cdctGroupedItemsBySheet.Exists(vItem.Name) Then
                        Set cdctGroupedItemsBySheet(vItem.Name) = vItem
                    End If
                Next
            End If
        Else
            If Not cdctGroupsBySheet.Exists(oSelctn.Name) Then
                Set cdctGroupsBySheet(oSelctn.Name) = oSelctn
            End If
            RaiseEvent Created(oSelctn)
            '-- whole-map group members are untracked (mirror of the StartWatching seeding)
        End If
        Exit Sub
    End If
    
'---- Groups count is still the same
    If UBound(cdctGroupsBySheet.Keys) + 1 = lGrpsCount Then

    '-- A grouped member could have been deleted / cut while the group structure is unchanged :
    '   the deletion machinery in the Else below only runs when the groups count
    '   moves, so a member loss would stay invisible on this branch
        If UBound(cdctGroupedItemsBySheet.Keys) + 1 > lGrpdShpsCount Then
            For Each vShpName In cdctGroupedItemsBySheet.Keys()
                Set oShp = Nothing
                On Error Resume Next
                Set oShp = ActiveSheet.Shapes(vShpName)
                Err.Clear: On Error GoTo ErrH:
                If oShp Is Nothing Then
                    '-- Registry upkeep mirrors the handler's test : a refused deletion
                    '   is undone, the member comes back -> registries must not move
                    If Not Me.MapIDsHandler.HasIDAMapObjectPrefix(vShpName) Then
                        cdctGroupedItemsBySheet.Remove vShpName
                        If cdctShapesBySheet.Exists(vShpName) Then cdctShapesBySheet.Remove vShpName
                    End If
'-------> Raises 'Deleted' event
                    RaiseDeletedConverging (vShpName) 'N.B: deletion is Canceled if shape is a mapexlsm object
                End If
            Next
        End If


    '-- Group could have been renamed
        '- Identifies new name : adds any new name to cdctGroupsBySheet
        Dim oRenamedShape As Shape, oShpOnSheet As Object
        Dim sNewName As String
        For Each oShpOnSheet In ActiveSheet.Shapes
            '- Adds newly named shape to cdctGroupsBySheet dictionary
            If oShpOnSheet.Type = msoGroup Then
            If Not cdctGroupsBySheet.Exists(oShpOnSheet.Name) Then
                Set cdctGroupsBySheet(oShpOnSheet.Name) = oShpOnSheet
                Set oRenamedShape = oShpOnSheet
                sNewName = oRenamedShape.Name
            End If
            End If
        Next
        Set oShp = Nothing
        '- Raises 'renamed' event after cdctGroupsBySheet update
        If Not oRenamedShape Is Nothing Then
        For Each vShpName In cdctGroupsBySheet.Keys()
            Set oShp = Nothing
            On Error Resume Next
            Set oShp = ActiveSheet.Shapes(vShpName)
            Err.Clear: On Error GoTo ErrH:   'restored every iteration (see RaiseShapeEvents)
            If oShp Is Nothing Then          'vShpName no longer resolves : the renamed group's old name
    '-------> Raises 'Renamed' event
                RaiseEvent Renamed(oRenamedShape, vShpName) 'N.B: renaming is Canceled if group is a mapexlsm object
                '-- same test as in the handler : a refused rename was undone, the sheet kept the old name, so
                '   the registry must drop the new one - for the legend groups too, not only GroupedMapID
                If Me.MapIDsHandler.HasIDAMapObjectPrefix(vShpName) _
                    Or vShpName = ThisWorkbook.Maps.GroupedMapID Then
                    cdctGroupsBySheet.Remove sNewName
                Else
                    cdctGroupsBySheet.Remove vShpName
                End If
                Exit For
            Else
                If Not oShp.Name = vShpName Then 'N.B: bypasses a bug : old group name can still point to a valid shape
                    RaiseEvent Renamed(oRenamedShape, vShpName)
                    '-- Same mirror as above
                    If Me.MapIDsHandler.HasIDAMapObjectPrefix(vShpName) _
                        Or vShpName = ThisWorkbook.Maps.GroupedMapID Then
                        cdctGroupsBySheet.Remove sNewName
                    Else
                        cdctGroupsBySheet.Remove vShpName
                    End If
                    Exit For
                End If
            End If
        Next
        End If

    '-- or/and group was acted on and/or selected
        If TypeName(coOldSelection) = TypeName(oSelctn) Then
    '-------> Raises 'ShapeOnAction' event
            RaiseEvent ShapeOnAction(oSelctn)
        Else
            If TypeName(coOldSelection) = "GroupObject" Then
    '-------> Raises 'Deselected' event
                RaiseEvent Deselected(coOldSelection)
            End If
            If TypeName(oSelctn) = "GroupObject" Then
    '-------> Raises 'Selected' event
                RaiseEvent Selected(oSelctn)
                '-------> Raises 'ShapeOnAction' event in case selection is mooved or changed during selection click
                RaiseEvent ShapeOnAction(oSelctn)
            End If
        
        End If

    Else
    
'--- A shapes of a group were deleted or a group was ungrouped
        If csOldSelectionName = ThisWorkbook.Maps.GroupedMapID Then

            MsgBox ThisWorkbook.Maps.MapsLocalizer.GetText("MBX_USRWARNG_MSG_TEXT_NODELETENORDUPLICATE"), vbExclamation
            '-- Tolerant : a programmatic ungroup cleared the undo stack - nothing to
            '   restore. Converge instead of looping
            On Error Resume Next
            Application.Undo
            Err.Clear: On Error GoTo ErrH:
            '-- If the whole-map group did not come back, adopt the live state :
            '   one warning, then a full reseed - never a second identical tick
            Set oShp = Nothing
            On Error Resume Next
            Set oShp = ActiveSheet.Shapes(ThisWorkbook.Maps.GroupedMapID)
            Err.Clear: On Error GoTo ErrH:
            If oShp Is Nothing Then
                StopWatching
                StartWatching ActiveSheet
                GoTo SubExit:
            End If

        Else            'Case the last group on sheet was ungrouped and/or group was deleted
            If UBound(cdctGroupedItemsBySheet.Keys) >= 1 And lGrpdShpsCount = 0 Then
                If UBound(cdctShapesBySheet.Keys) + 1 > lShpCount Then
                    If GroupDeletionRefused() Then GoTo SubExit:   'MapeXlsm group : refused outright
                    If MsgBox(ThisWorkbook.Maps.MapsLocalizer.GetText("MBX_USRWARNG_MSG_TEXT_CONFIRMGROUPDELETE"), vbYesNo) = vbYes Then
                    '-- some shapes were deleted
                        For Each vShpName In cdctShapesBySheet.Keys()
                            Set oShp = Nothing
                            On Error Resume Next
                            Set oShp = ActiveSheet.Shapes(vShpName)
                            Err.Clear: On Error GoTo ErrH:
                            If oShp Is Nothing Then
                                'deletes shape from cdctShapesBySheet only if not a mapexlsm object
                                If Not Me.MapIDsHandler.HasIDAMapObjectPrefix(vShpName) Then
                                    cdctShapesBySheet.Remove vShpName
                                End If
                '-------> Raises 'Deleted' event
                                RaiseDeletedConverging (vShpName) 'N.B: deletion is Canceled if shape is a mapexlsm object
                            End If
                        Next
                        cdctGroupedItemsBySheet.RemoveAll
                        cdctGroupsBySheet.Remove csOldSelectionName
                    Else
                        Application.Undo
                    End If
                Else
                    cdctGroupedItemsBySheet.RemoveAll
                    cdctGroupsBySheet.Remove csOldSelectionName
                End If
            
            'case a group amongst others was ungrouped or deleted
            ElseIf UBound(cdctGroupedItemsBySheet.Keys) + 1 > lGrpdShpsCount Then
                
                If UBound(cdctShapesBySheet.Keys) + 1 > lShpCount Then
                
                    If GroupDeletionRefused() Then GoTo SubExit:   'MapeXlsm group : refused outright
                    If MsgBox(ThisWorkbook.Maps.MapsLocalizer.GetText("MBX_USRWARNG_MSG_TEXT_CONFIRMGROUPDELETE"), vbYesNo) = vbYes Then
                '-- some shapes were deleted
                        For Each vShpName In cdctShapesBySheet.Keys()
                            Set oShp = Nothing
                            On Error Resume Next
                            Set oShp = ActiveSheet.Shapes(vShpName)
                            Err.Clear: On Error GoTo ErrH:
                            If oShp Is Nothing Then
                                'deletes shape from cdctShapesBySheet only if not a mapexlsm object
                                If Not Me.MapIDsHandler.HasIDAMapObjectPrefix(vShpName) Then
                                    cdctShapesBySheet.Remove vShpName
                                End If
                '-------> Raises 'Deleted' event
                                RaiseDeletedConverging (vShpName) 'N.B: deletion is Canceled if shape is a mapexlsm object
                            End If
                        Next
                        GoTo GroupDctUpdate:
                    Else
                        Application.Undo
                    End If
                Else
                    GoTo GroupDctUpdate:
                End If
            
            End If
        
        End If
    
    End If

GoTo SubExit:

GroupDctUpdate:
    cdctGroupedItemsBySheet.RemoveAll
    For Each oShp In ActiveSheet.Shapes
        If oShp.Type = msoGroup Then
            If oShp.Name <> ThisWorkbook.Maps.GroupedMapID Then
                For Each vItem In oShp.GroupItems
                    If Not cdctGroupedItemsBySheet.Exists(vItem.Name) Then
                        Set cdctGroupedItemsBySheet(vItem.Name) = vItem
                    End If
                Next
            End If
        End If
    Next
    cdctGroupsBySheet.Remove csOldSelectionName

SubExit:
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapesEventsWatch.RaiseGroupSelectionEvents", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : True when the just-deleted/ungrouped group carried at least one MapeXlsm
'                   object - the deletion is then refused outright
'-- Prerequisites : called from the group-deletion branches, before any confirmation ; caller must exit without touching the caches
'-- Invoked       : Me>RaiseGroupSelectionEvents
'-- Returns       : True = refused and undone
'----------------------------------------------------------
Private Function GroupDeletionRefused() As Boolean

    On Error GoTo ErrH:

Dim dctOnSheet  As gpcDictionary
Dim oShp        As Shape
Dim vGrpItm     As Variant
Dim vShpName    As Variant

    'names still on sheet, top-level and grouped (same set as the deletion diffs)
    Set dctOnSheet = New gpcDictionary
    For Each oShp In ActiveSheet.Shapes
        dctOnSheet(oShp.Name) = True
        If oShp.Type = msoGroup Then
            For Each vGrpItm In oShp.GroupItems
                dctOnSheet(vGrpItm.Name) = True
            Next
        End If
    Next

    For Each vShpName In cdctShapesBySheet.Keys()
        If Not dctOnSheet.Exists(vShpName) Then
            If Me.MapIDsHandler.HasIDAMapObjectPrefix(vShpName) Then
                MsgBox ThisWorkbook.Maps.MapsLocalizer.GetText("MBX_USRWARNG_MSG_TEXT_CANCELSHAPEDELETION"), vbExclamation
                Application.Undo
                GroupDeletionRefused = True
                Exit Function
            End If
        End If
    Next

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapesEventsWatch.GroupDeletionRefused", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Raises the events of a tick whose selection spans several shapes : deleted or
'                   created (duplicated) shapes when the shape count moved, a renamed shape when
'                   it did not, then the selection and geometry events on every tick
'-- Prerequisites : StartWatching ran - cdctShapesBySheet holds the sheet's shapes
'-- Invoked       : Me>coCmdBrs_OnUpdate
'-- Args          : oSelctn - the current selection
'-- N.B           : a DrawingObjects selection above MassSelectionSkipCount is skipped whole
'----------------------------------------------------------
Private Sub RaiseMultipleSelectionEvents(ByRef oSelctn As Object)

    On Error GoTo ErrH:

Dim oObj         As Object
Dim oShp         As Shape
Dim tPt          As ctPointAPI
Dim vShpName     As Variant
Dim sShtCodeName As String
Dim lShpCount    As Long
Dim i            As Long
Dim bStructureUnchanged As Boolean

'---- Mass-selection carve-out : see MassSelectionSkipCount
    If TypeName(oSelctn) = "DrawingObjects" Then
        If oSelctn.Count > Me.MassSelectionSkipCount Then Exit Sub
    End If

    bStructureUnchanged = StructureUnchanged()
    If bStructureUnchanged Then
        lShpCount = UBound(cdctShapesBySheet.Keys) + 1    'quiet tick : live = known, no O(n) sweep
    Else
        sShtCodeName = ActiveSheet.CodeName
        lShpCount = GetNonGroupShapesCount(sShtCodeName)
    End If
    
'---- Case some shape was created or deleted
    If UBound(cdctShapesBySheet.Keys) + 1 <> lShpCount Then

        If UBound(cdctShapesBySheet.Keys) + 1 > lShpCount Then
        '-- some shapes were deleted
            Dim dctOnSheet As gpcDictionary
            Dim vGrpItm As Variant
            Set dctOnSheet = New gpcDictionary
            '-- Same construction as RaiseShapeEvents' deletion branch : names still on
            '   sheet, top-level and grouped - a first-level-only set makes every group
            '   member look deleted (mass ghost events on any multi-selection tick)
            For Each oShp In ActiveSheet.Shapes
                dctOnSheet(oShp.Name) = True
                If oShp.Type = msoGroup Then
                    For Each vGrpItm In oShp.GroupItems
                        dctOnSheet(vGrpItm.Name) = True
                    Next
                End If
            Next
            For Each vShpName In cdctShapesBySheet.Keys()
                If Not dctOnSheet.Exists(vShpName) Then
                    'deletes shape from cdctShapesBySheet only if not a mapexlsm object
                    If Not Me.MapIDsHandler.HasIDAMapObjectPrefix(vShpName) Then
                        cdctShapesBySheet.Remove vShpName
                    End If
'-------> Raises 'Deleted' event
                    RaiseDeletedConverging (vShpName) 'N.B: deletion is Canceled if shape is a mapexlsm object
                End If
            Next
        Else
        '-- some shapes were created
            If TypeName(oSelctn) = "DrawingObjects" Then
            For i = 1 To oSelctn.Count
                Set oShp = oSelctn.ShapeRange(i)                '- Duplicated shape
'-------> Raises 'Duplicated' event
                If cdctShapesBySheet.Exists(oShp.Name) Then
                    If cdctShapesBySheet(oShp.Name).id <> oShp.id Then
                    RaiseEvent Duplicated(oShp)
                    Set cdctShapesBySheet(oShp.Name) = oShp
                    End If
                Else
                '- New shape
'-------> Raises 'Created' event
                    Set cdctShapesBySheet(oShp.Name) = oShp
                    RaiseEvent Created(oShp)
                End If
            Next
            End If
        End If

'---- Case shapes count stays identical : it could be that some shape was renamend, hidden or made visible, selected, deselected
    Else
            
    '-- Case of a shape being renamed
        '- Identifies new name : adds any new name to cdctShapesBySheet
        Dim oRenamedShape As Shape, oShpOnSheet As Object
        Dim sNewName As String
        If Not bStructureUnchanged Then
        For Each oShpOnSheet In ActiveSheet.Shapes
            '- Adds newly named shape to cdctShapesBySheet dictionary
            If oShpOnSheet.Type <> msoGroup Then
                If Not cdctShapesBySheet.Exists(oShpOnSheet.Name) Then
                    Set cdctShapesBySheet(oShpOnSheet.Name) = oShpOnSheet
                    Set oRenamedShape = oShpOnSheet
                    sNewName = oRenamedShape.Name
                End If
            End If

        Next
        End If
        '- Case of a renamed group member
        Dim oSelectedShape As Shape
        If oRenamedShape Is Nothing Then
            On Error Resume Next
            For Each oSelectedShape In oSelctn.ShapeRange
                If Not cdctShapesBySheet.Exists(oSelectedShape.Name) Then
                    Set oRenamedShape = oSelectedShape
                    Exit For
                End If
            Next
            If oRenamedShape Is Nothing Then
                For Each oSelectedShape In coOldSelection.ShapeRange
                    If Not cdctShapesBySheet.Exists(oSelectedShape.Name) Then
                        Set oRenamedShape = oSelectedShape
                        Exit For
                    End If
                Next
            End If
            Err.Clear: On Error GoTo ErrH:
            If Not oRenamedShape Is Nothing Then
                sNewName = oRenamedShape.Name
                Set cdctShapesBySheet(sNewName) = oRenamedShape
            End If
        End If
        Set oShp = Nothing
        '- Raises 'renamed' event after cdctShapesBySheet update.
        If Not oRenamedShape Is Nothing Then
        For Each vShpName In cdctShapesBySheet.Keys()
            Set oShp = Nothing
            On Error Resume Next
            Set oShp = ActiveSheet.Shapes(vShpName)
            Err.Clear: On Error GoTo ErrH:
            If oShp Is Nothing Then
'-------> Raises 'Renamed' event
                RaiseEvent Renamed(oRenamedShape, vShpName) 'N.B: renaming is Canceled if shape is a mapexlsm object
                If Me.MapIDsHandler.HasIDAMapObjectPrefix(vShpName) Then 'if shape is a mapexslm object name, erase new name from dictionary
                cdctShapesBySheet.Remove sNewName
                Else
                cdctShapesBySheet.Remove vShpName
                End If
            Exit For
            End If
        Next
        End If
    
    End If

    If Not bStructureUnchanged Then RefreshStructureCounters

'---- Selection / geometry events run on every tick, whatever the count branches did :
'     while a group member sits in the selection, Excel reports a transient
'     group state that unbalances the counts - kept inside the count-equal Else,
'     these events would starve for the whole life of such a selection
    If TypeName(coOldSelection) = TypeName(oSelctn) Then

        GetCursorPos tPt
        Set oObj = ActiveWindow.RangeFromPoint(tPt.x, tPt.y)
        If Not oObj Is Nothing Then
            If TypeName(oObj) <> "Range" Then
'-------> Raises 'ShapeOnAction' event
                RaiseEvent ShapeOnAction(oSelctn)
            End If
        End If

    Else

        If TypeName(coOldSelection) = "DrawingObjects" Then
            '-- Geometry check on the outgoing multi-selection : after a multi drag no
            '   tick fires while the selection is still held - the first tick we get
            '   is this deselection one, and the check must run on what was moved.
            '   Tolerant probe : the outgoing proxy may be stale
            Set oObj = Nothing
            On Error Resume Next
            Set oObj = coOldSelection.ShapeRange(1)
            Err.Clear: On Error GoTo ErrH:
            If Not oObj Is Nothing Then RaiseEvent ShapeOnAction(coOldSelection)
'-------> Raises 'Deselected' event
            RaiseEvent Deselected(coOldSelection)
        End If
        If TypeName(oSelctn) = "DrawingObjects" Then
'-------> Raises 'Selected' event
            RaiseEvent Selected(oSelctn)
        End If

    End If

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxMapShapesEventsWatch.RaiseMultipleSelectionEvents", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Raises chart-item modification events (bubble scale, gap width, gap depth, overlap)
'                   when a chart Series stays selected
'-- N.B           : the baseline is armed per chart : the series keep their default Excel names, identical
'                   from one chart to the next, so a name alone would compare a chart with another one's
'                   baseline
'-- Prerequisites : no UForm active (skipped when ufFormatting2 is open).
'-- Invoked       : Me>coCmdBrs_OnUpdate
'-- Args          : oSelctn - the selected object
'----------------------------------------------------------
Private Sub RaiseChartEvents(ByRef oSelctn As Object)

    On Error GoTo ErrH:

    If TypeName(oSelctn) = "PlotArea" Then Exit Sub

    If Me.ParentMap.UForms.ActiveUForm Is Nothing Then 'N.B: avoids event triggering when ufFormatting2 is opened

    If GetName(coOldSelection) = GetName(oSelctn) Then 'N.B: Uses selection name to trigger events

'---- Events when selection stays the same
    Select Case TypeName(oSelctn)

        Case "Series"
            If ActiveChart Is Nothing Then Exit Sub
            
            '-- Unarmed, or armed on another chart : seed and wait for the next tick
            If Not cbChartBaselineArmed Or csChartBaselineName <> ActiveChart.Parent.Name Then
                SeedChartItemsBaseline
                Exit Sub
            End If

            '-- Family discrimination : blind reads (e.g. Overlap on a pie) raise on
            '   every tick. Values are re-read after each raise : whether the handler
            '   applied or reset, the baseline lands on the live value
            If ActiveChart.ChartType = xlBubble Or ActiveChart.ChartType = xlBubble3DEffect Then

    '-- Bubble scale events catching
                If clChartBubbleScale <> ActiveChart.ChartGroups(1).BubbleScale Then
                    RaiseEvent ShapeItemOnAction( _
                        oSelctn, peFCT_SHPEVT_MODFITM_BBLSCALE, clChartBubbleScale, ActiveChart.ChartGroups(1).BubbleScale)
                End If
                clChartBubbleScale = ActiveChart.ChartGroups(1).BubbleScale

            ElseIf Not (ActiveChart.ChartType = xlPie Or ActiveChart.ChartType = xlDoughnut) Then

    '-- Gap width events catching
                If clChartGapWidth <> ActiveChart.ChartGroups(1).GapWidth Then
                    RaiseEvent ShapeItemOnAction( _
                        oSelctn, peFCT_SHPEVT_MODFITM_GAPWIDTH, clChartGapWidth, ActiveChart.ChartGroups(1).GapWidth)
                End If
                clChartGapWidth = ActiveChart.ChartGroups(1).GapWidth

    '-- Gap depth events catching
                If clChartGapDepth <> ActiveChart.GapDepth Then
                    RaiseEvent ShapeItemOnAction( _
                        oSelctn, peFCT_SHPEVT_MODFITM_GAPDEPTH, clChartGapDepth, ActiveChart.GapDepth)
                End If
                clChartGapDepth = ActiveChart.GapDepth

    '-- Overlap events catching
                If clChartBarOverlap <> ActiveChart.ChartGroups(1).Overlap Then
                    RaiseEvent ShapeItemOnAction( _
                        oSelctn, peFCT_SHPEVT_MODFITM_OVERLAP, clChartBarOverlap, ActiveChart.ChartGroups(1).Overlap)
                End If
                clChartBarOverlap = ActiveChart.ChartGroups(1).Overlap

            End If

    End Select

'----- Events when selection has changed : re-baseline on whatever chart is active now
    Else
        SeedChartItemsBaseline
    End If

    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapesEventsWatch.RaiseChartEvents", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Raises single-shape events (Created / Deleted / Renamed /
'                   Selected / Deselected / ShapeOnAction / ZOrderPositionChanged /
'                   VisibilityChanged) by diffing the shape caches.
'-- Prerequisites : watching started (caches populated).
'-- Invoked       : Me>coCmdBrs_OnUpdate
'-- Args          : oSelctn - the selected object
'----------------------------------------------------------
Private Sub RaiseShapeEvents(ByRef oSelctn As Object)

    On Error GoTo ErrH:

Dim oPrtObjct    As Object, oObj As Object
Dim oLastObject  As Object
Dim oCrntSelctn  As Object, oOldSelctn As Object
Dim oShp         As Shape
Dim tPt          As ctPointAPI
Dim vShpName     As Variant
Dim sShtCodeName As String
Dim lShpCount    As Long


    sShtCodeName = ActiveSheet.CodeName
    lShpCount = GetNonGroupShapesCount(sShtCodeName)

'---- Sets oLastObject
    Set oPrtObjct = oSelctn
    While TypeName(oPrtObjct) <> "Worksheet"
        Set oLastObject = oPrtObjct
        Set oPrtObjct = oPrtObjct.Parent
    Wend
    
'---- Events if shapes count has changed
    If UBound(cdctShapesBySheet.Keys) + 1 <> lShpCount Then
        
    '-- Some shape has been created
        If UBound(cdctShapesBySheet.Keys) + 1 < lShpCount Then
            For Each oShp In ActiveSheet.Shapes
                '- New shape
                If Not cdctShapesBySheet.Exists(oShp.Name) Then
                    Set cdctShapesBySheet(oShp.Name) = oShp
'-------> Raises 'Created' event
                    RaiseEvent Created(oShp)
                '- Duplicated shape
                Else
'-------> Raises 'Duplicated' event
                    If Not TypeName(oSelctn) = "Range" Then
                        If oShp.Name = oSelctn.Name Then
                            If cdctShapesBySheet(oShp.Name).id <> oSelctn.ShapeRange.id Then
                                RaiseEvent Duplicated(oSelctn)
                                On Error Resume Next
                                Set cdctShapesBySheet(oSelctn.Name) = oSelctn
                                On Error GoTo ErrH:
                                Exit For
                            End If
                        End If
                    End If
                End If
            Next
            
    '-- Some shape has been deleted
        Else
            Dim dctOnSheet As gpcDictionary
            Dim vGrpItm As Variant
            Set dctOnSheet = New gpcDictionary
            For Each oShp In ActiveSheet.Shapes
                dctOnSheet(oShp.Name) = True
                If oShp.Type = msoGroup Then
                    For Each vGrpItm In oShp.GroupItems
                        dctOnSheet(vGrpItm.Name) = True
                    Next
                End If
            Next
            For Each vShpName In cdctShapesBySheet.Keys()
                If Not dctOnSheet.Exists(vShpName) Then
                    'deletes shape from cdctShapesBySheet only if not a mapexlsm object
                    If Not Me.MapIDsHandler.HasIDAMapObjectPrefix(vShpName) Then
                        cdctShapesBySheet.Remove vShpName
                    End If
'-------> Raises 'Deleted' event
                    RaiseDeletedConverging (vShpName) 'N.B: deletion is Canceled if shape is a mapexlsm object
                End If
            Next
        End If

'---- Events if shapes count has not changed, selected shape might have been renamed
    Else
    '-- Identifies new name
        Dim oRenamedShape As Shape, oShpOnSheet As Object
        Dim sNewName As String
        For Each oShpOnSheet In ActiveSheet.Shapes
            '- Adds newly named shape to cdctShapesBySheet dictionary
            '  group containers excluded : they live in cdctGroupsBySheet, and adding them here breaks the
            '  invariant "cdctShapesBySheet mirrors GetNonGroupShapesCount"
            If oShpOnSheet.Type <> msoGroup Then
                If Not cdctShapesBySheet.Exists(oShpOnSheet.Name) Then
                    Set cdctShapesBySheet(oShpOnSheet.Name) = oShpOnSheet
                    Set oRenamedShape = oShpOnSheet
                    sNewName = oRenamedShape.Name
                End If
            End If
        Next
        '- Case of a renamed group member
        If oRenamedShape Is Nothing Then IdentifyRenamedFromSelection oSelctn, oRenamedShape, sNewName
        If oRenamedShape Is Nothing Then IdentifyRenamedFromSelection coOldSelection, oRenamedShape, sNewName
        Set oShp = Nothing
    '-- Raises event after cdctShapesBySheet update
        If Not oRenamedShape Is Nothing Then
        For Each vShpName In cdctShapesBySheet.Keys()
            Set oShp = Nothing
            On Error Resume Next
            Set oShp = ActiveSheet.Shapes(vShpName)
            Err.Clear: On Error GoTo ErrH:
            If oShp Is Nothing Then          'vShpName no longer resolves : the old name of the renamed shape
'-------> Raises "Renamed" event
                RaiseEvent Renamed(oRenamedShape, vShpName) 'N.B: renaming is Canceled if shape is a mapexlsm object
                If Me.MapIDsHandler.HasIDAMapObjectPrefix(vShpName) Then 'if shape is a mapexslm object name, erase new name from dictionary
                cdctShapesBySheet.Remove sNewName
                Else
                cdctShapesBySheet.Remove vShpName
                End If
            Exit For
            End If
        Next
        End If
    End If

'---- If selection is a shape then it could have changed or been selected,
'     otherwise if the old selection contained a shape and the new doesn't then shape has been deselected
'     Uses shape type name and shape name to decide if it has been selected, deselected or if something else is happening
    
    '-- selection is a shape
    If IsShape(oSelctn) Then
        If GetName(coOldSelection) = GetName(oSelctn) Then
        
        '- Chart case
            If TypeName(oSelctn) = "ChartArea" Then
                RaiseEvent ShapeOnAction(oSelctn)
                GoTo AfterActionCheck:
            End If
        
        '- This part of procedure is read on multiple cases : when zooming in or out on a sheet, when opening context menus, when interacting with custom ribbon, ...
        '- Using GetCursorPos along with RangeFromPoint allows further filtering and restrains event raising
          GetCursorPos tPt
          Set oObj = ActiveWindow.RangeFromPoint(tPt.x, tPt.y)
          If Not oObj Is Nothing Then
          If IsShape(oObj) Then
'-------> Raises 'ShapeOnAction' only when the selected shape's geometry actually changed
                Dim oTmp As Object
                Dim sGeom As String
                On Error Resume Next
                Set oTmp = oSelctn.ShapeRange(1)
                On Error GoTo ErrH:
                If oTmp Is Nothing Then Set oTmp = oSelctn
                sGeom = ShapeGeometryString(oTmp)
                If sGeom <> csOldSelectionGeometry Then
                    RaiseEvent ShapeOnAction(oTmp)
                End If
                csOldSelectionGeometry = sGeom
            End If
            End If
    
AfterActionCheck:
'-------> Raises 'ZOrderPositionChanged' event
            If IsSelectionPaneVisible Then
                Dim sShpUID As String
                Dim sLayerID As String
                Dim iPosition As Integer
                Dim oMapShape As Object
                sShpUID = GetName(oLastObject)   'tolerant : "" on a detached proxy
                '-- Membership probe, tolerant by contract : foreign shapes, legend
                '   children (suffixed names) and legend groups are not in MapShapes -
                '   only registered UIDs have a layer / z-order to check
                If sShpUID <> vbNullString Then
                    On Error Resume Next
                    Set oMapShape = Me.ParentMap.MapShapes(sShpUID)
                    Err.Clear: On Error GoTo ErrH:
                End If
                If Not oMapShape Is Nothing Then
                    sLayerID = oMapShape.LayerID
                    iPosition = Me.ParentMap.Layers(sLayerID).MapShapesList.Item(sShpUID)
                    If iPosition <> oMapShape.BuiltInShapeObj.ZOrderPosition Then
                        RaiseEvent ZOrderPositionChanged(oLastObject)
                    End If
                End If
            End If
        Else
'-------> Raises 'VisibilityChanged' event
            If IsSelectionPaneVisible Then
                Set oShp = ActiveSheet.Shapes(oLastObject.Name)
                If oShp.Visible <> cdctShapesVisibility(oLastObject.Name) Then
                    cdctShapesVisibility(oLastObject.Name) = oShp.Visible
                    RaiseEvent VisibilityChanged(oLastObject)
                End If
            End If
'-------> Raises Deselected' event
            If IsShape(coOldSelection) Then
                If TypeName(coOldSelection) = "ChartArea" Then Set oOldSelctn = coOldSelection Else Set oOldSelctn = coOldSelection.ShapeRange(1)
                RaiseEvent Deselected(oOldSelctn)
            End If
'-------> Raises 'Selected' event
            Dim bTmp As Boolean
            On Error Resume Next
            bTmp = oSelctn.Enabled
            On Error GoTo ErrH:
            If Err.Number = 0 Then
            If TypeName(oSelctn) = "ChartArea" Then Set oCrntSelctn = oSelctn Else Set oCrntSelctn = oSelctn.ShapeRange(1)
            RaiseEvent Selected(oCrntSelctn)
            'Raises ShapeOnAction event in case modification of size or location are made during the same click than selection
               csOldSelectionGeometry = ShapeGeometryString(oCrntSelctn)   'sets csOldSelectionGeometry baseline
            RaiseEvent ShapeOnAction(oCrntSelctn)
            Else
                Err.Clear
            End If
        End If
    
    Else
        
    '-- selection is not a shape but old selection is
        If IsShape(coOldSelection) Then
        '- old selection could have been deselected because visibility has changed
        '- Checks if it is the case
            If TypeName(Selection) = "Range" Then
                If IsSelectionPaneVisible Then
                    On Error Resume Next
                    Set oShp = ActiveSheet.Shapes(coOldSelection.Name)
                    On Error GoTo ErrH:
                    If Not oShp Is Nothing Then
                        If oShp.Visible <> cdctShapesVisibility(coOldSelection.Name) Then
                            cdctShapesVisibility(coOldSelection.Name) = oShp.Visible
'-------> Raises "VisibilityChanged" event
                            RaiseEvent VisibilityChanged(coOldSelection.Name)
                        End If
                    End If
                End If
            End If
'-------> Raises "Deselected" event
            If TypeName(coOldSelection) = "ChartArea" Then
                Set oOldSelctn = coOldSelection
            Else
                On Error Resume Next 'N.B: ShapeRange could be void after a shape deletion, hence this error catching
                Set oOldSelctn = coOldSelection.ShapeRange(1)
                Err.Clear: On Error GoTo ErrH:
            End If
            If Not oOldSelctn Is Nothing Then RaiseEvent Deselected(oOldSelctn)
        End If
    End If

    
    Exit Sub
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapesEventsWatch.RaiseShapeEvents", Err.Description, Erl

End Sub


'--------------------------
' Private helpers
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Returns an object's name if it has one (else empty).
'                   A chart is selected through its ChartArea proxy, which carries no usable name :
'                   resolves to the owning ChartObject name
'-- Prerequisites : none
'-- Invoked       : Me>coCmdBrs_OnUpdate, >IdentifyRenamedFromSelection, >RaiseChartEvents,
'                   >RaiseShapeEvents
'-- Args          : obj - any object
'-- Returns       : the object name, or ""
'----------------------------------------------------------
Private Function GetName(ByVal obj As Object) As String

    On Error Resume Next
    '--
    If TypeName(obj) = "ChartArea" Then
        GetName = obj.Parent.Parent.Name
    Else
        GetName = obj.Name
    End If
    On Error GoTo 0
    
End Function

'----------------------------------------------------------
'-- Purpose       : What Excel answers at the moment the watch fails : both selections, the active
'                   workbook and sheet, the VBA editor. Goes into the error detail
'-- Prerequisites : none
'-- Invoked       : Me>coCmdBrs_OnUpdate
'-- Args          : none
'-- Returns       : one line of text
'-- N.B           : tolerant on purpose : what cannot be read stays "unreadable", and that is an answer too
'----------------------------------------------------------
Private Function WatchContext() As String

Const csUNREADABLE As String = "unreadable"
Dim sSelection      As String
Dim sOldSelection   As String
Dim sWorkbook       As String
Dim sSheet          As String
Dim sIdeVisible     As String

    sSelection = csUNREADABLE
    sOldSelection = csUNREADABLE
    sWorkbook = csUNREADABLE
    sSheet = csUNREADABLE
    sIdeVisible = csUNREADABLE

    On Error Resume Next
    sSelection = TypeName(Selection)
    sOldSelection = TypeName(coOldSelection)
    sWorkbook = ActiveWorkbook.Name
    sSheet = ActiveSheet.CodeName
    sIdeVisible = CStr(ThisWorkbook.Maps.MapsSheets.IsIdeVisible)
    On Error GoTo 0

    WatchContext = "Selection: " & sSelection & " ; previous: " & sOldSelection & _
                   " ; workbook: " & sWorkbook & " ; sheet: " & sSheet & _
                   " ; VBA editor visible: " & sIdeVisible

End Function

'----------------------------------------------------------
'-- Purpose       : Identifies a renamed shape through a selection object : a selection whose name is
'                   unknown to cdctShapesBySheet has just been renamed. Catches the group members, which a
'                   first-level For Each does not see
'-- N.B           : tolerant by contract : some selectables (ranges, chart areas) do not resolve through
'                   Shapes(name), the byref arguments are then left untouched
'-- Invoked       : Me>RaiseShapeEvents
'-- Args          : oSelectionObject = current or previous selection ;
'                   oRenamedShape / sNewName = set when a rename is identified
'----------------------------------------------------------
Private Sub IdentifyRenamedFromSelection( _
    ByVal oSelectionObject As Object, _
    ByRef oRenamedShape As Shape, _
    ByRef sNewName As String)

Dim sSelectionName As String

    If oSelectionObject Is Nothing Then Exit Sub
    If Not IsShape(oSelectionObject) Then Exit Sub
    sSelectionName = GetName(oSelectionObject)
    If sSelectionName = vbNullString Then Exit Sub
    If cdctShapesBySheet.Exists(sSelectionName) Then Exit Sub

    On Error Resume Next
    Set oRenamedShape = ActiveSheet.Shapes(sSelectionName)
    On Error GoTo 0
    If oRenamedShape Is Nothing Then Exit Sub

    '-- A shape outside the enumerable scope was never seeded : its old name is in no registry, and adding the
    '   new one would falsify the counts
    If Not IsEnumerableByWatch(oRenamedShape) Then
        Set oRenamedShape = Nothing
        Exit Sub
    End If

    sNewName = oRenamedShape.Name
    Set cdctShapesBySheet(sNewName) = oRenamedShape

End Sub

'----------------------------------------------------------
'-- Purpose       : Raises 'Deleted' with confirmation and convergence
'-- N.B           : confirmation : the enumeration can lag one tick behind an undo, and a spurious event
'                   would undo the previous restore. The deep indexer is the authority
'-- N.B           : convergence : after a refused deletion the shape may come back with a dead reference,
'                   outside its group, under another name, or not at all, so the registries are updated on
'                   what the sheet holds after the undo
'-- Invoked       : Me>RaiseGroupSelectionEvents, >RaiseMultipleSelectionEvents, >RaiseShapeEvents
'-- Args          : vShpName - the cached name of the shape missing from the diff
'----------------------------------------------------------
Private Sub RaiseDeletedConverging(ByVal vShpName As Variant)

Dim oShp As Shape

'---- Confirms with the deep indexer : alive means enum lag or already-restored,
'     never a deletion to act on
    On Error Resume Next
    Set oShp = ActiveSheet.Shapes(vShpName)
    On Error GoTo 0
    If Not oShp Is Nothing Then
        ReRegisterShape vShpName, oShp
        Exit Sub
    End If

'---- Real deletion : raises (the handler refuses and undoes for map objects)
    #If mxDEBUG = 1 Then
    Debug.Print Format(Now, "hh:nn:ss"); " WATCH Deleted "; vShpName; " events="; Application.EnableEvents
    #End If
    RaiseEvent Deleted(vShpName)

'---- Converges on the post-undo reality
    On Error Resume Next
    Set oShp = ActiveSheet.Shapes(vShpName)
    On Error GoTo 0
    If oShp Is Nothing Then
        '-- Not restored (or under another name) : one warning, then reality wins
        If cdctShapesBySheet.Exists(vShpName) Then cdctShapesBySheet.Remove vShpName
        If cdctGroupedItemsBySheet.Exists(vShpName) Then cdctGroupedItemsBySheet.Remove vShpName
    Else
        ReRegisterShape vShpName, oShp
    End If

End Sub

'----------------------------------------------------------
'-- Purpose       : True when a shape belongs to the sets this watch enumerates : a
'                   first-level shape, or a direct member of a first-level group.
'                   Parent discriminates the host : "Worksheet" = first level,
'                   "GroupShapes" = grouped member on the sheet, anything else (a Chart for chart-internal
'                   shapes) is invisible to every enumeration of this class
'-- Invoked       : Me>IdentifyRenamedFromSelection, >ReRegisterShape
'-- Args          : oShp - the live shape to test
'----------------------------------------------------------
Private Function IsEnumerableByWatch(ByVal oShp As Shape) As Boolean

Dim oParent     As Object
Dim oGrandGroup As Shape

    On Error Resume Next
    Set oParent = oShp.Parent
    On Error GoTo 0

    Select Case TypeName(oParent)

        Case "Worksheet"
            IsEnumerableByWatch = True

        Case "GroupShapes"
            '-- Direct member if its group is itself first-level : ParentGroup on a
            '   first-level group raises, leaving the probe at Nothing
            On Error Resume Next
            Set oGrandGroup = oShp.ParentGroup.ParentGroup
            On Error GoTo 0
            IsEnumerableByWatch = (oGrandGroup Is Nothing)

        Case Else
            IsEnumerableByWatch = False

    End Select

End Function

'----------------------------------------------------------
'-- Purpose       : Re-registers a restored shape on reality : fresh object reference
'                   (the stored one died with the deletion), and the grouped-items
'                   registry follows where the shape actually came back (Excel may
'                   restore a deleted member at first level, outside its group)
'-- Invoked       : Me>RaiseDeletedConverging
'-- Args          : vShpName - the registry key ; oShp - the live shape
'----------------------------------------------------------
Private Sub ReRegisterShape(ByVal vShpName As Variant, ByVal oShp As Shape)

Dim oParentGroup As Shape

    '-- outside the enumerable scope : never register - and purge a key that already
    '   slipped in (it re-detects as deleted on every tick, forever)
    If Not IsEnumerableByWatch(oShp) Then
        If cdctShapesBySheet.Exists(vShpName) Then cdctShapesBySheet.Remove vShpName
        If cdctGroupedItemsBySheet.Exists(vShpName) Then cdctGroupedItemsBySheet.Remove vShpName
        Exit Sub
    End If

    '-- A group container files into cdctGroupsBySheet, never into the shapes
    '   registry : the count invariant (cdctShapesBySheet mirrors
    '   GetNonGroupShapesCount) excludes containers
    If oShp.Type = msoGroup Then
        Set cdctGroupsBySheet(vShpName) = oShp
        If cdctShapesBySheet.Exists(vShpName) Then cdctShapesBySheet.Remove vShpName
        Exit Sub
    End If

    Set cdctShapesBySheet(vShpName) = oShp

    '-- Tolerant by contract : ParentGroup raises on a non-grouped shape
    On Error Resume Next
    Set oParentGroup = oShp.ParentGroup
    On Error GoTo 0

    If oParentGroup Is Nothing Then
        If cdctGroupedItemsBySheet.Exists(vShpName) Then cdctGroupedItemsBySheet.Remove vShpName
    Else
        Set cdctGroupedItemsBySheet(vShpName) = oShp
    End If

    '-- Re-wires the model's built-in reference : after a delete + undo cycle the
    '   stored Shape object is dead (the restored shape is a new COM object).
    '   Tolerant by contract : foreign names have no model entry
    On Error Resume Next
    Set Me.Parent.Item(vShpName).BuiltInShapeObj = oShp
    On Error GoTo 0

End Sub

'----------------------------------------------------------
'-- Purpose       : Counts the shapes of a sheet, group items counted
'                   individually (groups themselves not counted).
'-- Prerequisites : none
'-- Invoked       : Me>RaiseGroupSelectionEvents, >RaiseMultipleSelectionEvents, >RaiseShapeEvents
'-- Args          : sSheetCodeName - the sheet codename
'-- Returns       : the count of (ungrouped-equivalent) shapes
'----------------------------------------------------------
Private Function GetNonGroupShapesCount(ByVal sSheetCodeName As String) As Long

    On Error GoTo ErrH:

Dim oSheet      As Worksheet
Dim oShp        As Shape
Dim lShpCount   As Long

    Set oSheet = ThisWorkbook.Maps.MapsSheets.SetSheetByCodeName(ActiveWorkbook, sSheetCodeName)
    If oSheet Is Nothing Then Exit Function
    
    For Each oShp In oSheet.Shapes
        If oShp.Type = msoGroup Then
            '-- whole-map group members are untracked (mirror of the StartWatching seeding)
            If oShp.Name <> ThisWorkbook.Maps.GroupedMapID Then _
                lShpCount = lShpCount + oShp.GroupItems.Count
        Else
            lShpCount = lShpCount + 1
        End If
    Next

    GetNonGroupShapesCount = lShpCount
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapesEventsWatch.GetNonGroupShapesCount", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Cheap structural probe : compares the live top-level shapes count
'                   (one COM call) and the grouped-items count read from the registered
'                   groups only (one COM call per group) against the cached counters.
'                   Replaces the per-tick O(n) sheet sweeps on quiet ticks.
'-- Prerequisites : the tick entry guaranteed ActiveSheet Is coWatchedSheet
'-- Invoked       : Me>RaiseGroupSelectionEvents, >RaiseMultipleSelectionEvents
'-- Returns       : True if nothing structural changed since the last refresh
'----------------------------------------------------------
Private Function StructureUnchanged() As Boolean

    On Error GoTo Changed:      'a dead registered group ref = structure changed

Dim vGrpName As Variant
Dim lGrpd    As Long

    If coWatchedSheet.Shapes.Count <> clKnownTopLevelCount Then Exit Function

    For Each vGrpName In cdctGroupsBySheet.Keys()
        '-- whole-map group members are untracked (mirror of the StartWatching seeding)
        If vGrpName <> ThisWorkbook.Maps.GroupedMapID Then _
            lGrpd = lGrpd + cdctGroupsBySheet(vGrpName).GroupItems.Count
    Next vGrpName

    StructureUnchanged = (lGrpd = clKnownGroupedItemsCount)

    Exit Function

Changed:
    Err.Clear   'tolerant probe : fails into the expensive path, which reconciles
End Function

'----------------------------------------------------------
'-- Purpose       : Recaches the structural counters read by StructureUnchanged.
'-- Prerequisites : registries seeded ; coWatchedSheet set
'-- Invoked       : Me>RaiseMultipleSelectionEvents, >StartWatching
'----------------------------------------------------------
Private Sub RefreshStructureCounters()

    On Error GoTo ErrH:

Dim vGrpName As Variant

    clKnownTopLevelCount = coWatchedSheet.Shapes.Count
    clKnownGroupedItemsCount = 0
    For Each vGrpName In cdctGroupsBySheet.Keys()
        If vGrpName <> ThisWorkbook.Maps.GroupedMapID Then
            On Error Resume Next    'a group deleted mid-flow : its members count for nothing
            clKnownGroupedItemsCount = clKnownGroupedItemsCount + cdctGroupsBySheet(vGrpName).GroupItems.Count
            Err.Clear: On Error GoTo ErrH:
        End If
    Next vGrpName

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapesEventsWatch.RefreshStructureCounters", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Removes from one registry every entry whose name carries a legend-shape UID
'-- Prerequisites : none
'-- Invoked       : Me>ResyncLegendShapes
'-- Args          : dct - the registry
'-- N.B           : Keys() hands a copy : removing while walking it is safe (same walk as the
'                   deletion diffs of the Raise* procedures)
'----------------------------------------------------------
Private Sub ForgetLegendEntries(ByRef dct As gpcDictionary)

    On Error GoTo ErrH:

Dim vKey    As Variant

    For Each vKey In dct.Keys()
        If Me.MapIDsHandler.HasIDALegendShapePrefix(CStr(vKey)) Then dct.Remove vKey
    Next vKey

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapesEventsWatch.ForgetLegendEntries", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : (Re)seeds the chart-items baseline from the active chart and arms
'                   the watch for it ; disarms when no chart is active. Family-aware :
'                   each property is only read on the family where it exists
'-- Invoked       : Me>RaiseChartEvents
'-- Args          : none
'----------------------------------------------------------
Private Sub SeedChartItemsBaseline()

    If ActiveChart Is Nothing Then
        cbChartBaselineArmed = False
        csChartBaselineName = vbNullString
        Exit Sub
    End If

    With ActiveChart
        If .ChartType = xlBubble Or .ChartType = xlBubble3DEffect Then
            clChartBubbleScale = .ChartGroups(1).BubbleScale
        ElseIf Not (.ChartType = xlPie Or .ChartType = xlDoughnut) Then
            clChartGapWidth = .ChartGroups(1).GapWidth
            clChartBarOverlap = .ChartGroups(1).Overlap
            clChartGapDepth = .GapDepth
        End If
        csChartBaselineName = .Parent.Name
    End With
    cbChartBaselineArmed = True

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets geometry signature of a shape/chart selection (empty if the object has no geometry)
'-- Prerequisites : none
'-- Invoked       : Me>RaiseShapeEvents
'-- Args          : tested Shape
'-- Returns       : String of concatenated values
'----------------------------------------------------------
Private Function ShapeGeometryString(ByVal oShp As Object) As String
    
    On Error Resume Next
    ShapeGeometryString = oShp.Left & "|" & oShp.top & "|" & oShp.Width & "|" & oShp.Height
    On Error GoTo 0

End Function

'----------------------------------------------------------
'-- Purpose       : True if the object is a drawing shape (rectangle / oval /
'                   picture / chart area / ...).
'-- Prerequisites : none
'-- Invoked       : Me>coCmdBrs_OnUpdate, >IdentifyRenamedFromSelection, >RaiseShapeEvents
'-- Args          : obj - any object
'-- Returns       : True if a shape
'----------------------------------------------------------
Private Function IsShape(ByVal obj As Object) As Boolean
    
    Select Case TypeName(obj)
        
        Case "Rectangle", "Arc", "Oval", "Drawing", "Picture", "ChartArea", "TextBox"
            IsShape = True
        Case Else
            IsShape = False
        
    End Select

End Function

'----------------------------------------------------------
'-- Purpose       : True if the object is a chart element (series / axis / legend / ...).
'-- Prerequisites : none
'-- Invoked       : Me>coCmdBrs_OnUpdate
'-- Args          : obj - any object
'-- Returns       : True if a chart element
'----------------------------------------------------------
Private Function IsChartElement(ByVal obj As Object) As Boolean
    
    Select Case TypeName(obj)
        
        Case "PlotArea", "Series", "DataLabels", "Axis", _
             "AxisTitle", "ChartTitle", "GridLines", "Legend", "Walls" ', "ChartArea"
            IsChartElement = True
        
        Case Else
            IsChartElement = False
            
    End Select

End Function

'----------------------------------------------------------
'-- Purpose       : True if the Selection pane (CommandBars("Selection")) is open.
'-- Prerequisites : none
'-- Invoked       : Me>coCmdBrs_OnUpdate, >RaiseShapeEvents
'-- Returns       : True if visible
'----------------------------------------------------------
Private Function IsSelectionPaneVisible() As Boolean
    
    On Error Resume Next
    IsSelectionPaneVisible = Application.CommandBars("Selection").Visible
    On Error GoTo 0

End Function

#End If 'if Not Mac : see l.295

'----------------------------------------------------------
'-- Purpose  : Reads PageSetup and raises PageSetupChanged on a paper-size / orientation change.
'-- Invoked  : mmodCustomRibbon>RCbPageSetupDialog ; mxAppEventsManager>coAppEvent_SheetActivate,
'              >coAppEvent_WorkbookBeforePrint
'----------------------------------------------------------
Public Sub CheckPageSetupChange()

    On Error GoTo ErrH:

Dim lCurrPaperSize As Long, lCurrOrientation As Long

    lCurrPaperSize = ActiveSheet.PageSetup.PaperSize
    lCurrOrientation = ActiveSheet.PageSetup.Orientation

    If lCurrPaperSize <> clLastKnownPaperSize Or lCurrOrientation <> clLastKnownOrientation Then
        RaiseEvent PageSetupChanged(clLastKnownPaperSize, lCurrPaperSize, clLastKnownOrientation, lCurrOrientation)
        '-- re-cache the resulting PageSetup (the consumer may have reverted an unsupported paper)
        clLastKnownPaperSize = ActiveSheet.PageSetup.PaperSize
        clLastKnownOrientation = ActiveSheet.PageSetup.Orientation
    End If

    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxMapShapesEventsWatch.CheckPageSetupChange", Err.Description, Erl
End Sub


Private Sub Class_Initialize()
    #If mxDEBUG Then
    plShapesWatchInstances = plShapesWatchInstances + 1
    #End If
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plShapesWatchInstances = plShapesWatchInstances - 1
    #End If
End Sub
