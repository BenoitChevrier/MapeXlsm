VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapFormatter"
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
' Class name    : mxMapFormatter
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxMapFormatter
' Purpose       : Centralizes the physical (Excel.Shape) manipulations on the map
'                 sheet : geometry, z-order and lifecycle (group / ungroup / delete /
'                 select). Logical classes (mxMapShapes, mxLegendShapes, mxMapLayout,
'                 mxLayer, ...) decide what to change and delegate the how here.
'                 Every mutation is bracketed by the shapes-events watcher suspension
'                 (SuspendWatching / ResumeWatching on mxMapShapesEventsWatch)
' Depends on    : mxMap, mxMapShapes, mxMapShapesEventsWatch, mxMapIDsHandler, mxLayer,
'                 mxMapsPaperFormats, gpcDictionary, fmodArraysFunctions
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' Parent                                mxMap                               Read-Write  : write-once
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' === Z-order ===
' Public  Order                         ()                                              : re-stacks every layer's shapes
' Public  SendToBack                    (ByVal sUID As String)                          : shape to the back of the z-order
' Public  BringForward                  (ByVal sUID As String, ByVal lSteps As Long)    : shape forward by n positions
' Public  SendBackward                  (ByVal sUID As String, ByVal lSteps As Long)    : shape backward by n positions
'
' === Geometry ===
' Public  ScaleMap                      ()                                              : scales and centers the drawn map to paper
'
' === Lifecycle ===
' Public  DeleteShape                   (ByVal sUID As String)                          : deletes one Excel shape (tolerant)
' Public  GroupShapes                   ()                                              : groups the whole map by ID hierarchy
' Public  UnGroupShapes                 ()                                              : ungroups everything but the legends
' Public  DisplayMapShapesText          (ByRef oCtrl As MSForms.control)                : toggles texts of one level+type family
'
' === Private helpers ===
' Private SuspendWatch                  ()                                              : suspends the shapes-events watcher
' Private ResumeWatch                   ()                                              : resumes it (re-syncs geometry caches)
' Private GetText                       (ByVal sStringID As String) As String           : localizer wrapper
'--------------------------------------

Option Explicit

'---- Class property variables
Private cpParent                        As mxMap
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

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


'----------------------------------------------------------
' Methods
'----------------------------------------------------------


'--------------------------
' Z-order methods
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Re-stacks every layer's shapes to the front in key order, then stores
'                   the fresh z-positions back into each layer
'-- Prerequisites : Me>ParentMap>Layers and MapShapes are loaded
'-- Invoked       : none : a dev tool, called by hand on the active map
'-- Args          : none
'----------------------------------------------------------
Public Sub Order()

    On Error GoTo ErrH:

Dim mxL     As mxLayer
Dim sShpUID As String
Dim i       As Long

    SuspendWatch

    With Me.ParentMap

    For Each mxL In .Layers
        mxL.MapShapesList.Sort peFCT_SLISTS_SORTING_BYKEYS, True, 0
        For i = 1 To mxL.MapShapesList.Count
            sShpUID = mxL.MapShapesList.GetKey(i)
            With .MapShapes(sShpUID).BuiltInShapeObj
                .ZOrder msoBringToFront
                mxL.MapShapesList(sShpUID) = .ZOrderPosition
            End With
        Next
        mxL.Update
    Next
    
    End With
    
    ResumeWatch
    
    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    ResumeWatch
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMapFormatter.Order", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Sends the shape to the back of the sheet z-order
'-- Prerequisites : the shape sUID exists on the map sheet
'-- Invoked       : mxBackgroundShapes>DrawBackgroundComponent, >DrawFromMapSource,
'                   >DrawNeighbourShapes, >Load
'-- Args          : sUID = shape unique id
'----------------------------------------------------------
Public Sub SendToBack(ByVal sUID As String)
    
    On Error GoTo ErrH:
    
    SuspendWatch
    Me.Parent.MapSheet.Shapes(sUID).ZOrder msoSendToBack
    ResumeWatch
    
    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    ResumeWatch
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMapFormatter.SendToBack", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : moves the shape forward by lSteps z-positions
'-- Prerequisites : shape sUID exists on the map sheet
'-- Invoked       : mxLayer>ShapeUp
'-- Args          : sUID - shape unique id ; lSteps - number of forward steps
'----------------------------------------------------------
Public Sub BringForward(ByVal sUID As String, ByVal lSteps As Long)

    On Error GoTo ErrH:

    Dim oShp As Shape

    SuspendWatch
    Set oShp = Me.Parent.MapSheet.Shapes(sUID)

    Dim i As Long
    For i = 1 To lSteps
        oShp.ZOrder msoBringForward
    Next

    ResumeWatch

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    ResumeWatch
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMapFormatter.BringForward", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : moves the shape backward by lSteps z-positions
'-- Prerequisites : shape sUID exists on the map sheet
'-- Invoked       : mxLayer>ShapeDown
'-- Args          : sUID - shape unique id ; lSteps - number of backward steps
'----------------------------------------------------------
Public Sub SendBackward(ByVal sUID As String, ByVal lSteps As Long)

    On Error GoTo ErrH:

    Dim oShp As Shape

    SuspendWatch
    Set oShp = Me.Parent.MapSheet.Shapes(sUID)

    Dim i As Long
    For i = 1 To lSteps
        oShp.ZOrder msoSendBackward
    Next

    ResumeWatch

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    ResumeWatch
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMapFormatter.SendBackward", sErrDesc, lErrLine

End Sub


'--------------------------
' Geometry methods
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Groups the drawn sectors and backgrounds, scales the group to the paper
'                   format (margins deducted), repositions and centers it, ungroups, then
'                   re-wires every BuiltInShapeObj reference (the cut/paste breaks them)
'                   and sets the print area
'-- Prerequisites : the map is drawn ; Me>ParentMap>MapLayout defaults are set
'-- Invoked       : mxMap>DrawMap
'-- Args          : none
'-- N.B           : timed under mxDEBUG, in three phases : the array of the shapes, the grouping, and the
'                   first read of the group's box, where Excel performs the deferred grouping
'----------------------------------------------------------
Public Sub ScaleMap()

    On Error GoTo ErrH:

Dim oSheet                  As Worksheet
Dim oGroupShape             As Shape
Dim oShapeRange             As ShapeRange
Dim asShapesToGroup()
Dim dblMargin               As Double
Dim dblPaperWidth           As Double, dblPaperHeight As Double
Dim dblMaxWidth             As Double
Dim dblMaxHeight            As Double
Dim dblMaxScaleMapRatio     As Double
Dim dblHeightScaleMapRatio  As Double
Dim dblWidthScaleMapRatio   As Double
Dim dblLeftOffset           As Double
Dim lPaperSize              As Long
Dim lOrientation            As Long
Dim lShapesNb               As Long
Dim lIndex                  As Long

    #If mxDEBUG Then
    Dim sngS0 As Single, sngSP As Single
    sngS0 = Timer: sngSP = sngS0
    Debug.Print "  -- ScaleMap"
    #End If


'---- 'In progress' window. During a draw the caller owns a progress bar, and two windows must never be
'     shown at once : both mark Maps>OperationSheet. Standalone, the wait message is kept. Group, Ungroup
'     and the Placement pass are three indivisible COM calls : the bar can only name them
    Dim bOwnsWindow As Boolean
    bOwnsWindow = Not ThisWorkbook.Maps.ProgressOwned
    If bOwnsWindow Then _
        ThisWorkbook.Maps.ShowOperationMessage GetText("UFM_UFPRGSBR_MSG_TEXT_SCALINGINPROGRESS")
    ThisWorkbook.Maps.ProgressLocal 0, GetText("UFM_UFPRGSBR_MSG_TEXT_GROUPINGINPROGRESS"), True
    
'---- Suspends shapes events watch
    Application.ScreenUpdating = False
    SuspendWatch
        
'---- Initializes variables
    With Me.ParentMap
    Set oSheet = .MapSheet
    lPaperSize = .MapLayout.DefaultPaperSize
    lOrientation = .MapLayout.DefaultOrientation
    dblMargin = Application.CentimetersToPoints(1)
    End With

    #If mxDEBUG Then
    xdevTick "     message, watch, settings", sngSP, sngS0
    #End If

'---- Groups map. The shapes are designated by index, never by name : Shapes.Range(names) scans the whole
'     collection for each name and is ten times slower, and the array of names costs one COM read per
'     shape. The grouping itself costs the same either way
    lShapesNb = oSheet.Shapes.Count
    ReDim avShapesToGroup(1 To lShapesNb)
    For lIndex = 1 To lShapesNb
        avShapesToGroup(lIndex) = lIndex
    Next lIndex

    #If mxDEBUG Then
    xdevTick "     index array (" & lShapesNb & " shapes)", sngSP, sngS0
    #End If

     Set oShapeRange = oSheet.Shapes.Range(avShapesToGroup)

    #If mxDEBUG Then
    xdevTick "     *** Range(indexes) resolve", sngSP, sngS0
    #End If

    oShapeRange.Group
    ThisWorkbook.Maps.ProgressLocal 0.44
    
    #If mxDEBUG Then
    xdevTick "     *** Range(names).Group", sngSP, sngS0
    #End If

    Set oGroupShape = oSheet.Shapes(1)


'---- Reads the paper dimensions already oriented
    With ThisWorkbook.Maps.MapsPaperFormats
    If Not .GetDimensionsPt(lPaperSize, lOrientation, dblPaperWidth, dblPaperHeight) Then
        MsgBox GetText("MBX_USRWARNG_MSG_TEXT_PAGEFORMATNOTSUPPORTED"), vbInformation
        .GetDimensionsPt xlPaperA4, lOrientation, dblPaperWidth, dblPaperHeight
    End If
    End With

    #If mxDEBUG Then
    xdevTick "     paper dimensions", sngSP, sngS0
    #End If

' Deducts the margins and the header column/row
    dblMaxWidth = dblPaperWidth - (dblMargin * 2) - (oSheet.Columns(1).Width * 1.2)
    dblMaxHeight = dblPaperHeight - (dblMargin * 2) - oSheet.Rows(1).Height
    With oGroupShape
        'defines max ratio for scaling
        dblHeightScaleMapRatio = dblMaxHeight / .Height
        dblWidthScaleMapRatio = dblMaxWidth / .Width
        'defines scaling ratio and scales map
        If .Width * dblHeightScaleMapRatio > dblMaxWidth Then _
            dblMaxScaleMapRatio = dblWidthScaleMapRatio Else _
            dblMaxScaleMapRatio = dblHeightScaleMapRatio
        .LockAspectRatio = msoTrue
    End With

    #If mxDEBUG Then
    xdevTick "     *** group box read (deferred Group paid here)", sngSP, sngS0
    #End If

    #If mxDEBUG Then
    If pbInjectScaleMapCrash Then Err.Raise vbObjectError + 9999, "TEST", "Injected ScaleMap crash"
    #End If

'---- Scales map
    oGroupShape.ScaleHeight dblMaxScaleMapRatio, msoFalse, msoScaleFromTopLeft

    #If mxDEBUG Then
    xdevTick "     ScaleHeight", sngSP, sngS0
    #End If

'--- Repositions map
    With oGroupShape
        .top = oSheet.Range("D8").top
        .Left = oSheet.Range("D8").Left
    End With

    #If mxDEBUG Then
    xdevTick "     reposition", sngSP, sngS0
    #End If

'--- Ungroups map
    ThisWorkbook.Maps.ProgressLocal 0.46, GetText("UFM_UFPRGSBR_MSG_TEXT_UNGROUPINGINPROGRESS"), True
    oGroupShape.Ungroup
    ThisWorkbook.Maps.ProgressLocal 0.63, GetText("UFM_UFPRGSBR_MSG_TEXT_ANCHORINGINPROGRESS"), True
    
    #If mxDEBUG Then
    xdevTick "     *** Ungroup", sngSP, sngS0
    #End If
    
'--- Resets Placement attribute
    Dim oShape As Shape
    For Each oShape In oSheet.Shapes
        oShape.Placement = xlFreeFloating
    Next oShape
    oSheet.Cells(1, 1).Activate

    #If mxDEBUG Then
    xdevTick "     *** Placement loop", sngSP, sngS0
    #End If

'---- Resumes shapes events watch
    ThisWorkbook.Maps.ProgressLocal 0.83
    ResumeWatch
    Application.ScreenUpdating = True
    If bOwnsWindow Then ThisWorkbook.Maps.CloseOperationMessage
    
    #If mxDEBUG Then
    xdevTick "     resume, screen, message", sngSP, sngS0
    #End If
    
    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    ResumeWatch
    Application.ScreenUpdating = True
    If bOwnsWindow Then ThisWorkbook.Maps.CloseOperationMessage
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMapFormatter.ScaleMap", sErrDesc, lErrLine
    
End Sub

'--------------------------
' Lifecycle methods
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Groups the whole map into one named group, nesting sub-groups along the
'                   sectors ID hierarchy ; legend shapes stay out
'-- Prerequisites : the map is drawn ; exits when Me>ParentMap>Grouped is already True
'-- Invoked       : mmodCustomRibbon>RCbGroupMap, >RCbMapLayoutOrientation ;
'                   mxDataShapes>DrawDataShapes ; mxGeoCodedShapes>DeleteAllObjects, >DrawAllGCShapes,
'                   >ReplaceAllGCShapes ; mxSectorsGroups>SetGroupsDimensions
'-- Args          : none
'----------------------------------------------------------
Public Sub GroupShapes()

    On Error GoTo ErrH:

Dim oShp    As Shape
Dim avIdx() As Variant
Dim i       As Long, n As Long

'---- Exits if map is already grouped
    If Me.ParentMap.Grouped Then Exit Sub

'---- 'In progress' message user form
    ThisWorkbook.Maps.ShowOperationMessage _
        ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFPRGSBR_MSG_TEXT_GROUPINGINPROGRESS")

'---- Screen updating off : the Group call would repaint the whole sheet otherwise
    Dim bScreenUpd As Boolean
    bScreenUpd = Application.ScreenUpdating
    Application.ScreenUpdating = False
    Application.Cursor = xlWait    'the deferred group build below costs up to ~15 s on a 8 700-shape map
    
'---- Suspends MapShape objects watch
    SuspendWatch

'---- Stops the watch here, while the shapes are still live top-level objects : releasing the registry
'     references after the grouping is far slower. No tick can fire in between, the watch is suspended
    Dim bWasWatching As Boolean
    With Me.Parent.MapShapes.MapShapesEventsWatch
        bWasWatching = .IsWatching
        If bWasWatching Then .StopWatching
    End With

'---- one pass : collects the sheet-level index of every map object (legends and foreign shapes excluded).
'     One flat group : every reader of the grouped state knows only the root name (GroupedMapID)
    ReDim avIdx(1 To Me.Parent.MapSheet.Shapes.Count)
    With Me.MapIDsHandler
        For Each oShp In Me.Parent.MapSheet.Shapes
            i = i + 1
            If .HasIDAMapObjectPrefix(oShp.Name) Then
                If Not .HasIDALegendShapePrefix(oShp.Name) Then
                    n = n + 1
                    avIdx(n) = i
                End If
            End If
        Next oShp
    End With

'---- Groups shapes and gives final name to the grouped map
    If n > 1 Then
        ReDim Preserve avIdx(1 To n)
        With Me.Parent.MapSheet.Shapes.Range(avIdx).Group
            .Name = ThisWorkbook.Maps.GroupedMapID
            .LockAspectRatio = msoTrue
        End With
    End If

'---- Forces Excel's deferred group build here, under the wait cursor : the Group call above returns at
'     once, and the first later touch of the group, possibly by the watcher, would pay for the build
    Dim dblDummy As Double
    dblDummy = Me.Parent.MapSheet.Shapes(ThisWorkbook.Maps.GroupedMapID).Width
    
'---- Saves map state and map flags
    With Me.Parent
        If Not .LoadingInProgress Then
        .Grouped = True
        .MapBackupSheet.SaveFlagsProjectFlags
        End If
    End With
    
    ResumeWatch False    'nothing to refresh : the watch is stopped, the restart below reseeds

    If bWasWatching Then Me.Parent.MapShapes.MapShapesEventsWatch.StartWatching Me.Parent.MapSheet

    Application.ScreenUpdating = bScreenUpd
    Application.Cursor = xlDefault
    ThisWorkbook.Maps.CloseOperationMessage
    
    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    ResumeWatch
    If bWasWatching Then Me.Parent.MapShapes.MapShapesEventsWatch.StartWatching Me.Parent.MapSheet
    Application.ScreenUpdating = True
    Application.Cursor = xlDefault
    ThisWorkbook.Maps.CloseOperationMessage
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMapFormatter.GroupShapes", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Ungroups every group of the map sheet except the legends, looping until
'                   no nested group remains
'-- Prerequisites : none
'-- Invoked       : mmodCustomRibbon>RCbDynMenuSelectByLvl, >RCbDynMenuSelectBySect,
'                   >RCbDynMenuSelectByType, >RCbUngroupMap ; mxDataShapes>DrawDataShapes ;
'                   mxMaps>LoadMap ; mxSectorsGroups>SetGroupsDimensions ;
'                   mxUfCtrlEventsHFormatting2>UngroupMapForGeocoding
'-- Args          : none
'----------------------------------------------------------
Public Sub UnGroupShapes()

    On Error GoTo ErrH:

Dim oSheet          As Worksheet
Dim oShape          As Shape
Dim cToUngroup      As Collection
Dim vName           As Variant
Dim bAnyUngrouped   As Boolean

    SuspendWatch

    Set oSheet = Me.Parent.MapSheet

    Do
        bAnyUngrouped = False
        Set cToUngroup = New Collection

    '---- Identifies groups to ungroup
        For Each oShape In oSheet.Shapes
            If oShape.Type <> msoGroup Then GoTo NextShape
            If Me.MapIDsHandler.HasIDALegendShapePrefix(oShape.Name) Then GoTo NextShape    ' skips legends
            cToUngroup.Add oShape.Name
NextShape:
        Next

    '---- Ungroups them
        For Each vName In cToUngroup
            On Error Resume Next
            oSheet.Shapes(CStr(vName)).Ungroup
            On Error GoTo ErrH:
            bAnyUngrouped = True
        Next

    Loop While bAnyUngrouped

    '---- Saves project flag
    With Me.Parent
        If Not .LoadingInProgress Then
            .Grouped = False
            .MapBackupSheet.SaveFlagsProjectFlags
        End If
    End With

    ResumeWatch False

    '-- Structural change under suspension : the watch dictionaries (not only the
    '   geometry caches) must be reseeded, else the first tick in CommandBars_OnUpdate sees a ghost ungroup
    '   and the GroupedMapID refusal loops on an undo stack our own operation cleared
    With Me.Parent.MapShapes.MapShapesEventsWatch
        If .IsWatching Then
            .StopWatching
            .StartWatching oSheet
        End If
    End With

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    ResumeWatch
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMapFormatter.UnGroupShapes", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : deletes the Excel shape identified by sUID (collection
'                   bookkeeping stays in the calling logical class)
'-- Prerequisites : none (no-op if the shape is already absent)
'-- Invoked       : mxBackgroundShapes>Delete ; mxDataShapes>DeleteDataShape ;
'                   mxLegendShapes>Delete, >Layout, >RedrawLegend
'-- Args          : sUID - shape unique id
'----------------------------------------------------------
Public Sub DeleteShape(ByVal sUID As String)
    
    On Error GoTo ErrH:

Dim oShp As Shape
    
    SuspendWatch
    
    On Error Resume Next
    Set oShp = Me.Parent.MapSheet.Shapes(sUID)
    On Error GoTo ErrH:
    If Not oShp Is Nothing Then oShp.Delete
    ResumeWatch
    
    Exit Sub
    
ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    ResumeWatch
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMapFormatter.DeleteShape", sErrDesc, lErrLine
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Toggles the text visibility of every map shape of one level and type
'                   family, re-applying number format, font color and size when shown
'-- Prerequisites : Me>ParentMap>MapShapes is populated (level/type index available)
'-- Invoked       : mxUfCtrlEventsHFormatting2>TtlVisb, >TxtVisb
'-- Args          : oCtrl = the calling form control (its name carries the level and type)
'----------------------------------------------------------
Public Sub DisplayMapShapesText(ByRef oCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim mxMShp           As Variant 'mxMapShape
Dim sDShpTypeTokenID As String
Dim sLvl           As String
Dim bVisible         As Boolean

    With Me.MapIDsHandler
        sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCtrl.Name)
        sLvl = .GetLvlFromID(oCtrl.Name)
    End With
    bVisible = oCtrl.Value

    For Each mxMShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sDShpTypeTokenID)
        
        With mxMShp
            .DisplayText bVisible
            If bVisible Then .MapShapeText.SetNumberFormat .MapShapeText.DigitsCount, .MapShapeText.IsNumberFormatInPercent
            .SetFontColor Me.ParentMap.MapShapes.MapShapesAttributesTable(peTBL_MSHPATTS_FONTCOLOR, .ShapeUID)
            .SetFontSize Me.ParentMap.MapShapes.MapShapesAttributesTable(peTBL_MSHPATTS_FONTSIZE, .ShapeUID)
            If TypeName(mxMShp) = "mxDataShapeLabel" Then .FormatTextWrapping
        End With
    
    Next
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapFormatter.DisplayMapShapesText", Err.Description, Erl

End Sub


'--------------------------
' Private helpers
'--------------------------

'----------------------------------------------------------
'-- Purpose       : suspends the shapes-events watcher (owned by mxMapShapes)
'-- Prerequisites : none
'-- Invoked       : Me>BringForward, >DeleteShape, >GroupShapes, >Order, >ScaleMap, >SendBackward,
'                   >SendToBack, >UnGroupShapes
'-- Args          : none
'----------------------------------------------------------
Private Sub SuspendWatch()
    Me.ParentMap.MapShapes.MapShapesEventsWatch.SuspendWatching
End Sub

'----------------------------------------------------------
'-- Purpose       : resumes the watcher (its setter re-syncs the geometry caches)
'-- Prerequisites : a prior SuspendWatch
'-- Invoked       : Me>BringForward, >DeleteShape, >GroupShapes, >Order, >ScaleMap, >SendBackward,
'                   >SendToBack, >UnGroupShapes
'-- Args          : none
'----------------------------------------------------------
Private Sub ResumeWatch(Optional ByVal bRefreshGeometryCaches As Boolean = True)
    Me.ParentMap.MapShapes.MapShapesEventsWatch.ResumeWatching bRefreshGeometryCaches
End Sub

'----------------------------------------------------------
'-- Purpose       : Wrapper for ThisWorkbook.Maps.MapsLocalizer.GetText
'-- Prerequisites : none
'-- Invoked       : Me>ScaleMap
'-- Args          : sStringID = text ID
'-- Returns       : localized text
'----------------------------------------------------------
Private Function GetText(ByVal sStringID As String) As String
    GetText = ThisWorkbook.Maps.MapsLocalizer.GetText(sStringID)
End Function

