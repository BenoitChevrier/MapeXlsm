Attribute VB_Name = "xdevSmokeTest"
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
' Licensed under the MapeXlsm License 1.1
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Module name   :   xdevSmokeTest
' Purpose       :   non-regression recipe for the deallocation campaign : captures a counter
'                   baseline, then checks that any scenario returns to it.
'                   Dev only - excluded from the User build
'
'------------------------------------------------------------------------------

Option Explicit

#If Not Mac Then

#If mxDEBUG Then


#If VBA7 Then
    Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef lpPerformanceCount As Currency) As Long
    Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
#Else
    Private Declare Function QueryPerformanceCounter Lib "kernel32" (ByRef lpPerformanceCount As Currency) As Long
    Private Declare Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
#End If


Private mavBase                 As Variant
Private mavPrev                 As Variant
Private mbIsBaseCaptured        As Boolean

'-- What SmokeModifyRepresentation does to the drawn representation
Public Enum peFCT_SMKTST_MDFACTNS
    peFCT_SMKTST_MDFACTN_REMOVEONEDATA = 1
    peFCT_SMKTST_MDFACTN_REMOVEREPRESENTATION
    peFCT_SMKTST_MDFACTN_CHANGECHARTTYPE
End Enum

Public plMapInstances                   As Long
Public plSectorShapeInstances           As Long
Public plDataShapesInstances            As Long
Public plDataShapeInstances             As Long
Public plMapShapesInstances             As Long

Public plMapSourceSheetInstances        As Long
Public plUFormInstances                 As Long
Public plCtrlDispatcherInstances        As Long
Public plSectorInstances                As Long
Public plLayerInstances                 As Long
Public plIDsHandlerInstances            As Long

Public plMatrixLoads                    As Long

Public plLegendShapeInstances           As Long
Public plLegendShapesInstances          As Long

Public plCtrlHandlerInstances           As Long
Public plShapesWatchInstances           As Long

Public plDataSeriesInstances            As Long
Public plDataSeriesPointInstances       As Long
Public plDataSeriesLabelInstances       As Long
Public plDataShapeTypeInstances         As Long
Public plDataShapeTypeTokenInstances    As Long
Public plBackgroundShapeInstances       As Long
Public plGeoCodedShapeInstances         As Long
Public plSectorsGroupInstances          As Long
Public plMapShapeTextInstances          As Long
Public plMapShapeCoreInstances          As Long
                                        
Public plDataChartInstances             As Long
Public plDataSeriesCollInstances        As Long
Public plDataSeriesPointsCollInstances  As Long
Public plDataSeriesLabelsCollInstances  As Long

Public plGpcTableInstances              As Long
Public plGpcSortableListInstances       As Long

Public plGpcTreeViewInstances           As Long
Public plGpcTreeNodeInstances           As Long
Public plGpcTreeNodeUIInstances         As Long

Public pbInjectLoadMapCrash             As Boolean
Public pbInjectScaleMapCrash            As Boolean


'-- Accumulators for the background drawing, filled under #If mxDEBUG by mxBackgroundShapes.
'   Public here, like plSectorInstances : the delivered classes only touch them in debug
Public pdblBgDraw                       As Double   'DrawFreeForm
Public pdblBgAdd                        As Double   'AddBgShape
Public pdblBgFmt                        As Double   'fill / line writes
Public pdblBgZOrder                     As Double   'SendToBack
Public plBgShapes                       As Long     'how many background shapes went through
Public pdblBgName                       As Double   'MakeBgdShapeID + Shape.Name write
Public pdblBgLayer                      As Double   'GetIDDefaultLayerIDFromDTypeTokenID
Public pdblBgFrame                      As Double   'DrawBackFrame, total
'-- DrawBackFrame, broken down into its four phases
Public pdblBFKeys                       As Double   'ShapeUID array, ReDim Preserve in the loops
Public pdblBFResolve                    As Double   'Shapes.Range(NAMES) for the bbox pass
Public pdblBFBox                        As Double   'bbox loop, 6 COM geometry reads per shape
Public pdblBFLimb                       As Double   'projection info + limb / fragment parsing
Public pdblBFMove                       As Double   'margin block, total
Public pdblBFMove2                      As Double   'margin block : the second Shapes.Range(NAMES)
Public pdblBFIncr                       As Double   'margin block : IncrementLeft + IncrementTop
Public pdblBFComp                       As Double   'DrawBackgroundComponent, ocean and frame
Public pdblBFUpdate                     As Double   'MapShapes.Update
Public plBFCalls                        As Long     'how many times DrawBackFrame ran
Public plBFKeys                         As Long     'how many names went into the ShapeRange

Public pdctMatrixKeys                   As gpcDictionary
'-- and the order they were read in : the counts say how much is wasted, only the sequence says
'   why. 40 loads of one GrpT sheet for 7 groups means something interleaves between each
Public psMatrixSequence                 As String


'--------------------------------------
' Methods
'--------------------------------------

'----------------------------------------------------------
'-- Purpose       : dev : zeroes the matrix-load counters before a draw
'-- Invoked       : by hand, immediate window :  xdevResetMatrixLoads
'----------------------------------------------------------
Public Sub xdevResetMatrixLoads()
    plMatrixLoads = 0
    Set pdctMatrixKeys = Nothing
    psMatrixSequence = vbNullString
End Sub

'----------------------------------------------------------
'-- Purpose       : dev : what the translation matrices were read, and how often. Decides step 5 of
'                   the i18n plan - whether the localizer's single-slot cache needs more slots
'-- Invoked       : by hand, immediate window :  xdevPrintMatrixLoads
'-- N.B           : a triple read once costs nothing to a bigger cache. Only the repeats matter,
'                   and they are listed
'----------------------------------------------------------
Public Sub xdevPrintMatrixLoads()

    Dim v       As Variant
    Dim lRepeat As Long
    Dim i As Long

    Debug.Print String$(70, "-")
    Debug.Print "MATRIX LOADS   " & plMatrixLoads & " sheet read(s)"
    If pdctMatrixKeys Is Nothing Then
        Debug.Print "  no triple recorded - counters were reset, or the build did not run"
        Debug.Print String$(70, "-")
        Exit Sub
    End If

    Debug.Print "  distinct (workbook, sheet, language) : " & pdctMatrixKeys.Count
    Debug.Print "  avoidable by a multi-slot cache      : " & (plMatrixLoads - pdctMatrixKeys.Count)
    For Each v In pdctMatrixKeys.Keys
        If pdctMatrixKeys(v) > 1 Then
            lRepeat = lRepeat + 1
            If lRepeat <= 25 Then Debug.Print "  " & pdctMatrixKeys(v) & " x   " & v
        End If
    Next v
    If lRepeat = 0 Then Debug.Print "  every triple read ONCE : the single slot is already optimal"
    If lRepeat > 25 Then Debug.Print "  ... " & (lRepeat - 25) & " more repeated triple(s)"
    
        '-- the sequence, consecutive repeats collapsed : the alternation pattern in a few lines
    Dim asSeq() As String
    Dim lRun    As Long
    Dim sPrev   As String
    Dim lShown  As Long
    If Len(psMatrixSequence) > 0 Then
        Debug.Print "  -- read order (consecutive repeats collapsed, first 40 runs)"
        asSeq = Split(psMatrixSequence, vbLf)
        sPrev = asSeq(0): lRun = 0
        For i = 0 To UBound(asSeq)
            If asSeq(i) = sPrev Then
                lRun = lRun + 1
            Else
                lShown = lShown + 1
                If lShown <= 40 Then Debug.Print "  " & IIf(lRun > 1, lRun & " x ", "     ") & sPrev
                sPrev = asSeq(i): lRun = 1
            End If
        Next i
        lShown = lShown + 1
        If lShown <= 40 Then Debug.Print "  " & IIf(lRun > 1, lRun & " x ", "     ") & sPrev
        If lShown > 40 Then Debug.Print "  ... " & (lShown - 40) & " more run(s)"
    End If
    
    
    Debug.Print String$(70, "-")

End Sub


'----------------------------------------------------------
'-- Purpose       : dev : zeroes the background accumulators before a draw
'-- Invoked       : mxMap>DrawMap (under #If mxDEBUG)
'----------------------------------------------------------
Public Sub xdevResetShapeTimers()
    pdblBgDraw = 0: pdblBgAdd = 0: pdblBgFmt = 0: pdblBgZOrder = 0: plBgShapes = 0
    pdblBgName = 0: pdblBgLayer = 0: pdblBgFrame = 0
    pdblBFKeys = 0: pdblBFResolve = 0: pdblBFBox = 0: pdblBFLimb = 0
    pdblBFMove = 0: pdblBFComp = 0: pdblBFUpdate = 0: plBFCalls = 0: plBFKeys = 0
    pdblBFMove2 = 0: pdblBFIncr = 0
End Sub

'----------------------------------------------------------
'-- Purpose       : dev : prints what the background drawing spent, and where
'-- Invoked       : mxMap>DrawMap (under #If mxDEBUG)
'----------------------------------------------------------
Public Sub xdevPrintShapeTimers()
    Debug.Print "  background shapes " & plBgShapes
    Debug.Print "  DrawFreeForm      " & Format$(pdblBgDraw, "0.00") & " s"
    Debug.Print "  AddBgShape        " & Format$(pdblBgAdd, "0.00") & " s"
    Debug.Print "  fill / line       " & Format$(pdblBgFmt, "0.00") & " s"
    Debug.Print "  SendToBack        " & Format$(pdblBgZOrder, "0.00") & " s"
    Debug.Print "  layer ID          " & Format$(pdblBgLayer, "0.00") & " s"
    Debug.Print "  Shape.Name write  " & Format$(pdblBgName, "0.00") & " s"
    Debug.Print "  DrawBackFrame     " & Format$(pdblBgFrame, "0.00") & " s" & _
                "   (" & plBFCalls & " call(s), " & plBFKeys & " names)"
    Debug.Print "    key array       " & Format$(pdblBFKeys, "0.00") & " s"
    Debug.Print "    Range(NAMES)    " & Format$(pdblBFResolve, "0.00") & " s"
    Debug.Print "    bbox loop       " & Format$(pdblBFBox, "0.00") & " s"
    Debug.Print "    limb parsing    " & Format$(pdblBFLimb, "0.00") & " s"
    Debug.Print "    margin / move   " & Format$(pdblBFMove, "0.00") & " s"
    Debug.Print "      2nd Range     " & Format$(pdblBFMove2, "0.00") & " s"
    Debug.Print "      Increment x2  " & Format$(pdblBFIncr, "0.00") & " s"
    Debug.Print "    components      " & Format$(pdblBFComp, "0.00") & " s"
    Debug.Print "    MapShapes.Update" & Format$(pdblBFUpdate, "0.00") & " s"
    Debug.Print "  ACCOUNTED         " & Format$(pdblBgDraw + pdblBgAdd + pdblBgFmt + _
                                                 pdblBgZOrder + pdblBgName + pdblBgLayer, "0.00") & " s"

End Sub

'----------------------------------------------------------
'-- Purpose       : The live instance counters of the project's classes, on one line
'-- Prerequisites : none
'-- Invoked       : -
'-- Args          : none
'-- Returns       : the line
'----------------------------------------------------------
Public Function InstanceCounts() As String

Dim s As String

    s = "Map=" & plMapInstances & " MapShapes=" & plMapShapesInstances
    s = s & " | DShps=" & plDataShapesInstances & " DShp=" & plDataShapeInstances & " SctShp=" & plSectorShapeInstances
    s = s & " || SrcSht=" & plMapSourceSheetInstances & " UForm=" & plUFormInstances
    s = s & " Dispatch=" & plCtrlDispatcherInstances & " Sect=" & plSectorInstances
    s = s & " Layer=" & plLayerInstances & " IDsH=" & plIDsHandlerInstances
    s = s & " Lgd=" & plLegendShapeInstances & "/" & plLegendShapesInstances
    s = s & " ctrlhdlr=" & plCtrlHandlerInstances & " shpwatch=" & plShapesWatchInstances
    s = s & " ||| DSer=" & plDataSeriesInstances & " DPnt=" & plDataSeriesPointInstances & " DLbl=" & plDataSeriesLabelInstances
    s = s & " | DTyp=" & plDataShapeTypeInstances & " DTkn=" & plDataShapeTypeTokenInstances
    s = s & " | BgdShp=" & plBackgroundShapeInstances & " GcdShp=" & plGeoCodedShapeInstances & " Grp=" & plSectorsGroupInstances
    s = s & " | MShpCore=" & plMapShapeCoreInstances & " ShpTxt=" & plMapShapeTextInstances
    s = s & " || DChart=" & plDataChartInstances & " DSerColl=" & plDataSeriesCollInstances
    s = s & " DPnts=" & plDataSeriesPointsCollInstances & " DLbls=" & plDataSeriesLabelsCollInstances
    s = s & " |||| gpcTbl=" & plGpcTableInstances & " gpcSLst=" & plGpcSortableListInstances
    s = s & " gpcTrV=" & plGpcTreeViewInstances & " gpcTrN=" & plGpcTreeNodeInstances & " gpcTrNUI=" & plGpcTreeNodeUIInstances
    
    InstanceCounts = s

End Function

'----------------------------------------------------------
'-- Purpose       : Current value of every instance counter, in display order
'----------------------------------------------------------
Private Function Counters() As Variant
    Counters = Array(plMapInstances, plMapShapesInstances, plDataShapesInstances, plDataShapeInstances, _
                     plSectorShapeInstances, plMapSourceSheetInstances, plUFormInstances, _
                     plCtrlDispatcherInstances, plSectorInstances, plLayerInstances, _
                     plIDsHandlerInstances, plLegendShapeInstances, plLegendShapesInstances, plCtrlHandlerInstances, plShapesWatchInstances, _
                     plDataSeriesInstances, plDataSeriesPointInstances, plDataSeriesLabelInstances, _
                     plDataShapeTypeInstances, plDataShapeTypeTokenInstances, _
                     plBackgroundShapeInstances, plGeoCodedShapeInstances, plSectorsGroupInstances, _
                     plMapShapeCoreInstances, plMapShapeTextInstances, _
                     plDataChartInstances, plDataSeriesCollInstances, _
                     plDataSeriesPointsCollInstances, plDataSeriesLabelsCollInstances, _
                     plGpcTableInstances, plGpcSortableListInstances, plGpcTreeViewInstances, _
                     plGpcTreeNodeInstances, plGpcTreeNodeUIInstances)
End Function

'----------------------------------------------------------
'-- Purpose       : The short labels of the instance counters, in snapshot order
'-- Prerequisites : none
'-- Invoked       : Me>SmokeBaseline, >SmokeCheck, >StepCheck
'-- Args          : none
'-- Returns       : the labels
'----------------------------------------------------------
Private Function Labels() As Variant
    Labels = Array("Map", "MapShapes", "DShps", "DShp", "SctShp", "SrcSht", _
                   "UForm", "Dispatch", "Sect", "Layer", "IDsH", "Lgd", "Lgds", "CtrlHdler", "shpwatch", _
                   "DSer", "DPnt", "DLbl", _
                   "DTyp", "DTkn", _
                   "BgdShp", "GcdShp", "Grp", _
                   "MShpCore", "ShpTxt", _
                   "DChart", "DSerColl", _
                   "DPnts", "DLbls", _
                   "gpcTbl", "gpcSLst", _
                   "Trvw", "TrNode", "TrNodeUI")
End Function

'----------------------------------------------------------
'-- Purpose       : Captures the reference state. Run it right after opening the add-in,
'                   before any map is loaded
'----------------------------------------------------------
Public Sub SmokeBaseline()

Dim i As Long, s As String

    mavBase = Counters
    mavPrev = mavBase
    mbIsBaseCaptured = True

    For i = LBound(mavBase) To UBound(mavBase)
        s = s & Labels()(i) & "=" & mavBase(i) & " "
    Next i
    Debug.Print "BASE   " & s

End Sub

'----------------------------------------------------------
'-- Purpose       : Compares the current state to the baseline and reports
'-- Args          : sLabel - what was just exercised, for the log
'----------------------------------------------------------
Public Sub SmokeCheck(Optional ByVal sLabel As String = "check")

Dim avNow   As Variant
Dim i       As Long
Dim sDrift  As String

    If Not mbIsBaseCaptured Then Debug.Print "!! SmokeBaseline never called": Exit Sub

    avNow = Counters
    For i = LBound(avNow) To UBound(avNow)
        If avNow(i) <> mavBase(i) Then _
            sDrift = sDrift & Labels()(i) & " " & mavBase(i) & "->" & avNow(i) & "  "
    Next i

    If Len(sDrift) = 0 Then
        Debug.Print "OK     " & sLabel
    Else
        Debug.Print "Drift  " & sLabel & " : " & sDrift
    End If

End Sub

'----------------------------------------------------------
'-- Purpose       : Fully automatic scenario : opens a workbook holding a drawn map, closes it,
'                   and checks the return to base. Exercises LoadMap and RemoveAllWorkBookMaps
'                   without a single userform, so it needs no human hand
'-- Args          : sFullName - full path of the test workbook
'----------------------------------------------------------
Public Sub SmokeMapLoadCycle(ByVal sFullName As String)

Dim wb As Workbook

    SmokeBaseline

    Set wb = Application.Workbooks.Open(sFullName)
    SmokeCheck "after opening (drift expected : the map is loaded)"

    wb.Close False
    Set wb = Nothing
    SmokeCheck "after closing"

End Sub

'----------------------------------------------------------
'-- Purpose       : Draws a complete map from an add-in source, bypassing ufMapsInfos and
'                   ufMapChoice. ufDataChoice is left to the user : it is the step that
'                   builds the representations (InitDShpTypesDataDShapes), which DrawMap
'                   deliberately does not do
'-- Prerequisites : the source is already imported in the add-in - the GroupedID column is
'                   read from ThisWorkbook, not from ActiveWorkbook ; a workbook is active
'-- Invoked       : by hand, from the Immediate window
'-- Args          : sSourceSheetCodeName      - codename of the source sheet inside the add-in
'                   sNewSheetName             - name to give the new map sheet
'                   sGroupsListSheetCodeName  - codename of the groups-list sheet ; omit for
'                                               no grouping
'                   sGroupID                  - the group to draw within that list ; omit
'                                               for no grouping
'-- N.B (groups)  : ufMapChoice offers a groups list then a group, or "No group". Both are
'                   reproduced here. SectorsGroups>InitDynamic keys on the group ID : the
'                   default group ID makes it build the single "out of group" group and read
'                   no sheet at all ; anything else sends it to GetGroupsList, which needs
'                   the list codename. The two are therefore all-or-nothing
'-- N.B           : reproduces the assignments ufMapChoice makes before DrawMap. ufMapsInfos is skipped :
'                   it only previews the sources on a scratch map
'-- N.B           : events are cut only around the sheet creation : SetNewSheet fires
'                   coAppEvent_WorkbookNewSheet, which would re-enter ProcessNewMap and open the forms
'                   this procedure avoids. Excel restores ScreenUpdating and DisplayAlerts on its own,
'                   never EnableEvents, hence the restore in ErrH
'----------------------------------------------------------
Public Sub SmokeDrawMapEndToEnd(ByVal sSourceSheetCodeName As String, _
                                ByVal sNewSheetName As String, _
                                Optional ByVal sGroupsListSheetCodeName As String = vbNullString, _
                                Optional ByVal sGroupID As String = vbNullString)

    On Error GoTo ErrH:

Dim uf As ufDataChoice

    DrawMapHeadless sSourceSheetCodeName, sNewSheetName, sGroupsListSheetCodeName, sGroupID

'---- 6. Hands over to the single remaining userform, which draws the representations
    Set uf = New ufDataChoice
    uf.Show

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    '-- Rolls the wreck back : releases the half-drawn map's object graph (the sheet
    '   is kept for inspection, debug-style). Without this, the wreck poisons every
    '   later scenario of the recipe
    On Error Resume Next
    ThisWorkbook.Maps.RemoveMap ThisWorkbook.Maps.ActiveMap
    Set ThisWorkbook.Maps.ActiveMap = Nothing
    On Error GoTo 0
    fmodErrors_DisplayError lErrN, sErrSrc, "xdevSmokeTest.SmokeDrawMapEndToEnd", sErrDesc, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Steps 1 to 5 of the end-to-end draw : everything up to and including
'                   DrawMap, with no userform at all
'-- Invoked       : Me>SmokeDrawMapEndToEnd, >SmokeDrawMapWithRepresentation
'-- Args          : see SmokeDrawMapEndToEnd
'----------------------------------------------------------
Private Sub DrawMapHeadless(ByVal sSourceSheetCodeName As String, _
                            ByVal sNewSheetName As String, _
                            ByVal sGroupsListSheetCodeName As String, _
                            ByVal sGroupID As String)

    On Error GoTo ErrH:

Dim mxMps   As mxMaps
Dim oSht    As Worksheet

    Set mxMps = ThisWorkbook.Maps

'---- 1. Closes the previous map exactly as coAppEvent_WorkbookNewSheet does : saves its
'        attributes, stops its watch, and leaves ActiveMap = Nothing for the whole sequence
    If Not mxMps.ActiveMap Is Nothing Then
        mxMps.UnSetActiveMap mxMps.ActiveMap.MapSheet
        Set mxMps.ActiveMap = Nothing
    End If

'---- 2. Map sheet from the map template. Events cut here and only here
    mxMps.MapDrawingInProgress = True
    Application.EnableEvents = False
    Set oSht = mxMps.MapsSheets.SetNewSheet(ActiveWorkbook, , peOBJ_MTYPES_SHTTYPE_MAP)
    oSht.Name = sNewSheetName
    oSht.Activate                       'the whole chain reads ActiveSheet, never a parameter
    Application.EnableEvents = True

'---- 3. Registers the map                                            (ufMapChoice)
    Set mxMps.ActiveMap = mxMps.AddMap(oSht.CodeName)

'---- 4. Binds the source and the selection                           (ufMapChoice)
    With mxMps.SourceSheetForNewMap
    '-- Also re-arms the source resolution mode (add-in, not visible workbook) : without it,
    '   an authoring path that ran earlier in the session would make SourceSheet fall back
    '   to ActiveSheet - here the new map sheet - and the settings would be read off it
        .ResetNewMapVariables
        .SourceSheetCodeName = sSourceSheetCodeName
        .SourceSheetName = mxMps.MapsLibraries.SourceSheetNameOf(sSourceSheetCodeName)
        .AreGroupsStatic = .GetSettingsGroupsAreStatic
        Set .Parent = mxMps.ActiveMap
        Set .ParentMap = .Parent
        .SetPaddedIDLength
    '-- Groups : all-or-nothing, see the N.B above. ResetNewMapVariables emptied both
        If Len(sGroupID) = 0 Then
            .GroupID = .MapIDsHandler.GetIDDefaultGroupID       'GroupsListsSheetCodeName stays empty
        Else
            If Len(sGroupsListSheetCodeName) = 0 Then _
                Err.Raise vbObjectError + 950, "xdevSmokeTest.SmokeDrawMapEndToEnd", _
                    "A group ID was given without its groups-list sheet codename : " & _
                    "SectorsGroups>InitDynamic would look for a sheet with an empty codename."
            .GroupsListsSheetCodeName = sGroupsListSheetCodeName
            .GroupID = sGroupID
        End If
        .SelectedGroupedIDs = .GetMapDataGroupedIDToParentedIDArray
    End With

'---- 5. Draws, with the draw-time background choice ufMapChoice would pose : everything the
'        source holds, plus the frame
    With mxMps.ActiveMap
        .BackgroundChoice = peOBJ_MTYPES_BGSMODE_SRCOCEANFRAME
        .AreInlandWatersDrawn = True
        .AreSourceLandsDrawn = True
        .DrawMap
    End With
    mxMps.SetActiveMap
    mxMps.MapDrawingInProgress = False

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl

    On Error Resume Next
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    mxMps.MapDrawingInProgress = False
    Unload ufProgressBar
    On Error GoTo 0

    fmodErrors_RaiseError lErrN, sErrSrc, "xdevSmokeTest.DrawMapHeadless", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Full end-to-end : draws the map, builds its data sheet, then drives
'                   ufDataChoice from code - sector coloring on data 1, one chart on
'                   data 2 and 3 - and triggers the representations. No user input at all
'-- Prerequisites : same as SmokeDrawMapEndToEnd
'-- Invoked       : Me>SmokeFullCycle ; xdevUtils>wk56
'-- Args          : exlChartType - the chart to draw for data 2 and 3 (xlPie for a 2D circle)
'                   the others   - see SmokeDrawMapEndToEnd
'-- N.B           : ufDataChoice is driven, not replaced : InitDTypesAndDTypeTokens reads its real
'                   controls. Show is mandatory, everything happens in UserForm_Activate, which Load alone
'                   never fires ; the form is modeless, so Show returns at once
'-- N.B           : the combos are set by ListIndex, never by Value : their displayed column holds a
'                   localized label, and the payload lives in a hidden column
'----------------------------------------------------------
Public Sub SmokeDrawMapWithRepresentation(ByVal sSourceSheetCodeName As String, _
                                          ByVal sNewSheetName As String, _
                                          Optional ByVal exlChartType As XlChartType = xlPie, _
                                          Optional ByVal sGroupsListSheetCodeName As String = vbNullString, _
                                          Optional ByVal sGroupID As String = vbNullString)

    On Error GoTo ErrH:

Dim mxMps       As mxMaps
Dim mxMp        As mxMap
Dim mxIDH       As mxMapIDsHandler
Dim uf          As ufDataChoice
Dim oCtrl       As MSForms.control
Dim oSpn        As MSForms.SpinButton
Dim sDataSheet          As String
Dim sDataSheetCodeName  As String
Dim iFirst              As Integer
Dim i                   As Long, lRow As Long

    Set mxMps = ThisWorkbook.Maps

'---- 1. The map
    DrawMapHeadless sSourceSheetCodeName, sNewSheetName, sGroupsListSheetCodeName, sGroupID
    Set mxMp = mxMps.ActiveMap
    Set mxIDH = mxMp.MapIDsHandler
    iFirst = mxIDH.SetFirstDataSerialNumber

'---- 2. The data sheet, generated from the map itself : AddNewDataSheet fills LongLabel and
'        SourceID, skips the background rows, and already writes three data headers.
'        Events are cut : it calls SetNewSheet, which fires coAppEvent_WorkbookNewSheet
    Application.EnableEvents = False
    sDataSheet = mxMp.MapDataSheet.AddNewDataSheet(True)
    sDataSheetCodeName = ActiveWorkbook.Worksheets(sDataSheet).CodeName
    FillSmokeData ActiveWorkbook.Worksheets(sDataSheet)
    Application.EnableEvents = True 'AddNewDataSheet re-activates the map sheet

'---- 3. ufDataChoice, shown so that Activate runs, then driven.
'        Any leftover instance goes first : AddUForm is tolerant and would keep the stale
'        wrapper, leaving Activate to configure a form that is no longer the one on screen
    For i = VBA.UserForms.Count - 1 To 0 Step -1
        If TypeName(VBA.UserForms(i)) = "ufDataChoice" Then
            VBA.UserForms(i).ClosingOnSheetChange = True
            Unload VBA.UserForms(i)
        End If
    Next i

    Set uf = New ufDataChoice
    uf.Show                                 'modeless : returns immediately
    uf.StartUpPosition = 0                  '0 = Manual
    uf.Left = -4000
    DoEvents


'---- 3a. Data source sheet -> route DSrcSht populates every data combo from the header row.
'         Matched on the codename column, not on the displayed name : that hidden column is
'         the payload InitDShpTypesDataDShapes itself reads back
    Set oCtrl = uf.Controls(mxIDH.SetControlNameWithGenericLevelAndSuffix(peCmbBox, peDSrcSht))
    '-- The route bails out silently when the wrapper has its events off, and the data combos
    '   then stay empty with nothing to signal it
    '-- Two distinct failures, two distinct messages. Indexing a missing key raises a bare 5,
    '   which is what hid the real cause : the wrapper is created by UserForm_Activate, so its
    '   absence means the event has not run - not that events are disabled
    If Not mxMp.UForms.Exists(uf.Name) Then _
        Err.Raise vbObjectError + 954, "xdevSmokeTest.SmokeDrawMapWithRepresentation", _
            "No wrapper for ufDataChoice : UserForm_Activate has not run. Show only queues " & _
            "it - the macro must yield (DoEvents) before the form can be driven."
    If Not mxMp.UForms(uf.Name).EventsEnabled Then _
        Err.Raise vbObjectError + 953, "xdevSmokeTest.SmokeDrawMapWithRepresentation", _
            "ufDataChoice's wrapper has EventsEnabled = False : the DSrcSht route would " & _
            "exit at once and no data combo would ever be filled."
    
    lRow = -1
    For i = 0 To oCtrl.ListCount - 1
    '-- never match the last entry : its payload is the sentinel peOBJ_MTYPES_SHTTYPE_DATA,
    '   and selecting it makes the route create a sheet and Unload the form we are driving
        If CStr(oCtrl.List(i, peCTL_CLSTBX_COLINDX_UFDCHC_DATASOURCE)) = sDataSheetCodeName _
           And CStr(oCtrl.List(i, peCTL_CLSTBX_COLINDX_UFDCHC_DATASOURCE)) <> CStr(peOBJ_MTYPES_SHTTYPE_DATA) Then
            lRow = i
            Exit For
        End If
    Next i
    SelectListRow oCtrl, lRow, "the data source sheet '" & sDataSheetCodeName & "'"
    
'---- 3b. Sectors coloring, frame C00, on data 1 -> route DatActv
    uf.Controls(mxIDH.SetControlName(peChkBox, peDatActv, peAllLevels, peSeries, peNone, _
                peContainerObjType, mxIDH.SetSectorsColorsFrameSerialNumber)).Value = True
    SelectListRow uf.Controls(mxIDH.SetControlName(peCmbBox, peDChoice, peAllLevels, peSeries, _
                  peNone, peDataObjType, mxIDH.MakeTwoDigitsSerial(iFirst))), 0, "data 1 (D1)"
                  
'---- 3c. Representation frame C01 -> route DatActv, which also builds the chart-type combo
'         (DatActv skips that combo for C00 : coloring is not a chart)
    uf.Controls(mxIDH.SetControlName(peChkBox, peDatActv, peAllLevels, peSeries, peNone, _
                peContainerObjType, mxIDH.MakeTwoDigitsSerial(iFirst))).Value = True

'---- 3d. Chart type. Found by prefix, not rebuilt : DatActv names this one through its own
'         SetControl helper, whose name grammar differs from SetControlName's
Dim bFound As Boolean
    bFound = False
    For Each oCtrl In uf.Controls
        If mxIDH.HasControlPrefix(oCtrl.Name, peCmbBox, peChrtTyp) Then bFound = True: Exit For
    Next
    If Not bFound Then _
        Err.Raise vbObjectError + 952, "xdevSmokeTest.SmokeDrawMapWithRepresentation", _
            "No chart-type combo on the form : DatActv did not build it, which means the " & _
            "C01 frame checkbox was not taken into account at step 3c."
    lRow = -1
    For i = 0 To oCtrl.ListCount - 1
        If Val(oCtrl.List(i, peCTL_CLSTBX_COLINDX_UFDCHC_CHARTTYPE)) = exlChartType Then
        lRow = i
            Exit For
        End If
    Next i
    SelectListRow oCtrl, lRow, "chart type " & exlChartType

'---- 3e. A second data in that frame -> route ObjtCnt adds the D03 combo.
'         Same nudge the reload branch of UserForm_Activate performs
    Set oSpn = uf.Controls(mxIDH.SetControlName(peCSpBtn, peObjtCnt, peAllLevels, peSeries, _
                           peNone, peContainerObjType, mxIDH.MakeTwoDigitsSerial(iFirst)))
    oSpn.Value = oSpn.Value + 1

'---- 3f. Data 2 and 3 into that frame. ListIndex is the data column order
    SelectListRow uf.Controls(mxIDH.SetControlName(peCmbBox, peDChoice, peAllLevels, peSeries, _
                  peNone, peDataObjType, mxIDH.MakeTwoDigitsSerial(iFirst + 1))), 1, "data 2 (D2)"
    SelectListRow uf.Controls(mxIDH.SetControlName(peCmbBox, peDChoice, peAllLevels, peSeries, _
                  peNone, peDataObjType, mxIDH.MakeTwoDigitsSerial(iFirst + 2))), 2, "data 3 (D3)"
                  
'---- 4. Presses the draw button. DrwDShp does nothing but Unload : the entire job lives in
'        QueryClose - InitDShpTypesDataDShapes, the persistence of the control table to the
'        backup sheet, then InvalidateDataControls. Calling Init directly and forcing a
'        no-op close, as this procedure did, ran the first third and skipped the rest : the
'        reload branch of UserForm_Activate then found no saved table and raised 9
    Unload uf

'---- 5. Ribbon : the wizard refreshes it through the sheet-activation events this procedure
'        deliberately bypassed
    mmodCustomRibbon.DisplayMapeXlsmTab

    Exit Sub
ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl

    On Error Resume Next
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Unload ufProgressBar
'-- Neutral close on the error path only : ClosingOnSheetChange short-circuits QueryClose so
'   a half-driven form cannot draw anything. The nominal path above must not use it
    If Not uf Is Nothing Then uf.ClosingOnSheetChange = True: Unload uf
    On Error GoTo 0

    On Error Resume Next
    ThisWorkbook.Maps.RemoveMap ThisWorkbook.Maps.ActiveMap
    Set ThisWorkbook.Maps.ActiveMap = Nothing
    On Error GoTo 0
    
    fmodErrors_DisplayError lErrN, sErrSrc, "xdevSmokeTest.SmokeDrawMapWithRepresentation", sErrDesc, lErrLine

End Sub


'----------------------------------------------------------
'-- Purpose       : Fills the three data columns of a generated data sheet with reproducible
'                   values
'-- Prerequisites : the sheet comes from MapDataSheet>AddNewDataSheet - header row 1,
'                   LongLabel in column 1, SourceID in column 2, data from column 3
'-- Invoked       : Me>SmokeDrawMapWithRepresentation
'-- Args          : oSht - the data sheet
'-- N.B           : deliberately not random : a smoke test that changes its own inputs
'                   cannot be compared from one run to the next
'----------------------------------------------------------
Private Sub FillSmokeData(ByVal oSht As Worksheet)

    On Error GoTo ErrH:

Dim lLastRow    As Long
Dim lRow        As Long
Const clROW_HEADERS     As Long = 1     'ciARRAYXY_DATASHEET_ROW_INIT
Const clROW_FIRSTDATA   As Long = 2
Const clCOL_FIRSTDATA   As Long = 3     'LongLabel 1, SourceID 2 (ciARRAYXY_DATASHEET_COL_INIT)

'---- Short, stable headers : they are the data combo entries, so localized defaults would
'     make the run unreadable in the log and locale-dependent to identify
    oSht.Cells(clROW_HEADERS, clCOL_FIRSTDATA) = "D1"
    oSht.Cells(clROW_HEADERS, clCOL_FIRSTDATA + 1) = "D2"
    oSht.Cells(clROW_HEADERS, clCOL_FIRSTDATA + 2) = "D3"

    lLastRow = oSht.Cells(oSht.Rows.Count, 2).End(xlUp).Row
    For lRow = clROW_FIRSTDATA To lLastRow
        oSht.Cells(lRow, clCOL_FIRSTDATA) = ((lRow * 37) Mod 100) + 1        'data 1 : coloring
        oSht.Cells(lRow, clCOL_FIRSTDATA + 1) = ((lRow * 13) Mod 60) + 20    'data 2 : chart
        oSht.Cells(lRow, clCOL_FIRSTDATA + 2) = ((lRow * 29) Mod 40) + 10    'data 3 : chart
    Next lRow

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "xdevSmokeTest.FillSmokeData", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Selects a row in a listbox-like control, and says what failed when the
'                   row is out of range
'-- Prerequisites : none
'-- Invoked       : Me>SmokeDrawMapWithRepresentation, >SmokeModifyRepresentation
'-- Args          : oCtrl - the control ; lRow - the 0-based row ; sWhat - what is being set
'-- N.B           : assigning ListIndex out of range raises a bare 380 that names neither
'                   the control nor the reason. Here the reason is almost always the same :
'                   the route that fills this control never ran, because the control it
'                   depends on was not set first
'----------------------------------------------------------
Private Sub SelectListRow(ByVal oCtrl As MSForms.control, ByVal lRow As Long, _
                          ByVal sWhat As String)

    On Error GoTo ErrH:

Dim i As Long

    If lRow < 0 Or lRow > oCtrl.ListCount - 1 Then
        Debug.Print "-- " & oCtrl.Name & " holds " & oCtrl.ListCount & " item(s) :"
        For i = 0 To oCtrl.ListCount - 1
            Debug.Print "   [" & i & "] " & oCtrl.List(i, 0)
        Next i
        Err.Raise vbObjectError + 951, "xdevSmokeTest.SelectListRow", _
            "Cannot select " & sWhat & " : row " & lRow & " is out of range in '" & _
            oCtrl.Name & "' (" & oCtrl.ListCount & " item(s)). The route that fills this " & _
            "control did not run - check the control it depends on was set first."
    End If

    oCtrl.ListIndex = lRow

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "xdevSmokeTest.SelectListRow", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Drives ufDataChoice on the already drawn map to exercise the modification
'                   path - the least-tested one, and where four defects were found in a day
'-- Prerequisites : an active map carrying a representation, drawn by
'                   SmokeDrawMapWithRepresentation. Use a non-pie chart type : a pie holds
'                   one series and one point per data, so it goes through ModifySeriesFormula
'                   and never reaches DeleteSeriesFromChart, which is what this exercises
'-- Invoked       : Me>SmokeFullCycle
'-- Args          : eAction          - what to change
'                   exlNewChartType  - the target type, for CHANGECHARTTYPE only
'-- N.B           : reopening is enough to rebuild the form : with DataShapeTypes non-empty,
'                   UserForm_Activate takes its reload branch and restores every control from
'                   the table QueryClose persisted. Only one control then has to change.
'                   DoEvents after Show is mandatory - Activate is queued behind this macro
'----------------------------------------------------------
Public Sub SmokeModifyRepresentation(ByVal eAction As peFCT_SMKTST_MDFACTNS, _
                                     Optional ByVal exlNewChartType As XlChartType = xlBarClustered)

    On Error GoTo ErrH:

Dim mxMp    As mxMap
Dim mxIDH   As mxMapIDsHandler
Dim uf      As ufDataChoice
Dim oCtrl   As MSForms.control
'Dim oSpn    As MSForms.SpinButton
Dim sSerial As String
Dim i       As Long, lRow As Long
Dim bFound  As Boolean

Dim sCtrlName As String

    Set mxMp = ThisWorkbook.Maps.ActiveMap
    If mxMp Is Nothing Then _
        Err.Raise vbObjectError + 955, "xdevSmokeTest.SmokeModifyRepresentation", _
            "No active map : draw one with SmokeDrawMapWithRepresentation first."
    If mxMp.DataShapeTypes.Count = 0 Then _
        Err.Raise vbObjectError + 956, "xdevSmokeTest.SmokeModifyRepresentation", _
            "The active map carries no representation to modify."

    Set mxIDH = mxMp.MapIDsHandler
    sSerial = mxIDH.MakeTwoDigitsSerial(mxIDH.SetFirstDataSerialNumber)   'the representation frame

'---- Leftover instances first : AddUForm is tolerant and would keep the stale wrapper
    For i = VBA.UserForms.Count - 1 To 0 Step -1
        If TypeName(VBA.UserForms(i)) = "ufDataChoice" Then
            VBA.UserForms(i).ClosingOnSheetChange = True
            Unload VBA.UserForms(i)
        End If
    Next i

    Set uf = New ufDataChoice
    uf.StartUpPosition = 0                  '0 = Manual
    uf.Left = -4000                         'off-screen : Show stays a real Show
    uf.Show
    DoEvents                                'lets the queued Activate - and its reload - run

    If Not mxMp.UForms.Exists(uf.Name) Then _
        Err.Raise vbObjectError + 954, "xdevSmokeTest.SmokeModifyRepresentation", _
            "No wrapper for ufDataChoice : UserForm_Activate has not run."

SmokeDumpMxControls "before action"

'---- The change
    Select Case eAction

    Case peFCT_SMKTST_MDFACTN_REMOVEONEDATA
    '-- Down on the frame's data-count spin : route ObjtCnt removes the last data combo.
    '   Clearing a combo instead would be refused by QueryClose, which rejects an empty combo
    '   in an active frame.
    '   The control is addressed by name, never held in a variable : a control reference kept
    '   across Unload keeps the form instance alive, and releasing it afterwards touches a
    '   dead COM server (RPC_E_SERVER_DIED). Hold names, not controls
        sCtrlName = mxIDH.SetControlName(peCSpBtn, peObjtCnt, peAllLevels, peSeries, _
                                         peNone, peContainerObjType, sSerial)
        If uf.Controls(sCtrlName).Value <= 1 Then _
            Err.Raise vbObjectError + 957, "xdevSmokeTest.SmokeModifyRepresentation", _
                "The representation holds a single data : removing it means removing the " & _
                "representation - use peFCT_SMKTST_MDFACTN_REMOVEREPRESENTATION."
        uf.Controls(sCtrlName).Value = uf.Controls(sCtrlName).Value - 1

    Case peFCT_SMKTST_MDFACTN_REMOVEREPRESENTATION
    '-- Unchecking the frame drops the whole type : it orphans its legend item, and is the only action that
    '   reaches mxLegendShapes>Delete
        uf.Controls(mxIDH.SetControlName(peChkBox, peDatActv, peAllLevels, peSeries, peNone, _
                    peContainerObjType, sSerial)).Value = False

    Case peFCT_SMKTST_MDFACTN_CHANGECHARTTYPE
        bFound = False
        For Each oCtrl In uf.Controls
            If mxIDH.HasControlPrefix(oCtrl.Name, peCmbBox, peChrtTyp) Then bFound = True: Exit For
        Next
        If Not bFound Then _
            Err.Raise vbObjectError + 952, "xdevSmokeTest.SmokeModifyRepresentation", _
                "No chart-type combo on the form."
        lRow = -1
        For i = 0 To oCtrl.ListCount - 1
            If Val(oCtrl.List(i, peCTL_CLSTBX_COLINDX_UFDCHC_CHARTTYPE)) = exlNewChartType Then
                lRow = i
                Exit For
            End If
        Next i
        SelectListRow oCtrl, lRow, "chart type " & exlNewChartType

    End Select


SmokeDumpMxControls "after action"


'---- Presses the modify button. QueryClose carries UpdateDTypesAndDShapes, the persistence of
'     the control table and InvalidateDataControls ; its backup-sheet prompt is silenced
    uf.SkipBackupSheetPrompt = True
    Unload uf

    mmodCustomRibbon.DisplayMapeXlsmTab

'-- Explicit release : the two objects that survived the whole teardown were exactly these
'   two locals. A procedure that yields to Excel through DoEvents while holding references
'   to the object graph cannot be assumed to drop them on exit

    Set uf = Nothing
    Set mxIDH = Nothing
    Set mxMp = Nothing

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl

    On Error Resume Next
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Unload ufProgressBar
    If Not uf Is Nothing Then uf.ClosingOnSheetChange = True: Unload uf
    On Error GoTo 0
    
    Set oCtrl = Nothing
    Set uf = Nothing
    Set mxIDH = Nothing
    Set mxMp = Nothing

    fmodErrors_DisplayError lErrN, sErrSrc, _
        "xdevSmokeTest.SmokeModifyRepresentation", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Dumps, for every chart data shape, the series it actually carries -
'                   registered side and Excel side - so a "series not found" can be read
'                   rather than guessed
'-- Prerequisites : a map is active and carries chart representations
'-- Invoked       : by hand, from the Immediate window
'-- Args          : none
'-- N.B           : mxDataShapes>ModifyDataShapes sweeps every chart of a type and calls
'                   DeleteSeriesFromChart on each, and that one raises when the series is
'                   absent. The caller therefore assumes every chart of a type carries every
'                   token of that type. This says whether the assumption holds
'----------------------------------------------------------
Public Sub SmokeDumpChartSeries()

    On Error GoTo ErrH:

Dim mxDShp      As mxDataShape
Dim mxSeries    As mxDataSeries
Dim sLine       As String
Dim lCharts     As Long, lRegistered As Long, lExcel As Long

    For Each mxDShp In ThisWorkbook.Maps.ActiveMap.DataShapes

        If Not mxDShp.DataChart Is Nothing Then

            lCharts = lCharts + 1
            sLine = vbNullString
            lRegistered = 0
        '-- counted in the loop rather than through .Count : DeleteSeriesFromChart proves
        '   For Each works on this collection, nothing proves .Count does
            For Each mxSeries In mxDShp.DataChart.DataSeriesCollection
                lRegistered = lRegistered + 1
                sLine = sLine & " " & mxSeries.InstanceUID
            Next

            lExcel = -1
            On Error Resume Next
            lExcel = mxDShp.BuiltInShapeObj.Chart.SeriesCollection.Count
            On Error GoTo ErrH:

            Debug.Print mxDShp.BuiltInShapeObj.Name & _
                        "  | registered=" & lRegistered & " excel=" & lExcel & "  |" & sLine
        End If

    Next

    Debug.Print "-- " & lCharts & " chart shape(s)"

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "xdevSmokeTest.SmokeDumpChartSeries", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The whole non-regression scenario in one call : draw, modify twice,
'                   tear down, and report every step
'-- Prerequisites : the source is imported in the add-in ; a workbook is active and holds at
'                   least one sheet besides the map to come - Excel refuses to delete the last
'-- Invoked       : by hand, from the Immediate window
'-- Args          : sSourceSheetCodeName, sNewSheetName - see SmokeDrawMapWithRepresentation
'                   exlChartType - use a non-pie type : a pie never reaches
'                   DeleteSeriesFromChart, which step 2 exists to exercise
'-- N.B           : the sheet deletion runs with events live on purpose -
'                   coAppEvent_SheetBeforeDelete is what removes the map from ciMaps and
'                   releases it. Cutting events here would make step 4 measure nothing
'----------------------------------------------------------
Public Sub SmokeFullCycle( _
    ByVal sSourceSheetCodeName As String, _
    ByVal sNewSheetName As String, _
    Optional ByVal exlChartType As XlChartType = xlColumnClustered, _
    Optional ByVal sGroupsListSheetCodeName As String = vbNullString, _
    Optional ByVal sGroupID As String = vbNullString, _
    Optional ByVal bSkipModifications As Boolean = False)

    On Error GoTo ErrH:

Dim oMapSheet As Worksheet

    Debug.Print String$(72, "-")
    Debug.Print "SMOKE FULL CYCLE   source=" & sSourceSheetCodeName & "   chart=" & exlChartType

    SmokeBaseline

    SmokeDrawMapWithRepresentation sSourceSheetCodeName, sNewSheetName, exlChartType, sGroupsListSheetCodeName
    StepCheck "1. drawing + representation"

'---- Skipped when bisecting : draw then tear down, nothing in between
    If Not bSkipModifications Then
        SmokeModifyRepresentation peFCT_SMKTST_MDFACTN_REMOVEONEDATA
        StepCheck "2. removing one data             (exercises DeleteSeriesFromChart)"

        SmokeModifyRepresentation peFCT_SMKTST_MDFACTN_REMOVEREPRESENTATION
        StepCheck "3. removing the representation   (exercises mxLegendShapes>Delete : Lgd must drop)"
    End If
    
    '---- The teardown itself. DeleteSheet only removes the worksheet : what releases the map is
    '     the Maps.Remove that mmodCustomMenus>RCbCustomizedDelete performs right after, in its
    '     "Final twicks" block. coAppEvent_SheetBeforeDelete is empty - the teardown hangs off a
    '     UI command, not off the sheet lifecycle
    Dim sMapCodeName As String
    sMapCodeName = ThisWorkbook.Maps.ActiveMap.MapSheet.CodeName
    Set oMapSheet = ThisWorkbook.Maps.ActiveMap.MapSheet
    If ThisWorkbook.Maps.MapsSheets.DeleteSheet(oMapSheet) Then
    '-- Released before the Remove and before measuring : a Worksheet reference held by this
    '   very procedure would keep objects alive and pollute the reading
        Set oMapSheet = Nothing
        ThisWorkbook.Maps.RemoveOrphanMaps
    End If
    StepCheck "4. deleting the tab + Maps.Remove"

    SmokeCheck "Summary - must be OK"
    Debug.Print String$(72, "-")

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl

    On Error Resume Next
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    On Error GoTo 0

    fmodErrors_DisplayError lErrN, sErrSrc, "xdevSmokeTest.SmokeFullCycle", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Reports the drift since the previous step, not since the baseline
'-- Prerequisites : SmokeBaseline was called - it seeds the previous snapshot
'-- Invoked       : Me>SmokeFullCycle
'-- Args          : sLabel - what was just exercised
'-- N.B           : in a chained scenario every step drifts from the base by construction,
'                   so a base comparison says nothing. What tells whether something leaked
'                   is the step-to-step delta
'----------------------------------------------------------
Private Sub StepCheck(ByVal sLabel As String)

Dim avNow   As Variant
Dim i       As Long
Dim sDelta  As String

    avNow = Counters
    For i = LBound(avNow) To UBound(avNow)
        If avNow(i) <> mavPrev(i) Then _
            sDelta = sDelta & Labels()(i) & " " & mavPrev(i) & "->" & avNow(i) & "  "
    Next i

    If Len(sDelta) = 0 Then
        Debug.Print "   = " & sLabel & " : nothing moved"
    Else
        Debug.Print "   > " & sLabel & " : " & sDelta
    End If

    mavPrev = avNow

End Sub


'----------------------------------------------------------
'-- Purpose       : dev : prints how long one phase took, and the running total
'-- Prerequisites : mxDEBUG - every caller sits inside a #If block
'-- Invoked       : mxMap>DrawMap
'-- Args          : sLabel   - what the phase did
'                   sngPrev  - the previous tick, updated here
'                   sngStart - when the run started
'-- N.B           : Timer, not a Win32 counter : a probe must not add a library dependency, and
'                   its ~15 ms resolution says all there is to say about a phase that takes 15 ms
'----------------------------------------------------------
Public Sub xdevTick(ByVal sLabel As String, ByRef sngPrev As Single, ByVal sngStart As Single)
    Dim sngNow As Single
    sngNow = Timer
    Debug.Print Format$(sngNow - sngPrev, "0.00") & " s" & vbTab & _
                Format$(sngNow - sngStart, "0.00") & " tot" & vbTab & sLabel
    sngPrev = sngNow
End Sub

'----------------------------------------------------------
'-- Purpose       : dev : seconds from a high-resolution counter, for accumulating thousands of
'                   short phases. Timer's 15 ms granularity under-counts them to zero
'-- Prerequisites : Windows. The module is excluded from the User build (csDEV_PREFIX)
'-- Invoked       : mxSectorShapes>CreateAllSectorShapes (under #If mxDEBUG)
'----------------------------------------------------------
Public Function xdevNow() As Double
    Dim cCount As Currency, cFreq As Currency
    QueryPerformanceCounter cCount
    QueryPerformanceFrequency cFreq
    If cFreq = 0 Then xdevNow = Timer Else xdevNow = CDbl(cCount) / CDbl(cFreq)
End Function

#End If

#End If
