VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapShapesDrawer"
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
' Class name    :   mxMapShapesDrawer
' Hierarchy     :   ThisWorkbook > mxMaps > mxMap > mxMapShapesDrawer
' Purpose       :   Low-level factory that creates Excel shapes on the map sheet.
'                   DrawMapShape is the single entry point for auto-shape /
'                   textbox / line / chart creation ; DrawFreeForm builds sector
'                   freeforms from the SVG-like path coordinates held in the map
'                   source sheet, as mxMapsSvgPaths reads them.
' Depends on    :   mxMap, mxMapIDsHandler, mxMapSourceSheet, mxMapsSvgImport, mxMapsSvgPaths, fmodArraysFunctions
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Public Enum peOBJ_DRAWER_SHPTYPES                                                             : Excel type of drawing
'--------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' Parent                                mxMap                               Read-Write  : write-once back-reference
' ParentMap                             mxMap                               Read-Write  : parent map
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : for handling map strings
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  DrawMapShape                  (ByVal eKind As peOBJ_DRAWER_SHPTYPES, _
'                                        ByVal vType As Variant, _
'                                        ByVal dblLeft As Double, _
'                                        ByVal dblTop As Double, _
'                                        ByVal dblWidth As Double, _
'                                        ByVal dblHeight As Double, _
'                                        Optional ByVal vStyle As Variant) As Shape     : single factory for every Excel shape (autoshape / textbox / line / chart)
' Public  DrawFreeForm                  (ByVal sSctrParentedID As String, _
'                                        Optional ByRef oSheet As Worksheet, _
'                                        Optional ByVal bComputeAnchor As Boolean, _
'                                        Optional ByRef dblAnchorX As Double, _
'                                        Optional ByRef dblAnchorY As Double, _
'                                        Optional ByVal bDropArtefacts As Boolean = False) : builds a sector's freeforms, one per sub-path mxMapsSvgPaths reads, the artefacts dropped on demand ; returns a Freeform/ParentedID array ; on demand, the anchor point
' Private GetCoordinates                (ByVal sId As String, _
'                                        ByVal bTestDrawing As Boolean) As Variant      : the sector's path tokens : its rows in the map source, merged and cut up by mxMapsSvgPaths
' Private MinPieceSize                  () As Double                                    : the smallest piece drawn, in SVG coordinates : a fraction of the drawn fragment's width
' Private GetText                       (ByVal sStringID As String) As String           : wrapper over MapsLocalizer.GetText
'--------------------------------------


Option Explicit

'---- Class property variables
Private cpParent                        As mxMap
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler

'---- Class constants
Private Const cdblMINPIECEFRACTION      As Double = 0.00022 'smallest piece drawn, as a fraction of the drawn fragment's width


'----------------------------------------------------------
' Public Enumerations
'----------------------------------------------------------

Public Enum peOBJ_DRAWER_SHPTYPES
    peOBJ_DRAWER_SHPTYPE_AUTOSHAPE = 1   'vType = MsoAutoShapeType
    peOBJ_DRAWER_SHPTYPE_TEXTBOX         'vType = MsoTextOrientation (optional, def. horizontal)
    peOBJ_DRAWER_SHPTYPE_CHART           'vType = XlChartType ; vStyle = style (optional, def. -1)
End Enum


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

'----------------------------------------------------------
'-- Purpose       : single factory for every Excel shape creation on the map
'                   sheet (auto-shape / textbox / line / chart). Centralizes the
'                   Shapes.Add* calls and the sheet reference in one place.
'-- Prerequisites : none
'                   ; mxLegendShape>AppendColorKey, >BuildLegendOnSheet, >DrawBarText, >DrawClassBar,
'                   >DrawLegendSwatch, >DrawLegendTitle, >FrameAndGroupLegend ;
'                   mxLegendShape>BuildLegendOnSheet, >DrawBarText, >DrawClassBar, >DrawLegendSwatch,
'                   >DrawLegendTitle, >FrameAndGroupLegend
'-- Args          : eKind               - shape kind (see peOBJ_DRAWER_SHPTYPES)
'                   vType               - MsoAutoShapeType / MsoTextOrientation / XlChartType (per kind)
'                   dblLeft, dblTop     - bounding-box top-left (pt)
'                   dblWidth, dblHeight - box size ; for a line, the end offset from top-left
'                   vStyle              - chart style for AddChart2 (def. -1) ; ignored otherwise
'-- Returns       : the created Shape
'----------------------------------------------------------
Public Function DrawMapShape( _
    ByVal eKind As peOBJ_DRAWER_SHPTYPES, _
    ByVal vType As Variant, _
    ByVal dblLeft As Double, ByVal dblTop As Double, _
    ByVal dblWidth As Double, ByVal dblHeight As Double, _
    Optional ByVal vStyle As Variant) As Shape

    On Error GoTo ErrH:

    With Me.ParentMap.MapSheet.Shapes

    Select Case eKind

        Case peOBJ_DRAWER_SHPTYPE_AUTOSHAPE          'vType = MsoAutoShapeType
            Set DrawMapShape = .AddShape(CLng(vType), dblLeft, dblTop, dblWidth, dblHeight)

        Case peOBJ_DRAWER_SHPTYPE_TEXTBOX            'vType = MsoTextOrientation
            Set DrawMapShape = .AddTextbox(CLng(vType), dblLeft, dblTop, dblWidth, dblHeight)

        Case peOBJ_DRAWER_SHPTYPE_CHART              'vType = XlChartType ; vStyle = style (def. -1)
            Set DrawMapShape = .AddChart2( _
                IIf(IsMissing(vStyle), -1, CLng(vStyle)), CLng(vType), dblLeft, dblTop, dblWidth, dblHeight)
        
    End Select

    End With

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapesDrawer.DrawMapShape", Err.Description, Erl

End Function


'----------------------------------------------------------
'-- Purpose       : Draws a sector's freeforms : one per sub-path of its source path, as
'                   mxMapsSvgPaths>PathToSubPaths reads it ; each one's SerialID is its rank
'-- Prerequisites : Me>Parent>MapSourceSheet (Me>GetCoordinates)
'-- Invoked       : mxBackgroundShapes>DrawFromMapSource, >DrawNeighbourShapes ;
'                   mxMapSourceSheet>TestDrawSector ; mxSectorShapes>CreateAllSectorShapes
'-- Args          : sSctrParentedID - the sector to draw
'                   oSheet - the test sheet, for a test drawing only ; the map sheet otherwise
'                   bComputeAnchor - also computes the sector's anchor point (mxSectorShapes only)
'                   dblAnchorX, dblAnchorY - [out] that anchor point, in SVG coordinates
'                   bDropArtefacts - drops the sub-paths whose larger side is under Me>MinPieceSize, then
'                   those lying inside a larger sub-path of the path, the largest one excepted
'                   (mxMapsSvgPaths>DropTinySubPaths, >DropContainedSubPaths)
'-- Returns       : a (serial, freeform / ParentedID) array
'-- N.B           : mxMapsSvgPaths alone reads the path syntax, so the anchor is computed on exactly what
'                   is drawn. This procedure only hands the points to Excel : BuildFreeform, AddNodes,
'                   ConvertToShape per sub-path
'-- N.B           : an error carries its position in the path and the tokens around it, then the sector :
'                   mxMapSourceSheet>TestDrawSector shows it
'-- N.B           : the artefacts are dropped and the anchor computed before any shape is built : a sector
'                   with no anchor raises with no shape left behind. Only the sectors ask for the anchor
'----------------------------------------------------------
Public Function DrawFreeForm( _
    ByVal sSctrParentedID As String, _
    Optional ByRef oSheet As Worksheet, _
    Optional ByVal bComputeAnchor As Boolean = False, _
    Optional ByRef dblAnchorX As Double, _
    Optional ByRef dblAnchorY As Double, _
    Optional ByVal bDropArtefacts As Boolean = False)

    On Error GoTo ErrH:

Dim avShapes()
Dim iSerialID       As Integer
Dim oShapeBuilder   As Excel.FreeformBuilder
Dim avCoord         As Variant
Dim cSubPaths       As Collection
Dim vSubPath        As Variant
Dim adSp()          As Double
Dim dblMinPieceSize As Double
Dim bTestDrawing    As Boolean
Dim j               As Long
Const iFREEFORM     As Integer = 1
Const iParentedID   As Integer = 2

    If oSheet Is Nothing Then
        Set oSheet = Me.ParentMap.MapSheet
        bTestDrawing = False
    Else
        bTestDrawing = True
    End If

    iSerialID = 1
    ' iSerialId is initialized at 1
    ' if initialized at 0, first secondary shape ID would be '0000' which is serial ID for main
    ReDim avShapes(1 To iSerialID, iFREEFORM To iParentedID)

'---- The path, read once (mxMapsSvgPaths : one column per node, rows peOBJ_SVGPTH_NODEROWS)
    avCoord = GetCoordinates(sSctrParentedID, bTestDrawing)
    Set cSubPaths = Me.ParentMap.Parent.MapsSvgPaths.PathToSubPaths(avCoord)
    If bDropArtefacts Then
        dblMinPieceSize = MinPieceSize
        If dblMinPieceSize > 0 Then Set cSubPaths = Me.ParentMap.Parent.MapsSvgPaths.DropTinySubPaths(cSubPaths, dblMinPieceSize)
        Set cSubPaths = Me.ParentMap.Parent.MapsSvgPaths.DropContainedSubPaths(cSubPaths)
    End If
    If bComputeAnchor Then Me.ParentMap.Parent.MapsSvgPaths.GetAnchorPoint cSubPaths, dblAnchorX, dblAnchorY

'---- One freeform per sub-path
    For Each vSubPath In cSubPaths
        adSp = vSubPath
        '- the freeform is created on the start (column 0) ; one AddNodes per following node
        Set oShapeBuilder = oSheet.Shapes.BuildFreeform(msoEditingAuto, _
            adSp(peOBJ_SVGPTH_NODEROW_X, 0), adSp(peOBJ_SVGPTH_NODEROW_Y, 0))
        For j = 1 To UBound(adSp, 2)
            '- a curve : AddNodes takes the two control points first, the end point last
            If adSp(peOBJ_SVGPTH_NODEROW_TYPE, j) = peOBJ_SVGPTH_NDETYPE_CURVE Then
                oShapeBuilder.AddNodes msoSegmentCurve, msoEditingCorner, _
                    adSp(peOBJ_SVGPTH_NODEROW_CTRL1X, j), adSp(peOBJ_SVGPTH_NODEROW_CTRL1Y, j), _
                    adSp(peOBJ_SVGPTH_NODEROW_CTRL2X, j), adSp(peOBJ_SVGPTH_NODEROW_CTRL2Y, j), _
                    adSp(peOBJ_SVGPTH_NODEROW_X, j), adSp(peOBJ_SVGPTH_NODEROW_Y, j)
            Else
                oShapeBuilder.AddNodes msoSegmentLine, msoEditingAuto, _
                    adSp(peOBJ_SVGPTH_NODEROW_X, j), adSp(peOBJ_SVGPTH_NODEROW_Y, j)
            End If
        Next j
        If iSerialID > 1 Then fmodArraysFunctions.Redim2DDim1 avShapes, 1
        Set avShapes(iSerialID, iFREEFORM) = oShapeBuilder.ConvertToShape
        avShapes(iSerialID, iParentedID) = sSctrParentedID
        iSerialID = iSerialID + 1
        Set oShapeBuilder = Nothing
    Next vSubPath

    DrawFreeForm = avShapes

    Exit Function

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    Set oShapeBuilder = Nothing
    '-- mxMapsSvgPaths has said where in the path ; the localized text and the sector are added here
    If lErrN = peERR_ERRHDL_CODENBR_SVGPATHUNKNOWNTOKEN Then sErrDesc = GetText("ERR_ERRHDLNG_MSG_TEXT_WRONGCHAR") & " - " & sErrDesc
    sErrDesc = sErrDesc & " [" & sSctrParentedID & "]"
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMapShapesDrawer.DrawFreeForm", sErrDesc, lErrLine

End Function

'----------------------------------------------------------
'-- Purpose       : The sector's path tokens : its rows read from the map source, then merged and cut up
'                   by mxMapsSvgPaths (>MergeCoordRows, >PathTokens)
'-- Prerequisites : Me.Parent.MapSourceSheet
'-- Invoked       : Me>DrawFreeForm
'-- Args          : sId - the sector's ParentedID ; bTestDrawing - test drawing (source in the visible workbook)
'-- Returns       : the tokens, 0-based (mxMapsSvgPaths>PathTokens)
'----------------------------------------------------------
Private Function GetCoordinates(ByVal sID As String, ByVal bTestDrawing As Boolean) As Variant

    On Error GoTo ErrH:

Dim avMapSource()
Dim vRow        As Variant
Dim asRows()    As String
Dim sCoord      As String
Dim n           As Long

'---- The sector's rows, in the source's order (indexed lookup)
    If bTestDrawing Then Me.Parent.MapSourceSheet.IsSourceInVisibleWorkbook = True 'necessary for getting the right range for avMapSource
    avMapSource = Me.Parent.MapSourceSheet.MapSourceArray
    For Each vRow In Me.Parent.MapSourceSheet.MapSourceRowsOf(sID)
        n = n + 1
        ReDim Preserve asRows(1 To n)
        asRows(n) = CStr(avMapSource(CLng(vRow), UBound(avMapSource, 2)))
    Next vRow
    If n > 0 Then sCoord = Me.ParentMap.Parent.MapsSvgPaths.MergeCoordRows(asRows)

'---- Empty guard : names the sector at fault
    If Len(sCoord) = 0 Then Err.Raise peERR_ERRHDL_CODENBR_SVGPATHEMPTY, "mxMapShapesDrawer.GetCoordinates", _
        "Coordinates empty for sector '" & sID & "'."

    GetCoordinates = Me.ParentMap.Parent.MapsSvgPaths.PathTokens(sCoord)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapesDrawer.GetCoordinates", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The smallest piece drawn, in SVG coordinates : a fraction of the width of the drawn
'                   fragment
'-- Prerequisites : none
'-- Invoked       : Me>DrawFreeForm
'-- Args          : none
'-- Returns       : the minimum larger side of a piece ; 0 when the map has no fragment box yet (every
'                   piece drawn)
'-- N.B           : the map is drawn 1:1 in the SVG frame and scaled to the paper afterwards : a size in
'                   points has no meaning yet, a fraction of the fragment does. The fragment box is the
'                   mx-fragment-svgbox annotation, which mxMap>DrawMap writes after the sectors and before
'                   the backgrounds : the sectors are drawn before it exists. What is drawn beyond the
'                   fragment widens the picture, so a piece dropped is at most the fraction of the paper
'----------------------------------------------------------
Private Function MinPieceSize() As Double

    On Error GoTo ErrH:

Dim dblX1 As Double, dblY1 As Double
Dim dblX2 As Double, dblY2 As Double

    If Me.ParentMap.Parent.MapsSvgImport.ParseAnnotatedBox(Me.ParentMap.ProjectionInfo, "mx-fragment-svgbox:", _
                                                           dblX1, dblY1, dblX2, dblY2) Then
        MinPieceSize = cdblMINPIECEFRACTION * (dblX2 - dblX1)
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapesDrawer.MinPieceSize", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Wrapper over ThisWorkbook.Maps.MapsLocalizer.GetText
'-- Prerequisites : none
'-- Invoked       : Me>DrawFreeForm
'-- Args          : sStringID - string key to localize
'-- Returns       : the localized text
'----------------------------------------------------------
Private Function GetText(ByVal sStringID As String) As String

    On Error GoTo ErrH:
    
    GetText = ThisWorkbook.Maps.MapsLocalizer.GetText(sStringID)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapesDrawer.GetText", Err.Description, Erl

End Function

