VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxGeoSheetTransform"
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
' Class name    : mxGeoSheetTransform
' Hierarchy     : none - a local object : its caller creates it for one batch and drops it after ;
'                 the map never holds it, so there is no cache to invalidate
' Purpose       : The degrees -> sheet and SVG -> sheet transforms of one map : calibrated once, then
'                 places any number of points (geocoded objects in degrees ; the data shapes on their
'                 sectors' anchor points, in SVG coordinates)
' Depends on    : mxMap, mxMapsProjections, mxMapsSvgImport, mxMapSourceSheet, mxSectorShapes,
'                 mxSectorShape
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' Parent                                mxMap                               Read-Write  : the map the transform is calibrated on
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Private Calibrate                     ()                                              : measures the map and chains its two affinities
' Private CalibrateSvgToSheet           ()                                              : measures the map's box and its SVG -> sheet affinity
' Public  ProjectToSheet                (ByVal dblLat As Double, _
'                                        ByVal dblLong As Double, _
'                                        ByRef dblX As Double, _
'                                        ByRef dblY As Double) As Boolean               : a point in degrees -> its sheet point ; False on the hidden side
' Public  SvgToSheet                    (ByVal dblSvgX As Double, _
'                                        ByVal dblSvgY As Double, _
'                                        ByRef dblX As Double, _
'                                        ByRef dblY As Double)                          : a point in SVG coordinates -> its sheet point
'--------------------------------------

Option Explicit

'----- Class properties variables
Private cpParent                        As mxMap

'----- Calibration (Me>Calibrate, >CalibrateSvgToSheet)
Private cbCalibrated                    As Boolean
Private cbSvgToSheetCalibrated          As Boolean      'the map's box and the SVG -> sheet affinity (Me>CalibrateSvgToSheet)
Private ceProjectionCode                As peOBJ_MAPSRC_PJNTYPES
Private cdblLon0                        As Double
Private cdblLat0                        As Double
Private cdblLat1                        As Double
Private cdblLat2                        As Double
Private cdblEcc2                        As Double
Private cdblPMinX                       As Double       'projected bounds, in ProjectPoint's normalised frame
Private cdblPMaxX                       As Double
Private cdblPMinY                       As Double
Private cdblPMaxY                       As Double
Private cdblMapLeft                     As Double       'the map's box on the sheet, measured on the drawn sector shapes
Private cdblMapTop                      As Double
Private cdblMapWidth                    As Double
Private cdblMapHeight                   As Double
Private cbSvgCalibration                As Boolean      'True : projected -> SVG -> sheet ; False : the plain projected scale
Private cdblSx1                         As Double       'SVG antecedent of the projected box (mx-drawn-svgbox), top-left
Private cdblSy1                         As Double
Private cdblFx1                         As Double       'the drawing's frozen SVG box (mx-fragment-svgbox), top-left
Private cdblFy1                         As Double
Private cdblSvgPerProjX                 As Double
Private cdblSvgPerProjY                 As Double
Private cdblSheetPerSvgX                As Double
Private cdblSheetPerSvgY                As Double
Private cdblXScale                      As Double       'unprojected source only
Private cdblYScale                      As Double


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(ByVal mxParent As mxMap)
    Set cpParent = mxParent
    cbCalibrated = False
    cbSvgToSheetCalibrated = False
End Property

Public Property Get Parent() As mxMap
    Set Parent = cpParent
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : A point in degrees -> its sheet point, through the map's projection and its two
'                   affinities (Me>Calibrate)
'-- Prerequisites : Me>Parent is set ; the map's sector shapes are drawn
'-- Invoked       : mxGeoCodedShapes>DrawGCShape, >ReplaceAllGCShapes
'-- Args          : dblLat, dblLong - the point, in degrees
'                   dblX, dblY      - [out] its sheet point (a point, not a top-left corner)
'-- Returns       : True ; False when the point lies on the hidden side of the globe, dblX and dblY
'                   then left untouched
'-- N.B           : calibrates at the first point only : a batch whose sectors carry no reference point
'                   never measures the map. On an azimuthal projection a hidden point still comes
'                   back from ProjectPoint with coordinates - the mirror ghost of itself on the
'                   visible disk - which is why bVisible decides, never the coordinates
'----------------------------------------------------------
Public Function ProjectToSheet( _
    ByVal dblLat As Double, _
    ByVal dblLong As Double, _
    ByRef dblX As Double, _
    ByRef dblY As Double) As Boolean

    On Error GoTo ErrH:

Dim dblPX       As Double, dblPY As Double
Dim bVisible    As Boolean

    If Not cbCalibrated Then Calibrate

    cpParent.Parent.MapsProjections.ProjectPoint dblLat, dblLong, ceProjectionCode, _
        cdblLon0, cdblLat0, cdblLat1, cdblLat2, cdblEcc2, dblPX, dblPY, bVisible
    If Not bVisible Then Exit Function

'---- projected -> SVG -> sheet (Y flipped once : projected max = North = SVG top = sheet top)
    If cbSvgCalibration Then
        dblX = cdblMapLeft + ((cdblSx1 + (dblPX - cdblPMinX) * cdblSvgPerProjX) - cdblFx1) * cdblSheetPerSvgX
        dblY = cdblMapTop + ((cdblSy1 + (cdblPMaxY - dblPY) * cdblSvgPerProjY) - cdblFy1) * cdblSheetPerSvgY
    Else
        dblX = (dblPX - cdblPMinX) * cdblXScale + cdblMapLeft
        dblY = (cdblPMaxY - dblPY) * cdblYScale + cdblMapTop
    End If
    ProjectToSheet = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxGeoSheetTransform.ProjectToSheet", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : A point in SVG coordinates -> its sheet point : the second affinity of
'                   Me>ProjectToSheet alone
'-- Prerequisites : Me>Parent is set ; the map's sector shapes are drawn
'-- Invoked       : mxDataShape>SetPosition ; mxDataShapes>DrawDataShapes ; xdevAnchorBench>xdevBenchAnchorMap
'-- Args          : dblSvgX, dblSvgY - the point, in the source's SVG coordinates
'                   dblX, dblY       - [out] its sheet point
'-- N.B           : works for every source, wiki included : it needs only mx-fragment-svgbox, which
'                   mxMap>DrawMap writes whatever the source. Me>ProjectToSheet's first affinity needs
'                   mx-drawn-svgbox besides, which only the mapshaper import writes
'----------------------------------------------------------
Public Sub SvgToSheet( _
    ByVal dblSvgX As Double, _
    ByVal dblSvgY As Double, _
    ByRef dblX As Double, _
    ByRef dblY As Double)

    On Error GoTo ErrH:

    If Not cbSvgToSheetCalibrated Then CalibrateSvgToSheet
    dblX = cdblMapLeft + (dblSvgX - cdblFx1) * cdblSheetPerSvgX
    dblY = cdblMapTop + (dblSvgY - cdblFy1) * cdblSheetPerSvgY

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxGeoSheetTransform.SvgToSheet", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Measures the map and chains its two affinities, once for the whole batch
'-- Prerequisites : Me>Parent is set ; the map's sector shapes are drawn
'-- Invoked       : Me>ProjectToSheet
'-- Args          : none
'-- N.B           : two chained affinities, exact by construction :
'                   (1) projected <-> SVG, from the source's two annotations : the map is drawn 1:1 in the
'                       SVG frame, so the source's correspondence holds for any subset ;
'                   (2) SVG -> sheet, by Me>CalibrateSvgToSheet, shared with Me>SvgToSheet.
'                   Measured on the drawn paths, it does not suffer from the bias of a conic projection's box
'                   nor from the simplification. Falls back to the plain projected scale for an unprojected
'                   source, where the lon/lat grid below is exact
'----------------------------------------------------------
Private Sub Calibrate()

    On Error GoTo ErrH:

Dim dblPX                    As Double, dblPY As Double
Dim bVisible                 As Boolean
Dim dblGLat                  As Double, dblGLong As Double
Dim dblXmin                  As Double, dblYMin As Double, dblXmax As Double, dblYmax As Double
Dim dblX0                    As Double, dblY0 As Double
Dim dblERAD                  As Double
Dim dblSx2                   As Double, dblSy2 As Double
Dim r                        As Long, c As Long
Const dblBIG                 As Double = 1E+308     'bounds sentinel
Const lGRID                  As Long = 32           'projected-bounds sampling grid

'---- The map's box on the sheet and the SVG -> sheet affinity (2)
    If Not cbSvgToSheetCalibrated Then CalibrateSvgToSheet

'---- Projection params : parsed from the source -info (mapshaper), else presets
    ceProjectionCode = cpParent.ProjectionCode
    With cpParent.Parent
    If Not .MapsSvgImport.ParseMapshaperProjParams( _
                cpParent.MapSourceSheet.GetSettingsProjectionInfo, cdblLon0, cdblLat0, cdblLat1, cdblLat2, cdblEcc2) Then
        .MapsProjections.GetPresetParams ceProjectionCode, cdblLon0, cdblLat0, cdblLat1, cdblLat2, cdblEcc2
    End If
    End With

'---- Projected bounding box : mapshaper's real projected geometry extent (2nd -info block),
'     mapped into ProjectPoint's normalised frame (drop the false origin, /Earth radius).
'     Falls back to grid-sampling the lon/lat box for an unprojected source (exact there).
    dblERAD = IIf(ceProjectionCode = peOBJ_MAPSRC_PJNTYPE_LAEA Or _
                  ceProjectionCode = peOBJ_MAPSRC_PJNTYPE_MOLLWEIDE, 6371000#, 6378137#)  'Authalic radius (LAEA) vs. GRS80 semi-major axis (conic / Mercator projections)
    If cpParent.Parent.MapsSvgImport.ParseMapshaperProjectedBounds( _
            cpParent.MapSourceSheet.GetSettingsProjectionInfo, _
            dblXmin, dblYMin, dblXmax, dblYmax, dblX0, dblY0) Then
        cdblPMinX = (dblXmin - dblX0) / dblERAD: cdblPMaxX = (dblXmax - dblX0) / dblERAD
        cdblPMinY = (dblYMin - dblY0) / dblERAD: cdblPMaxY = (dblYmax - dblY0) / dblERAD
    Else
        cdblPMinX = dblBIG: cdblPMinY = dblBIG: cdblPMaxX = -dblBIG: cdblPMaxY = -dblBIG
        For r = 0 To lGRID
            dblGLat = cpParent.SouthLatitude + (cpParent.NorthLatitude - cpParent.SouthLatitude) * r / lGRID
            For c = 0 To lGRID
                dblGLong = cpParent.WestLongitude + (cpParent.EastLongitude - cpParent.WestLongitude) * c / lGRID
                cpParent.Parent.MapsProjections.ProjectPoint dblGLat, dblGLong, ceProjectionCode, _
                    cdblLon0, cdblLat0, cdblLat1, cdblLat2, cdblEcc2, dblPX, dblPY, bVisible
            '-- a hidden grid point returns its mirror ghost : counted in, it would widen the
            '   projected bounding box to the whole disk and shrink the map for nothing
                If bVisible Then
                    If dblPX < cdblPMinX Then cdblPMinX = dblPX
                    If dblPX > cdblPMaxX Then cdblPMaxX = dblPX
                    If dblPY < cdblPMinY Then cdblPMinY = dblPY
                    If dblPY > cdblPMaxY Then cdblPMaxY = dblPY
                End If
            Next c
        Next r
    End If

'---- Calibration : the two chained affinities (see N.B)
    With cpParent.Parent.MapsSvgImport
        cbSvgCalibration = .ParseAnnotatedBox(cpParent.ProjectionInfo, "mx-drawn-svgbox:", _
                                              cdblSx1, cdblSy1, dblSx2, dblSy2)
    End With

    If cbSvgCalibration Then
        cdblSvgPerProjX = (dblSx2 - cdblSx1) / (cdblPMaxX - cdblPMinX)
        cdblSvgPerProjY = (dblSy2 - cdblSy1) / (cdblPMaxY - cdblPMinY)
    Else
        cdblXScale = cdblMapWidth / (cdblPMaxX - cdblPMinX)
        cdblYScale = cdblMapHeight / (cdblPMaxY - cdblPMinY)
    End If

    cbCalibrated = True

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxGeoSheetTransform.Calibrate", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Measures the map's box on the sheet and its SVG -> sheet affinity, once for the batch
'-- Prerequisites : Me>Parent is set ; the map's sector shapes are drawn
'-- Invoked       : Me>Calibrate, >SvgToSheet
'-- Args          : none
'-- N.B           : the shapes are built 1:1 in the SVG frame (mxMapShapesDrawer>DrawFreeForm), and
'                   mxMap>DrawMap freezes their SVG box in mx-fragment-svgbox at once : the live box
'                   measured here against it recovers a map moved or resized since. Without that
'                   annotation, the live box is taken as the SVG box
'----------------------------------------------------------
Private Sub CalibrateSvgToSheet()

    On Error GoTo ErrH:

Dim mxSctShp                 As mxSectorShape
Dim dblRight                 As Double, dblBottom As Double
Dim dblFx2                   As Double, dblFy2 As Double
Const dblBIG                 As Double = 1E+308     'bounds sentinel

'---- Map bounding box on sheet (from the drawn sector shapes)
    cdblMapTop = dblBIG: cdblMapLeft = dblBIG
    For Each mxSctShp In cpParent.SectorShapes
        With mxSctShp.BuiltInShapeObj
            If .top < cdblMapTop Then cdblMapTop = .top
            If .Left < cdblMapLeft Then cdblMapLeft = .Left
            If .top + .Height > dblBottom Then dblBottom = .top + .Height
            If .Left + .Width > dblRight Then dblRight = .Left + .Width
        End With
    Next
    cdblMapHeight = dblBottom - cdblMapTop
    cdblMapWidth = dblRight - cdblMapLeft

'---- The drawing's frozen SVG box
    If Not cpParent.Parent.MapsSvgImport.ParseAnnotatedBox(cpParent.ProjectionInfo, "mx-fragment-svgbox:", _
                                                         cdblFx1, cdblFy1, dblFx2, dblFy2) Then
        '-- map drawn before this scheme : the live box is taken as the SVG box,
        '   i.e. the map is assumed never to have been moved
        cdblFx1 = cdblMapLeft: cdblFy1 = cdblMapTop
        dblFx2 = cdblMapLeft + cdblMapWidth: dblFy2 = cdblMapTop + cdblMapHeight
    End If
    cdblSheetPerSvgX = cdblMapWidth / (dblFx2 - cdblFx1)
    cdblSheetPerSvgY = cdblMapHeight / (dblFy2 - cdblFy1)

    cbSvgToSheetCalibrated = True

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxGeoSheetTransform.CalibrateSvgToSheet", Err.Description, Erl

End Sub
