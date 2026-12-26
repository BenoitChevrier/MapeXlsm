VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxDataShapesFormatter"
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
' Class name    : mxDataShapesFormatter
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxDataShapes > mxDataShapesFormatter
' Purpose       : Formatting operations on data-shape components (shape body, chart title,
'                 series, labels). Stateless operator : applies bulk formatting on the
'                 mxDataShape objects held by ParentMap>MapShapes, filtered by level and
'                 data-shape-type token ID
' Depends on    : mxMap, mxMapIDsHandler, mxDataShapes, mxDataShape, mxDataChart, mxDataSeries,
'                 mxDataSeriesPoint, mxDataShapeTypes, mxDataShapeTypeToken, mxMapShapes, mxGeoSheetTransform
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Private Enum ceTBL_LSKEYS_DATASHPS_POSITIONS                                          : 1-based lists keys of the positions backup
' Public  Enum peFCT_UFFRMT_POSITNSV_OPTIONS                                            : vertical position options
' Public  Enum peFCT_UFFRMT_POSITNSH_OPTIONS                                            : horizontal position options
'--------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' Parent                                mxDataShapes                        Read-Write  : write-once ; parent collection
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
' DEFAULTMARGINSIZE                     Long                                Read-Only   : default label margin
' DEFAULTFONTSIZE                       Long                                Read-Only   : default font size
' DEFAULTBUBBLESCALE                    Long                                Read-Only   : default bubble scale of the bubble charts
' DEFAULTBARWIDTH                       Long                                Read-Only   : default value of the bars' Width control
' DEFAULTBARGAP                         Long                                Read-Only   : default value of the bars' Gap control
' DEFAULTFRAMEWIDTH                     Double                              Read-Only   : default frame width of a data shape (a circle chart then takes its own)
' DEFAULTFRAMEHEIGHT                    Double                              Read-Only   : default frame height of a data shape
' DEFAULTDIGITSCOUNT                    Integer                             Read-Only   : default digits count
' DEFAULTDSHAPEPOSITION                 String                              Read-Only   : default position (= do not change)
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  SetDShapesFontSize            (ByRef oCallerCtrl As MSForms.control)          : sets the shapes text font size
' Public  SetDShapesFontColor           (ByRef oCallerCtrl As MSForms.control)          : sets the shapes text font color
' Public  SetDShapesLineVisible         (ByRef oCallerCtrl As MSForms.control)          : shows or hides the shapes outline
' Public  SetDShapesLineColor           (ByRef oCtrl As MSForms.control) As Boolean     : sets the shapes outline color and transparency
' Public  SetDShapesFillVisible         (ByRef oCallerCtrl As MSForms.control)          : shows or hides the shapes fill
' Public  SetDShapesFillColor           (ByRef oCallerCtrl As MSForms.control) As Boolean : sets the shapes fill color and transparency
' Public  SetDShapesSize                (ByVal sDShpTypeTokenID, _
'                                       ByVal dblTargetHeight As Double, _
'                                       ByVal dblTargetWidth As Double)                 : sets the shapes size
' Public  SetDShapesPosition            (ByVal sLvl As String, _
'                                       ByVal sDShpTypeTokenID As String)               : positions the shapes
' Public  SetDChartTitleLineColor       (ByRef oCallerCtrl As MSForms.control) As Boolean : sets the chart title outline color and transparency
' Public  SetDChartTitleLineVisible     (ByRef oCallerCtrl As MSForms.control)          : shows or hides the chart title outline
' Public  SetDChartTitleFontColor       (ByRef oCallerCtrl As MSForms.control)          : sets the chart title font color
' Public  SetDChartTitleFillColor       (ByRef oCtrl As MSForms.control) As Boolean     : sets the chart title fill color and transparency
' Public  SetDChartTitleFillVisible     (ByRef oCallerCtrl As MSForms.control)          : shows or hides the chart title fill
' Public  SetDChartSeriesLineColor      (ByRef oCallerCtrl As MSForms.control) As Boolean : sets the chart series outline color and transparency
' Public  SetDChartSeriesLineVisible    (ByRef oCallerCtrl As MSForms.control, _
'                                       Optional ByVal bAllSeries As Boolean)           : shows or hides the chart series outline
' Public  SetDChartSeriesFillColor      (ByRef oCallerCtrl As MSForms.control) As Boolean : sets the chart series fill color and transparency
' Public  SetDChartSeriesFillVisible    (ByRef oCallerCtrl As MSForms.control, _
'                                       Optional ByVal bAllSeries As Boolean)           : shows or hides the chart series fill
' Public  SetDChartSeriesGapWidth       (ByRef oControlOrSeries As Object, _
'                                       Optional ByVal vNewArg As Variant)              : sets the chart series gap width
' Public  BarGapWidthFromControl        (ByVal lControlValue As Long) As Long           : Excel's gap width for a Width control value
' Public  BarOverlapFromControl         (ByVal lControlValue As Long) As Long           : Excel's overlap for a Gap control value
' Public  SetDChartSeriesGapDepth       (ByRef oControlOrSeries As Object, _
'                                       Optional ByVal vNewArg As Variant)              : sets the chart series gap depth
' Public  SetDChartSeriesOverlap        (ByRef oControlOrSeries As Object, _
'                                       Optional ByVal vNewArg As Variant)              : sets the chart series overlap
' Public  SetDChartSeriesBubbleScale    (ByRef oControlOrSeries As Object, _
'                                       Optional ByVal vNewArg As Variant)              : sets the chart series bubble scale
' Public  SetDChartLabelsVisible        (ByRef oCallerCtrl As MSForms.control, _
'                                       Optional ByVal bAllSeries As Boolean)           : shows or hides the chart labels
' Public  SetDChartLabelsFontSize       (ByRef oCallerCtrl As MSForms.control, _
'                                       Optional ByVal bAllSeries As Boolean)           : sets the chart labels font size
' Public  SetDChartLabelsFontColor      (ByRef oCallerCtrl As MSForms.control, _
'                                       Optional ByVal bAllSeries As Boolean)           : sets the chart labels font color
' Public  SetDChartLabelsNumberFormat   (ByRef oCallerCtrl As MSForms.control, _
'                                       Optional ByVal bAllSeries As Boolean)           : sets the chart labels number format
' Public  SetDChartLabelsTextInPrct     (ByRef oCallerCtrl As MSForms.control, _
'                                       Optional ByVal bAllSeries As Boolean)           : toggles percent format on the chart labels
' Public  SetDChartLabelsDataNameVisible(ByRef oCallerCtrl As MSForms.control, _
'                                       Optional ByVal bAllSeries As Boolean)           : shows or hides the labels data name
' Public  SetDChartLabelsLegendVisible  (ByRef oCallerCtrl As MSForms.control, _
'                                       Optional ByVal bAllSeries As Boolean)           : shows or hides the labels legend key
' Public  SetDChartLabelsValueVisible   (ByRef oCallerCtrl As MSForms.control, _
'                                       Optional ByVal bAllSeries As Boolean)           : shows or hides the labels value
' Public  SetDChartLabelsFillColor      (ByRef oCallerCtrl As MSForms.control, _
'                                       Optional ByVal bAllSeries As Boolean) As Boolean : sets the chart labels fill color and transparency
' Public  SetDChartLabelsFillVisible    (ByRef oCallerCtrl As MSForms.control, _
'                                       Optional ByVal bAllSeries As Boolean)           : shows or hides the chart labels fill
' Public  SetDChartLabelsLineColor      (ByRef oCallerCtrl As MSForms.control, _
'                                       Optional ByVal bAllSeries As Boolean) As Boolean : sets the chart labels outline color and transparency
' Public  SetDChartLabelsLineVisible    (ByRef oCallerCtrl As MSForms.control, _
'                                       Optional ByVal bAllSeries As Boolean)           : shows or hides the chart labels outline
' Public  SetDChartLabelsPosition       (ByRef oCtrl As MSForms.control, _
'                                       Optional ByVal bAllSeries As Boolean)           : sets the chart labels position
' Private GetSeriesContainerID          (ByVal sControlID As String) As String          : container token ID from a control ID
' Private GetTargetLabels               (ByRef oCallerCtrl As MSForms.control, _
'                                       ByVal bAllSeries As Boolean) As Collection      : the data labels a control acts on
' Private PickLabelsColor               (ByRef cLabels As Collection, _
'                                       ByVal ePart As peFCT_CLRPCK_OBJTYPES, _
'                                       ByRef lColor As Long, _
'                                       ByRef sglTransparency As Single) As Boolean     : opens the color dialog on the first label displayed
' Private PickNewColor                  (Optional ByVal dblOldColor As Double = xlNone) As Double : wrapper for mxMaps>PickNewColor
' Private PickColorAndTransparency      (ByVal oHostShape As Shape, _
'                                       ByVal oChartElement As Object, _
'                                       ByVal ePart As peFCT_CLRPCK_OBJTYPES, _
'                                       ByRef lColor As Long, _
'                                       ByRef sglTransparency As Single) As Boolean     : wrapper for mxMapsDisplayUtils>PickColorAndTransparency
'--------------------------------------

Option Explicit

'----- Class properties variables
Private cpParent                        As mxDataShapes
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler

'----- Class constants
Private Const clDEFAULTMARGINSIZE       As Long = 2
Private Const clDEFAULTFONTSIZE         As Long = 8
Private Const clDEFAULTBUBBLESCALE      As Long = 255       'goes with cdblDEFAULTCIRCLEFRAMEHEIGHT (Me>GetDefaultFrameHeight)
Private Const clDEFAULTBARWIDTH         As Long = 20        'in the Width control's units (Me>BarGapWidthFromControl)
Private Const clDEFAULTBARGAP           As Long = 30        'in the Gap control's units (Me>BarOverlapFromControl)
Private Const clBARGAPWIDTH_MAX         As Long = 500       'Excel's ChartGroup.GapWidth upper bound
Private Const cdblDEFAULTFRAMEWIDTH     As Double = 140
Private Const cdblDEFAULTFRAMEHEIGHT    As Double = 85
Private Const cdblDEFAULTCIRCLEFRAMEHEIGHT _
                                        As Double = 92
Private Const ciDEFAULTDIGITSCOUNT      As Integer = 2
Private Const csDEFAULTDSHAPEPOSITION   As String = vbNullString

'----- Class enumerations
'N.B: enum is 1-based as lists keys indexes in a gpcTable are 1-based
Private Enum ceTBL_LSKEYS_DATASHPS_POSITIONS
    cePOSITNP = 1
    cePOSITNV
    cePOSITNH
    ceOFFSETV
    ceOFFSETH
End Enum


'----------------------------------------------------------
' Public enumerations
'----------------------------------------------------------

Public Enum peFCT_UFFRMT_POSITNSV_OPTIONS
    peFCT_UFFRMT_POSITNSV_MIDDLE = 1
    peFCT_UFFRMT_POSITNSV_BOTTOM
    peFCT_UFFRMT_POSITNSV_UNDER
    peFCT_UFFRMT_POSITNSV_ABOVE
    peFCT_UFFRMT_POSITNSV_TOP
End Enum

Public Enum peFCT_UFFRMT_POSITNSH_OPTIONS
    peFCT_UFFRMT_POSITNSH_CENTER = 1
    peFCT_UFFRMT_POSITNSH_RIGHT
    peFCT_UFFRMT_POSITNSH_LEFT
End Enum


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(ByVal mxParent As mxDataShapes)
    If (cpParent Is Nothing) Or (mxParent Is Nothing) Then Set cpParent = mxParent
End Property

Public Property Get Parent() As mxDataShapes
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
' DEFAULTMARGINSIZE
''''''''''''''
Public Property Get DEFAULTMARGINSIZE() As Long
    DEFAULTMARGINSIZE = clDEFAULTMARGINSIZE
End Property

''''''''''''''
' DEFAULTFONTSIZE
''''''''''''''
Public Property Get DEFAULTFONTSIZE() As Long
    DEFAULTFONTSIZE = clDEFAULTFONTSIZE
End Property

''''''''''''''
' DEFAULTBUBBLESCALE
''''''''''''''
Public Property Get DEFAULTBUBBLESCALE() As Long
    DEFAULTBUBBLESCALE = clDEFAULTBUBBLESCALE
End Property

''''''''''''''
' DEFAULTBARWIDTH
''''''''''''''
Public Property Get DEFAULTBARWIDTH() As Long
    DEFAULTBARWIDTH = clDEFAULTBARWIDTH
End Property

''''''''''''''
' DEFAULTBARGAP
''''''''''''''
Public Property Get DEFAULTBARGAP() As Long
    DEFAULTBARGAP = clDEFAULTBARGAP
End Property

''''''''''''''
' DEFAULTDIGITSCOUNT
''''''''''''''
Public Property Get DEFAULTDIGITSCOUNT() As Integer
    DEFAULTDIGITSCOUNT = ciDEFAULTDIGITSCOUNT
End Property

''''''''''''''
' DEFAULTFRAMEWIDTH
''''''''''''''
Public Property Get DEFAULTFRAMEWIDTH() As Double
    DEFAULTFRAMEWIDTH = cdblDEFAULTFRAMEWIDTH
End Property

''''''''''''''
' DEFAULTFRAMEHEIGHT
''''''''''''''
Public Property Get DEFAULTFRAMEHEIGHT() As Double
    DEFAULTFRAMEHEIGHT = cdblDEFAULTFRAMEHEIGHT
End Property

''''''''''''''
' DEFAULTDSHAPEPOSITION
''''''''''''''
Public Property Get DEFAULTDSHAPEPOSITION() As String
    DEFAULTDSHAPEPOSITION = csDEFAULTDSHAPEPOSITION
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------


'--------------------------
' DShape body
'--------------------------

'----------------------------------------------------------
'-- Purpose       : The default frame height of a chart of a given type : a circle chart's is taller
'-- Prerequisites : none
'-- Invoked       : mxDataShapes>DrawDataShapes, >ModifyDataShapesChartType
'-- Args          : exlChtType - the chart's built-in type
'-- Returns       : the height in points
'-- N.B           : a circle chart must hold, in height, a title and a label above its bubble, the bubble, and a
'                   label below it (mxDataChart>LayoutBubbleChart) : 86,1 pt, more than 85 pt leaves. Excel sizes
'                   bubbles on the frame : clDEFAULTBUBBLESCALE goes with this height to keep the largest bubble
'                   at 35,5 pt, its size at 85 pt and 300
'----------------------------------------------------------
Public Function GetDefaultFrameHeight(ByVal exlChtType As XlChartType) As Double

    On Error GoTo ErrH:

    If Me.ParentMap.DataShapeTypes.GetDShapeTypeFromXlChartType(exlChtType) = peOBJ_MTYPES_DSHPTYP_CCLCHART Then
        GetDefaultFrameHeight = cdblDEFAULTCIRCLEFRAMEHEIGHT
    Else
        GetDefaultFrameHeight = cdblDEFAULTFRAMEHEIGHT
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.GetDefaultFrameHeight", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : sets DataShapes text font size
'-- Prerequisites : existing mxMap ; mxDataShape objects existing in mxMapShapes
'-- Invoked       : mxUfCtrlEventsHFormatting2>FntSize, >TFntSiz
'-- Args          : caller control
'-- N.B           : a chart's title changes height with its font : placed again over what it names
'----------------------------------------------------------
Public Sub SetDShapesFontSize(ByRef oCallerCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim mxDShp           As Variant 'mxDataShape
Dim sDShpTypeTokenID As String
Dim sLvl           As String
Dim dblFntSize       As Double

    With Me.MapIDsHandler
        sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCallerCtrl.Name)
        sLvl = .GetLvlFromID(oCallerCtrl.Name)
    End With
    dblFntSize = oCallerCtrl.Value

    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sDShpTypeTokenID)
        mxDShp.SetFontSize dblFntSize
        If mxDShp.BuiltInShapeObj.HasChart Then
            If mxDShp.DataChart.Chart.HasTitle Then mxDShp.DataChart.PlaceChartTitle
        End If
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDShapesFontSize", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : sets DataShapes text font color
'-- Prerequisites : existing mxMap ; mxDataShape objects existing in mxMapShapes
'-- Invoked       : mxUfCtrlEventsHFormatting2>FntColr
'-- Args          : caller control
'----------------------------------------------------------
Public Sub SetDShapesFontColor(ByRef oCallerCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim mxDShp           As Variant 'mxDataShape
Dim lColor           As Long
Dim sDShpTypeTokenID As String
Dim sLvl           As String

    With Me.MapIDsHandler
        sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCallerCtrl.Name)
        sLvl = .GetLvlFromID(oCallerCtrl.Name)
    End With

    lColor = -99
    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sDShpTypeTokenID)
        If lColor = -99 Then lColor = PickNewColor(mxDShp.GetFontColor)
        mxDShp.SetFontColor lColor
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDShapesFontColor", Err.Description, Erl

End Sub

'--------------------------
' Line
'--------------------------

'----------------------------------------------------------
'-- Purpose       : sets DataShape line visible
'-- Prerequisites : existing mxMap ; mxDataShape objects existing in mxMapShapes
'-- Invoked       : mxUfCtrlEventsHFormatting2>LineVis
'-- Args          : caller control
'----------------------------------------------------------
Public Sub SetDShapesLineVisible(ByRef oCallerCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim mxDShp           As Variant 'mxDataShape
Dim sDShpTypeTokenID As String
Dim sLvl           As String
Dim bVisible         As Boolean

    With Me.MapIDsHandler
        sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCallerCtrl.Name)
        sLvl = .GetLvlFromID(oCallerCtrl.Name)
    End With
    bVisible = oCallerCtrl.Value

    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sDShpTypeTokenID)
        mxDShp.DisplayLine bVisible
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDShapesLineVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : sets datashape objects line color and transparency
'-- Prerequisites : existing mxMap ; mxDataShape objects existing in mxMapShapes
'-- Invoked       : mxUfCtrlEventsHFormatting2>LineCol
'-- Args          : caller control
'-- Returns       : False when the dialog was cancelled
'-- N.B           : the transparency lives in the shape, which the workbook saves : no attributes table column
'----------------------------------------------------------
Public Function SetDShapesLineColor(ByRef oCtrl As MSForms.control) As Boolean

    On Error GoTo ErrH:

Dim mxDShp           As Variant 'mxDataShape
Dim lColor           As Long
Dim sglTransparency  As Single
Dim sDShpTypeTokenID As String
Dim sLvl           As String

    With Me.MapIDsHandler
        sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCtrl.Name)
        sLvl = .GetLvlFromID(oCtrl.Name)
    End With

    lColor = -99
    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sDShpTypeTokenID)
        If lColor = -99 Then
            If Not PickColorAndTransparency(mxDShp.BuiltInShapeObj, Nothing, peFCT_CLRPCK_OBJTYPE_LINE, lColor, sglTransparency) Then Exit Function
        End If
        mxDShp.SetLineColor lColor
        mxDShp.BuiltInShapeObj.Line.Transparency = sglTransparency
    Next
    SetDShapesLineColor = lColor <> -99

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDShapesLineColor", Err.Description, Erl

End Function

'--------------------------
' Fill
'--------------------------

'----------------------------------------------------------
'-- Purpose       : sets datashape objects fill visible
'-- Prerequisites : existing mxMap ; mxDataShape objects existing in mxMapShapes
'-- Invoked       : mxUfCtrlEventsHFormatting2>FillVis
'-- Args          : caller control
'----------------------------------------------------------
Public Sub SetDShapesFillVisible(ByRef oCallerCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim mxDShp           As Variant 'mxDataShape
Dim sDShpTypeTokenID As String
Dim sLvl           As String
Dim bVisible         As Boolean

    With Me.MapIDsHandler
        sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCallerCtrl.Name)
        sLvl = .GetLvlFromID(oCallerCtrl.Name)
    End With
    bVisible = oCallerCtrl.Value

    Select Case True

        Case Me.MapIDsHandler.GetMapObjectType(sDShpTypeTokenID) = peContainerObjType, Me.MapIDsHandler.IsType(sDShpTypeTokenID, peSector, peLabel)
        For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sDShpTypeTokenID)
            mxDShp.DisplayFill bVisible
        Next

        Case Me.MapIDsHandler.GetMapObjectType(sDShpTypeTokenID) = peDataObjType
        If Me.MapIDsHandler.HasIDALabelType(sDShpTypeTokenID) Then
            For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sDShpTypeTokenID)
                mxDShp.DisplayFill bVisible
            Next
        Else
            Me.SetDChartSeriesFillVisible oCallerCtrl
        End If

    End Select

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDShapesFillVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : sets datashape objects fill color and transparency
'-- Prerequisites : existing mxMap ; mxDataShape objects existing in mxMapShapes
'-- Invoked       : mxUfCtrlEventsHFormatting2>FillCol
'-- Args          : caller control
'-- Returns       : False when the dialog was cancelled
'-- N.B           : the transparency lives in the shape, which the workbook saves : no attributes table column
'----------------------------------------------------------
Public Function SetDShapesFillColor(ByRef oCallerCtrl As MSForms.control) As Boolean

    On Error GoTo ErrH:

Dim mxDShp           As Variant 'mxDataShape
Dim lColor           As Long
Dim sglTransparency  As Single
Dim sDShpTypeTokenID As String
Dim sLvl           As String

    With Me.MapIDsHandler
        sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCallerCtrl.Name)
        sLvl = .GetLvlFromID(oCallerCtrl.Name)
    End With

    lColor = -99
    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sDShpTypeTokenID)
        If lColor = -99 Then
            If Not PickColorAndTransparency(mxDShp.BuiltInShapeObj, Nothing, peFCT_CLRPCK_OBJTYPE_FILL, lColor, sglTransparency) Then Exit Function
        End If
        mxDShp.SetFillColor lColor
        mxDShp.BuiltInShapeObj.Fill.Transparency = sglTransparency
    Next
    SetDShapesFillColor = lColor <> -99

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDShapesFillColor", Err.Description, Erl

End Function


'--------------------------
' Size
'--------------------------

'----------------------------------------------------------
'-- Purpose       : sets datashape obejcts size
'-- Prerequisites : existing mxMap ; mxDataShape objects existing in mxMapShapes
'-- Invoked       : mxDataChart>cpChart_Resize
'-- Args          : datashape objects TypeTokenID ; target height ; target width
'----------------------------------------------------------
Public Sub SetDShapesSize( _
    ByVal sDShpTypeTokenID As String, _
    ByVal dblTargetHeight As Double, _
    ByVal dblTargetWidth As Double)

    On Error GoTo ErrH:

Dim mxDShp      As Variant
Dim vKey        As Variant
Dim sDataType   As String
Dim dblTypeMax  As Double
Dim oGeoTransform As mxGeoSheetTransform

    Me.ParentMap.MapShapes.MapShapesEventsWatch.SuspendWatching

    For Each vKey In Me.ParentMap.MapLevels.Keys
        For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(vKey, sDShpTypeTokenID)
            mxDShp.SetDataShapeSize dblTargetHeight, dblTargetWidth
        Next
    Next
    
    '-- a circle chart : its bubbles follow the frame's smaller side, its plot area must follow them, and the
    '   stretch from the top-left corner moved it off its anchor (mxDataChart>LayoutBubbleChart)
    sDataType = Me.ParentMap.DataShapeTypes.DataShapeTypeTokenTypeIDs(sDShpTypeTokenID)
    With Me.ParentMap.DataShapeTypes(sDataType)
        If Me.ParentMap.DataShapeTypes.GetDShapeTypeFromXlChartType(.Tokens(1).ShapeType) = peOBJ_MTYPES_DSHPTYP_CCLCHART Then
            .CalcMaxValueForType
            dblTypeMax = .TokenMaxValue
            Set oGeoTransform = New mxGeoSheetTransform
            Set oGeoTransform.Parent = Me.ParentMap
            For Each vKey In Me.ParentMap.MapLevels.Keys
                For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(vKey, sDShpTypeTokenID)
                    mxDShp.DataChart.LayoutBubbleChart dblTypeMax
                    mxDShp.SetPosition oGeoTransform
                Next
            Next
        End If
    End With
    
    '-- refresh graduated (bar/bubble) legends so their swatches match the new chart size
    Me.ParentMap.LegendShapes.UpdateOneLegendType peOBJ_MTYPES_LGDTYPE_GRADUATED

    Me.ParentMap.MapShapes.MapShapesEventsWatch.ResumeWatching

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDShapesSize", Err.Description, Erl

End Sub


'--------------------------
' Position
'--------------------------

'----------------------------------------------------------
'-- Purpose       : sets datashape objects position
'-- Prerequisites : existing mxMap ; mxDataShape objects existing in mxMapShapes
'-- Invoked       : mxUfCtrlEventsHFormatting2>LbMWdth_CspBtn, >LongLbl, >SetPosn, >ShrtLbl
'-- Args          : DataShape objects level and TypeTokenID
'----------------------------------------------------------
Public Sub SetDShapesPosition(ByVal sLvl As String, ByVal sDShpTypeTokenID As String)

    On Error GoTo ErrH:

Dim mxDShp          As Variant 'mxDataShape
Dim oGeoTransform   As mxGeoSheetTransform

    Me.ParentMap.MapShapes.MapShapesEventsWatch.SuspendWatching

    '-- one SVG -> sheet transform for the whole batch : it measures the map at its first anchor point
    Set oGeoTransform = New mxGeoSheetTransform
    Set oGeoTransform.Parent = Me.ParentMap
    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sDShpTypeTokenID)
        mxDShp.SetPosition oGeoTransform
    Next

    Me.ParentMap.MapShapes.MapShapesEventsWatch.ResumeWatching

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDShapesPosition", Err.Description, Erl

End Sub


'--------------------------
' ChartTitle
'--------------------------

'----------------------------------------------------------
'-- Purpose       : sets datachart objects title line color and transparency
'-- Prerequisites : existing mxMap ; mxDataShape objects existing in mxMapShapes
'-- Invoked       : mxUfCtrlEventsHFormatting2>TLneCol
'-- Args          : caller control
'-- Returns       : False when the dialog was cancelled, or no chart has a title
'----------------------------------------------------------
Public Function SetDChartTitleLineColor(ByRef oCallerCtrl As MSForms.control) As Boolean

    On Error GoTo ErrH:

Dim mxDShp              As Variant 'mxDataShape
Dim sDShpTypeTokenID    As String
Dim sLvl              As String
Dim lColor              As Long
Dim sglTransparency     As Single

    With Me.MapIDsHandler
        sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCallerCtrl.Name)
        sLvl = .GetLvlFromID(oCallerCtrl.Name)
    End With

    lColor = -99
    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sDShpTypeTokenID)
        With mxDShp.DataChart
            If .Chart.HasTitle Then
                If lColor = -99 Then
                    If Not PickColorAndTransparency(mxDShp.BuiltInShapeObj, .Chart.ChartTitle, peFCT_CLRPCK_OBJTYPE_LINE, lColor, sglTransparency) Then Exit Function
                End If
                .SetChartTitleLine lColor, sglTransparency
            End If
        End With
    Next
    SetDChartTitleLineColor = lColor <> -99

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDChartTitleLineColor", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : sets datacharts title line visible
'-- Prerequisites : existing mxMap ; mxDataShape objects existing in mxMapShapes
'-- Invoked       : mxUfCtrlEventsHFormatting2>TLneVis
'-- Args          : caller control
'----------------------------------------------------------
Public Sub SetDChartTitleLineVisible(ByRef oCallerCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim mxDShp              As Variant 'mxDataShape
Dim sDShpTypeTokenID    As String
Dim sLvl              As String

    With Me.MapIDsHandler
        sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCallerCtrl.Name)
        sLvl = .GetLvlFromID(oCallerCtrl.Name)
    End With

    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sDShpTypeTokenID)
        With mxDShp.DataChart
            If .Chart.HasTitle Then .SetChartTitleLineVisible oCallerCtrl.Value
        End With
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDChartTitleLineVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : sets datachart objects title font color
'-- Prerequisites : existing mxMap ; mxDataShape objects existing in mxMapShapes
'-- Invoked       : mxUfCtrlEventsHFormatting2>TFntClr
'-- Args          : caller control
'----------------------------------------------------------
Public Sub SetDChartTitleFontColor(ByRef oCallerCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim mxDShp              As Variant 'mxDataShape
Dim sDShpTypeTokenID    As String
Dim sLvl              As String
Dim lColor              As Long

    With Me.MapIDsHandler
        sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCallerCtrl.Name)
        sLvl = .GetLvlFromID(oCallerCtrl.Name)
    End With

    lColor = -99
    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sDShpTypeTokenID)
        With mxDShp.DataChart
            If .Chart.HasTitle Then
                If lColor = -99 Then lColor = PickNewColor(.GetChartTitleFontColor)
                .SetChartTitleFontColor lColor
            End If
        End With
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDChartTitleFontColor", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : sets datachart objects title fill color and transparency
'-- Prerequisites : existing mxMap ; mxDataShape objects existing in mxMapShapes
'-- Invoked       : mxUfCtrlEventsHFormatting2>TFilCol
'-- Args          : caller control
'-- Returns       : False when the dialog was cancelled, or no chart has a title
'----------------------------------------------------------
Public Function SetDChartTitleFillColor(ByRef oCtrl As MSForms.control) As Boolean

    On Error GoTo ErrH:

Dim mxDShp              As Variant 'mxDataShape
Dim sDShpTypeTokenID    As String
Dim sLvl              As String
Dim lColor              As Long
Dim sglTransparency     As Single

    With Me.MapIDsHandler
        sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCtrl.Name)
        sLvl = .GetLvlFromID(oCtrl.Name)
    End With

    lColor = -99
    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sDShpTypeTokenID)
        With mxDShp.DataChart
            If .Chart.HasTitle Then
                If lColor = -99 Then
                    If Not PickColorAndTransparency(mxDShp.BuiltInShapeObj, .Chart.ChartTitle, peFCT_CLRPCK_OBJTYPE_FILL, lColor, sglTransparency) Then Exit Function
                End If
                .SetChartTitleFill lColor, sglTransparency
            End If
        End With
    Next
    SetDChartTitleFillColor = lColor <> -99

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDChartTitleFillColor", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : sets datachart objects title fill visible
'-- Prerequisites : existing mxMap ; mxDataShape objects existing in mxMapShapes
'-- Invoked       : mxUfCtrlEventsHFormatting2>TFilVis
'-- Args          : caller control
'----------------------------------------------------------
Public Sub SetDChartTitleFillVisible(ByRef oCallerCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim mxDShp              As Variant 'mxDataShape
Dim sDShpTypeTokenID    As String
Dim sLvl              As String

    With Me.MapIDsHandler
        sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCallerCtrl.Name)
        sLvl = .GetLvlFromID(oCallerCtrl.Name)
    End With

    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sDShpTypeTokenID)
        With mxDShp.DataChart
            If .Chart.HasTitle Then .SetChartTitleFillVisible oCallerCtrl.Value
        End With
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDChartTitleFillVisible", Err.Description, Erl

End Sub


'--------------------------
' ChartSeries
'--------------------------

'----------------------------------------------------------
'-- Purpose       : sets datachartseries line color and transparency
'-- Prerequisites : existing mxMap ; mxDataShape objects with datachart existing in mxMapShapes
'-- Invoked       : mxUfCtrlEventsHFormatting2>LineCol
'-- Args          : caller control
'-- Returns       : False when the dialog was cancelled
'-- N.B           : the transparency lives in the point, which the workbook saves : no attributes table column
'----------------------------------------------------------
Public Function SetDChartSeriesLineColor(ByRef oCallerCtrl As MSForms.control) As Boolean

    On Error GoTo ErrH:

Dim mxDShp              As Variant 'mxDataShape
Dim mxSrs               As mxDataSeries
Dim mxPt                As mxDataSeriesPoint
Dim sDShpTypeTokenID    As String
Dim sSriesContainerID   As String
Dim sLvl              As String
Dim lColor              As Long
Dim sglTransparency     As Single

    With Me.MapIDsHandler
        sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCallerCtrl.Name)
        sLvl = .GetLvlFromID(oCallerCtrl.Name)
    End With
    sSriesContainerID = GetSeriesContainerID(oCallerCtrl.Name)
    lColor = -99

    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sSriesContainerID)
        For Each mxSrs In mxDShp.DataChart.DataSeriesCollection
            If mxSrs.MxPoints.Exists(sDShpTypeTokenID) Then
                Set mxPt = mxSrs.MxPoints(sDShpTypeTokenID)
                If lColor = -99 Then
                    If Not PickColorAndTransparency(mxDShp.BuiltInShapeObj, mxPt.BuiltInObject, peFCT_CLRPCK_OBJTYPE_LINE, lColor, sglTransparency) Then Exit Function
                End If
                mxDShp.DataChart.SetSeriesLineVisible True, sDShpTypeTokenID
                mxPt.LineColor = lColor
                mxPt.LineTransparency = sglTransparency
            End If
        Next
    Next
    SetDChartSeriesLineColor = lColor <> -99

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDChartSeriesLineColor", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : sets datachartseries line visible
'-- Prerequisites : existing mxMap ; mxDataShape objects with datachart existing in mxMapShapes
'-- Invoked       : mxUfCtrlEventsHFormatting2>LineVis, >ShpVisb_Click
'-- Args          : caller control ; optional all series as Boolean
'----------------------------------------------------------
Public Sub SetDChartSeriesLineVisible(ByRef oCallerCtrl As MSForms.control, Optional ByVal bAllSeries As Boolean)

    On Error GoTo ErrH:

Dim mxDShp              As Variant 'mxDataShape
Dim sDShpTypeTokenID    As String
Dim sSriesContainerID   As String
Dim sLvl              As String
Dim bVisible            As Boolean

    With Me.MapIDsHandler
        sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCallerCtrl.Name)
        sLvl = .GetLvlFromID(oCallerCtrl.Name)
    End With
    sSriesContainerID = GetSeriesContainerID(oCallerCtrl.Name)
    bVisible = oCallerCtrl.Value
    If bAllSeries Then sDShpTypeTokenID = vbNullString

    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sSriesContainerID)
        mxDShp.DataChart.SetSeriesLineVisible bVisible, sDShpTypeTokenID
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDChartSeriesLineVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : sets datachartseries fill color and transparency
'-- Prerequisites : existing mxMap ; mxDataShape objects with datachart existing in mxMapShapes
'-- Invoked       : mxUfCtrlEventsHFormatting2>FillCol
'-- Args          : caller control
'-- Returns       : False when the dialog was cancelled
'-- N.B           : the transparency lives in the point, which the workbook saves : no attributes table column
'----------------------------------------------------------
Public Function SetDChartSeriesFillColor(ByRef oCallerCtrl As MSForms.control) As Boolean

    On Error GoTo ErrH:

Dim mxDShp              As Variant 'mxDataShape
Dim mxSrs               As mxDataSeries
Dim mxPt                As mxDataSeriesPoint
Dim sDShpTypeTokenID    As String
Dim sSriesContainerID   As String
Dim sLvl              As String
Dim lColor              As Long
Dim sglTransparency     As Single

    With Me.MapIDsHandler
        sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCallerCtrl.Name)
        sLvl = .GetLvlFromID(oCallerCtrl.Name)
    End With
    sSriesContainerID = GetSeriesContainerID(oCallerCtrl.Name)
    lColor = -99

    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sSriesContainerID)
        For Each mxSrs In mxDShp.DataChart.DataSeriesCollection
            If mxSrs.MxPoints.Exists(sDShpTypeTokenID) Then
                Set mxPt = mxSrs.MxPoints(sDShpTypeTokenID)
                If lColor = -99 Then
                    If Not PickColorAndTransparency(mxDShp.BuiltInShapeObj, mxPt.BuiltInObject, peFCT_CLRPCK_OBJTYPE_FILL, lColor, sglTransparency) Then Exit Function
                End If
                mxDShp.DataChart.SetSeriesFillVisible True, sDShpTypeTokenID
                mxPt.FillColor = lColor
                mxPt.FillTransparency = sglTransparency
            End If
        Next
    Next
    SetDChartSeriesFillColor = lColor <> -99

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDChartSeriesFillColor", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : sets datachartseries fill visible
'-- Prerequisites : existing mxMap ; mxDataShape objects with datachart existing in mxMapShapes
'-- Invoked       : Me>SetDShapesFillVisible ; mxUfCtrlEventsHFormatting2>ShpVisb_Click
'-- Args          : caller control ; optional all series as Boolean
'----------------------------------------------------------
Public Sub SetDChartSeriesFillVisible(ByRef oCallerCtrl As MSForms.control, Optional ByVal bAllSeries As Boolean)

    On Error GoTo ErrH:

Dim mxDShp              As Variant 'mxDataShape
Dim sDShpTypeTokenID    As String
Dim sSriesContainerID   As String
Dim sLvl              As String
Dim bVisible            As Boolean

    With Me.MapIDsHandler
        sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCallerCtrl.Name)
        sLvl = .GetLvlFromID(oCallerCtrl.Name)
    End With
    sSriesContainerID = GetSeriesContainerID(oCallerCtrl.Name)
    bVisible = oCallerCtrl.Value
    If bAllSeries Then sDShpTypeTokenID = vbNullString

    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sSriesContainerID)
        mxDShp.DataChart.SetSeriesFillVisible bVisible, sDShpTypeTokenID
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDChartSeriesFillVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : sets datachartseries gap width
'-- Prerequisites : existing mxMap ; mxDataShape objects with datachart existing in mxMapShapes
'-- Invoked       : mxMapShapes>cpMpShpsEventsWatch_ShapeItemOnAction ;
'                   mxUfCtrlEventsHFormatting2>BrWidth
'-- Args          : series or caller control, new value (optional)
'-- N.B           : a control's value is converted (Me>BarGapWidthFromControl) ; a series' is Excel's own
'----------------------------------------------------------
Public Sub SetDChartSeriesGapWidth( _
    ByRef oControlOrSeries As Object, _
    Optional ByVal vNewArg As Variant)

    On Error GoTo ErrH:

Dim mxDSTypeToken       As mxDataShapeTypeToken
Dim mxDShp              As Variant 'mxDataShape
Dim vArg                As Variant
Dim sSriesContainerID   As String
Dim sDShpTypeTokenID    As String, sDShpTypeID As String
Dim i                   As Long

'---- Identifies series container ID

    Select Case TypeName(oControlOrSeries)

        Case "SpinButton"
        sDShpTypeID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oControlOrSeries.Name)
        vArg = BarGapWidthFromControl(oControlOrSeries.Value)

        Case "Series"
        'Identifies typetoken
        sDShpTypeTokenID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oControlOrSeries.Name)
        sDShpTypeID = Me.ParentMap.DataShapeTypes.DataShapeTypeTokenTypeIDs(sDShpTypeTokenID)
        vArg = vNewArg

    End Select

    For Each mxDSTypeToken In Me.ParentMap.DataShapeTypes(sDShpTypeID).Tokens
        If mxDSTypeToken.MapObjectType = peContainerObjType Then
            sSriesContainerID = mxDSTypeToken.TokenID
            Exit For
        End If
    Next

'---- Sets gap width
    Application.ScreenUpdating = False
    For i = Me.ParentMap.GetMaxLevel To Me.ParentMap.GetMinLevel
        For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(i, sSriesContainerID)
            mxDShp.SetDShapeGapWidth vArg
        Next
    Next

'---- Updates screen
    Application.ScreenUpdating = True

    Exit Sub

ErrH:
    Application.ScreenUpdating = True
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDChartSeriesGapWidth", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Gives every bar chart of a type the 3D depth set in Excel on one of them
'-- Prerequisites : existing mxMap ; mxDataShape objects with datachart existing in mxMapShapes
'-- Invoked       : mxMapShapes>cpMpShpsEventsWatch_ShapeItemOnAction
'-- Args          : oSeries - the series selected in the chart changed ; vNewArg - its GapDepth, Excel's own value
'-- N.B           : the form does not set the depth : its scale coefficient sets the bars' height
'                   (Me>SetDChartBarsHeightScale). A 3D chart only : a 2D one takes the value without
'                   error and keeps 150
'----------------------------------------------------------
Public Sub SetDChartSeriesGapDepth( _
    ByRef oSeries As Object, _
    ByVal vNewArg As Variant)

    On Error GoTo ErrH:

Dim mxDSTypeToken       As mxDataShapeTypeToken
Dim mxDShp              As Variant 'mxDataShape
Dim sSriesContainerID   As String
Dim sDShpTypeTokenID    As String, sDShpTypeID As String
Dim i                   As Long

'---- Identifies series container ID
    sDShpTypeTokenID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oSeries.Name)
    sDShpTypeID = Me.ParentMap.DataShapeTypes.DataShapeTypeTokenTypeIDs(sDShpTypeTokenID)
    For Each mxDSTypeToken In Me.ParentMap.DataShapeTypes(sDShpTypeID).Tokens
        If mxDSTypeToken.MapObjectType = peContainerObjType Then
            sSriesContainerID = mxDSTypeToken.TokenID
            Exit For
        End If
    Next

'---- Sets gap depth
    Application.ScreenUpdating = False
    For i = Me.ParentMap.GetMaxLevel To Me.ParentMap.GetMinLevel
        For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(i, sSriesContainerID)
            mxDShp.SetDShapeGapDepth vNewArg
        Next
    Next

'---- Updates screen
    Application.ScreenUpdating = True

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    Application.ScreenUpdating = True
    fmodErrors_RaiseError lErrN, sErrSrc, "mxDataShapesFormatter.SetDChartSeriesGapDepth", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Excel's gap width for a value of the bars' Width control : the wider the bars, the
'                   smaller the gap
'-- Prerequisites : none
'-- Invoked       : Me>SetDChartSeriesGapWidth ; mxDataChart>SetChartDefaultFormatting
'-- Args          : lControlValue - the Width control's value
'-- Returns       : the ChartGroup.GapWidth to write
'----------------------------------------------------------
Public Function BarGapWidthFromControl(ByVal lControlValue As Long) As Long

    On Error GoTo ErrH:

    BarGapWidthFromControl = clBARGAPWIDTH_MAX - lControlValue

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.BarGapWidthFromControl", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Excel's overlap for a value of the bars' Gap control : a gap is a negative overlap
'-- Prerequisites : none
'-- Invoked       : Me>SetDChartSeriesOverlap ; mxDataChart>SetChartDefaultFormatting
'-- Args          : lControlValue - the Gap control's value
'-- Returns       : the ChartGroup.Overlap to write
'----------------------------------------------------------
Public Function BarOverlapFromControl(ByVal lControlValue As Long) As Long

    On Error GoTo ErrH:

    BarOverlapFromControl = -lControlValue

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.BarOverlapFromControl", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Scales the height of every bar chart of a type : its plot area and its frame
'                   (mxDataChart>LayoutBarChart), each chart then put back where it stood
'-- Prerequisites : existing mxMap ; the bar charts of the type drawn
'-- Invoked       : mxUfCtrlEventsHFormatting2>SetCoef
'-- Args          : oCallerCtrl - the scale coefficient control, in percent of the default layout
'-- N.B           : a chart with a position (PositionP) is positioned again (mxDataShape>SetPosition) ;
'                   one without keeps its anchor point, the bars' base (mxDataChart>GetAnchorOffset),
'                   where it was on the sheet. A chart resized by hand is laid out again from the default
'                   layout. The caller refreshes the legends
'                   (mxUfCtrlEventsHFormatting2>RefreshLegendsOfControl)
'----------------------------------------------------------
Public Sub SetDChartBarsHeightScale(ByRef oCallerCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim mxDSTypeToken       As mxDataShapeTypeToken
Dim mxDShp              As Variant 'mxDataShape
Dim vKey                As Variant
Dim sDShpTypeID         As String
Dim sSriesContainerID   As String
Dim dblHeightScale      As Double
Dim dblAnchorX          As Double, dblAnchorY As Double
Dim dblCentreDX         As Double, dblCentreDY As Double
Dim oGeoTransform       As mxGeoSheetTransform
Dim bSuspended          As Boolean

'---- The charts' token of the type, and the scale
    sDShpTypeID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oCallerCtrl.Name)
    For Each mxDSTypeToken In Me.ParentMap.DataShapeTypes(sDShpTypeID).Tokens
        If mxDSTypeToken.MapObjectType = peContainerObjType Then
            sSriesContainerID = mxDSTypeToken.TokenID
            Exit For
        End If
    Next
    dblHeightScale = oCallerCtrl.Value / 100

'---- Lays every chart out again, then puts it back
    Set oGeoTransform = New mxGeoSheetTransform
    Set oGeoTransform.Parent = Me.ParentMap
    Me.ParentMap.MapShapes.MapShapesEventsWatch.SuspendWatching
    bSuspended = True
    Application.ScreenUpdating = False
    For Each vKey In Me.ParentMap.MapLevels.Keys
        For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(vKey, sSriesContainerID)
            With mxDShp
            If .PositionP = Me.DEFAULTDSHAPEPOSITION Then
                '-- no position : the anchor point stays where it is on the sheet. Read on the shape :
                '   the model's Left / Top are rounded
                .DataChart.GetAnchorOffset dblCentreDX, dblCentreDY
                dblAnchorX = .BuiltInShapeObj.Left + dblCentreDX
                dblAnchorY = .BuiltInShapeObj.top + dblCentreDY
                .DataChart.LayoutBarChart dblHeightScale
                .DataChart.GetAnchorOffset dblCentreDX, dblCentreDY
                .Left = dblAnchorX - dblCentreDX
                .top = dblAnchorY - dblCentreDY
            Else
                .DataChart.LayoutBarChart dblHeightScale
                .SetPosition oGeoTransform
            End If
            End With
        Next
    Next
    Me.ParentMap.MapShapes.MapShapesEventsWatch.ResumeWatching
    bSuspended = False

'---- Updates screen
    Application.ScreenUpdating = True

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    If bSuspended Then Me.ParentMap.MapShapes.MapShapesEventsWatch.ResumeWatching
    Application.ScreenUpdating = True
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxDataShapesFormatter.SetDChartBarsHeightScale", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : sets datachartseries overlap
'-- Prerequisites : existing mxMap ; mxDataShape objects with datachart existing in mxMapShapes
'-- Invoked       : mxMapShapes>cpMpShpsEventsWatch_ShapeItemOnAction ;
'                   mxUfCtrlEventsHFormatting2>BChtGap
'-- Args          : series or caller control, new value (optional)
'-- N.B           : a control's value is converted (Me>BarOverlapFromControl) ; a series' is Excel's own
'----------------------------------------------------------
Public Sub SetDChartSeriesOverlap( _
    ByRef oControlOrSeries As Object, _
    Optional ByVal vNewArg As Variant)

    On Error GoTo ErrH:

Dim mxDSTypeToken       As mxDataShapeTypeToken
Dim mxDShp              As Variant 'mxDataShape
Dim vArg                As Variant
Dim sSriesContainerID   As String
Dim sDShpTypeTokenID    As String, sDShpTypeID As String
Dim i                   As Long

'---- Identifies series container ID

    Select Case TypeName(oControlOrSeries)

        Case "SpinButton"
        sDShpTypeID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oControlOrSeries.Name)
        vArg = BarOverlapFromControl(oControlOrSeries.Value)

        Case "Series"
        'Identifies typetoken
        sDShpTypeTokenID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oControlOrSeries.Name)
        sDShpTypeID = Me.ParentMap.DataShapeTypes.DataShapeTypeTokenTypeIDs(sDShpTypeTokenID)
        vArg = vNewArg

    End Select

    For Each mxDSTypeToken In Me.ParentMap.DataShapeTypes(sDShpTypeID).Tokens
        If mxDSTypeToken.MapObjectType = peContainerObjType Then
            sSriesContainerID = mxDSTypeToken.TokenID
            Exit For
        End If
    Next

'---- Sets series overlap
    Application.ScreenUpdating = False
    For i = Me.ParentMap.GetMaxLevel To Me.ParentMap.GetMinLevel
        For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(i, sSriesContainerID)
            mxDShp.SetDShapeOverlap vArg
        Next
    Next

'---- Updates screen
    Application.ScreenUpdating = True

    Exit Sub

ErrH:
    Application.ScreenUpdating = True
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDChartSeriesOverlap", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : scales bubble series with choosen coefficient
'-- Prerequisites : existing mxMap ; mxDataShape objects with datachart existing in mxMapShapes
'-- Invoked       : mxMapShapes>cpMpShpsEventsWatch_ShapeItemOnAction ;
'                   mxUfCtrlEventsHFormatting2>SetCoef
'-- Args          : series or caller control, new value (optional)
'-- N.B           : the bubbles change size, so every chart is laid out again (mxDataChart>LayoutBubbleChart :
'                   its plot area follows its largest bubble) and put back on its anchor
'----------------------------------------------------------
Public Sub SetDChartSeriesBubbleScale( _
    ByRef oControlOrSeries As Object, _
    Optional ByVal vNewArg As Variant)

    On Error GoTo ErrH:

Dim mxDSTypeToken       As mxDataShapeTypeToken
Dim mxDShp              As Variant 'mxDataShape
Dim vArg                As Variant
Dim sSriesContainerID   As String
Dim sDShpTypeTokenID    As String, sDShpTypeID As String
Dim i                   As Long
Dim dblTypeMax          As Double
Dim oGeoTransform       As mxGeoSheetTransform
Dim bSuspended          As Boolean

'---- Identifies series container ID

    Select Case TypeName(oControlOrSeries)

        Case "SpinButton"
        sDShpTypeID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oControlOrSeries.Name)
        vArg = oControlOrSeries.Value

        Case "Series"
        'Identifies typetoken
        sDShpTypeTokenID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oControlOrSeries.Name)
        sDShpTypeID = Me.ParentMap.DataShapeTypes.DataShapeTypeTokenTypeIDs(sDShpTypeTokenID)
        vArg = vNewArg

    End Select

    For Each mxDSTypeToken In Me.ParentMap.DataShapeTypes(sDShpTypeID).Tokens
        If mxDSTypeToken.MapObjectType = peContainerObjType Then
            sSriesContainerID = mxDSTypeToken.TokenID
            Exit For
        End If
    Next

'---- Sets bubblescale, then lays each chart out again and puts it back on its anchor
    With Me.ParentMap.DataShapeTypes(sDShpTypeID)
        .CalcMaxValueForType
        dblTypeMax = .TokenMaxValue
    End With
    Set oGeoTransform = New mxGeoSheetTransform
    Set oGeoTransform.Parent = Me.ParentMap
    Me.ParentMap.MapShapes.MapShapesEventsWatch.SuspendWatching
    bSuspended = True
    Application.ScreenUpdating = False
    For i = Me.ParentMap.GetMaxLevel To Me.ParentMap.GetMinLevel
        For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(i, sSriesContainerID)
            mxDShp.SetDShapeBubbleScale vArg
            mxDShp.DataChart.LayoutBubbleChart dblTypeMax
            mxDShp.SetPosition oGeoTransform
        Next
    Next
    Me.ParentMap.MapShapes.MapShapesEventsWatch.ResumeWatching
    bSuspended = False

'---- Updates screen
    Application.ScreenUpdating = True

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    If bSuspended Then Me.ParentMap.MapShapes.MapShapesEventsWatch.ResumeWatching
    Application.ScreenUpdating = True
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxDataShapesFormatter.SetDChartSeriesBubbleScale", sErrDesc, lErrLine

End Sub
'--------------------------
' ChartLabels
'--------------------------

'----------------------------------------------------------
'-- Purpose       : sets datachartseries labels visible
'-- Prerequisites : existing mxMap ; mxDataShape objects with datachart existing in mxMapShapes
'-- Invoked       : mxUfCtrlEventsHFormatting2>LblVisb, >ShpVisb_Click
'-- Args          : caller control ; all series as Boolean
'----------------------------------------------------------
Public Sub SetDChartLabelsVisible(ByRef oCallerCtrl As MSForms.control, Optional ByVal bAllSeries As Boolean)

    On Error GoTo ErrH:

Dim oSrs                As Series
Dim mxDShp              As Variant 'mxDataShape
Dim sDShpTypeTokenID    As String
Dim sSriesContainerID   As String
Dim sLvl              As String
Dim sSrsID              As String
Dim bVisible            As Boolean
Dim i                   As Long

    With Me.MapIDsHandler
        sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCallerCtrl.Name)
        sLvl = .GetLvlFromID(oCallerCtrl.Name)
    End With
    sSriesContainerID = GetSeriesContainerID(oCallerCtrl.Name)
    bVisible = oCallerCtrl.Value

    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sSriesContainerID)
        With mxDShp.DataChart.Chart.FullSeriesCollection
        For i = 1 To .Count
            Set oSrs = .Item(i)
            sSrsID = oSrs.Name
            If bAllSeries Then
                mxDShp.DataChart.SetSeriesDataLabelsVisible bVisible, sSrsID
            Else
                If Me.MapIDsHandler.IsMxChartType(sSriesContainerID, pePie) Then
                     If Me.MapIDsHandler.HasIDDataShapeTypeTokenID(oSrs.Name, sSriesContainerID) Then
                        mxDShp.DataChart.SetSeriesDataLabelsVisible bVisible, sSrsID, , sDShpTypeTokenID
                        Exit For
                    End If
                Else
                    If Me.MapIDsHandler.HasIDDataShapeTypeTokenID(oSrs.Name, sDShpTypeTokenID) Then
                        mxDShp.DataChart.SetSeriesDataLabelsVisible bVisible, sSrsID
                        Exit For
                    End If
                End If
            End If
        Next
        End With
        If mxDShp.DataChart.Chart.HasTitle Then mxDShp.DataChart.PlaceChartTitle
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDChartLabelsVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : sets datachartseries font size
'-- Prerequisites : existing mxMap ; mxDataShape objects with datachart existing in mxMapShapes
'-- Invoked       : mxUfCtrlEventsHFormatting2>LFntSiz
'-- Args          : caller control ; all series as Boolean
'----------------------------------------------------------
Public Sub SetDChartLabelsFontSize(ByRef oCallerCtrl As MSForms.control, Optional ByVal bAllSeries As Boolean)

    On Error GoTo ErrH:

Dim oSrs                As Series
Dim mxDShp              As Variant 'mxDataShape
Dim sDShpTypeTokenID    As String
Dim sSriesContainerID   As String
Dim sLvl              As String
Dim sSrsID              As String, sLblID As String
Dim i                   As Long, j As Long

    With Me.MapIDsHandler
        sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCallerCtrl.Name)
        sLvl = .GetLvlFromID(oCallerCtrl.Name)
    End With
    sSriesContainerID = GetSeriesContainerID(oCallerCtrl.Name)

    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sSriesContainerID)
        With mxDShp.DataChart
        For i = 1 To .Chart.FullSeriesCollection.Count
            Set oSrs = .Chart.FullSeriesCollection.Item(i)
            sSrsID = oSrs.Name
            With .DataSeriesCollection(sSrsID)
            If bAllSeries Then
                If .HasDataLabels Then
                    For j = LBound(oSrs.Values) To UBound(oSrs.Values)
                        sLblID = sSrsID & "_" & j
                        mxDShp.DataChart.DataSeriesLabels(sLblID).FontSize = oCallerCtrl.Value
                    Next j
                End If
            Else
                If Me.MapIDsHandler.IsMxChartType(sSriesContainerID, pePie) Then
                     If Me.MapIDsHandler.HasIDDataShapeTypeTokenID(oSrs.Name, sSriesContainerID) Then
                        j = Me.MapIDsHandler.GetSeriesPointSerialNumber(.MxPoints(sDShpTypeTokenID).BuiltInObject.Name)
                        sLblID = sSrsID & "_" & j
                        If .MxPoints(j).BuiltInObject.HasDataLabel Then
                            mxDShp.DataChart.DataSeriesLabels(sLblID).FontSize = oCallerCtrl.Value
                        End If
                        Exit For
                    End If
                Else
                    If Me.MapIDsHandler.HasIDDataShapeTypeTokenID(oSrs.Name, sDShpTypeTokenID) Then
                        For j = LBound(oSrs.Values) To UBound(oSrs.Values)
                            sLblID = sSrsID & "_" & j
                            mxDShp.DataChart.DataSeriesLabels(sLblID).FontSize = oCallerCtrl.Value
                        Next j
                        Exit For
                    End If
                End If
            End If
            End With
        Next
        End With
        If mxDShp.DataChart.Chart.HasTitle Then mxDShp.DataChart.PlaceChartTitle
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDChartLabelsFontSize", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : sets datachartseries font color
'-- Prerequisites : existing mxMap ; mxDataShape objects with datachart existing in mxMapShapes
'-- Invoked       : mxUfCtrlEventsHFormatting2>LFntClr
'-- Args          : caller control ; all series as Boolean
'----------------------------------------------------------
Public Sub SetDChartLabelsFontColor(ByRef oCallerCtrl As MSForms.control, Optional ByVal bAllSeries As Boolean)

    On Error GoTo ErrH:

Dim oSrs                As Series
Dim mxDShp              As Variant 'mxDataShape
Dim sDShpTypeTokenID    As String
Dim sSriesContainerID   As String
Dim sLvl              As String
Dim sSrsID              As String, sLblID As String
Dim lColor              As Long
Dim i                   As Long, j As Long

    With Me.MapIDsHandler
        sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCallerCtrl.Name)
        sLvl = .GetLvlFromID(oCallerCtrl.Name)
    End With
    sSriesContainerID = GetSeriesContainerID(oCallerCtrl.Name)
    lColor = -99

    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sSriesContainerID)
        With mxDShp.DataChart
        For i = 1 To .Chart.FullSeriesCollection.Count
            Set oSrs = .Chart.FullSeriesCollection.Item(i)
            sSrsID = oSrs.Name
            With .DataSeriesCollection(sSrsID)
            If bAllSeries Then
                If .HasDataLabels Then
                    For j = LBound(oSrs.Values) To UBound(oSrs.Values)
                        sLblID = sSrsID & "_" & j
                        If lColor = -99 Then lColor = PickNewColor(mxDShp.DataChart.DataSeriesLabels(sLblID).FontColor)
                        mxDShp.DataChart.DataSeriesLabels(sLblID).FontColor = lColor
                    Next j
                End If
            Else
                If Me.MapIDsHandler.IsMxChartType(sSriesContainerID, pePie) Then
                     If Me.MapIDsHandler.HasIDDataShapeTypeTokenID(oSrs.Name, sSriesContainerID) Then
                        j = Me.MapIDsHandler.GetSeriesPointSerialNumber(.MxPoints(sDShpTypeTokenID).BuiltInObject.Name)
                        sLblID = sSrsID & "_" & j
                        If .MxPoints(j).BuiltInObject.HasDataLabel Then
                            If lColor = -99 Then lColor = PickNewColor(mxDShp.DataChart.DataSeriesLabels(sLblID).FontColor)
                            mxDShp.DataChart.DataSeriesLabels(sLblID).FontColor = lColor
                        End If
                        Exit For
                    End If
                Else
                    If Me.MapIDsHandler.HasIDDataShapeTypeTokenID(oSrs.Name, sDShpTypeTokenID) Then
                        For j = LBound(oSrs.Values) To UBound(oSrs.Values)
                            sLblID = sSrsID & "_" & j
                            If lColor = -99 Then lColor = PickNewColor(mxDShp.DataChart.DataSeriesLabels(sLblID).FontColor)
                            mxDShp.DataChart.DataSeriesLabels(sLblID).FontColor = lColor
                        Next j
                        Exit For
                    End If
                End If
            End If
            End With
        Next
        End With
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDChartLabelsFontColor", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : sets datachart objects labels number format
'-- Prerequisites : existing mxMap ; mxDataShape objects with datachart existing in mxMapShapes
'-- Invoked       : mxUfCtrlEventsHFormatting2>DgtsCnt, >LblVlue_ChkBox, >LblVlue_COptBt
'-- Args          : caller control ; all series as Boolean
'----------------------------------------------------------
Public Sub SetDChartLabelsNumberFormat(ByRef oCallerCtrl As MSForms.control, Optional ByVal bAllSeries As Boolean)

    On Error GoTo ErrH:

Dim oSrs                As Series
Dim mxDShp              As Variant 'mxDataShape
Dim sDShpTypeTokenID    As String
Dim sSriesContainerID   As String
Dim sLvl              As String
Dim sSrsID              As String
Dim iDgtsCnt            As Integer
Dim i                   As Long, j As Long

    With Me.MapIDsHandler
        sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCallerCtrl.Name)
        sLvl = .GetLvlFromID(oCallerCtrl.Name)
    End With
    sSriesContainerID = GetSeriesContainerID(oCallerCtrl.Name)
    iDgtsCnt = oCallerCtrl.Value

    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sSriesContainerID)
        With mxDShp.DataChart
        For i = 1 To .Chart.FullSeriesCollection.Count
            Set oSrs = .Chart.FullSeriesCollection.Item(i)
            sSrsID = oSrs.Name
            With .DataSeriesCollection(sSrsID)
            If bAllSeries Then
                If .HasDataLabels Then
                    For j = LBound(oSrs.Values) To UBound(oSrs.Values)
                        mxDShp.DataChart.SetSeriesDataLabelsNumberFormat iDgtsCnt, sSrsID
                    Next j
                End If
            Else
                If Me.MapIDsHandler.IsMxChartType(sSriesContainerID, pePie) Then
                     If Me.MapIDsHandler.HasIDDataShapeTypeTokenID(oSrs.Name, sSriesContainerID) Then
                        j = Me.MapIDsHandler.GetSeriesPointSerialNumber(.MxPoints(sDShpTypeTokenID).BuiltInObject.Name)
                        If .MxPoints(j).BuiltInObject.HasDataLabel Then
                            mxDShp.DataChart.SetSeriesDataLabelsNumberFormat iDgtsCnt, sSrsID, sDShpTypeTokenID
                        End If
                        Exit For
                    End If
                Else
                    If Me.MapIDsHandler.HasIDDataShapeTypeTokenID(oSrs.Name, sDShpTypeTokenID) Then
                        For j = LBound(oSrs.Values) To UBound(oSrs.Values)
                            mxDShp.DataChart.SetSeriesDataLabelsNumberFormat iDgtsCnt, sSrsID
                        Next j
                        Exit For
                    End If
                End If
            End If
            End With
        Next
        End With
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDChartLabelsNumberFormat", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : sets datachart objects labels number format
'-- Prerequisites : existing mxMap ; mxDataShape objects with datachart existing in mxMapShapes
'-- Invoked       : mxUfCtrlEventsHFormatting2>LblPcnt
'-- Args          : caller control ; all series as Boolean
'----------------------------------------------------------
Public Sub SetDChartLabelsTextInPrct(ByRef oCallerCtrl As MSForms.control, Optional ByVal bAllSeries As Boolean)

    On Error GoTo ErrH:

Dim oSrs                As Series
Dim mxDShp              As Variant 'mxDataShape
Dim sDShpTypeTokenID    As String
Dim sSriesContainerID   As String
Dim sLvl              As String
Dim sSrsID              As String
Dim i                   As Long

    With Me.MapIDsHandler
        sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCallerCtrl.Name)
        sLvl = .GetLvlFromID(oCallerCtrl.Name)
    End With
    sSriesContainerID = GetSeriesContainerID(oCallerCtrl.Name)

    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sSriesContainerID)
        With mxDShp.DataChart.Chart.FullSeriesCollection
        For i = 1 To .Count
            Set oSrs = .Item(i)
            sSrsID = oSrs.Name
            If bAllSeries Then
                If mxDShp.DataChart.DataSeriesCollection(sSrsID).HasDataLabels Then
                mxDShp.DataChart.SetSeriesDataLabelsTextInPercent oCallerCtrl.Value, sSrsID
                End If
            Else
                If Me.MapIDsHandler.IsMxChartType(sSriesContainerID, pePie) Then
                     If Me.MapIDsHandler.HasIDDataShapeTypeTokenID(oSrs.Name, sSriesContainerID) Then
                        mxDShp.DataChart.SetSeriesDataLabelsTextInPercent oCallerCtrl.Value, sSrsID, sDShpTypeTokenID
                        Exit For
                    End If
                Else
                    If Me.MapIDsHandler.HasIDDataShapeTypeTokenID(oSrs.Name, sDShpTypeTokenID) Then
                        mxDShp.DataChart.SetSeriesDataLabelsTextInPercent oCallerCtrl.Value, sSrsID
                        Exit For
                    End If
                End If
            End If
        Next
        End With
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDChartLabelsTextInPrct", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : sets datachart objects labels format : data name
'-- Prerequisites : existing mxMap ; mxDataShape objects with datachart existing in mxMapShapes
'-- Invoked       : mxUfCtrlEventsHFormatting2>LDtaNme
'-- Args          : caller control ; all series as Boolean
'----------------------------------------------------------
Public Sub SetDChartLabelsDataNameVisible(ByRef oCallerCtrl As MSForms.control, Optional ByVal bAllSeries As Boolean)

    On Error GoTo ErrH:

Dim oSrs                As Series
Dim mxDShp              As Variant 'mxDataShape
Dim sDShpTypeTokenID    As String
Dim sSriesContainerID   As String
Dim sLvl              As String
Dim sSrsID              As String
Dim i                   As Long

    With Me.MapIDsHandler
        sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCallerCtrl.Name)
        sLvl = .GetLvlFromID(oCallerCtrl.Name)
    End With
    sSriesContainerID = GetSeriesContainerID(oCallerCtrl.Name)

    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sSriesContainerID)
        With mxDShp.DataChart.Chart.FullSeriesCollection
        For i = 1 To .Count
            Set oSrs = .Item(i)
            sSrsID = oSrs.Name
            If bAllSeries Then
                If mxDShp.DataChart.DataSeriesCollection(sSrsID).HasDataLabels Then
                mxDShp.DataChart.SetSeriesDataLabelsDataNameVisible oCallerCtrl.Value, sSrsID
                End If
            Else
                If Me.MapIDsHandler.IsMxChartType(sSriesContainerID, pePie) Then
                     If Me.MapIDsHandler.HasIDDataShapeTypeTokenID(oSrs.Name, sSriesContainerID) Then
                        mxDShp.DataChart.SetSeriesDataLabelsDataNameVisible oCallerCtrl.Value, sSrsID, sDShpTypeTokenID
                        Exit For
                    End If
                Else
                    If Me.MapIDsHandler.HasIDDataShapeTypeTokenID(oSrs.Name, sDShpTypeTokenID) Then
                        mxDShp.DataChart.SetSeriesDataLabelsDataNameVisible oCallerCtrl.Value, sSrsID
                        Exit For
                    End If
                End If
            End If
        Next
        End With
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDChartLabelsDataNameVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : sets datachart objects labels format : data legend
'-- Prerequisites : existing mxMap ; mxDataShape objects with datachart existing in mxMapShapes
'-- Invoked       : mxUfCtrlEventsHFormatting2>LDtaLgd
'-- Args          : caller control ; all series as Boolean
'----------------------------------------------------------
Public Sub SetDChartLabelsLegendVisible(ByRef oCallerCtrl As MSForms.control, Optional ByVal bAllSeries As Boolean)

    On Error GoTo ErrH:

Dim oSrs                As Series
Dim mxDShp              As Variant 'mxDataShape
Dim sDShpTypeTokenID    As String
Dim sSriesContainerID   As String
Dim sLvl              As String
Dim sSrsID              As String
Dim i                   As Long

    With Me.MapIDsHandler
        sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCallerCtrl.Name)
        sLvl = .GetLvlFromID(oCallerCtrl.Name)
    End With
    sSriesContainerID = GetSeriesContainerID(oCallerCtrl.Name)

    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sSriesContainerID)
        With mxDShp.DataChart.Chart.FullSeriesCollection
        For i = 1 To .Count
            Set oSrs = .Item(i)
            sSrsID = oSrs.Name
            If bAllSeries Then
                If mxDShp.DataChart.DataSeriesCollection(sSrsID).HasDataLabels Then
                mxDShp.DataChart.SetSeriesDataLabelsLegendVisible oCallerCtrl.Value, sSrsID
                End If
            Else
                If Me.MapIDsHandler.IsMxChartType(sSriesContainerID, pePie) Then
                     If Me.MapIDsHandler.HasIDDataShapeTypeTokenID(oSrs.Name, sSriesContainerID) Then
                        mxDShp.DataChart.SetSeriesDataLabelsLegendVisible oCallerCtrl.Value, sSrsID, sDShpTypeTokenID
                        Exit For
                    End If
                Else
                    If Me.MapIDsHandler.HasIDDataShapeTypeTokenID(oSrs.Name, sDShpTypeTokenID) Then
                        mxDShp.DataChart.SetSeriesDataLabelsLegendVisible oCallerCtrl.Value, sSrsID
                        Exit For
                    End If
                End If
            End If
        Next
        End With
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDChartLabelsLegendVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : sets datachart objects labels format : data value
'-- Prerequisites : existing mxMap ; mxDataShape objects with datachart existing in mxMapShapes
'-- Invoked       : mxUfCtrlEventsHFormatting2>LblVlue_ChkBox, >LblVlue_COptBt
'-- Args          : caller control ; all series as Boolean
'----------------------------------------------------------
Public Sub SetDChartLabelsValueVisible(ByRef oCallerCtrl As MSForms.control, Optional ByVal bAllSeries As Boolean)

    On Error GoTo ErrH:

Dim oSrs                As Series
Dim mxDShp              As Variant 'mxDataShape
Dim sDShpTypeTokenID    As String
Dim sSriesContainerID   As String
Dim sLvl              As String
Dim sSrsID              As String
Dim i                   As Long

    With Me.MapIDsHandler
        sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCallerCtrl.Name)
        sLvl = .GetLvlFromID(oCallerCtrl.Name)
    End With
    sSriesContainerID = GetSeriesContainerID(oCallerCtrl.Name)

    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sSriesContainerID)
        With mxDShp.DataChart.Chart.FullSeriesCollection
        For i = 1 To .Count
            Set oSrs = .Item(i)
            sSrsID = oSrs.Name
            If bAllSeries Then
                If mxDShp.DataChart.DataSeriesCollection(sSrsID).HasDataLabels Then
                mxDShp.DataChart.SetSeriesDataLabelsVisible oCallerCtrl.Value, sSrsID
                End If
            Else
                If Me.MapIDsHandler.IsMxChartType(sSriesContainerID, pePie) Then
                     If Me.MapIDsHandler.HasIDDataShapeTypeTokenID(oSrs.Name, sSriesContainerID) Then
                        mxDShp.DataChart.SetSeriesDataLabelsValueVisible oCallerCtrl.Value, sSrsID, sDShpTypeTokenID
                        Exit For
                    End If
                Else
                    If Me.MapIDsHandler.HasIDDataShapeTypeTokenID(oSrs.Name, sDShpTypeTokenID) Then
                        mxDShp.DataChart.SetSeriesDataLabelsValueVisible oCallerCtrl.Value, sSrsID
                        Exit For
                    End If
                End If
            End If
        Next
        End With
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDChartLabelsValueVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : sets datachart objects labels fill color and transparency
'-- Prerequisites : existing mxMap ; mxDataShape objects with datachart existing in mxMapShapes
'-- Invoked       : mxUfCtrlEventsHFormatting2>LFilCol
'-- Args          : caller control ; all series as Boolean
'-- Returns       : False when the dialog was cancelled, or no label is displayed
'----------------------------------------------------------
Public Function SetDChartLabelsFillColor(ByRef oCallerCtrl As MSForms.control, Optional ByVal bAllSeries As Boolean) As Boolean

    On Error GoTo ErrH:

Dim cLabels             As Collection
Dim mxDSLbl             As mxDataSeriesLabel
Dim lColor              As Long
Dim sglTransparency     As Single

    Set cLabels = GetTargetLabels(oCallerCtrl, bAllSeries)
    If Not PickLabelsColor(cLabels, peFCT_CLRPCK_OBJTYPE_FILL, lColor, sglTransparency) Then Exit Function

    For Each mxDSLbl In cLabels
        mxDSLbl.FillVisible = True
        mxDSLbl.FillColor = lColor
        mxDSLbl.FillTransparency = sglTransparency
    Next
    SetDChartLabelsFillColor = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDChartLabelsFillColor", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : sets datachart objects labels fill visible
'-- Prerequisites : existing mxMap ; mxDataShape objects with datachart existing in mxMapShapes
'-- Invoked       : mxUfCtrlEventsHFormatting2>LFilVis
'-- Args          : caller control ; all series as Boolean
'----------------------------------------------------------
Public Sub SetDChartLabelsFillVisible(ByRef oCallerCtrl As MSForms.control, Optional ByVal bAllSeries As Boolean)

    On Error GoTo ErrH:

Dim oSrs                As Series
Dim mxDShp              As Variant 'mxDataShape
Dim sDShpTypeTokenID    As String
Dim sSriesContainerID   As String
Dim sLvl              As String
Dim sSrsID              As String
Dim bVisible            As Boolean
Dim i                   As Long

    With Me.MapIDsHandler
        sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCallerCtrl.Name)
        sLvl = .GetLvlFromID(oCallerCtrl.Name)
    End With
    sSriesContainerID = GetSeriesContainerID(oCallerCtrl.Name)
    bVisible = oCallerCtrl.Value

    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sSriesContainerID)
        With mxDShp.DataChart.Chart.FullSeriesCollection
        For i = 1 To .Count
            Set oSrs = .Item(i)
            sSrsID = oSrs.Name
            If bAllSeries Then
                mxDShp.DataChart.SetSeriesDataLabelsFillVisible bVisible, sSrsID
            Else
                If Me.MapIDsHandler.IsMxChartType(sSriesContainerID, pePie) Then
                     If Me.MapIDsHandler.HasIDDataShapeTypeTokenID(oSrs.Name, sSriesContainerID) Then
                        mxDShp.DataChart.SetSeriesDataLabelsFillVisible bVisible, sSrsID, sDShpTypeTokenID
                        Exit For
                    End If
                Else
                    If Me.MapIDsHandler.HasIDDataShapeTypeTokenID(oSrs.Name, sDShpTypeTokenID) Then
                        mxDShp.DataChart.SetSeriesDataLabelsFillVisible bVisible, sSrsID
                        Exit For
                    End If
                End If
            End If
        Next
        End With
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDChartLabelsFillVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : sets datachart objects labels line color and transparency
'-- Prerequisites : existing mxMap ; mxDataShape objects with datachart existing in mxMapShapes
'-- Invoked       : mxUfCtrlEventsHFormatting2>LLneCol
'-- Args          : caller control ; all series as Boolean
'-- Returns       : False when the dialog was cancelled, or no label is displayed
'----------------------------------------------------------
Public Function SetDChartLabelsLineColor(ByRef oCallerCtrl As MSForms.control, Optional ByVal bAllSeries As Boolean) As Boolean

    On Error GoTo ErrH:

Dim cLabels             As Collection
Dim mxDSLbl             As mxDataSeriesLabel
Dim lColor              As Long
Dim sglTransparency     As Single

    Set cLabels = GetTargetLabels(oCallerCtrl, bAllSeries)
    If Not PickLabelsColor(cLabels, peFCT_CLRPCK_OBJTYPE_LINE, lColor, sglTransparency) Then Exit Function

    For Each mxDSLbl In cLabels
        mxDSLbl.LineVisible = True
        mxDSLbl.LineColor = lColor
        mxDSLbl.LineTransparency = sglTransparency
    Next
    SetDChartLabelsLineColor = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDChartLabelsLineColor", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : sets datachart objects labels line visible
'-- Prerequisites : existing mxMap ; mxDataShape objects with datachart existing in mxMapShapes
'-- Invoked       : mxUfCtrlEventsHFormatting2>LLneVis
'-- Args          : caller control ; all series as Boolean
'----------------------------------------------------------
Public Sub SetDChartLabelsLineVisible(ByRef oCallerCtrl As MSForms.control, Optional ByVal bAllSeries As Boolean)

    On Error GoTo ErrH:

Dim oSrs                As Series
Dim mxDShp              As Variant 'mxDataShape
Dim sDShpTypeTokenID    As String
Dim sSriesContainerID   As String
Dim sLvl              As String
Dim sSrsID              As String
Dim bVisible            As Boolean
Dim i                   As Long

    With Me.MapIDsHandler
        sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCallerCtrl.Name)
        sLvl = .GetLvlFromID(oCallerCtrl.Name)
    End With
    sSriesContainerID = GetSeriesContainerID(oCallerCtrl.Name)
    bVisible = oCallerCtrl.Value

    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sSriesContainerID)
        With mxDShp.DataChart.Chart.FullSeriesCollection
        For i = 1 To .Count
            Set oSrs = .Item(i)
            sSrsID = oSrs.Name
            If bAllSeries Then
                If mxDShp.DataChart.DataSeriesCollection(sSrsID).HasDataLabels Then
                mxDShp.DataChart.SetSeriesDataLabelsLineVisible bVisible, sSrsID
                End If
            Else
                If Me.MapIDsHandler.IsMxChartType(sSriesContainerID, pePie) Then
                     If Me.MapIDsHandler.HasIDDataShapeTypeTokenID(oSrs.Name, sSriesContainerID) Then
                        mxDShp.DataChart.SetSeriesDataLabelsLineVisible bVisible, sSrsID, sDShpTypeTokenID
                        Exit For
                    End If
                Else
                    If Me.MapIDsHandler.HasIDDataShapeTypeTokenID(oSrs.Name, sDShpTypeTokenID) Then
                        mxDShp.DataChart.SetSeriesDataLabelsLineVisible bVisible, sSrsID
                        Exit For
                    End If
                End If
            End If
        Next
        End With
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDChartLabelsLineVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : sets datachart objects labels position
'-- Prerequisites : existing mxMap ; mxDataShape objects with datachart existing in mxMapShapes
'-- Invoked       : mxUfCtrlEventsHFormatting2>LblPos1, >LblPos2, >LblPos3, >LblPos4
'-- Args          : caller control, all series as Boolean
'----------------------------------------------------------
Public Sub SetDChartLabelsPosition(ByRef oCtrl As MSForms.control, Optional ByVal bAllSeries As Boolean)

    On Error GoTo ErrH:

Dim oSrs                As Series
Dim mxDShp              As Variant 'mxDataShape
Dim sDShpTypeTokenID    As String
Dim sSriesContainerID   As String
Dim sLvl                As String
Dim sSrsID              As String
Dim xlPosition          As XlDataLabelPosition
Dim i                   As Long

    With Me.MapIDsHandler
        sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCtrl.Name)
        sLvl = .GetLvlFromID(oCtrl.Name)
    End With
    sSriesContainerID = GetSeriesContainerID(oCtrl.Name)

    'N.B: See mxUfCtrlEventsHFormatting2>InitDShapeLabelPositionOptBtns for control captions associated with constants below
    Select Case True
    Case Me.MapIDsHandler.IsMxChartType(oCtrl.Name, pePie)

        Select Case Me.MapIDsHandler.GetControlFunctionSerialNumber(oCtrl.Name)
            Case 1: xlPosition = xlLabelPositionOutsideEnd 'N.B:constant
            Case 2: xlPosition = xlLabelPositionInsideEnd 'N.B:constant
            Case 3: xlPosition = xlLabelPositionCenter 'N.B:constant
            Case 4: xlPosition = xlLabelPositionBestFit 'N.B:constant
        End Select

    Case Me.MapIDsHandler.IsMxChartType(oCtrl.Name, peBar)
        Select Case Me.MapIDsHandler.GetControlFunctionSerialNumber(oCtrl.Name)
            Case 1: xlPosition = xlLabelPositionOutsideEnd 'N.B:constant
            Case 2: xlPosition = xlLabelPositionInsideEnd 'N.B:constant
            Case 3: xlPosition = xlLabelPositionInsideBase 'N.B:constant
            Case 4: xlPosition = xlLabelPositionCenter 'N.B:constant
        End Select

    Case Me.MapIDsHandler.IsMxChartType(oCtrl.Name, peCircle)
        Select Case Me.MapIDsHandler.GetControlFunctionSerialNumber(oCtrl.Name)
            Case 1: xlPosition = xlLabelPositionAbove 'N.B:constant
            Case 2: xlPosition = xlLabelPositionBelow 'N.B:constant
            Case 3: xlPosition = xlLabelPositionRight 'N.B:constant
            Case 4: xlPosition = xlLabelPositionLeft 'N.B:constant
        End Select

    End Select

    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sSriesContainerID)
        With mxDShp.DataChart.Chart.FullSeriesCollection
        For i = 1 To .Count
            Set oSrs = .Item(i)
            sSrsID = oSrs.Name
            If bAllSeries Then
                If mxDShp.DataChart.DataSeriesCollection(sSrsID).HasDataLabels Then
                mxDShp.DataChart.SetSeriesDataLabelsPosition xlPosition, sSrsID
                End If
            Else
                If Me.MapIDsHandler.IsMxChartType(sSriesContainerID, pePie) Then
                     If Me.MapIDsHandler.HasIDDataShapeTypeTokenID(oSrs.Name, sSriesContainerID) Then
                        mxDShp.DataChart.SetSeriesDataLabelsPosition xlPosition, sSrsID, sDShpTypeTokenID
                        Exit For
                    End If
                Else
                    If Me.MapIDsHandler.HasIDDataShapeTypeTokenID(oSrs.Name, sDShpTypeTokenID) Then
                        mxDShp.DataChart.SetSeriesDataLabelsPosition xlPosition, sSrsID
                        Exit For
                    End If
                End If
            End If
        Next
        End With
        If mxDShp.DataChart.Chart.HasTitle Then mxDShp.DataChart.PlaceChartTitle
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.SetDChartLabelsPosition", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Class helpers
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : gets series container ID
'-- Invoked       : Me (17 procedures)
'-- Args          : series control ID
'-- Returns       : token(container) ID
'----------------------------------------------------------
Private Function GetSeriesContainerID(ByVal sControlID As String) As String

    On Error GoTo ErrH:

Dim mxDSTypeToken       As mxDataShapeTypeToken
Dim sDShpTypeTokenID    As String, sDShpTypeID As String

    With Me.MapIDsHandler
    sDShpTypeTokenID = .GetDataShapeTypeTokenID(sControlID)
    sDShpTypeID = Me.ParentMap.DataShapeTypes.DataShapeTypeTokenTypeIDs(sDShpTypeTokenID)
    For Each mxDSTypeToken In Me.ParentMap.DataShapeTypes(sDShpTypeID).Tokens
        If mxDSTypeToken.MapObjectType = peContainerObjType Then GetSeriesContainerID = mxDSTypeToken.TokenID
    Next
    End With

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.GetSeriesContainerID", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Wrapper for mxMaps>PickNewColor
'-- Invoked       : Me>SetDChartLabelsFontColor, >SetDChartTitleFontColor, >SetDShapesFontColor
'-- Args          : old color (optional)
'-- Returns       : color choosed by user
'----------------------------------------------------------
Private Function PickNewColor(Optional ByVal dblOldColor As Double = xlNone) As Double

    On Error GoTo ErrH:

    PickNewColor = ThisWorkbook.Maps.MapsDisplayUtils.PickNewColor(dblOldColor)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.PickNewColor", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Wrapper for mxMapsDisplayUtils>PickColorAndTransparency
'-- Invoked       : Me>PickLabelsColor, >SetDChartSeriesFillColor, >SetDChartSeriesLineColor,
'                   >SetDChartTitleFillColor, >SetDChartTitleLineColor, >SetDShapesFillColor, >SetDShapesLineColor
'-- Args          : oHostShape, oChartElement, ePart ; lColor, sglTransparency = [out] what was chosen
'-- Returns       : False when the dialog changed nothing
'----------------------------------------------------------
Private Function PickColorAndTransparency( _
    ByVal oHostShape As Shape, _
    ByVal oChartElement As Object, _
    ByVal ePart As peFCT_CLRPCK_OBJTYPES, _
    ByRef lColor As Long, _
    ByRef sglTransparency As Single) As Boolean

    On Error GoTo ErrH:

    PickColorAndTransparency = ThisWorkbook.Maps.MapsDisplayUtils.PickColorAndTransparency( _
        Me.ParentMap, oHostShape, oChartElement, ePart, lColor, sglTransparency)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.PickColorAndTransparency", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Opens the color dialog on the first label displayed : a label switched off has no
'                   built-in object to select
'-- Prerequisites : none
'-- Invoked       : Me>SetDChartLabelsFillColor, >SetDChartLabelsLineColor
'-- Args          : cLabels = the labels ; ePart ; lColor, sglTransparency = [out] what was chosen
'-- Returns       : False when the dialog changed nothing, or no label is displayed
'----------------------------------------------------------
Private Function PickLabelsColor( _
    ByRef cLabels As Collection, _
    ByVal ePart As peFCT_CLRPCK_OBJTYPES, _
    ByRef lColor As Long, _
    ByRef sglTransparency As Single) As Boolean

    On Error GoTo ErrH:

Dim mxDSLbl As mxDataSeriesLabel

    For Each mxDSLbl In cLabels
        If Not mxDSLbl.BuiltInObject Is Nothing Then
            PickLabelsColor = PickColorAndTransparency( _
                mxDSLbl.Parent.Parent.Shape, mxDSLbl.BuiltInObject, ePart, lColor, sglTransparency)
            Exit Function
        End If
    Next

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.PickLabelsColor", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Lists the data labels a control acts on
'-- Prerequisites : existing mxMap ; mxDataShape objects with datachart existing in mxMapShapes
'-- Invoked       : Me>SetDChartLabelsFillColor, >SetDChartLabelsLineColor
'-- Args          : caller control ; all series as Boolean
'-- Returns       : a Collection of mxDataSeriesLabel
'----------------------------------------------------------
Private Function GetTargetLabels(ByRef oCallerCtrl As MSForms.control, ByVal bAllSeries As Boolean) As Collection

    On Error GoTo ErrH:

Dim cLabels             As Collection
Dim oSrs                As Series
Dim mxDShp              As Variant 'mxDataShape
Dim sDShpTypeTokenID    As String
Dim sSriesContainerID   As String
Dim sLvl              As String
Dim sSrsID              As String
Dim i                   As Long, j As Long

    With Me.MapIDsHandler
        sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCallerCtrl.Name)
        sLvl = .GetLvlFromID(oCallerCtrl.Name)
    End With
    sSriesContainerID = GetSeriesContainerID(oCallerCtrl.Name)
    Set cLabels = New Collection

    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sSriesContainerID)
        With mxDShp.DataChart
        For i = 1 To .Chart.FullSeriesCollection.Count
            Set oSrs = .Chart.FullSeriesCollection.Item(i)
            sSrsID = oSrs.Name
            With .DataSeriesCollection(sSrsID)
            If bAllSeries Then
                If .HasDataLabels Then
                    For j = LBound(oSrs.Values) To UBound(oSrs.Values)
                        cLabels.Add mxDShp.DataChart.DataSeriesLabels(sSrsID & "_" & j)
                    Next j
                End If
            Else
                If Me.MapIDsHandler.IsMxChartType(sSriesContainerID, pePie) Then
                     If Me.MapIDsHandler.HasIDDataShapeTypeTokenID(oSrs.Name, sSriesContainerID) Then
                        j = Me.MapIDsHandler.GetSeriesPointSerialNumber(.MxPoints(sDShpTypeTokenID).BuiltInObject.Name)
                        If .MxPoints(j).BuiltInObject.HasDataLabel Then cLabels.Add mxDShp.DataChart.DataSeriesLabels(sSrsID & "_" & j)
                        Exit For
                    End If
                Else
                    If Me.MapIDsHandler.HasIDDataShapeTypeTokenID(oSrs.Name, sDShpTypeTokenID) Then
                        For j = LBound(oSrs.Values) To UBound(oSrs.Values)
                            cLabels.Add mxDShp.DataChart.DataSeriesLabels(sSrsID & "_" & j)
                        Next j
                        Exit For
                    End If
                End If
            End If
            End With
        Next
        End With
    Next
    Set GetTargetLabels = cLabels

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapesFormatter.GetTargetLabels", Err.Description, Erl

End Function

