VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxDataChart"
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
' Class name    : mxDataChart
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxDataShapes > mxDataShape > mxDataChart
' Purpose       : Wrapper for the Excel built-in chart of a data shape : type, series,
'                 axes, gridlines, title and data labels
' Depends on    : mxDataShape, mxMap, mxMapIDsHandler, mxData, mxMapShapesDrawer,
'                 mxDataSeriesCollection, mxDataSeriesLabels, mxDataShapeType,
'                 mxDataShapeTypeToken
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' Parent                                mxDataShape                         Read-Write  : write-once ; the owning data shape
' ParentMap                             mxMap                               Read-Write  : parent map
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
' Chart                                 Chart                               Read-Write  : the underlying Excel Chart
' Shape                                 Shape                               Read-Write  : the underlying Excel chart Shape
' ShapeName                             String                              Read-Write  : the chart shape name
' DataSeriesCollection                  mxDataSeriesCollection              Read-Write  : the chart's data series
' DataSeriesLabels                      mxDataSeriesLabels                  Read-Write  : the chart's data labels
'--------------------------------------

'--------------------------------------
' Events (Class objects)
'--------------------------------------
' Private cpChart_Resize                ()                                              : rescales the plot area on resize
' Private cpChart_MouseMove             (ByVal Button As Long, ByVal Shift As Long, _
'                                        ByVal X As Long, ByVal Y As Long)              : tooltip on hover over the chart
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
'
' === Collection handlers ===
' Public  ReleaseChart                  ()                                              : release all graph objects from chart
' Public  AddChartShape                 (ByVal oDrawer As mxMapShapesDrawer, _
'                                        ByVal exlChtType As XlChartType, _
'                                        ByVal sShapeName As String, _
'                                        ByVal sglShapeLeft As Single, _
'                                        ByVal sglShapeTop As Single, _
'                                        ByVal sglShapeWidth As Single, _
'                                        ByVal sglShapeHeight As Single) As Shape       : draws and wires a new chart shape
' Public  ModifyChartType               (ByVal exlChtType As XlChartType)               : changes the chart type
' Public  AddSeriesToNewChart           (ByRef mxDshpType As mxDataShapeType)           : adds all a type's series to a new chart
' Public  AddSeriesToModifiedChart      (ByRef mxPassedDTkn As mxDataShapeTypeToken)    : adds one token's series to an existing chart
' Public  DeleteSeriesFromChart         (ByVal sTokenID As String)                      : removes a token's series from the chart
' Public  ModifySeriesFormula           (ByVal sSeriesID As String)                     : rewrites a series source formula
'
' === Default chart formatting method ===
' Public  SetChartDefaultFormatting     ()                                              : applies the default chart formatting
' Public  ApplyCommonScale              ()                                              : the axis scale every chart of the type shares ; a circle chart's layout
' Public  LayoutBubbleChart             (ByVal dblTypeMax As Double)                    : a circle chart's frame width, plot area, axes and title, from its bubbles and BubbleScale
' Public  LayoutBarChart                (ByVal dblHeightScale As Double)                : a bar chart's plot area and frame height, from a height scale
' Public  GetAnchorOffset               (ByRef dblDX As Double, _
'                                        ByRef dblDY As Double)                         : the chart's point that sits on its anchor
' Public  GetPointsBox                  (ByRef dblLeft As Double, _
'                                        ByRef dblTop As Double, _
'                                        ByRef dblRight As Double, _
'                                        ByRef dblBottom As Double) As Boolean          : the box of the bubbles or bars drawn, relative to the chart shape
' Private GetChartAreaInset             (ByRef dblInsetX As Double, _
'                                        ByRef dblInsetY As Double)                     : from the chart shape's corner to its chart area's
'
' === Chart shape ===
' Public  SetChartShapeLineVisible      (ByVal bDisplayed As Boolean)                   : shows or hides the chart shape outline
' Public  SetChartShapeFillVisible      (ByVal bDisplayed As Boolean)                   : shows or hides the chart shape fill
'
' === Axes ===
' Public  SetXAxisVisible               (ByVal bDisplayed As Boolean)                   : shows or hides the X axis
' Public  SetYAxisVisible               (ByVal bDisplayed As Boolean)                   : shows or hides the Y axis
' Public  SetXandYAxisVisible           (ByVal bAreAxesDisplayed As Boolean)            : shows or hides both axes
' Public  SetXAxisMinScale              (ByVal bIsAuto As Boolean, _
'                                       Optional ByVal dblValue As Double = 0)          : sets the X axis minimum scale
' Public  SetXAxisMaxScale              (ByVal bIsAuto As Boolean, _
'                                       Optional ByVal dblValue As Double = 0)          : sets the X axis maximum scale
' Public  SetYAxisMinScale              (ByVal bIsAuto As Boolean, _
'                                       Optional ByVal dblValue As Double = 0)          : sets the Y axis minimum scale
' Public  SetYAxisMaxScale              (ByVal bIsAuto As Boolean, _
'                                       Optional ByVal dblValue As Double = 0)          : sets the Y axis maximum scale
' === Grid lines ===
' Public  SetXGridLinesVisible          (ByVal bIsGridLinesDisplayed As Boolean)        : shows or hides the X gridlines
' Public  SetYGridLinesVisible          (ByVal bIsGridLinesDisplayed As Boolean)        : shows or hides the Y gridlines
' Public  SetXandYGridLinesVisible      (ByVal bAreGridLinesDisplayed As Boolean)       : shows or hides both gridlines
'
' === Chart plot area ===
' Private RescaleChartsPlotArea         (ByRef oPltArea As PlotArea)                    : rescales the chart plot area
'
' === Chart title ===
' Public  SetChartTitleVisible          (ByVal bIsVisible As Boolean)                   : shows or hides the chart title
' Public  PlaceChartTitle               ()                                              : the chart's title, centred over its bubbles, bars or pie and the labels above them
' Public  SetChartTitleFillVisible      (ByVal bDisplayed As Boolean)                   : shows or hides the title fill
' Public  SetChartTitleLineVisible      (ByVal bDisplayed As Boolean)                   : shows or hides the title outline
' Public  SetChartTitleFontColor        (ByVal lColor As Long)                          : sets the title font color
' Public  GetChartTitleFontColor        () As Long                                      : reads the title font color
' Public  SetChartTitleFill             (ByVal lColor As Long, _
'                                       ByVal sglTransparency As Single)                : shows the title fill with a color and a transparency
' Public  SetChartTitleLine             (ByVal lColor As Long, _
'                                       ByVal sglTransparency As Single)                : shows the title outline with a color and a transparency
' Public  SetChartShapeLegendVisible    (ByVal bDisplayed As Boolean)                   : shows or hides the chart legend
'
' === Data labels ===
' Public  SetSeriesDataLabelsVisible    (ByVal bDisplay As Boolean, _
'                                       ByVal sSeriesID As String, _
'                                       Optional ByVal bDefaultFormatting As Boolean, _
'                                       Optional ByVal sDShpTypeTokenID As String)      : shows or hides a series data labels
' Public  SetSeriesDataLabelsFillVisible(ByVal bDisplay As Boolean, _
'                                       ByVal sSeriesID As String, _
'                                       Optional ByVal sDShpTypeTokenID As String)      : shows or hides the data labels fill
' Public  SetSeriesDataLabelsLineVisible(ByVal bDisplay As Boolean, _
'                                       ByVal sSeriesID As String, _
'                                       Optional ByVal sDShpTypeTokenID As String)      : shows or hides the data labels outline
' Public  SetSeriesDataLabelsNumberFormat(ByVal iTargetDigitsCount As Integer, _
'                                       ByVal sSeriesID As String, _
'                                       Optional ByVal sDShpTypeTokenID As String)      : sets the data labels number format
' Public  SetSeriesDataLabelsTextInPercent(ByVal bDisplay As Boolean, _
'                                       ByVal sSeriesID As String, _
'                                       Optional ByVal sDShpTypeTokenID As String)      : toggles percent format on the data labels
' Public  SetSeriesDataLabelsLegendVisible(ByVal bDisplay As Boolean, _
'                                       ByVal sSeriesID As String, _
'                                       Optional ByVal sDShpTypeTokenID As String)      : shows or hides the label legend key
' Public  SetSeriesDataLabelsDataNameVisible(ByVal bDisplay As Boolean, _
'                                       ByVal sSeriesID As String, _
'                                       Optional ByVal sDShpTypeTokenID As String)      : shows or hides the label data name
' Public  SetSeriesDataLabelsValueVisible(ByVal bDisplay As Boolean, _
'                                       ByVal sSeriesID As String, _
'                                       Optional ByVal sDShpTypeTokenID As String)      : shows or hides the label value
' Public  SetSeriesDataLabelsPosition   (ByVal xlPosition As XlDataLabelPosition, _
'                                       ByVal sSeriesID As String, _
'                                       Optional ByVal sDShpTypeTokenID As String)      : sets the data labels position
' Private Function ComposeDataLabelCaption _
'                                       (ByVal sLblID As String, _
'                                        ByVal dblValue As Double, _
'                                        ByVal dblSeriesTotal As Double, _
'                                        ByVal sCategoryName As String) As String       : builds one data label's whole caption
' Public  RefreshSeriesDataLabelsCaption(ByVal sSeriesID As String, Optional ByVal _
'                                                           sDShpTypeTokenID As String) : re-renders a series' data labels
'
' === Data Series ===
' Public  SetSeriesFillVisible          (ByVal bDisplay As Boolean, _
'                                       ByVal sDTypeTokenID As String)                  : shows or hides a series fill
' Public  SetSeriesLineVisible          (ByVal bDisplay As Boolean, _
'                                       ByVal sDTypeTokenID As String)                  : shows or hides a series line
' Public  SetSeriesGapDepth             (ByVal dblGap As Double)                        : sets the series gap depth
' Public  SetSeriesGapWidth             (ByVal dblGap As Double)                        : sets the series gap width
' Public  SetSeriesOverlap              (ByVal dblOverlap As Double)                    : sets the series overlap
' Public  SetSeriesBubbleScale          (ByVal dblScale As Double)                      : sets the series bubble scale
' Private SetNewBubbleOutline           (ByVal mxSeries As mxDataSeries)                : the default outline of a new series' bubbles
' Private SeriesLiteralValue            (ByVal vValue As Variant, _
'                                       Optional ByVal bSquareRoot As Boolean, _
'                                       Optional ByVal bZeroIfNotDefined As Boolean) As String : a series literal, #N/A when not defined
'
' === Helpers ===
' Private ParentDataKey                 () As String                                    : Data-table key of Me.Parent
' Private GetText                       (ByVal sText As String) As String               : wrapper over MapsLocalizer.GetText
'--------------------------------------

Option Explicit

'----- Class properties variables
Private cpParent                        As Variant 'mxDataShape
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler
Private WithEvents cpChart              As Chart
Attribute cpChart.VB_VarHelpID = -1
Private cpShape                         As Shape
Private cpDataSeriesCollection          As mxDataSeriesCollection
Private cpDataSeriesLabels              As mxDataSeriesLabels

'----- Class constants
Private Const csPOINTIDCHAR1            As String = "S"
Private Const csPOINTIDCHAR2            As String = "P"
'-- the circles' layout (Me>LayoutBubbleChart)
Private Const cdblBUBBLE_FRAMESHRINK    As Double = 10      'what Excel takes off a frame's smaller side before sizing its bubbles
Private Const cdblBUBBLE_GAP            As Double = 4       'between two neighbour bubbles at the type's max
Private Const cdblBUBBLE_SIDEMARGIN     As Double = 10      'empty room left and right of the plot area, in the chart area
Private Const cdblBUBBLE_LOWERING       As Double = 7       'how far below the chart area's middle the plot area sits : more room above, for a label and a title
Private Const cdblBUBBLE_LINE_WEIGHT    As Double = 0.5     'a bubble's outline

Private Const cdblBAR_PLOTTOP           As Double = 8       'a bar chart's default plot area, in its default frame (Me>SetChartDefaultFormatting, >LayoutBarChart)
Private Const cdblBAR_PLOTLEFT          As Double = 10
Private Const cdblBAR_PLOTWIDTH         As Double = 120
Private Const cdblBAR_PLOTHEIGHT        As Double = 67

Private Const cdblPIE_PLOTSIZE          As Double = 36      'a pie's diameter : the largest bubble's at the default scale (35,5 pt)
Private Const cdblPIE_PLOTTOP           As Double = 24.5    'the plot area centred in the default frame, 140 x 85 (Me>SetChartDefaultFormatting)
Private Const cdblPIE_PLOTLEFT          As Double = 52
Private Const cdblPIE_LINE_WEIGHT       As Double = 0.5     'a slice's outline, as thin as a bubble's (cdblBUBBLE_LINE_WEIGHT)

Private Const cdblCHARTAREA_GAP         As Double = 6       'a frame less its chart area, each way, whatever the frame's size
Private Const cdblTITLE_GAP             As Double = 1       'between a chart's title and the top of what it names (Me>PlaceChartTitle)


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(mxParent As Variant) 'mxDataShape
    Set cpParent = mxParent
End Property

Public Property Get Parent() As Variant 'mxDataShape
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
' Chart
''''''''''''''
Public Property Set Chart(ByVal oCht As Chart)
    Set cpChart = oCht
End Property

Public Property Get Chart() As Chart
    Set Chart = cpChart
End Property

''''''''''''''
' Shape
''''''''''''''
Public Property Set Shape(ByVal oShp As Shape)
    Set cpShape = oShp
End Property

Public Property Get Shape() As Shape
    Set Shape = cpShape
End Property

''''''''''''''
' ShapeName
''''''''''''''
Public Property Let ShapeName(ByVal sName As String)
    cpShape.Name = sName
End Property

Public Property Get ShapeName() As String
    ShapeName = cpShape.Name
End Property

''''''''''''''
' DataSeriesCollection
''''''''''''''
Public Property Set DataSeriesCollection(ByVal mxDataSeriesCollection As mxDataSeriesCollection)
    Set cpDataSeriesCollection = mxDataSeriesCollection
End Property

Public Property Get DataSeriesCollection() As mxDataSeriesCollection
    Set DataSeriesCollection = cpDataSeriesCollection
End Property

''''''''''''''
' DataSeriesLabels
''''''''''''''
Public Property Set DataSeriesLabels(ByVal mxDataSeriesLabels As mxDataSeriesLabels)
    Set cpDataSeriesLabels = mxDataSeriesLabels
End Property

Public Property Get DataSeriesLabels() As mxDataSeriesLabels
    Set DataSeriesLabels = cpDataSeriesLabels
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------


'--------------------------
' Collection handlers
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Breaks every reference cycle the chart is part of, so that it dies with
'                   its DataShape. Class_Initialize wires DataSeriesCollection and
'                   DataSeriesLabels back to Me, and mxDataShapes wires Me back to the shape :
'                   left in place, these three cycles make the chart, its shape and the whole
'                   map graph immortal
'-- Prerequisites : none
'-- Invoked       : mxDataShapes>ReleaseDataShape
'-- Args          : none
'----------------------------------------------------------
Public Sub ReleaseChart()

    If Not cpDataSeriesCollection Is Nothing Then
        cpDataSeriesCollection.Clear 'empties the series sub-graph : nulling the reference alone left it orphaned but alive
        Set cpDataSeriesCollection.Parent = Nothing
        Set cpDataSeriesCollection.ParentMap = Nothing
    End If
    If Not cpDataSeriesLabels Is Nothing Then
        cpDataSeriesLabels.Clear
        Set cpDataSeriesLabels.Parent = Nothing
        Set cpDataSeriesLabels.ParentMap = Nothing
    End If

    Set cpDataSeriesCollection = Nothing
    Set cpDataSeriesLabels = Nothing

    Set cpParent = Nothing
    Set cpParentMap = Nothing
    Set cpMapIDsHandler = Nothing

    Set cpChart = Nothing
    Set cpShape = Nothing

End Sub

'----------------------------------------------------------
'-- Purpose       : Adds a chart shape
'-- Prerequisites : none
'-- Invoked       : mxDataShapes>DrawDataShapes
'-- Args          : XlChartType ; shape name ; target left/top/height/width
'-- Returns       : added shape as Shape
'----------------------------------------------------------
Public Function AddChartShape( _
    ByVal oDrawer As mxMapShapesDrawer, _
    ByVal exlChtType As XlChartType, _
    ByVal sShapeName As String, _
    ByVal sglShapeLeft As Single, _
    ByVal sglShapeTop As Single, _
    ByVal sglShapeWidth As Single, _
    ByVal sglShapeHeight As Single) As Shape

    On Error GoTo ErrH:
    
    Set Me.Shape = oDrawer.DrawMapShape( _
        peOBJ_DRAWER_SHPTYPE_CHART, exlChtType, sglShapeLeft, sglShapeTop, sglShapeWidth, sglShapeHeight)
    Me.Shape.Name = sShapeName
    Me.ShapeName = sShapeName
    Set Me.Chart = Me.Shape.Chart
    
    Set AddChartShape = Me.Shape

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.AddChartShape", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Modifies chart type
'-- Prerequisites : Me>Chart
'-- Invoked       : mmodCustomMenus>RCbCustomizedChangeChartType ;
'                   mmodCustomRibbon>RCbMyChartChangeTypeButtonOnAction ;
'                   mxDataShapes>DrawDataShapes, >ModifyDataShapes, >ModifyDataShapesChartType
'-- Args          : New Chart Type As XlChartType
'----------------------------------------------------------
Public Sub ModifyChartType(ByVal exlChtType As XlChartType)

    On Error GoTo ErrH:

    Me.Chart.ChartType = exlChtType

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.ModifyChartType", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : adds series to a new chart
'-- Prerequisites : mxMap>DataShapeTypes
'-- Invoked       : mxDataShapes>DrawDataShapes
'-- Args          : given mxDataShapeType
'----------------------------------------------------------
Public Sub AddSeriesToNewChart(ByRef mxDShpType As mxDataShapeType)

    On Error GoTo ErrH:

Dim oXlSeries       As Series
Dim cPtIDToTokenID  As Collection
Dim mxDT            As mxData
Dim mxDTkn          As mxDataShapeTypeToken
Dim vVal            As Variant
Dim sMxSeriesID     As String
Dim sXValues        As String, sYValues As String, sBubbleSize As String
Dim sPtName         As String
Dim sFmla           As String
Dim iIndex          As Long, n As Long
Const sQUOTE        As String = """"


    Set cPtIDToTokenID = New Collection
    n = 1

    With Me.ParentMap
    Set mxDT = .Data
    
    Dim eMxDShpType As peOBJ_MTYPES_DSHPTYPS
    eMxDShpType = .DataShapeTypes.GetDShapeTypeFromXlChartType(Me.Chart.ChartType)
    
    Select Case eMxDShpType
    
    Case peOBJ_MTYPES_DSHPTYP_PIECHART
        'initializes series index
        iIndex = 1 'N.B: pie charts have only one series
        'adds new series
        Me.Chart.SeriesCollection.NewSeries
        'sets XValues and YValues
        For Each mxDTkn In mxDShpType.Tokens
            If mxDTkn.IsUsedForCalculations Then
                sXValues = sXValues & IIf(sXValues = vbNullString, vbNullString, ",") & sQUOTE & mxDTkn.DataLabel & sQUOTE
                vVal = SeriesLiteralValue(mxDT(mxDTkn.TokenID, ParentDataKey))    '#N/A when not defined : nothing is drawn
                sYValues = sYValues & IIf(sYValues = vbNullString, vbNullString, ",") & vVal
        'Populates collection of PointID/TokenID pairs
                sPtName = csPOINTIDCHAR1 & iIndex & csPOINTIDCHAR2 & n
                cPtIDToTokenID.Add mxDTkn.TokenID, sPtName
                n = n + 1
            Else 'Only data container token
        'sets series name
                sMxSeriesID = Me.Parent.GroupID & Me.MapIDsHandler.IDsDefaultSeparator & ParentDataKey & mxDTkn.TokenID
            End If
        Next
        sXValues = "{" & sXValues & "}"
        sYValues = "{" & sYValues & "}"
        'sets series's formula according to series name, XValues and YValues
        sFmla = "=SERIES(" & sQUOTE & sMxSeriesID & sQUOTE & "," & sXValues & "," & sYValues & "," & iIndex & ")"
        Me.Chart.SeriesCollection(1).Formula = sFmla
        'adds series to DataChart.Series collection
        Set oXlSeries = Me.Chart.SeriesCollection(iIndex)
        Me.DataSeriesCollection.AddMxDataSeries Me.Chart, oXlSeries, sMxSeriesID, iIndex, cPtIDToTokenID
     
    Case peOBJ_MTYPES_DSHPTYP_BARCHART
        'initializes series index
        iIndex = 1
        For Each mxDTkn In mxDShpType.Tokens
            If mxDTkn.IsUsedForCalculations Then
        'adds new series
                Me.Chart.SeriesCollection.NewSeries
        'sets series' name
                sMxSeriesID = Me.Parent.GroupID & Me.MapIDsHandler.IDsDefaultSeparator & ParentDataKey & mxDTkn.TokenID
        'sets XValues and YValues
                vVal = SeriesLiteralValue(mxDT(mxDTkn.TokenID, ParentDataKey))    '#N/A when not defined : nothing is drawn
                sYValues = "{" & vVal & "}"
                sXValues = sQUOTE & ParentDataKey & sQUOTE
        'Populates collection of PointID/TokenID pairs
                sPtName = csPOINTIDCHAR1 & iIndex & csPOINTIDCHAR2 & 1
                cPtIDToTokenID.Add mxDTkn.TokenID, sPtName
        'sets series's formula
                sFmla = "=SERIES(" & sQUOTE & sMxSeriesID & sQUOTE & "," & sXValues & "," & sYValues & "," & iIndex & ")"
                Me.Chart.SeriesCollection(iIndex).Formula = sFmla
        'adds series to DataChart.Series collection
                Set oXlSeries = Me.Chart.SeriesCollection(iIndex)
                Me.DataSeriesCollection.AddMxDataSeries Me.Chart, oXlSeries, sMxSeriesID, iIndex, cPtIDToTokenID
        'increments series index
                iIndex = iIndex + 1
            End If
        Next
    
    Case peOBJ_MTYPES_DSHPTYP_CCLCHART
        Dim sMaxValueForType As String
        mxDShpType.CalcMaxValueForType
        sMaxValueForType = .Parent.MapsNumbersUtils.SetDecimalSeparatorToDot(mxDShpType.TokenMaxValue) 'N.B. : used to ensure every bubble in charts has size relative to max value
        'initializes series index
        iIndex = 1
        For Each mxDTkn In mxDShpType.Tokens
            If mxDShpType.Tokens.Item(mxDTkn.TokenID).IsUsedForCalculations Then
        'adds new series
                Me.Chart.SeriesCollection.NewSeries
        'sets series' name
                sMxSeriesID = Me.Parent.GroupID & Me.MapIDsHandler.IDsDefaultSeparator & ParentDataKey & mxDTkn.TokenID
        'sets XValues and YValues
                sXValues = "{" & iIndex & "}"
                vVal = mxDT(mxDTkn.TokenID, ParentDataKey)
                sYValues = "{" & SeriesLiteralValue(vVal, True) & "}"    '#N/A when not defined : no bubble drawn
        'sets bubble max value
                sBubbleSize = "{" & SeriesLiteralValue(vVal, False, True) & "," & sMaxValueForType & "}"
        'Populates collection of PointID/TokenID pairs
                sPtName = csPOINTIDCHAR1 & iIndex & csPOINTIDCHAR2 & 1
                cPtIDToTokenID.Add mxDTkn.TokenID, sPtName
        'sets series' formula
                sFmla = "=SERIES(" & sQUOTE & sMxSeriesID & sQUOTE & "," & sXValues & "," & sYValues & "," & iIndex & "," & sBubbleSize & ")"
                Me.Chart.SeriesCollection(iIndex).Formula = sFmla
        'adds series to DataChart.SeriesCollection, with its default outline
                Set oXlSeries = Me.Chart.SeriesCollection(iIndex)
                SetNewBubbleOutline Me.DataSeriesCollection.AddMxDataSeries(Me.Chart, oXlSeries, sMxSeriesID, iIndex, cPtIDToTokenID)
        'increments series index
                iIndex = iIndex + 1
            End If
        Next

    
    End Select
    
    End With
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.AddSeriesToNewChart", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : adds series to a modified chart
'-- Prerequisites : existing chart with series
'-- Invoked       : mxDataShapes>ModifyDataShapes, >ModifyDataShapesChartType
'-- Args          : sector ID ; TypeToken whose series to modify
'----------------------------------------------------------
Public Sub AddSeriesToModifiedChart(ByRef mxPassedDTkn As mxDataShapeTypeToken)

    On Error GoTo ErrH:

Dim oXlSeries       As Series
Dim cPtIDToTokenID  As Collection
Dim mxDT            As mxData
Dim mxDShpType      As mxDataShapeType
Dim vVal            As Variant
Dim sMxSeriesID     As String
Dim sXValues        As String, sYValues As String, sBubbleSize As String
Dim sFmla           As String, sOldFmla As String
Dim sPtName         As String
Dim iIndex          As Long, n As Long
Const sQUOTE        As String = """"


    Set cPtIDToTokenID = New Collection
    Set mxDT = Me.ParentMap.Data
    Set mxDShpType = mxPassedDTkn.Parent

    Select Case Me.ParentMap.DataShapeTypes.GetDShapeTypeFromXlChartType(mxPassedDTkn.ShapeType)
    
    '-- Just modifies series formula (unless procedure is called from DataShapes>ModifyDataShapesChartType)
    Case peOBJ_MTYPES_DSHPTYP_PIECHART
        Dim mxDTkn As mxDataShapeTypeToken
        n = 1
        'Set series index
        iIndex = 1
        'sets series' name
        sMxSeriesID = Me.Parent.GroupID & Me.MapIDsHandler.IDsDefaultSeparator & ParentDataKey & mxPassedDTkn.TokenID
        'sets XValues and YValues
        For Each mxDTkn In mxDShpType.Tokens
            If mxDTkn.IsUsedForCalculations Then
                sXValues = sXValues & IIf(sXValues = vbNullString, vbNullString, ",") & sQUOTE & mxDTkn.DataLabel & sQUOTE
                vVal = SeriesLiteralValue(mxDT(mxDTkn.TokenID, ParentDataKey))    '#N/A when not defined : nothing is drawn
                sYValues = sYValues & IIf(sYValues = vbNullString, vbNullString, ",") & vVal
                'Populates collection of PointID/TokenID pairs
                sPtName = csPOINTIDCHAR1 & iIndex & csPOINTIDCHAR2 & n
                cPtIDToTokenID.Add mxDTkn.TokenID, sPtName
                n = n + 1
            End If
        Next
        sYValues = "{" & sYValues & "}"
        sXValues = "{" & sXValues & "}"
        'sets series's formula according to series' name, XValues and YValues
        sFmla = "=SERIES(" & sQUOTE & sMxSeriesID & sQUOTE & "," & sXValues & "," & sYValues & "," & iIndex & ")"
        If Me.Chart.SeriesCollection.Count = 0 Then Me.Chart.SeriesCollection.NewSeries
        Set oXlSeries = Me.Chart.SeriesCollection(iIndex)
        oXlSeries.Values = sYValues
        sOldFmla = oXlSeries.Formula
        oXlSeries.Formula = WorksheetFunction.Substitute(oXlSeries.Formula, sOldFmla, sFmla)
        Me.DataSeriesCollection.AddMxDataSeries Me.Chart, oXlSeries, sMxSeriesID, iIndex, cPtIDToTokenID
                     
    
    '-- Adds new series to chart
    Case peOBJ_MTYPES_DSHPTYP_BARCHART
        'adds new series to chart
        Me.Chart.SeriesCollection.NewSeries
        'Set series index and oXlSeries
        iIndex = Me.Chart.FullSeriesCollection.Count
        Set oXlSeries = Me.Chart.SeriesCollection(iIndex)
        'sets series' name
        sMxSeriesID = Me.Parent.GroupID & Me.MapIDsHandler.IDsDefaultSeparator & ParentDataKey & mxPassedDTkn.TokenID
        'sets XValues and YValues
        vVal = SeriesLiteralValue(mxDT(mxPassedDTkn.TokenID, ParentDataKey))    '#N/A when not defined : nothing is drawn
        sYValues = "{" & vVal & "}": oXlSeries.Values = sYValues
        sXValues = sQUOTE & ParentDataKey & sQUOTE
        'Populates collection of PointID/TokenID pairs
        sPtName = csPOINTIDCHAR1 & iIndex & csPOINTIDCHAR2 & 1
        cPtIDToTokenID.Add mxPassedDTkn.TokenID, sPtName
        'sets series's formula
        sFmla = "=SERIES(" & sQUOTE & sMxSeriesID & sQUOTE & "," & sXValues & "," & sYValues & "," & iIndex & ")"
        sOldFmla = oXlSeries.Formula
        oXlSeries.Formula = WorksheetFunction.Substitute(oXlSeries.Formula, sOldFmla, sFmla)
        'adds series to DataChart.Series collection
        Me.DataSeriesCollection.AddMxDataSeries Me.Chart, oXlSeries, sMxSeriesID, iIndex, cPtIDToTokenID
    
    '-- Adds new series to chart
    Case peOBJ_MTYPES_DSHPTYP_CCLCHART
        Dim sMaxValueForType As String
        Dim eChrtType As XlChartType: eChrtType = Me.Chart.ChartType
        mxDShpType.CalcMaxValueForType
        sMaxValueForType = Me.ParentMap.Parent.MapsNumbersUtils.SetDecimalSeparatorToDot(mxDShpType.TokenMaxValue)
        'adds new series to chart
        Me.Chart.SeriesCollection.NewSeries
        'Set series index
        iIndex = Me.Chart.FullSeriesCollection.Count
        Set oXlSeries = Me.Chart.SeriesCollection(iIndex)
        'sets series' name
        sMxSeriesID = Me.Parent.GroupID & Me.MapIDsHandler.IDsDefaultSeparator & ParentDataKey & mxPassedDTkn.TokenID
        'sets XValues and YValues
        sXValues = "{" & iIndex & "}"
        vVal = mxDT(mxPassedDTkn.TokenID, ParentDataKey)
        sYValues = "{" & SeriesLiteralValue(vVal, True) & "}"    '#N/A when not defined : no bubble drawn
        oXlSeries.Values = sYValues
        Me.Chart.ChartType = eChrtType 'work-around when switching from bubble3D to bubble
        'sets bubble max value
        sBubbleSize = "{" & SeriesLiteralValue(vVal, False, True) & "," & sMaxValueForType & "}"
        'Populates collection of PointID/TokenID pairs
        sPtName = csPOINTIDCHAR1 & iIndex & csPOINTIDCHAR2 & 1
        cPtIDToTokenID.Add mxPassedDTkn.TokenID, sPtName
        'sets series' formula
        sFmla = "=SERIES(" & sQUOTE & sMxSeriesID & sQUOTE & "," & sXValues & "," & sYValues & "," & iIndex & "," & sBubbleSize & ")"
        sOldFmla = oXlSeries.Formula
        oXlSeries.Formula = WorksheetFunction.Substitute(oXlSeries.Formula, sOldFmla, sFmla)
        'adds series to DataChart.Series collection, with its default outline
        SetNewBubbleOutline Me.DataSeriesCollection.AddMxDataSeries(Me.Chart, oXlSeries, sMxSeriesID, iIndex, cPtIDToTokenID)
        
    End Select
        
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.AddSeriesToModifiedChart", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Removes series from chart and linked collections
'-- Prerequisites : Me>Parent>BuiltInShapeObj, >Chart, >DataSeriesCollection
'-- Invoked       : mxDataShapes>ModifyDataShapes
'-- Args          : token whose series to delete
'----------------------------------------------------------
Public Sub DeleteSeriesFromChart(ByVal sTokenID As String)
    
    On Error GoTo ErrH:
 
Dim mxSeries        As mxDataSeries
Dim mxTargetSeries  As mxDataSeries
Dim iDeletedIndex   As Long

    Me.Parent.Visible = True        'through the model : its visibility cache follows (mxMapShape>Visible)

    '-- The DataSeriesCollection is keyed by the series InstanceUID (GroupID + sep + SectorParentedID +
    '   tokenID), not by the bare token : the token is resolved to its series
    For Each mxSeries In Me.DataSeriesCollection
        If Me.MapIDsHandler.HasIDDataShapeTypeTokenID(mxSeries.InstanceUID, sTokenID) Then
            Set mxTargetSeries = mxSeries
            Exit For
        End If
    Next

    If mxTargetSeries Is Nothing Then _
        Err.Raise peERR_ERRHDL_CODENBR_SERIESNOTFOUND, "mxDataChart.DeleteSeriesFromChart", _
                  "No series found for token '" & sTokenID & "'"

    '-- Deletes through the live Excel Series reference, not a stored index : Excel reindexes on each delete
    iDeletedIndex = mxTargetSeries.SeriesCollectionIndex
    mxTargetSeries.BuiltInObject.Delete
    Me.DataSeriesCollection.RemoveMxDataSeries mxTargetSeries.InstanceUID
    
    '-- Excel shifts every series after the deleted one down by 1 : keep the
    '   stored SeriesCollectionIndex in sync so later index-based access
    '   (ComputeGraduatedInputs, ModifySeriesFormula, ...) stays valid.
    For Each mxSeries In Me.DataSeriesCollection
        If mxSeries.SeriesCollectionIndex > iDeletedIndex Then
            mxSeries.SeriesCollectionIndex = mxSeries.SeriesCollectionIndex - 1
        End If
    Next
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.DeleteSeriesFromChart", Err.Description, Erl

End Sub


'----------------------------------------------------------
'-- Purpose       : Modifies chart series formula
'-- Prerequisites : ParentMap>Data, >DataShapeTypes
'-- Invoked       : mxDataShapes>DrawDataShapes, >ModifyDataShapes, >ModifyDataShapesChartType ;
'                   mxMap>ApplyDataToMap ; mxSectorsGroups>RecalculateGroupValuesOfType
'-- Args          : sector ID, series ID
'----------------------------------------------------------
Public Sub ModifySeriesFormula(ByVal sSeriesID As String)
    
    On Error GoTo ErrH:

Dim mxDT            As mxData
Dim mxDShpType      As mxDataShapeType
Dim mxDTkn          As mxDataShapeTypeToken
Dim vVal            As Variant
Dim sDataLabel      As String
Dim sMxSeriesID     As String, sTokenID As String
Dim sXValues        As String, sYValues As String, sBubbleSize As String
Dim sFmla           As String
Dim iIndex          As Long
Const sQUOTE        As String = """"

    Set mxDT = Me.ParentMap.Data
    sTokenID = Me.MapIDsHandler.GetDataShapeTypeTokenID(sSeriesID)
    With Me.ParentMap.DataShapeTypes
        Set mxDShpType = .Item(.DataShapeTypeTokenTypeIDs(sTokenID))
    End With

    Select Case Me.ParentMap.DataShapeTypes.GetDShapeTypeFromXlChartType(Me.Chart.ChartType)
    
    Case peOBJ_MTYPES_DSHPTYP_PIECHART
        'initializes series index
        iIndex = 1
        'sets XValues and YValues
        For Each mxDTkn In mxDShpType.Tokens
            If mxDTkn.IsUsedForCalculations Then
                sDataLabel = mxDTkn.DataLabel
                sXValues = sXValues & IIf(sXValues = vbNullString, vbNullString, ",") & sQUOTE & sDataLabel & sQUOTE
                vVal = SeriesLiteralValue(mxDT(mxDTkn.TokenID, ParentDataKey))    '#N/A when not defined : nothing is drawn
                sYValues = sYValues & IIf(sYValues = vbNullString, vbNullString, ",") & vVal
            Else 'Only data container token
        'sets series name
                sMxSeriesID = sQUOTE & Me.Parent.GroupID & Me.MapIDsHandler.IDsDefaultSeparator & ParentDataKey & mxDTkn.TokenID & sQUOTE
            End If
        Next
        sXValues = "{" & sXValues & "}"
        sYValues = "{" & sYValues & "}"
        'sets series's formula according to series' name, XValues and YValues
        sFmla = "=SERIES(" & sMxSeriesID & "," & sXValues & "," & sYValues & "," & iIndex & ")"
        Me.Chart.SeriesCollection(1).Formula = sFmla
     
    
    Case peOBJ_MTYPES_DSHPTYP_BARCHART
        'Set series index
        iIndex = Me.DataSeriesCollection(sSeriesID).SeriesCollectionIndex
        'sets series' name
        sDataLabel = sSeriesID
        sMxSeriesID = sQUOTE & sDataLabel & sQUOTE
        'sets XValues and YValues
        vVal = SeriesLiteralValue(mxDT(sTokenID, ParentDataKey))    '#N/A when not defined : nothing is drawn
        sYValues = "{" & vVal & "}"
        sXValues = sQUOTE & ParentDataKey & sQUOTE
        'sets series's formula
        sFmla = "=SERIES(" & sMxSeriesID & "," & sXValues & "," & sYValues & "," & iIndex & ")"
        Me.Chart.SeriesCollection(iIndex).Formula = sFmla
    
    
    Case peOBJ_MTYPES_DSHPTYP_CCLCHART
        Dim sMaxValueForType As String
        mxDShpType.CalcMaxValueForType
        sMaxValueForType = Me.ParentMap.Parent.MapsNumbersUtils.SetDecimalSeparatorToDot(mxDShpType.TokenMaxValue) 'N.B. : used to ensure every bubble in charts has size relative to max value
        'Set series index
        iIndex = Me.DataSeriesCollection(sSeriesID).SeriesCollectionIndex
        'sets series' name
        sDataLabel = sSeriesID
        sMxSeriesID = sQUOTE & sDataLabel & sQUOTE
        'sets XValues and YValues
        sXValues = "{" & iIndex & "}"
        vVal = mxDT(sTokenID, ParentDataKey)
        sYValues = "{" & SeriesLiteralValue(vVal, True) & "}"    '#N/A when not defined : no bubble drawn
        'sets bubble size
        sBubbleSize = "{" & SeriesLiteralValue(vVal, False, True) & "," & sMaxValueForType & "}"
        'sets series' formula
        sFmla = "=SERIES(" & sMxSeriesID & "," & sXValues & "," & sYValues & "," & iIndex & "," & sBubbleSize & ")"
        Me.Chart.SeriesCollection(iIndex).Formula = sFmla
    
    End Select
        
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.ModifySeriesFormula", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets default chart features
'-- Prerequisites : chart with series
'-- Invoked       : mxDataShapes>DrawDataShapes, >ModifyDataShapes, >ModifyDataShapesChartType
'-- N.B           : the axis scale lives in Me>ApplyCommonScale, which the data refresh calls alone. The
'                   plot area takes its size first, its position after : a position that does not fit the
'                   current size is ignored, without error. The outline weight comes after the
'                   VaryByCategories toggle, which resets it
'----------------------------------------------------------
Public Sub SetChartDefaultFormatting()

    On Error GoTo ErrH:

Dim eDShpType As peOBJ_MTYPES_DSHPTYPS
eDShpType = Me.ParentMap.DataShapeTypes.GetDShapeTypeFromXlChartType(Me.Chart.ChartType)

'---- chart shape fill
    Me.SetChartShapeFillVisible False

'---- chart shape line
    Me.SetChartShapeLineVisible False

'---- chart title
    Me.SetChartTitleVisible False

'---- chart legend
    Me.SetChartShapeLegendVisible False

'---- plot area : set for the default frame (mxDataShapesFormatter) - a chart that changes type is put back to
'     it first (mxDataShapes>ModifyDataShapesChartType) ; a circle chart then takes its own width (Me>LayoutBubbleChart)
    With Me.Chart.PlotArea
    '-- fill
    .Format.Fill.Visible = msoFalse

    '-- line
    .Format.Line.Visible = msoFalse

    '-- Top / Left / Height / Width ; a circle chart's : Me>LayoutBubbleChart, from Me>ApplyCommonScale below
    Select Case eDShpType
        Case peOBJ_MTYPES_DSHPTYP_BARCHART
            .top = cdblBAR_PLOTTOP
            .Height = cdblBAR_PLOTHEIGHT
            .Width = cdblBAR_PLOTWIDTH
            .Left = cdblBAR_PLOTLEFT
        Case peOBJ_MTYPES_DSHPTYP_PIECHART
            '-- the size first : a position that does not fit the current size is not taken (N.B. above)
            .Width = cdblPIE_PLOTSIZE
            .Height = cdblPIE_PLOTSIZE
            .top = cdblPIE_PLOTTOP
            .Left = cdblPIE_PLOTLEFT
    End Select

    End With

'---- Bubble scale : before the common scale, which lays a circle chart out from it (Me>LayoutBubbleChart)
    If eDShpType = peOBJ_MTYPES_DSHPTYP_CCLCHART Then _
        Me.SetSeriesBubbleScale Me.ParentMap.DataShapes.DataShapesFormatter.DEFAULTBUBBLESCALE

'---- Axis : the scale every chart of the type shares (Me>ApplyCommonScale) ; a circle chart's layout
    Me.ApplyCommonScale

'---- GridLines
    Select Case eDShpType

    Case peOBJ_MTYPES_DSHPTYP_BARCHART, peOBJ_MTYPES_DSHPTYP_CCLCHART
        Me.SetXandYGridLinesVisible False

    End Select

'---- Other attributes
    Select Case eDShpType

    Case peOBJ_MTYPES_DSHPTYP_BARCHART
        '-- where the form's Width and Gap controls start (mxDataShapesFormatter>DEFAULTBARWIDTH, >DEFAULTBARGAP)
        With Me.ParentMap.DataShapes.DataShapesFormatter
            Me.SetSeriesGapWidth .BarGapWidthFromControl(.DEFAULTBARWIDTH)
            Me.SetSeriesOverlap .BarOverlapFromControl(.DEFAULTBARGAP)
        End With

    Case peOBJ_MTYPES_DSHPTYP_PIECHART
        Me.Chart.ChartGroups(1).VaryByCategories = False
        Me.Chart.ChartGroups(1).VaryByCategories = True
        '-- after the toggle, which resets it (N.B. above) ; set on the series, every slice takes it
        Me.Chart.SeriesCollection(1).Format.Line.Weight = cdblPIE_LINE_WEIGHT

    End Select

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetChartDefaultFormatting", Err.Description, Erl

End Sub


'----------------------------------------------------------
'-- Purpose       : Sets the axis scale every chart of the data shape type shares, from the type's maximum
'                   value : bars get a top margin, a circle chart is laid out from it
'                   (Me>LayoutBubbleChart). The title is placed again over what it names
'                   (Me>PlaceChartTitle)
'-- Prerequisites : the chart holds its series ; Map>Data is up to date
'-- Invoked       : Me>SetChartDefaultFormatting ; mxDataShapes>ModifyDataShapesChartType ;
'                   mxMap>ApplyDataToMap ; mxSectorsGroups>RecalculateGroupValuesOfType
'-- Args          : none
'-- N.B           : apart from Me>SetChartDefaultFormatting, so that new data can rescale a chart without
'                   resetting its formatting. The type's max is recomputed here
'----------------------------------------------------------
Public Sub ApplyCommonScale()

    On Error GoTo ErrH:

    Dim eDShpType As peOBJ_MTYPES_DSHPTYPS
    eDShpType = Me.ParentMap.DataShapeTypes.GetDShapeTypeFromXlChartType(Me.Chart.ChartType)
    
    Select Case eDShpType

    Case peOBJ_MTYPES_DSHPTYP_BARCHART
        Dim sDShpTypeTokenID As String, sDataType As String
        sDShpTypeTokenID = Me.MapIDsHandler.GetDataShapeTypeTokenID(Me.Parent.InstanceUID)
        sDataType = Me.ParentMap.DataShapeTypes.DataShapeTypeTokenTypeIDs(sDShpTypeTokenID)
        With Me.ParentMap.DataShapeTypes(sDataType)
            .CalcMaxValueForType
            .CalcMinValueForType
            Me.SetYAxisMinScale False, 0
            Me.SetYAxisMaxScale False, .TokenMaxValue * 1.25 'N.B: constant ; extra top margin so the tallest bar and its data label clear the plot area top
        End With
        Me.SetXandYAxisVisible False
    
    Case peOBJ_MTYPES_DSHPTYP_CCLCHART
        Dim sCclTokenID As String, sCclDataType As String
        sCclTokenID = Me.MapIDsHandler.GetDataShapeTypeTokenID(Me.Parent.InstanceUID)
        sCclDataType = Me.ParentMap.DataShapeTypes.DataShapeTypeTokenTypeIDs(sCclTokenID)
        With Me.ParentMap.DataShapeTypes(sCclDataType)
            .CalcMaxValueForType
            Me.LayoutBubbleChart .TokenMaxValue
        End With

    End Select

'---- The title, over what it names : a bar's height follows the data (a circle chart's : Me>LayoutBubbleChart)
    If eDShpType <> peOBJ_MTYPES_DSHPTYP_CCLCHART Then
        If Me.Chart.HasTitle Then PlaceChartTitle
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.ApplyCommonScale", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Lays a circle chart out from its bubbles count and its current BubbleScale : the frame's
'                   width, the plot area and both axes - then its title over the bubbles
'-- Prerequisites : Me>Chart is a bubble chart holding its series (one per bubble), its BubbleScale set
'-- Invoked       : Me>ApplyCommonScale ; mxDataShapesFormatter>SetDChartSeriesBubbleScale, >SetDShapesSize
'-- Args          : dblTypeMax - the type's max value (mxDataShapeType>CalcMaxValueForType), the size every
'                                chart's bubbles are scaled against (the sizes {v, max}, Me>AddSeriesToNewChart)
'-- N.B           : Excel sizes the bubbles on the frame, never on the plot area : the type's max is drawn
'                   d0 = (smaller side - 10) x 3s / (10 + 3s) wide, s = BubbleScale / 100. The frame is
'                   never narrower than high, so that d0 depends on its height and on BubbleScale only
'-- N.B           : Excel truncates the plot area's inside size to whole points and clips what leaves it,
'                   the bubbles' outline included : the size is asked in whole points, by excess, and what
'                   Excel kept is read back
'-- N.B           : the X axis puts series i at the same place in every chart of the type ; the Y axis
'                   puts every bubble's bottom half an outline above the plot's bottom. The frame changes
'                   width : the caller puts the chart back on its anchor (mxDataShape>SetPosition, or the
'                   drawing's own placing)
'----------------------------------------------------------
Public Sub LayoutBubbleChart(ByVal dblTypeMax As Double)

    On Error GoTo ErrH:

Dim lBubbles        As Long
Dim dblScale        As Double
Dim dblFrameHeight  As Double
Dim dblFrameWidth   As Double
Dim dblD0           As Double
Dim dblPlotWidth    As Double
Dim dblPlotHeight   As Double
Dim dblUnit         As Double       'points per unit of the Y axis
Dim dblMargin       As Double       'between a bubble's bottom and the plot's bottom
Dim dblYMin         As Double

    lBubbles = Me.Chart.SeriesCollection.Count
    If lBubbles = 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxDataChart.LayoutBubbleChart", _
                  "No series in the circle chart " & Me.ShapeName
    If dblTypeMax <= 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxDataChart.LayoutBubbleChart", _
                  "No positive max for the type of " & Me.ShapeName & " : " & dblTypeMax

'---- The largest bubble, from the frame's height and the bubble scale ; the plot's size for n of them, in whole
'     points by excess (-Int(-x) : the smallest whole number not below x) - Excel truncates what it is given
    dblScale = Me.Chart.ChartGroups(1).BubbleScale / 100
    dblFrameHeight = Me.Shape.Height
    dblD0 = (dblFrameHeight - cdblBUBBLE_FRAMESHRINK) * 3 * dblScale / (10 + 3 * dblScale)
    dblPlotWidth = -Int(-(lBubbles * (dblD0 + cdblBUBBLE_GAP)))
    dblPlotHeight = -Int(-(dblD0 + cdblBUBBLE_LINE_WEIGHT))

'---- The frame : the width for n bubbles and the side margins, never below its height (the height stays the smaller side)
    dblFrameWidth = dblPlotWidth + cdblCHARTAREA_GAP + 2 * cdblBUBBLE_SIDEMARGIN
    If dblFrameWidth < dblFrameHeight Then dblFrameWidth = dblFrameHeight
    Me.Parent.Width = dblFrameWidth

'---- The axes hidden first : shown, they take room, and the plot area is not given the size asked ; X
'     from 0,5 to n + 0,5
    Me.SetXandYAxisVisible False
    Me.SetXAxisMinScale False, 0.5
    Me.SetXAxisMaxScale False, lBubbles + 0.5

'---- The plot area : sized from the chart area's corner (elsewhere Excel may keep a smaller size), what
'     Excel kept read back, then centred across and lowered
    With Me.Chart.PlotArea
        .InsideLeft = 0
        .InsideTop = 0
        .InsideWidth = dblPlotWidth
        .InsideHeight = dblPlotHeight
        dblPlotWidth = .InsideWidth
        dblPlotHeight = .InsideHeight
        .InsideLeft = (dblFrameWidth - cdblCHARTAREA_GAP - dblPlotWidth) / 2
        .InsideTop = (dblFrameHeight - cdblCHARTAREA_GAP - dblPlotHeight) / 2 + cdblBUBBLE_LOWERING
    End With

'---- The Y axis on the height kept : every bubble's bottom half an outline above the plot's bottom
    dblUnit = dblD0 / (2 * Sqr(dblTypeMax))
    dblMargin = cdblBUBBLE_LINE_WEIGHT / 2
    dblYMin = -dblMargin / dblUnit
    Me.SetYAxisMinScale False, dblYMin
    Me.SetYAxisMaxScale False, dblYMin + dblPlotHeight / dblUnit

'---- The title, over the bubbles
    If Me.Chart.HasTitle Then PlaceChartTitle

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.LayoutBubbleChart", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Lays a bar chart out at a height scale : its plot area's height, and its frame's, which
'                   keeps the default room around the plot ; then its title over the bars
'-- Prerequisites : Me>Chart is a bar chart
'-- Invoked       : mxDataShapesFormatter>SetDChartBarsHeightScale
'-- Args          : dblHeightScale - 1 = the default layout (Me>SetChartDefaultFormatting)
'-- N.B           : the plot area is sized, not left to follow the frame, which would stretch it more than
'                   asked. The frame changes height : the caller puts the chart back on its anchor
'----------------------------------------------------------
Public Sub LayoutBarChart(ByVal dblHeightScale As Double)

    On Error GoTo ErrH:

Dim dblPlotHeight   As Double

    If dblHeightScale <= 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxDataChart.LayoutBarChart", _
                  "No positive height scale for " & Me.ShapeName & " : " & dblHeightScale

'---- The frame first, so that the plot area has room to grow ; then the plot area, from the default top
    dblPlotHeight = cdblBAR_PLOTHEIGHT * dblHeightScale
    Me.Parent.Height = Me.ParentMap.DataShapes.DataShapesFormatter.DEFAULTFRAMEHEIGHT _
                       - cdblBAR_PLOTHEIGHT + dblPlotHeight
    With Me.Chart.PlotArea
        .top = cdblBAR_PLOTTOP
        .Height = dblPlotHeight
    End With

'---- The title, over the bars
    If Me.Chart.HasTitle Then PlaceChartTitle

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.LayoutBarChart", Err.Description, Erl

End Sub


'----------------------------------------------------------
'-- Purpose       : The point of the chart that a centred chart puts on its anchor, relative to the chart
'                   shape's top-left corner : the bubbles' centre for circles, the bars' foot for bars
'                   (horizontally the middle of the bars), the plot area's centre otherwise (pies)
'-- Prerequisites : Me>Chart is set, its series and its common scale applied (Me>ApplyCommonScale)
'-- Invoked       : mxDataShape>SetPosition ; mxDataShapes>CaptureCarriedChart, >DrawDataShapes,
'                   >ModifyDataShapesChartType ; mxDataShapesFormatter>SetDChartBarsHeightScale
'-- Args          : dblDX - [out] horizontal offset from the shape's left
'                   dblDY - [out] vertical offset from the shape's top
'-- N.B           : a bubble group is not at the plot's centre : its place depends on the values drawn,
'                   and is read on the bubbles (Me>GetPointsBox). So is the bars' foot, which in 3D is
'                   above the plot's bottom ; with no bar drawn, the base line on the axis
'----------------------------------------------------------
Public Sub GetAnchorOffset(ByRef dblDX As Double, ByRef dblDY As Double)

    On Error GoTo ErrH:

Dim dblLeft     As Double, dblTop As Double, dblRight As Double, dblBottom As Double
Dim dblMin      As Double, dblMax As Double, dblBase As Double
Dim dblInsetX   As Double, dblInsetY As Double

'---- By default the plot area's centre (pies)
    With Me.Chart.PlotArea
        dblDX = .InsideLeft + .InsideWidth / 2
        dblDY = .InsideTop + .InsideHeight / 2
    End With

    Select Case Me.ParentMap.DataShapeTypes.GetDShapeTypeFromXlChartType(Me.Chart.ChartType)

    '-- circles : the centre of the box of the bubbles actually drawn, already relative to the shape ;
    '   none measurable, the plot's centre stays
        Case peOBJ_MTYPES_DSHPTYP_CCLCHART
            If GetPointsBox(dblLeft, dblTop, dblRight, dblBottom) Then
                dblDX = (dblLeft + dblRight) / 2
                dblDY = (dblTop + dblBottom) / 2
                Exit Sub
            End If

    '-- bars (vertical columns : the only bar types supported, mxMapsChartTypes) : the foot of the bars actually
    '   drawn, in the middle of them, already relative to the shape ; none measurable, the base line, i.e. the
    '   value 0 on the common scale - the plot's bottom when the scale starts at 0 (Me>ApplyCommonScale)
        Case peOBJ_MTYPES_DSHPTYP_BARCHART
            If GetPointsBox(dblLeft, dblTop, dblRight, dblBottom) Then
                dblDX = (dblLeft + dblRight) / 2
                dblDY = dblBottom
                Exit Sub
            End If
            With Me.Chart.Axes(xlValue)
                dblMin = .MinimumScale
                dblMax = .MaximumScale
            End With
            If dblMax > dblMin Then
                dblBase = 0
                If dblBase < dblMin Then dblBase = dblMin
                If dblBase > dblMax Then dblBase = dblMax
                With Me.Chart.PlotArea
                    dblDY = .InsideTop + .InsideHeight * (dblMax - dblBase) / (dblMax - dblMin)
                End With
            End If

    End Select

'---- From the chart area's corner to the shape's
    GetChartAreaInset dblInsetX, dblInsetY
    dblDX = dblDX + dblInsetX
    dblDY = dblDY + dblInsetY

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.GetAnchorOffset", Err.Description, Erl

End Sub


'----------------------------------------------------------
'-- Purpose       : The box of the points actually drawn - bubbles or bars - relative to the chart shape's
'                   top-left corner
'-- Prerequisites : Me>Chart is a circle or bar chart, one point per series, its series and its common scale
'                   applied (Me>ApplyCommonScale)
'-- Invoked       : Me>GetAnchorOffset ; mxDataShape>SetPosition
'-- Args          : dblLeft   - [out] the box's left side
'                   dblTop    - [out] the box's top side
'                   dblRight  - [out] the box's right side
'                   dblBottom - [out] the box's bottom side
'-- Returns       : False if no point can be measured : a #N/A value draws nothing and has no geometry
'-- N.B           : Point.Left / Top / Width / Height : Excel 2013 and later. A 3D bar's box takes in its
'                   top and side faces ; its bottom is the bars' foot
'----------------------------------------------------------
Public Function GetPointsBox( _
    ByRef dblLeft As Double, _
    ByRef dblTop As Double, _
    ByRef dblRight As Double, _
    ByRef dblBottom As Double) As Boolean

    On Error GoTo ErrH:

Dim oSrs        As Series
Dim oPt         As Point
Dim vValues     As Variant
Dim dblInsetX   As Double, dblInsetY As Double

'---- The box, relative to the chart area
    dblLeft = 1E+308: dblTop = 1E+308: dblRight = -1E+308: dblBottom = -1E+308
    For Each oSrs In Me.Chart.SeriesCollection
        vValues = oSrs.Values
        If Not IsError(vValues(LBound(vValues))) Then
            Set oPt = oSrs.Points(1)
            If oPt.Width > 0 Then
                If oPt.Left < dblLeft Then dblLeft = oPt.Left
                If oPt.top < dblTop Then dblTop = oPt.top
                If oPt.Left + oPt.Width > dblRight Then dblRight = oPt.Left + oPt.Width
                If oPt.top + oPt.Height > dblBottom Then dblBottom = oPt.top + oPt.Height
                GetPointsBox = True
            End If
        End If
    Next oSrs
    If Not GetPointsBox Then Exit Function

'---- From the chart area's corner to the shape's
    GetChartAreaInset dblInsetX, dblInsetY
    dblLeft = dblLeft + dblInsetX
    dblTop = dblTop + dblInsetY
    dblRight = dblRight + dblInsetX
    dblBottom = dblBottom + dblInsetY

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.GetPointsBox", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The distance from the chart shape's top-left corner to its chart area's : what turns
'                   Point.Left / Top and PlotArea.Inside*, relative to the chart area, into positions in the shape
'-- Prerequisites : Me>Chart is set
'-- Invoked       : Me>GetAnchorOffset, >GetPointsBox
'-- Args          : dblInsetX - [out] horizontal distance
'                   dblInsetY - [out] vertical distance
'-- N.B           : the chart area is smaller than its shape by the same gap each way, whatever the
'                   shape's size, and is not centred in it : 5/8 of the gap lie on the left and on the
'                   top. Me.Chart.Parent is the ChartObject, i.e. the shape's box
'----------------------------------------------------------
Private Sub GetChartAreaInset(ByRef dblInsetX As Double, ByRef dblInsetY As Double)

    On Error GoTo ErrH:

    With Me.Chart
        dblInsetX = (.Parent.Width - .ChartArea.Width) * 5 / 8
        dblInsetY = (.Parent.Height - .ChartArea.Height) * 5 / 8
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.GetChartAreaInset", Err.Description, Erl

End Sub

'--------------------------
' ChartShape
'--------------------------

'----------------------------------------------------------
'-- Purpose       : sets chart shape line visible
'-- Prerequisites : Me.Shape
'-- Invoked       : Me>SetChartDefaultFormatting
'-- Args          : displayed flag
'----------------------------------------------------------
Public Sub SetChartShapeLineVisible(ByVal bDisplayed As Boolean)

    On Error GoTo ErrH:
    
    If bDisplayed Then
        Me.Shape.Line.Visible = msoTrue
    Else
        Me.Shape.Line.Visible = msoFalse
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetChartShapeLineVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : sets chart shape fill visible
'-- Prerequisites : Me>Shape
'-- Invoked       : Me>SetChartDefaultFormatting
'-- Args          : displayed flag
'----------------------------------------------------------
Public Sub SetChartShapeFillVisible(ByVal bDisplayed As Boolean)

    On Error GoTo ErrH:
    
    If bDisplayed Then
        Me.Shape.Fill.Visible = msoTrue
    Else
        Me.Shape.Fill.Visible = msoFalse
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetChartShapeFillVisible", Err.Description, Erl

End Sub


'--------------------------
' Axis
'--------------------------

'----------------------------------------------------------
'-- Purpose       : sets chart X axis visible
'-- Prerequisites : Me>Chart
'-- Invoked       : Me>SetXandYAxisVisible
'-- Args          : displayed flag
'----------------------------------------------------------
Public Sub SetXAxisVisible(ByVal bDisplayed As Boolean)

    On Error GoTo ErrH:
    
    If bDisplayed Then
        Chart.SetElement msoElementPrimaryCategoryAxisShow
    Else
        Chart.SetElement msoElementPrimaryCategoryAxisNone
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetXAxisVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : sets chart Y axis visible
'-- Prerequisites : Me>Chart
'-- Invoked       : Me>SetXandYAxisVisible
'-- Args          : displayed flag
'----------------------------------------------------------
Public Sub SetYAxisVisible(ByVal bDisplayed As Boolean)

    On Error GoTo ErrH:
    
    If bDisplayed Then
        Chart.SetElement msoElementPrimaryValueAxisShow
    Else
        Chart.SetElement msoElementPrimaryValueAxisNone
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetYAxisVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets x axis and y axis visible
'-- Prerequisites : None
'-- Invoked       : Me>ApplyCommonScale, >LayoutBubbleChart
'-- Args          : boolean
'----------------------------------------------------------
Public Sub SetXandYAxisVisible(ByVal bAreAxesDisplayed As Boolean)

    On Error GoTo ErrH:
    
    SetXAxisVisible bAreAxesDisplayed
    SetYAxisVisible bAreAxesDisplayed

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetXandYAxisVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Set XAxis minimum scale
'-- Prerequisites : None
'-- Invoked       : /
'-- Args          : is auto as boolean, optional min scale value
'----------------------------------------------------------
Public Sub SetXAxisMinScale(ByVal bIsAuto As Boolean, Optional ByVal dblValue As Double = 0)

    On Error GoTo ErrH:
    
    If bIsAuto Then
        Me.Chart.Axes(xlCategory).MinimumScaleIsAuto = True
    Else
        Me.Chart.Axes(xlCategory).MinimumScale = dblValue
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetXAxisMinScale", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Set XAxis maximum scale
'-- Prerequisites : None
'-- Invoked       : /
'-- Args          : is auto as boolean, optional max scale value
'----------------------------------------------------------
Public Sub SetXAxisMaxScale(ByVal bIsAuto As Boolean, Optional ByVal dblValue As Double = 0)

    On Error GoTo ErrH:
    
    If bIsAuto Then
        Me.Chart.Axes(xlCategory).MaximumScaleIsAuto = True
    Else
        Me.Chart.Axes(xlCategory).MaximumScale = dblValue
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetXAxisMaxScale", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Set YAxis minimum scale
'-- Prerequisites : None
'-- Invoked       : Me>ApplyCommonScale, >LayoutBubbleChart
'-- Args          : is auto as boolean, optional min scale value
'----------------------------------------------------------
Public Sub SetYAxisMinScale(ByVal bIsAuto As Boolean, Optional ByVal dblValue As Double = 0)

    On Error GoTo ErrH:
    
    If bIsAuto Then
        Me.Chart.Axes(xlValue).MinimumScaleIsAuto = True
    Else
        Me.Chart.Axes(xlValue).MinimumScale = dblValue
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetYAxisMinScale", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Set YAxis maximum scale
'-- Prerequisites : None
'-- Invoked       : Me>ApplyCommonScale, >LayoutBubbleChart
'-- Args          : is auto as boolean, optional min scale value
'----------------------------------------------------------
Public Sub SetYAxisMaxScale(ByVal bIsAuto As Boolean, Optional ByVal dblValue As Double = 0)

    On Error GoTo ErrH:
    
    If bIsAuto Then
        Me.Chart.Axes(xlValue).MaximumScaleIsAuto = True
    Else
        Me.Chart.Axes(xlValue).MaximumScale = dblValue
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetYAxisMaxScale", Err.Description, Erl

End Sub

'--------------------------
' GridLines
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Sets XGridLines visible
'-- Prerequisites : none
'-- Invoked       : Me>SetXandYGridLinesVisible
'-- Args          : is visible as boolean
'----------------------------------------------------------
Public Sub SetXGridLinesVisible(ByVal bIsGridLinesDisplayed As Boolean)

    On Error GoTo ErrH:
    
    If bIsGridLinesDisplayed Then
        Chart.SetElement msoElementPrimaryCategoryGridLinesMajor
    Else
        Chart.SetElement msoElementPrimaryCategoryGridLinesNone
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetXGridLinesVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets YGridLines visible
'-- Prerequisites : none
'-- Invoked       : Me>SetXandYGridLinesVisible
'-- Args          : is visible as boolean
'----------------------------------------------------------
Public Sub SetYGridLinesVisible(ByVal bIsGridLinesDisplayed As Boolean)

    On Error GoTo ErrH:
    
    If bIsGridLinesDisplayed Then
        Chart.SetElement msoElementPrimaryValueGridLinesMajor
    Else
        Chart.SetElement msoElementPrimaryValueGridLinesNone
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetYGridLinesVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets XGridLines and YGridLines visible
'-- Prerequisites : none
'-- Invoked       : Me>SetChartDefaultFormatting
'-- Args          : is visible as boolean
'----------------------------------------------------------
Public Sub SetXandYGridLinesVisible(ByVal bAreGridLinesDisplayed As Boolean)

    On Error GoTo ErrH:
    
    SetXGridLinesVisible bAreGridLinesDisplayed
    SetYGridLinesVisible bAreGridLinesDisplayed

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetXandYGridLinesVisible", Err.Description, Erl

End Sub


'--------------------------
' ChartPlotArea
'--------------------------


'----------------------------------------------------------
'-- Purpose       : Rescales the chart plot area
'-- Prerequisites : none
'-- Invoked       : Me>cpChart_Resize
'-- Args          : oPltArea = the chart plot area
'----------------------------------------------------------
Private Sub RescaleChartsPlotArea(ByRef oPltArea As PlotArea)
    
    On Error GoTo ErrH:

Dim mxDShp As Variant
Dim bVisible As Boolean

    Me.ParentMap.MapShapes.MapShapesEventsWatch.SuspendWatching

    For Each mxDShp In Me.ParentMap.DataShapes
    
        If mxDShp.BuiltInShapeObj.HasChart _
          And Me.ParentMap.DataShapeTypes.DataShapeTypeTokenTypeIDs(mxDShp.DataShapeTypeTokenID) = _
              Me.ParentMap.DataShapeTypes.DataShapeTypeTokenTypeIDs(Me.Parent.DataShapeTypeTokenID) Then
            bVisible = mxDShp.BuiltInShapeObj.Visible
            mxDShp.BuiltInShapeObj.Visible = True
            With mxDShp.DataChart.Chart.PlotArea
                .Height = oPltArea.Height
                .Width = oPltArea.Width
                .Left = oPltArea.Left
                .top = oPltArea.top
                .InsideHeight = oPltArea.InsideHeight
                .InsideWidth = oPltArea.InsideWidth
                .InsideLeft = oPltArea.InsideLeft
                .InsideTop = oPltArea.InsideTop
            End With
            mxDShp.BuiltInShapeObj.Visible = bVisible
        End If
       
    Next
    
    '-- refresh graduated (bar/bubble) legends so their swatches match the new chart size
    Me.ParentMap.LegendShapes.UpdateOneLegendType peOBJ_MTYPES_LGDTYPE_GRADUATED
    
    Me.ParentMap.MapShapes.MapShapesEventsWatch.ResumeWatching
    
    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long, sFailedShapeUID As String
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    sFailedShapeUID = mxDShp.InstanceUID
    Me.ParentMap.MapShapes.MapShapesEventsWatch.ResumeWatching
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxDataChart.RescaleChartsPlotArea: " & sFailedShapeUID, sErrDesc, lErrLine

End Sub


'--------------------------
' ChartTitle
'--------------------------

'----------------------------------------------------------
'-- Purpose       : sets chart title visible
'-- Prerequisites : Me>Parent>MapShapeText
'-- Invoked       : Me>SetChartDefaultFormatting ; mxDataShapeXChart>DisplayText ; mxDataShapes>ApplyCarriedChart
'-- Args          : displayed flag
'----------------------------------------------------------
Public Sub SetChartTitleVisible(ByVal bIsVisible As Boolean)

    On Error GoTo ErrH:

'---- Displays title
    If bIsVisible Then
        With Me.Parent.MapShapeText
        If .TextBuiltInParent Is Nothing Then
            Chart.SetElement msoElementChartTitleCenteredOverlay
        '-- A new title's fill and line are automatic : they read visible, draw nothing, and Visible has no hold on them.
        '   A color makes them real ; hidden from then on, they can be shown and hidden at will
            With Chart.ChartTitle.Format
                .Fill.ForeColor.RGB = vbWhite
                .Fill.Visible = msoFalse
                .Line.ForeColor.RGB = vbBlack
                .Line.Visible = msoFalse
            End With
            .InitTextBuiltInParent
            .InitTextAndFormatting
        Else
            .ReloadTextAndFormatting
        End If
        .DisplayText True
        PlaceChartTitle
        End With
    Else
        Chart.SetElement msoElementChartTitleNone
        Set Me.Parent.MapShapeText.TextBuiltInParent = Nothing
    End If
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetChartTitleVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Puts the chart's title centred over what it names, right above its top : the bubbles or
'                   the bars actually drawn and the labels above them, the disc of a pie
'-- Prerequisites : Me>Chart has a title, its text set (the title's size is read)
'-- Invoked       : Me>LayoutBubbleChart, >ApplyCommonScale, >SetChartTitleVisible ;
'                   mxDataShapesFormatter>SetDShapesFontSize, >SetDChartLabelsVisible, >SetDChartLabelsFontSize,
'                   >SetDChartLabelsPosition
'-- Args          : none
'-- N.B           : Excel puts a centred overlay title at the top of the chart area, far above a short bar
'                   or a small bubble : it goes here right above what it names. A label above a point
'                   counts : the top taken is the highest of the points and their labels. A #N/A value
'                   draws nothing and is skipped ; with nothing drawn, the title stays where it is
'-- N.B           : ChartTitle.Left / Top are in the chart area's frame, as Point (Excel 2013 and later)
'                   and PlotArea.Inside* are
'----------------------------------------------------------
Public Sub PlaceChartTitle()

    On Error GoTo ErrH:

Dim oSrs        As Series
Dim oPt         As Point
Dim vValues     As Variant
Dim lPoint      As Long
Dim dblTop      As Double, dblL As Double, dblR As Double
Dim dblTitleTop As Double, dblTitleLeft As Double
Dim bMeasured   As Boolean

    dblTop = 1E+308: dblL = 1E+308: dblR = -1E+308

    Select Case Me.ParentMap.DataShapeTypes.GetDShapeTypeFromXlChartType(Me.Chart.ChartType)

    '-- bubbles and bars : the box of the points actually drawn - its left and right, its top or a label's above it
        Case peOBJ_MTYPES_DSHPTYP_CCLCHART, peOBJ_MTYPES_DSHPTYP_BARCHART
            For Each oSrs In Me.Chart.SeriesCollection
                vValues = oSrs.Values
                For lPoint = LBound(vValues) To UBound(vValues)
                    If Not IsError(vValues(lPoint)) Then
                        Set oPt = oSrs.Points(lPoint - LBound(vValues) + 1)
                        If oPt.Width > 0 Then
                            If oPt.top < dblTop Then dblTop = oPt.top
                            If oPt.Left < dblL Then dblL = oPt.Left
                            If oPt.Left + oPt.Width > dblR Then dblR = oPt.Left + oPt.Width
                            If oPt.HasDataLabel Then
                                If oPt.DataLabel.top < dblTop Then dblTop = oPt.DataLabel.top
                            End If
                            bMeasured = True
                        End If
                    End If
                Next lPoint
            Next oSrs

    '-- a pie : the square its disc fills
        Case peOBJ_MTYPES_DSHPTYP_PIECHART
            With Me.Chart.PlotArea
                dblTop = .InsideTop
                dblL = .InsideLeft
                dblR = .InsideLeft + .InsideWidth
            End With
            bMeasured = True

    End Select
    If Not bMeasured Then Exit Sub

'---- The title : centred on the box, its bottom cdblTITLE_GAP above the box's top - within the chart area
    With Me.Chart.ChartTitle
        dblTitleTop = dblTop - .Height - cdblTITLE_GAP
        If dblTitleTop < 0 Then dblTitleTop = 0
        dblTitleLeft = (dblL + dblR) / 2 - .Width / 2
        If dblTitleLeft < 0 Then dblTitleLeft = 0
        .top = dblTitleTop
        .Left = dblTitleLeft
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.PlaceChartTitle", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Hides/Displays DataShape Title Fill
'-- Prerequisites : Me>Parent>MapShapeText
'-- Invoked       : mxDataShapesFormatter>SetDChartTitleFillVisible
'-- Args          : displayed flag
'----------------------------------------------------------
Public Sub SetChartTitleFillVisible(ByVal bDisplayed As Boolean)
    
    On Error GoTo ErrH:

    With Me.Parent.MapShapeText
        .FillVisible = bDisplayed
    '-- Excel ignores, silently, a color written on a hidden title fill : the one picked meanwhile is only in the model
        If bDisplayed Then .FillColor = .FillColor
    End With
        
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetChartTitleFillVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Hides/Displays DataShape Title Line
'-- Prerequisites : Me>Parent>MapShapeText
'-- Invoked       : mxDataShapesFormatter>SetDChartTitleLineVisible
'-- Args          : displayed flag
'----------------------------------------------------------
Public Sub SetChartTitleLineVisible(ByVal bDisplayed As Boolean)
    
    On Error GoTo ErrH:
    
    With Me.Parent.MapShapeText
        .LineVisible = bDisplayed
    '-- Excel ignores, silently, a color written on a hidden title line : the one picked meanwhile is only in the model
        If bDisplayed Then .LineColor = .LineColor
    End With
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetChartTitleLineVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets DataShape Title Font Color
'-- Prerequisites : Me>Parent>MapShapeText
'-- Invoked       : mxDataShapesFormatter>SetDChartTitleFontColor
'-- Args          : color as long
'----------------------------------------------------------
Public Sub SetChartTitleFontColor(ByVal lColor As Long)

    On Error GoTo ErrH:
    Me.Parent.MapShapeText.FontColor = lColor
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetChartTitleFontColor", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Gets DataShape Title Font Color
'-- Prerequisites : Me>Parent>MapShapeText
'-- Invoked       : mxDataShapesFormatter>SetDChartTitleFontColor
'-- Returns       : font color
'----------------------------------------------------------
Public Function GetChartTitleFontColor() As Long

    On Error GoTo ErrH:
    GetChartTitleFontColor = Me.Parent.MapShapeText.FontColor
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.GetChartTitleFontColor", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Shows the DataShape Title Fill with a color and a transparency
'-- Prerequisites : Me>Parent>MapShapeText ; the chart has a title
'-- Invoked       : mxDataShapesFormatter>SetDChartTitleFillColor ; mxDataShapes>ApplyCarriedChart
'-- Args          : color as long ; transparency, 0 to 1
'-- N.B           : shown first : Excel ignores, silently, what is written on a hidden title fill.
'                   The transparency lives in the chart, which the workbook saves : no attributes table column
'----------------------------------------------------------
Public Sub SetChartTitleFill(ByVal lColor As Long, ByVal sglTransparency As Single)

    On Error GoTo ErrH:

    With Me.Parent.MapShapeText
        .FillVisible = True
        .FillColor = lColor
    End With
    Me.Chart.ChartTitle.Format.Fill.Transparency = sglTransparency

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetChartTitleFill", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Shows the DataShape Title Line with a color and a transparency
'-- Prerequisites : Me>Parent>MapShapeText ; the chart has a title
'-- Invoked       : mxDataShapesFormatter>SetDChartTitleLineColor ; mxDataShapes>ApplyCarriedChart
'-- Args          : color as long ; transparency, 0 to 1
'-- N.B           : shown first : Excel ignores, silently, what is written on a hidden title line.
'                   The transparency lives in the chart, which the workbook saves : no attributes table column
'----------------------------------------------------------
Public Sub SetChartTitleLine(ByVal lColor As Long, ByVal sglTransparency As Single)

    On Error GoTo ErrH:

    With Me.Parent.MapShapeText
        .LineVisible = True
        .LineColor = lColor
    End With
    Me.Chart.ChartTitle.Format.Line.Transparency = sglTransparency

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetChartTitleLine", Err.Description, Erl

End Sub


'--------------------------
' Legend
'--------------------------

'----------------------------------------------------------
'-- Purpose       : sets chart legend visible
'-- Prerequisites : Me>Chart
'-- Invoked       : Me>SetChartDefaultFormatting
'-- Args          : is displayed as boolean
'----------------------------------------------------------
Public Sub SetChartShapeLegendVisible(ByVal bDisplayed As Boolean)

    On Error GoTo ErrH:
    
    If bDisplayed Then
        Chart.SetElement msoElementLegendRight
    Else
        Chart.SetElement msoElementLegendNone
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetChartShapeLegendVisible", Err.Description, Erl

End Sub


'--------------------------
' DataLabels
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Sets series data labels visible
'-- Prerequisites : existing SeriesID in DataSeriesCollection
'-- Invoked       : mxDataShapesFormatter>SetDChartLabelsValueVisible, >SetDChartLabelsVisible ;
'                   mxDataShapes>ApplyCarriedChart, >DrawDataShapes, >ModifyDataShapes, >ModifyDataShapesChartType
'-- Args          : Are DataLabels displayed ; Series ID ; is formatting default or reloaded
'----------------------------------------------------------
Public Sub SetSeriesDataLabelsVisible( _
    ByVal bDisplay As Boolean, _
    ByVal sSeriesID As String, _
    Optional ByVal bDefaultFormatting As Boolean, _
    Optional ByVal sDShpTypeTokenID As String)
    
    On Error GoTo ErrH:

Dim iSrsIndex   As Long
Dim sLblID      As String
Dim i           As Long, iLBnd As Long, iUBnd As Long

    With Me
    
    iSrsIndex = .DataSeriesCollection(sSeriesID).SeriesCollectionIndex

    If sDShpTypeTokenID = vbNullString Then
        iLBnd = LBound(.Chart.FullSeriesCollection(iSrsIndex).Values)
        iUBnd = UBound(.Chart.FullSeriesCollection(iSrsIndex).Values)
    Else
        iLBnd = Me.MapIDsHandler.GetSeriesPointSerialNumber(.DataSeriesCollection(sSeriesID).MxPoints(sDShpTypeTokenID).BuiltInObject.Name)
        iUBnd = iLBnd
    End If


'---- Shows label
    If bDisplay Then
    '-- Initializes Me.DataSeriesLabels if necessary
        If .DataSeriesLabels Is Nothing Then
            Set .DataSeriesLabels = New mxDataSeriesLabels
            Set .DataSeriesLabels.Parent = Me
        End If
        With .DataSeriesLabels
    '-- Shows label and adds DSLabel to DSLabels collection if it is not a member of it
    '    (case DataLabel is displayed for the first time)...
        For i = iLBnd To iUBnd
            Me.DataSeriesCollection(sSeriesID).MxPoints(i).BuiltInObject.HasDataLabel = bDisplay
            sLblID = sSeriesID & "_" & i
            If Not .Exists(sLblID) Then
                .AddDSLabel Me.Chart.FullSeriesCollection(iSrsIndex).DataLabels(i), sLblID
            Else
    '-- or reinitalizes BuiltinObject if it has been deleted
    '     (case DataLabel has been displayed and hidden, DataSeriesLabels(sSeriesID) already exists but buit-in object has been set to Nothing
                Set .Item(sLblID).BuiltInObject = Me.Chart.FullSeriesCollection(iSrsIndex).DataLabels(i)
            End If
    '-- Sets series.HasDataLabels
            If sDShpTypeTokenID = vbNullString Then Me.DataSeriesCollection(sSeriesID).HasDataLabels = True
    '-- Formats label
            With .Item(sLblID)
            If bDefaultFormatting Then
                .DefaultLabelFormatting
            Else
                .ReloadDLabelTextAndFormatting
                .ApplyPreviousLabelFormatting
            End If
            End With
        Next
        End With

'---- Hides label
    Else
        If Not .DataSeriesLabels Is Nothing Then
            With .DataSeriesLabels
            For i = iLBnd To iUBnd
                sLblID = sSeriesID & "_" & i
                If .Exists(sLblID) Then
                    Me.DataSeriesCollection(sSeriesID).MxPoints(i).BuiltInObject.HasDataLabel = bDisplay
                    .Item(sLblID).Visible = False
                    Set .Item(sLblID).BuiltInObject = Nothing
                End If
            Next
            End With
        End If
    End If
    
    End With

    If bDisplay Then Me.RefreshSeriesDataLabelsCaption sSeriesID, sDShpTypeTokenID

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetSeriesDataLabelsVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets series dataLabels fill visible
'-- Prerequisites : existing SeriesID in DataSeriesCollection
'-- Invoked       : mxDataShapesFormatter>SetDChartLabelsFillVisible
'-- Args          : visible as boolean, series ID, TypeTokenID
'----------------------------------------------------------
Public Sub SetSeriesDataLabelsFillVisible(ByVal bDisplay As Boolean, ByVal sSeriesID As String, Optional ByVal sDShpTypeTokenID As String)
    
    On Error GoTo ErrH:

Dim sLblID      As String
Dim iSrsIndex   As Long, i As Long
Dim iLBnd       As Long, iUBnd As Long

    With Me
    iSrsIndex = .DataSeriesCollection(sSeriesID).SeriesCollectionIndex

    If sDShpTypeTokenID = vbNullString Then
        iLBnd = LBound(.Chart.FullSeriesCollection(iSrsIndex).Values)
        iUBnd = UBound(.Chart.FullSeriesCollection(iSrsIndex).Values)
    Else
        iLBnd = Me.MapIDsHandler.GetSeriesPointSerialNumber(.DataSeriesCollection(sSeriesID).MxPoints(sDShpTypeTokenID).BuiltInObject.Name)
        iUBnd = iLBnd
    End If

    For i = iLBnd To iUBnd
        sLblID = sSeriesID & "_" & i
        If Me.DataSeriesCollection(sSeriesID).MxPoints(i).BuiltInObject.HasDataLabel Then
            .DataSeriesLabels(sLblID).FillVisible = bDisplay
        End If
    Next i
    End With
        
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetSeriesDataLabelsFillVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets series dataLabels line visible
'-- Prerequisites : existing SeriesID in DataSeriesCollection
'-- Invoked       : mxDataShapesFormatter>SetDChartLabelsLineVisible
'-- Args          : visible as boolean, series ID, TypeTokenID (optional)
'----------------------------------------------------------
Public Sub SetSeriesDataLabelsLineVisible(ByVal bDisplay As Boolean, ByVal sSeriesID As String, Optional ByVal sDShpTypeTokenID As String)
    
    On Error GoTo ErrH:

Dim sLblID      As String
Dim iSrsIndex   As Long, i As Long
Dim iLBnd       As Long, iUBnd As Long

    With Me
    iSrsIndex = .DataSeriesCollection(sSeriesID).SeriesCollectionIndex

    If sDShpTypeTokenID = vbNullString Then
        iLBnd = LBound(.Chart.FullSeriesCollection(iSrsIndex).Values)
        iUBnd = UBound(.Chart.FullSeriesCollection(iSrsIndex).Values)
    Else
        iLBnd = Me.MapIDsHandler.GetSeriesPointSerialNumber(.DataSeriesCollection(sSeriesID).MxPoints(sDShpTypeTokenID).BuiltInObject.Name)
        iUBnd = iLBnd
    End If

    For i = iLBnd To iUBnd
        sLblID = sSeriesID & "_" & i
        If Me.DataSeriesCollection(sSeriesID).MxPoints(i).BuiltInObject.HasDataLabel Then
            .DataSeriesLabels(sLblID).LineVisible = bDisplay
        End If
    Next i
    End With
        
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetSeriesDataLabelsLineVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets series dataLabels number format
'-- Prerequisites : existing SeriesID in DataSeriesCollection
'-- Invoked       : mxDataShapesFormatter>SetDChartLabelsNumberFormat
'-- Args          : Series ID and target digits count
'----------------------------------------------------------
Public Sub SetSeriesDataLabelsNumberFormat(ByVal iTargetDigitsCount As Integer, ByVal sSeriesID As String, Optional ByVal sDShpTypeTokenID As String)

    On Error GoTo ErrH:

Dim sLblID      As String
Dim iSrsIndex   As Long, i As Long
Dim iLBnd       As Long, iUBnd As Long

    With Me
    iSrsIndex = .DataSeriesCollection(sSeriesID).SeriesCollectionIndex

    If sDShpTypeTokenID = vbNullString Then
        iLBnd = LBound(.Chart.FullSeriesCollection(iSrsIndex).Values)
        iUBnd = UBound(.Chart.FullSeriesCollection(iSrsIndex).Values)
    Else
        iLBnd = Me.MapIDsHandler.GetSeriesPointSerialNumber(.DataSeriesCollection(sSeriesID).MxPoints(sDShpTypeTokenID).BuiltInObject.Name)
        iUBnd = iLBnd
    End If

    For i = iLBnd To iUBnd
        sLblID = sSeriesID & "_" & i
        If Me.DataSeriesCollection(sSeriesID).MxPoints(i).BuiltInObject.HasDataLabel Then
            Me.DataSeriesLabels(sLblID).DigitsCount = iTargetDigitsCount
        End If
    Next i
    End With

    Me.RefreshSeriesDataLabelsCaption sSeriesID, sDShpTypeTokenID
        
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetSeriesDataLabelsNumberFormat", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets series dataLabels text in percent
'-- Prerequisites : existing SeriesID in DataSeriesCollection
'-- Invoked       : mxDataShapesFormatter>SetDChartLabelsTextInPrct
'-- Args          : visible as boolean, series ID, TypeTokenID (optional)
'----------------------------------------------------------
Public Sub SetSeriesDataLabelsTextInPercent(ByVal bDisplay As Boolean, ByVal sSeriesID As String, Optional ByVal sDShpTypeTokenID As String)
    
    On Error GoTo ErrH:

Dim sLblID      As String
Dim iSrsIndex   As Long, i As Long
Dim iLBnd       As Long, iUBnd As Long

    With Me
    iSrsIndex = .DataSeriesCollection(sSeriesID).SeriesCollectionIndex

    If sDShpTypeTokenID = vbNullString Then
        iLBnd = LBound(.Chart.FullSeriesCollection(iSrsIndex).Values)
        iUBnd = UBound(.Chart.FullSeriesCollection(iSrsIndex).Values)
    Else
        iLBnd = Me.MapIDsHandler.GetSeriesPointSerialNumber(.DataSeriesCollection(sSeriesID).MxPoints(sDShpTypeTokenID).BuiltInObject.Name)
        iUBnd = iLBnd
    End If

    For i = iLBnd To iUBnd
        sLblID = sSeriesID & "_" & i
        If Me.DataSeriesCollection(sSeriesID).MxPoints(i).BuiltInObject.HasDataLabel Then
            .DataSeriesLabels(sLblID).NumberFormatInPercent = bDisplay
        End If
    Next i
    End With
    
    Me.RefreshSeriesDataLabelsCaption sSeriesID, sDShpTypeTokenID
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetSeriesDataLabelsTextInPercent", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets series datalabels legend visible
'-- Prerequisites : existing series in Me.DataSeriesCollection
'-- Invoked       : mxDataShapesFormatter>SetDChartLabelsLegendVisible
'-- Args          : is visible, series ID, DShpTypeTokenID (optional)
'----------------------------------------------------------
Public Sub SetSeriesDataLabelsLegendVisible(ByVal bDisplay As Boolean, ByVal sSeriesID As String, Optional ByVal sDShpTypeTokenID As String)
    
    On Error GoTo ErrH:

Dim sLblID      As String
Dim iSrsIndex   As Long, i As Long
Dim iLBnd       As Long, iUBnd As Long

    With Me
    iSrsIndex = .DataSeriesCollection(sSeriesID).SeriesCollectionIndex

    If sDShpTypeTokenID = vbNullString Then
        iLBnd = LBound(.Chart.FullSeriesCollection(iSrsIndex).Values)
        iUBnd = UBound(.Chart.FullSeriesCollection(iSrsIndex).Values)
    Else
        iLBnd = Me.MapIDsHandler.GetSeriesPointSerialNumber(.DataSeriesCollection(sSeriesID).MxPoints(sDShpTypeTokenID).BuiltInObject.Name)
        iUBnd = iLBnd
    End If

    For i = iLBnd To iUBnd
        sLblID = sSeriesID & "_" & i
        If Me.DataSeriesCollection(sSeriesID).MxPoints(i).BuiltInObject.HasDataLabel Then
            .DataSeriesLabels(sLblID).ShowLegendKey = bDisplay
        End If
    Next i
    End With
        
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetSeriesDataLabelsLegendVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets series datalabels dataname visible
'-- Prerequisites : existing series in Me.DataSeriesCollection
'-- Invoked       : mxDataShapesFormatter>SetDChartLabelsDataNameVisible
'-- Args          : is visible, series ID, DShpTypeTokenID (optional)
'----------------------------------------------------------
Public Sub SetSeriesDataLabelsDataNameVisible(ByVal bDisplay As Boolean, ByVal sSeriesID As String, Optional ByVal sDShpTypeTokenID As String)
    
    On Error GoTo ErrH:

Dim sLblID      As String
Dim iSrsIndex   As Long, i As Long
Dim iLBnd       As Long, iUBnd As Long

    With Me
    iSrsIndex = .DataSeriesCollection(sSeriesID).SeriesCollectionIndex

    If sDShpTypeTokenID = vbNullString Then
        iLBnd = LBound(.Chart.FullSeriesCollection(iSrsIndex).Values)
        iUBnd = UBound(.Chart.FullSeriesCollection(iSrsIndex).Values)
    Else
        iLBnd = Me.MapIDsHandler.GetSeriesPointSerialNumber(.DataSeriesCollection(sSeriesID).MxPoints(sDShpTypeTokenID).BuiltInObject.Name)
        iUBnd = iLBnd
    End If

    For i = iLBnd To iUBnd
        sLblID = sSeriesID & "_" & i
        If Me.DataSeriesCollection(sSeriesID).MxPoints(i).BuiltInObject.HasDataLabel Then
            .DataSeriesLabels(sLblID).ShowCategoryName = bDisplay
        End If
    Next i
    End With
    
    Me.RefreshSeriesDataLabelsCaption sSeriesID, sDShpTypeTokenID
        
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetSeriesDataLabelsDataNameVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets series datalabels value visible
'-- Prerequisites : existing series in Me.DataSeriesCollection
'-- Invoked       : mxDataShapesFormatter>SetDChartLabelsValueVisible
'-- Args          : is visible, series ID, DShpTypeTokenID (optional)
'----------------------------------------------------------
Public Sub SetSeriesDataLabelsValueVisible(ByVal bDisplay As Boolean, ByVal sSeriesID As String, Optional ByVal sDShpTypeTokenID As String)
    
    On Error GoTo ErrH:

Dim sLblID      As String
Dim iSrsIndex   As Long, i As Long
Dim iLBnd       As Long, iUBnd As Long

    With Me
    iSrsIndex = .DataSeriesCollection(sSeriesID).SeriesCollectionIndex

    If sDShpTypeTokenID = vbNullString Then
        iLBnd = LBound(.Chart.FullSeriesCollection(iSrsIndex).Values)
        iUBnd = UBound(.Chart.FullSeriesCollection(iSrsIndex).Values)
    Else
        iLBnd = Me.MapIDsHandler.GetSeriesPointSerialNumber(.DataSeriesCollection(sSeriesID).MxPoints(sDShpTypeTokenID).BuiltInObject.Name)
        iUBnd = iLBnd
    End If

    For i = iLBnd To iUBnd
        sLblID = sSeriesID & "_" & i
        Select Case True
            Case Me.MapIDsHandler.IsMxChartType(sSeriesID, peCircle)
                .DataSeriesLabels(sLblID).ShowValue = False
                .DataSeriesLabels(sLblID).ShowBubbleSize = bDisplay
            Case Else
                .DataSeriesLabels(sLblID).ShowValue = bDisplay
        End Select
    Next i
    End With
        
    Me.RefreshSeriesDataLabelsCaption sSeriesID, sDShpTypeTokenID
        
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetSeriesDataLabelsValueVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets series datalabels position
'-- Prerequisites : existing series in Me.DataSeriesCollection
'-- Invoked       : mxDataShapesFormatter>SetDChartLabelsPosition
'-- Args          : datalabel position, series ID, DShpTypeTokenID (optional)
'----------------------------------------------------------
Public Sub SetSeriesDataLabelsPosition(ByVal xlPosition As XlDataLabelPosition, ByVal sSeriesID As String, Optional ByVal sDShpTypeTokenID As String)
    
    On Error GoTo ErrH:

Dim sLblID      As String
Dim iSrsIndex   As Long, i As Long
Dim iLBnd       As Long, iUBnd As Long

    With Me
    iSrsIndex = .DataSeriesCollection(sSeriesID).SeriesCollectionIndex

    If sDShpTypeTokenID = vbNullString Then
        iLBnd = LBound(.Chart.FullSeriesCollection(iSrsIndex).Values)
        iUBnd = UBound(.Chart.FullSeriesCollection(iSrsIndex).Values)
    Else
        iLBnd = Me.MapIDsHandler.GetSeriesPointSerialNumber(.DataSeriesCollection(sSeriesID).MxPoints(sDShpTypeTokenID).BuiltInObject.Name)
        iUBnd = iLBnd
    End If

    For i = iLBnd To iUBnd
        sLblID = sSeriesID & "_" & i
        If Me.DataSeriesCollection(sSeriesID).MxPoints(i).BuiltInObject.HasDataLabel Then
            .DataSeriesLabels(sLblID).Position = xlPosition
        End If
    Next i
    End With
        
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetSeriesDataLabelsPosition", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Builds one data label's whole caption in the map language.
'                   Excel renders native labels in the system locale, so we own the text.
'-- Invoked       : Me>RefreshSeriesDataLabelsCaption
'-- Args          : label ID ; its point value ; the series total (pie %) ; the category name
'----------------------------------------------------------
Private Function ComposeDataLabelCaption( _
    ByVal sLblID As String, _
    ByVal dblValue As Double, _
    ByVal dblSeriesTotal As Double, _
    ByVal sCategoryName As String) As String

Dim oNum    As mxMapsNumbersUtils
Dim sLang   As String
Dim sSep    As String
Dim sCap    As String

    Set oNum = Me.ParentMap.Parent.MapsNumbersUtils
    sLang = Me.ParentMap.Language

    With Me.DataSeriesLabels(sLblID)
        sSep = .Separator
    '-- Category name (frozen source = current XValue ; see note on map-language coherence)
        If .ShowCategoryName Then sCap = sCap & IIf(sCap = vbNullString, vbNullString, sSep) & sCategoryName
    '-- Value (or value-as-percent when NumberFormatInPercent)
        If .ShowValue Then sCap = sCap & IIf(sCap = vbNullString, vbNullString, sSep) _
            & oNum.FormatValue(dblValue, .DigitsCount, .NumberFormatInPercent, sLang)
    '-- Bubble size (bubble charts : the value is the size)
        If .ShowBubbleSize Then sCap = sCap & IIf(sCap = vbNullString, vbNullString, sSep) _
            & oNum.FormatValue(dblValue, .DigitsCount, .NumberFormatInPercent, sLang)
    '-- Pie share, computed ourselves (value / series total), rendered as percent
        If .ShowPercentage Then sCap = sCap & IIf(sCap = vbNullString, vbNullString, sSep) _
            & oNum.FormatValue(IIf(dblSeriesTotal = 0, 0, dblValue / dblSeriesTotal), .DigitsCount, True, sLang)
    End With

    ComposeDataLabelCaption = sCap

End Function

'----------------------------------------------------------
'-- Purpose       : Re-renders a series' data labels in the map language (manual-text override)
'-- Prerequisites : the labels' built-in objects are live (label displayed)
'-- Invoked       : Me>SetSeriesDataLabelsDataNameVisible, >SetSeriesDataLabelsNumberFormat,
'                   >SetSeriesDataLabelsTextInPercent, >SetSeriesDataLabelsValueVisible,
'                   >SetSeriesDataLabelsVisible ; mxDataSeriesLabels>LoadDSeriesLabels ;
'                   mxMap>RelabelMap ; mxSectorsGroups>RecalculateGroupValuesOfType
'-- Args          : series ID ; optional single data-shape-type token to limit to one point
'----------------------------------------------------------
Public Sub RefreshSeriesDataLabelsCaption(ByVal sSeriesID As String, Optional ByVal sDShpTypeTokenID As String)

    On Error GoTo ErrH:

Dim iSrsIndex   As Long
Dim i           As Long, iLBnd As Long, iUBnd As Long
Dim sLblID      As String
Dim vValues     As Variant
Dim vXValues    As Variant
Dim dblTotal    As Double
Dim sTok As String, dblV As Double

    With Me
    If .DataSeriesLabels Is Nothing Then Exit Sub

    iSrsIndex = .DataSeriesCollection(sSeriesID).SeriesCollectionIndex
    vValues = .Chart.FullSeriesCollection(iSrsIndex).Values
    vXValues = .Chart.FullSeriesCollection(iSrsIndex).XValues

'---- Series total for pie share (guarded manual sum : tolerates empties/errors)
    dblTotal = 0
    For i = LBound(vValues) To UBound(vValues)
        If IsNumeric(vValues(i)) Then dblTotal = dblTotal + vValues(i)
    Next i

    If sDShpTypeTokenID = vbNullString Then
        iLBnd = LBound(vValues): iUBnd = UBound(vValues)
    Else
        iLBnd = .MapIDsHandler.GetSeriesPointSerialNumber(.DataSeriesCollection(sSeriesID).MxPoints(sDShpTypeTokenID).BuiltInObject.Name)
        iUBnd = iLBnd
    End If

    For i = iLBnd To iUBnd
        sLblID = sSeriesID & "_" & i
        If .DataSeriesLabels.Exists(sLblID) Then
            '-- a point with no label of its own shown (hidden one by one, or a value Excel draws no point
            '   for) still hands back a DataLabel object, a dead one : every property raises #5. There is
            '   nothing to write there
            If Not .DataSeriesLabels(sLblID).BuiltInObject Is Nothing And Not IsError(vValues(i)) Then
            If .Chart.FullSeriesCollection(iSrsIndex).Points(i).HasDataLabel Then
                sTok = .DataSeriesCollection(sSeriesID).MxPoints(i).InstanceUID
                dblV = Val(.ParentMap.Parent.MapsNumbersUtils.SetDecimalSeparatorToDot(.ParentMap.Data(sTok, ParentDataKey)))
                With .DataSeriesLabels(sLblID).BuiltInObject
                    .AutoText = False
                    .Text = ComposeDataLabelCaption(sLblID, dblV, dblTotal, CStr(vXValues(i)))
                End With
            End If
            End If
        End If
    Next i
    
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.RefreshSeriesDataLabelsCaption", Err.Description, Erl

End Sub



'--------------------------
' Data Series
'--------------------------

'----------------------------------------------------------
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Shows or hides the fill of the chart points - of one data-shape type token,
'                   or of every series when the token is empty
'-- Prerequisites : Me>DataSeriesCollection is loaded
'-- Invoked       : mxDataShapesFormatter>SetDChartSeriesFillVisible
'-- Args          : bDisplay - the wanted state ; sDTypeTokenID - the token, empty for all
'----------------------------------------------------------
Public Sub SetSeriesFillVisible( _
    ByVal bDisplay As Boolean, _
    ByVal sDTypeTokenID As String)
    
    On Error GoTo ErrH:

Dim mxSrs   As mxDataSeries
Dim mxPt    As mxDataSeriesPoint

    If sDTypeTokenID = vbNullString Then
        For Each mxSrs In Me.DataSeriesCollection
            For Each mxPt In mxSrs.MxPoints: mxPt.FillVisible = bDisplay: Next
        Next
    Else
        For Each mxSrs In Me.DataSeriesCollection
            If mxSrs.MxPoints.Exists(sDTypeTokenID) Then mxSrs.MxPoints(sDTypeTokenID).FillVisible = bDisplay
        Next
    End If
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetSeriesFillVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Shows or hides the outline of the chart points - of one data-shape type
'                   token, or of every series when the token is empty
'-- Prerequisites : Me>DataSeriesCollection is loaded
'-- Invoked       : mxDataShapesFormatter>SetDChartSeriesLineVisible
'-- Args          : bDisplay - the wanted state ; sDTypeTokenID - the token, empty for all
'-- N.B           : a bubble's outline takes its weight each time it is shown : left to Excel, the weight
'                   varies from one bubble to another. Bars and pies keep Excel's
'----------------------------------------------------------
Public Sub SetSeriesLineVisible( _
    ByVal bDisplay As Boolean, _
    ByVal sDTypeTokenID As String)
    
    On Error GoTo ErrH:

Dim mxSrs As mxDataSeries
Dim mxPt As mxDataSeriesPoint
Dim bShowBubbles As Boolean

    bShowBubbles = bDisplay And _
        Me.ParentMap.DataShapeTypes.GetDShapeTypeFromXlChartType(Me.Chart.ChartType) = peOBJ_MTYPES_DSHPTYP_CCLCHART

    If sDTypeTokenID = vbNullString Then
        For Each mxSrs In Me.DataSeriesCollection
            For Each mxPt In mxSrs.MxPoints
                mxPt.LineVisible = bDisplay
                If bShowBubbles Then mxPt.BuiltInObject.Format.Line.Weight = cdblBUBBLE_LINE_WEIGHT
            Next
        Next
    Else
        For Each mxSrs In Me.DataSeriesCollection
            If mxSrs.MxPoints.Exists(sDTypeTokenID) Then
                Set mxPt = mxSrs.MxPoints(sDTypeTokenID)
                mxPt.LineVisible = bDisplay
                If bShowBubbles Then mxPt.BuiltInObject.Format.Line.Weight = cdblBUBBLE_LINE_WEIGHT
            End If
        Next
    End If
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetSeriesLineVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Set series gap depth
'-- Prerequisites : none
'-- Invoked       : mxDataShapeBarChart>SetDShapeGapDepth
'-- Args          : gap depth as double
'----------------------------------------------------------
Public Sub SetSeriesGapDepth(ByVal dblGap As Double)

    On Error GoTo ErrH:

    Me.Chart.GapDepth = dblGap
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetSeriesGapDepth", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Set series gap width
'-- Prerequisites : none
'-- Invoked       : Me>SetChartDefaultFormatting ; mxDataShapeBarChart>SetDShapeGapWidth
'-- Args          : gap width as double
'----------------------------------------------------------
Public Sub SetSeriesGapWidth(ByVal dblGap As Double)

    On Error GoTo ErrH:

    Me.Chart.ChartGroups(1).GapWidth = dblGap
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetSeriesGapWidth", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Set series overlap
'-- Prerequisites : None
'-- Invoked       : Me>SetChartDefaultFormatting ; mxDataShapeBarChart>SetDShapeOverlap
'-- Args          : overlap as double
'----------------------------------------------------------
Public Sub SetSeriesOverlap(ByVal dblOverlap As Double)

    On Error GoTo ErrH:

    Me.Chart.ChartGroups(1).Overlap = dblOverlap
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetSeriesOverlap", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Set series bubble scale
'-- Prerequisites : none
'-- Invoked       : Me>SetChartDefaultFormatting ; mxDataShapeCircleChart>SetDShapeBubbleScale
'-- Args          : scale as double
'----------------------------------------------------------
Public Sub SetSeriesBubbleScale(ByVal dblScale As Double)

    On Error GoTo ErrH:

    Me.Chart.ChartGroups(1).SizeRepresents = xlSizeIsArea
    Me.Chart.ChartGroups(1).BubbleScale = dblScale

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetSeriesBubbleScale", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Gives the bubbles of a new series their default outline : visible, black, thin - what the
'                   form's outline box says at a first drawing
'-- Prerequisites : mxSeries holds its points (mxDataSeriesCollection>AddMxDataSeries)
'-- Invoked       : Me>AddSeriesToNewChart, >AddSeriesToModifiedChart
'-- Args          : mxSeries - the new series
'-- N.B           : only here. Me>SetChartDefaultFormatting runs again each time a chart gains a series, and
'                   would show an outline hidden since ; mxDataSeriesPoints>PopulateCollection also runs when a
'                   map is reloaded. The weight comes last : showing the outline may change it
'                   (Me>SetSeriesLineVisible)
'----------------------------------------------------------
Private Sub SetNewBubbleOutline(ByVal mxSeries As mxDataSeries)

    On Error GoTo ErrH:

Dim mxPt As mxDataSeriesPoint

    For Each mxPt In mxSeries.MxPoints
        mxPt.LineVisible = True
        mxPt.LineColor = vbBlack
        mxPt.BuiltInObject.Format.Line.Weight = cdblBUBBLE_LINE_WEIGHT
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SetNewBubbleOutline", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The literal a series array holds for one data value : the value with a dot decimal
'                   separator - or #N/A when the value is not defined, so that nothing is drawn there
'-- Prerequisites : none
'-- Invoked       : Me>AddSeriesToNewChart, >AddSeriesToModifiedChart, >ModifySeriesFormula
'-- Args          : vValue            - the value read in Map>Data : a number, or the not-defined sentinel
'                   bSquareRoot       - True for a bubble's Y value, the square root of the value
'                   bZeroIfNotDefined - True for a bubble size : 0 instead of #N/A, the point being
'                                       hidden already by its #N/A Y value
'-- Returns       : the literal, as text
'-- N.B           : a not-defined value is never written as 0 : a missing datum would look like a true
'                   zero
'----------------------------------------------------------
Private Function SeriesLiteralValue( _
    ByVal vValue As Variant, _
    Optional ByVal bSquareRoot As Boolean = False, _
    Optional ByVal bZeroIfNotDefined As Boolean = False) As String

    On Error GoTo ErrH:

    With Me.ParentMap.Parent.MapsNumbersUtils
    If .IsNotDefined(CStr(vValue)) Then
        SeriesLiteralValue = IIf(bZeroIfNotDefined, "0", "#N/A")
    ElseIf bSquareRoot Then
        SeriesLiteralValue = .SetDecimalSeparatorToDot(Sqr(Val(.SetDecimalSeparatorToDot(vValue))))
    Else
        SeriesLiteralValue = .SetDecimalSeparatorToDot(vValue)
    End If
    End With

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataChart.SeriesLiteralValue", Err.Description, Erl

End Function


'--------------------------
' Private Helpers
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Data-table key of Me.Parent : a group data shape is stored under its PseudoDShpId (=
'                   its SectorParentedID), a sector under its SectorSourceID
'-- Invoked       : Me>AddSeriesToModifiedChart, >AddSeriesToNewChart, >cpChart_MouseMove,
'                   >ModifySeriesFormula, >RefreshSeriesDataLabelsCaption
'-- Returns       : the key to look Me.Parent up in ParentMap.Data
'----------------------------------------------------------
Private Function ParentDataKey() As String
    If Me.Parent.IsGroupShape Then
        ParentDataKey = Me.Parent.SectorParentedID       'group  : PseudoDShpId
    Else
        ParentDataKey = Me.Parent.SectorSourceID     'sector : raw source ID
    End If
End Function

'----------------------------------------------------------
'-- Purpose       : Wrapper for ThisWorkbook.Maps.MapsLocalizer.GetText function
'-- Prerequisites : None
'-- Invoked       : Me>cpChart_Resize
'-- Args          : text ID
'-- Returns       : localized text
'----------------------------------------------------------

Private Function GetText(ByVal sText As String) As String
    
    GetText = ThisWorkbook.Maps.MapsLocalizer.GetText(sText)
    
End Function


'----------------------------------------------------------
' Events (Class objects)
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Catches chart resize event
'-- Prerequisites : Me.Parent.DataShapeTypeTokenID
'----------------------------------------------------------
Private Sub cpChart_Resize()

    On Error GoTo ErrH:
    
Dim sglHeight       As Single, sglWidth As Single
Dim sWarningMessage As String
Dim oGeoTransform   As mxGeoSheetTransform
Dim bSuspended      As Boolean
    
    If TypeName(Selection) = "PlotArea" Then
        If Me.ParentMap.DataShapeTypes.GetDShapeTypeFromXlChartType(Me.Chart.ChartType) = peOBJ_MTYPES_DSHPTYP_CCLCHART Then
        '-- a circle chart : its plot area laid out again, the chart back on its anchor
            Me.ParentMap.MapShapes.MapShapesEventsWatch.SuspendWatching
            bSuspended = True
            Me.ApplyCommonScale
            Set oGeoTransform = New mxGeoSheetTransform
            Set oGeoTransform.Parent = Me.ParentMap
            Me.Parent.SetPosition oGeoTransform
            Me.ParentMap.MapShapes.MapShapesEventsWatch.ResumeWatching
            bSuspended = False
        Else
            sWarningMessage = GetText("MBX_USRWARNG_MSG_TEXT_APPLYMODIFCTNTOALLSHAPES")
            If MsgBox(sWarningMessage, vbYesNo) = vbYes Then
                RescaleChartsPlotArea Me.Chart.PlotArea
            Else
                Application.Undo
            End If
        End If
    Else
        sWarningMessage = GetText("MBX_USRWARNG_MSG_TEXT_APPLYMODIFCTNTOALLSHAPES")
        If MsgBox(sWarningMessage, vbYesNo) = vbYes Then
            sglHeight = Me.Shape.Height
            sglWidth = Me.Shape.Width
            Application.Undo 'N.B: undoing action to prevent shape that has just been resized to be resized twice in procedure triggered by next line
            Me.ParentMap.DataShapes.DataShapesFormatter.SetDShapesSize Me.Parent.DataShapeTypeTokenID, sglHeight, sglWidth
        Else
            Application.Undo
        End If
    End If
    
    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    If bSuspended Then Me.ParentMap.MapShapes.MapShapesEventsWatch.ResumeWatching
    On Error GoTo 0
    fmodErrors_DisplayError lErrN, sErrSrc, "mxDataChart.cpChart_Resize", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Catches chart mousemove event
'-- Prerequisites : none
'----------------------------------------------------------
Private Sub cpChart_MouseMove(ByVal Button As Long, ByVal Shift As Long, ByVal x As Long, ByVal y As Long)

    On Error GoTo ErrH:

Dim oTxtbox     As Shape
Dim lElementID  As Long
Dim Arg1        As Long, Arg2 As Long
Dim sDataID     As String, sTypeID As String
Dim sDataTxt    As String, sDataLbl As String
Const sTXTBXNAME As String = "hover"

'---- Sets procedure variables
    On Error Resume Next
    Me.Chart.GetChartElement x, y, lElementID, Arg1, Arg2
    On Error GoTo ErrH:
    If (lElementID = 0) And (Arg1 = 0) And (Arg2 = 0) Then Exit Sub

'---- Identifies if textbox already exists
    On Error Resume Next
    Set oTxtbox = Me.ParentMap.MapSheet.Shapes(sTXTBXNAME)
    Err.Clear: On Error GoTo ErrH:

'---- if mouse moves over series or datalabels
    If lElementID = xlSeries Or lElementID = xlDataLabel Then
        
    '-- Sets textbox and textbox settings
        If oTxtbox Is Nothing Then
            Set oTxtbox = Me.ParentMap.MapShapesDrawer.DrawMapShape( _
                peOBJ_DRAWER_SHPTYPE_TEXTBOX, msoTextOrientationHorizontal, x, y, 10, 10)
            With oTxtbox
                .Name = sTXTBXNAME
                .Fill.Solid
                .Fill.ForeColor.SchemeColor = 9
                .Line.DashStyle = msoLineSolid
                .ZOrder msoBringToFront
                .TextFrame2.WordWrap = msoFalse
                .TextFrame2.AutoSize = msoAutoSizeShapeToFitText
                With .TextFrame.Characters
                With .Font
                    .Name = "Arial"
                    .Size = 8
                    .ColorIndex = 16
                End With
                End With
            End With
        End If
              
        With Me.ParentMap
    '-- Sets textbox text
            sDataID = Me.DataSeriesCollection(Arg1).MxPoints(Arg2).InstanceUID
            sTypeID = .DataShapeTypes.DataShapeTypeTokenTypeIDs(sDataID)
            sDataLbl = .DataShapeTypes(sTypeID).Tokens(sDataID).DataLabel
            sDataTxt = Format(.Data(sDataID, ParentDataKey), .Parent.DefaultNumberFormat)
            Me.ParentMap.MapSheet.Shapes(sTXTBXNAME).TextFrame.Characters.Text = _
                Me.Parent.GetLabelFromShapeID & vbCrLf & sDataLbl & " : " & sDataTxt
        End With
    '-- Sets textbox position
        Const dblHOVERMARGIN As Double = 10 'N.B: constant ; gap below the X axis
        With Me.Chart.PlotArea
            oTxtbox.top = Me.Parent.BuiltInShapeObj.top + .InsideTop + .InsideHeight + dblHOVERMARGIN
            oTxtbox.Left = Me.Parent.BuiltInShapeObj.Left + .InsideLeft + (.InsideWidth - oTxtbox.Width) / 2
        End With

'---- else deletes textbox if exists
    Else
        If Not oTxtbox Is Nothing Then oTxtbox.Delete
    End If

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxDataChart.cpChart_MouseMove", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
   
   #If mxDEBUG Then
   plDataChartInstances = plDataChartInstances + 1
   #End If
   
   Set Me.DataSeriesCollection = New mxDataSeriesCollection
   If Not cpDataSeriesCollection Is Nothing Then Set cpDataSeriesCollection.Parent = Me
   
   Set Me.DataSeriesLabels = New mxDataSeriesLabels
   If Not cpDataSeriesLabels Is Nothing Then Set cpDataSeriesLabels.Parent = Me

End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plDataChartInstances = plDataChartInstances - 1
    #End If
End Sub
