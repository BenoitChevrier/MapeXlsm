VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxUfCtrlEventsHFormatting2"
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
' Class name    :   mxUfCtrlEventsHFormatting2
' Hierarchy     :   ThisWorkbook > mxMaps > mxMap > mxUForms > mxUForm > mxUfCtrlEventsHFormatting2
' Purpose       :   Per-userform control-event action handler for ufFormatting2
' Depends on    :   mxUfCtrlEventsHandlerI, mxUForm, mxMap, mxMapIDsHandler, mxBackgroundShape, mxDataShapeType,
'                   mxDataShapeTypeToken, mxGeoCodedShape, mxSectorShape, gpcSortableList, mxUfCtrlEventsBridge, MSForms
' Implements    :   mxUfCtrlEventsHandlerI
'------------------------------------------------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' ParentMxUForm                         mxUForm                             Read-Write  : owning userform wrapper (set via the mxUfCtrlEventsHandlerI contract)
' ParentMap                             mxMap                               Read-Only   : shortcut for ParentMxUForm.ParentMap
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : shortcut for ParentMxUForm.MapIDsHandler
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' === Interface entry (mxUfCtrlEventsHandlerI)
' Private mxUfCtrlEventsHandlerI_HandleControlEvent  : dispatches a control event, by eventName, to a Route* router
'
' === Routers
' Private RouteChkBoxClick            (ByVal oCtrl As MSForms.control)                      : routes a checkbox Click to its action
' Private RouteChkBoxMouseUp          (ByVal oCtrl As MSForms.control, _
'                                      ByVal avArgs As Variant)                             : routes a checkbox MouseUp to its action
' Private RouteCmbBoxChange           (ByVal oCtrl As MSForms.control)                      : routes a combobox Change to its action
' Private RouteCmdBtnClick            (ByVal oCtrl As MSForms.control)                      : routes a command-button Click to its action
' Private RouteCLstBxBeforeDragOver   (ByVal oCtrl As MSForms.control)                      : routes a listbox BeforeDragOver to its action
' Private RouteCLstBxBeforeDropOrPaste(ByVal oCtrl As MSForms.control, _
'                                      ByVal avArgs As Variant)                             : routes a listbox BeforeDropOrPaste to its action
' Private RouteCLstBxMouseMove        (ByVal oCtrl As MSForms.control, _
'                                      ByVal avArgs As Variant)                             : routes a listbox MouseMove to its action
' Private RouteCMltpgChange           (ByVal oCtrl As MSForms.control)                      : routes a multipage Change to its action
' Private RouteCMltpgMouseDown        (ByVal oCtrl As MSForms.control)                      : routes a multipage MouseDown to its action
' Private RouteCOptBtClick            (ByVal oCtrl As MSForms.control)                      : routes an option-button Click to its action
' Private RouteCSpBtnChange           (ByVal oCtrl As MSForms.control)                      : routes a spinbutton Change to its action
' Private RouteCSclBrChange           (ByVal oCtrl As MSForms.control)                      : routes a scrollbar Change to its action
' Private RouteCTxBoxChange           (ByVal oCtrl As MSForms.control)                      : routes a textbox Change to its action
' Private RouteCTxBoxKeyDown          (ByVal oCtrl, ByVal avArgs)                           : routes a textbox KeyDown to its action
'
' === Actions - ChkBox_Click
' Private BackVis                     (ByVal oArgCtrl As MSForms.control)                   : background frame visibility
' Private ClrRegm                     (ByVal oArgCtrl As MSForms.control)                   : coloring by groups rather than by sectors
' Private ClrRvrs                     (ByVal oArgCtrl As MSForms.control)                   : colors in reverse order
' Private FillVis                     (ByVal oArgCtrl As MSForms.control)                   : fill visibility (sector / background / data)
' Private GObjLbl                     (ByVal oArgCtrl As MSForms.control)                   : shows or hides the geocoded objects' labels
' Private LDtaLgd                     (ByVal oArgCtrl As MSForms.control)                   : data-chart legend labels visibility
' Private LDtaNme                     (ByVal oArgCtrl As MSForms.control)                   : data-name labels visibility
' Private LFilVis                     (ByVal oArgCtrl As MSForms.control)                   : label fill visibility
' Private LgdUniq                     (ByVal oArgCtrl As MSForms.control)                   : one legend for the whole chart (graduated types)
' Private LLneVis                     (ByVal oArgCtrl As MSForms.control)                   : label line (border) visibility
' Private LineVis                     (ByVal oArgCtrl As MSForms.control)                   : line visibility
' Private LgndVis                     (ByVal oArgCtrl As MSForms.control)                   : legend visibility
' Private LblPcnt                     (ByVal oArgCtrl As MSForms.control)                   : percentage labels visibility
' Private LblVlue_ChkBox              (ByVal oArgCtrl As MSForms.control)                   : value labels visibility
' Private LblVisb                     (ByVal oArgCtrl As MSForms.control)                   : labels visibility
' Private RvrsVis                     (ByVal oArgCtrl As MSForms.control)                   : rivers visibility
' Private SeasVis                     (ByVal oArgCtrl As MSForms.control)                   : seas visibility
' Private TFilVis                     (ByVal oArgCtrl As MSForms.control)                   : title fill visibility
' Private TLneVis                     (ByVal oArgCtrl As MSForms.control)                   : title line (border) visibility
' Private MainSct                     (ByVal oArgCtrl As MSForms.control)                   : main-sector shape toggle
' Private TxtVisb                     (ByVal oArgCtrl As MSForms.control)                   : text visibility
' Private ShpVisb_Click               (ByVal oArgCtrl As MSForms.control)                   : shape visibility
' Private TtlVisb                     (ByVal oArgCtrl As MSForms.control)                   : title visibility
'
' === Actions - ChkBox_MouseUp
' Private ShpVisb_MouseUp             (ByVal oArgCtrl As MSForms.control, _
'                                      ByVal args As Variant)                               : shape visibility (tri-state via MouseUp)
'
' === Actions - CmdBtn_Click
' Private BlnkSec                     (ByVal oArgCtrl As MSForms.control)                   : blanks (uncolors) the sectors
' Private FillCol                     (ByVal oArgCtrl As MSForms.control)                   : fill color picker
' Private FntColr                     (ByVal oArgCtrl As MSForms.control)                   : font color picker
' Private GObjDel                     (ByVal oArgCtrl As MSForms.control)                   : deletes a geocoded object
' Private GObjIns                     (ByVal oArgCtrl As MSForms.control)                   : inserts a geocoded object
' Private GObjRep                     (ByVal oArgCtrl As MSForms.control)                   : replaces a geocoded object
' Private GrpCalc                     (ByVal oArgCtrl As MSForms.control)                   : applies the group calculation of a frame
' Private LFilCol                     (ByVal oArgCtrl As MSForms.control)                   : label fill color picker
' Private LFntClr                     (ByVal oArgCtrl As MSForms.control)                   : label font color picker
' Private LgdRlyt                     (ByVal oArgCtrl As MSForms.control)                   : re-lays out the legends, Map tab
' Private LineCol                     (ByVal oArgCtrl As MSForms.control)                   : line color picker
' Private LLneCol                     (ByVal oArgCtrl As MSForms.control)                   : label line color picker
' Private ClcBnds                     (ByVal oArgCtrl As MSForms.control)                   : applies the color quantiles
' Private SetPosn                     (ByVal oArgCtrl As MSForms.control)                   : applies the shape position
' Private ShapeUp                     (ByVal oArgCtrl As MSForms.control)                   : moves the shape up in z-order
' Private ShpDown                     (ByVal oArgCtrl As MSForms.control)                   : moves the shape down in z-order
' Private TFilCol                     (ByVal oArgCtrl As MSForms.control)                   : title fill color picker
' Private TFntClr                     (ByVal oArgCtrl As MSForms.control)                   : title font color picker
' Private TLneCol                     (ByVal oArgCtrl As MSForms.control)                   : title line color picker
'
' === Actions - CmbBox_Change
' Private ClasfTp                     (ByVal oArgCtrl As MSForms.control)                   : classification method
' Private ClrSchm                     (ByVal oArgCtrl As MSForms.control)                   : color scheme, preset or Custom
' Private LgdText                     (ByVal oArgCtrl As MSForms.control)                   : what a group-level legend writes : values, groups or both
' Private PaletTp                     (ByVal oArgCtrl As MSForms.control)                   : palette type
' Private GrpList                     (ByVal oArgCtrl As MSForms.control)                   : a group-calculation list changed (mode, level, weight)
' Private PositnH                     (ByVal oArgCtrl As MSForms.control)                   : horizontal relative position
' Private PositnP                     (ByVal oArgCtrl As MSForms.control)                   : reference (parent) position
' Private PositnV                     (ByVal oArgCtrl As MSForms.control)                   : vertical relative position
' Private GObjSrc                     (ByVal oArgCtrl As MSForms.control)                   : geocoded-object source
'
' === Actions - COptBt_Click
' Private LbAWdth                     (ByVal oArgCtrl As MSForms.control)                   : label auto-width
' Private LbMWdth                     (ByVal oArgCtrl As MSForms.control)                   : label manual-width
' Private LblPcnt_COptBt              (ByVal oArgCtrl As MSForms.control)                   : percentage-label mode
' Private LblPos1                     (ByVal oArgCtrl As MSForms.control)                   : label position 1
' Private LblPos2                     (ByVal oArgCtrl As MSForms.control)                   : label position 2
' Private LblPos3                     (ByVal oArgCtrl As MSForms.control)                   : label position 3
' Private LblPos4                     (ByVal oArgCtrl As MSForms.control)                   : label position 4
' Private LblVlue_COptBt              (ByVal oArgCtrl As MSForms.control)                   : value-label mode
' Private LgdZone                     (ByVal oArgCtrl As MSForms.control)                   : legend zone position, Map tab (the four LgdZon<n>)
' Private LongLbl                     (ByVal oArgCtrl As MSForms.control)                   : long label
' Private ShrtLbl                     (ByVal oArgCtrl As MSForms.control)                   : short label
'
' === Actions - CSpBtn_Change
' Private BChtGap                     (ByVal oArgCtrl As MSForms.control)                   : bar-chart gap width
' Private BrWidth                     (ByVal oArgCtrl As MSForms.control)                   : border / line width
' Private TFntSiz                     (ByVal oArgCtrl As MSForms.control)                   : title font size
' Private LFntSiz                     (ByVal oArgCtrl As MSForms.control)                   : label font size
' Private SetCoef                     (ByVal oArgCtrl As MSForms.control)                   : scaling coefficient
' Private OffsetH                     (ByVal oArgCtrl As MSForms.control)                   : horizontal offset
' Private OffsetV                     (ByVal oArgCtrl As MSForms.control)                   : vertical offset
' Private ColrLum                     (ByVal oArgCtrl As MSForms.control)                   : color contrast (Custom)
' Private Complxt                     (ByVal oArgCtrl As MSForms.control)                   : shape complexity (points count)
' Private ColrCnt                     (ByVal oArgCtrl As MSForms.control)                   : colors count
' Private DgtsCnt                     (ByVal oArgCtrl As MSForms.control)                   : decimal digits count
' Private FntSize                     (ByVal oArgCtrl As MSForms.control)                   : font size
' Private IntvCnt                     (ByVal oArgCtrl As MSForms.control)                   : intervals per side (fixed intervals)
' Private LbMWdth_CspBtn              (ByVal oArgCtrl As MSForms.control)                   : label manual width
' Private LgdOrdr                     (ByVal oArgCtrl As MSForms.control)                   : legend order
'
' === Actions - CSclBr_Change
' Private ColrHue                     (ByVal oArgCtrl As MSForms.control)                   : color hue
' Private ClrHue2                     (ByVal oArgCtrl As MSForms.control)                   : second color hue
'
' === Actions - CTxBox_Change
' Private PivotVl                     (ByVal oArgCtrl As MSForms.control)                   : pivot value (fixed intervals)
' Private IntvSiz                     (ByVal oArgCtrl As MSForms.control)                   : interval size (fixed intervals)
' Private BndValN                     (ByVal oArgCtrl As MSForms.control)                   : a class threshold typed by hand
'
' === Actions - CTxBox_KeyDown
' Private LgdTitl                     (ByVal oArgCtrl, ByVal avArgs)                        : legend title override, applied on Enter
'
' === Actions - CMltpg_Change
' Private Actions_Change              (ByVal oArgCtrl As MSForms.control)                   : 'Actions' tab change
' Private Objects_Change              (ByVal oArgCtrl As MSForms.control)                   : 'Objects' tab change
' Private AllShps_Change              (ByVal oArgCtrl As MSForms.control)                   : 'AllShapes' tab change
' Private AllLvls_Change              (ByVal oArgCtrl As MSForms.control)                   : 'AllLevels' tab change
'
' === Actions - CMltpg_MouseDown
' Private AllShps_MouseDown           (ByVal oArgCtrl As MSForms.control)                   : 'AllShapes' tab MouseDown
' Private AllLvls_MouseDown           (ByVal oArgCtrl As MSForms.control)                   : 'AllLevels' tab MouseDown
' Private Objects_MouseDown           (ByVal oArgCtrl As MSForms.control)                   : 'Objects' tab MouseDown
' Private Actions_MouseDown           (ByVal oArgCtrl As MSForms.control)                   : 'Actions' tab MouseDown
'
' === Actions - CLstBx drag&drop (shape order)
' Private ShpOrdr_BeforeDragOver      (ByVal oCtrl As MSForms.control)                      : forwards BeforeDragOver to CtrlEventsBridge
' Private ShpOrdr_BeforeDropOrPaste   (ByVal oCtrl As MSForms.control, _
'                                      ByVal avArgs As Variant)                             : forwards BeforeDropOrPaste to CtrlEventsBridge
' Private ShpOrdr_MouseMove           (ByVal oCtrl As MSForms.control, _
'                                      ByVal avArgs As Variant)                             : forwards MouseMove to CtrlEventsBridge
' Private ShpOrdr_AfterDragAndDrop    (ByVal oCtrl As MSForms.control)                      : re-orders the shapes' z-order per the reordered list
'
' === Helpers
' Private HandlePreviousPageControls  (ByRef oProcessedMultiPage As MSForms.MultiPage)      : saves then clears the previous page's controls
' Private SetControlsAtPageLoading    (ByRef oCurrentMultipage As MSForms.MultiPage, _
'                                      ByRef oArgCtrl As MSForms.control)                   : initializes or reloads a page's controls
' Private InitPositionComboBoxes      (ByRef oCurrentMultipage As Object)                   : fills the position comboboxes
' Private InitOrderListBoxes          (ByRef oCurrentMultipage As MultiPage)                : fills the shape-order listboxes (sorted by z-order)
' Private InitSpinButtonsLabels       (ByRef oCurrentMultipage As MultiPage)                : sets the spinbuttons' value labels
' Private InitDShapeLabelPositionOptBtns()                                                  : sets the data-label position option buttons per chart type
' Private InitColoringComboBoxes      (ByRef oContainer As Object)                          : fills the classification and palette combos under a container
' Private FillColoringCombos          (ByRef oCtrls As Object)                              : recursive worker of InitColoringComboBoxes
' Private FillLegendTextCombo         (ByRef oCmbBox As MSForms.ComboBox)                   : lists the three texts of a group-level legend
' Private SyncColoringControls        (ByRef oContainer As Object)                          : syncs the coloring controls under a container with the map's state
' Private SyncColoringCombos          (ByRef oCtrls As Object)                              : recursive worker of SyncColoringControls
' Private ValidateColoringInputs      (ByVal iSctrsLayerNbr As Integer, _
'                                      ByVal sLvl As String) As Boolean                     : checks the color bound fields are filled
' Private FillSchemeComboBox          (ByRef oCmbBox As MSForms.ComboBox, _
'                                      ByVal ePalette As peFCT_UFFRMT_CPALETTE_OPTIONS)     : lists a family's schemes in a combo
' Private ShowPaletteSwatches         (ByVal iSctrsLayerNbr As Integer, _
'                                      ByVal sLvl As String)                                : the level's color scale as a row of swatches
' Private SyncPaletteControls         (ByVal iSctrsLayerNbr As Integer, _
'                                      ByVal sLvl As String)                                : sets a level's palette controls as its family requires
' Private ShowClassificationState     (ByVal iSctrsLayerNbr As Integer, _
'                                      ByRef oArgCtrl As MSForms.control)                   : computes color class bounds and updates the textboxes
' Private IsAnyLevelColoredByGroup   (ByVal iSctrsLayerNbr As Integer) As Boolean          : True when a level of the layer is colored by group
' Private SyncClassificationControls  (ByVal iSctrsLayerNbr As Integer, _
'                                      ByVal sLvl As String)                                : sets a level's classification controls as its method requires
' Private ShowColorsCount             (ByVal iSctrsLayerNbr As Integer, _
'                                      ByVal sLvl As String)                                : shows a level's colors count, its spin capped at the group level
' Private FitClassificationParameters (ByRef oMltpg As MSForms.MultiPage, _
'                                      ByVal sLvlType As String)                            : fits the parameters multipage to its active page
' Private RecomputeFixedIntervals     (ByVal iSctrsLayerNbr As Integer, _
'                                      ByVal sLvl As String)                                : recomputes a level after a fixed-intervals parameter changed
' Private BuildColorsBoundsTextBoxes  (ByVal iSctrsLayerNbr As Integer, _
'                                      ByVal sLvl As String, _
'                                      ByVal iColorsCount As Integer)                       : (re)builds a level's threshold rows (label + textbox)
' Private RefreshColorsBoundsLabels   (ByVal iSctrsLayerNbr As Integer, _
'                                      ByVal sLvl As String)                                : refreshes the threshold labels in place
' Private UpdateColorsBoundsTextBoxes (ByVal iSctrsLayerNbr As Integer, _
'                                      ByVal sSectLevel As String)                          : fills the colors values textboxes
' Private TestCircularityInPositions  (ByVal sCurrentPosCmbBoxName As String, _
'                                      ByVal sTargetPosID As String) As Boolean             : detects a circular relative-position reference
' Private SyncGroupCalcCombos         (ByRef oCtrls As Object)                              : sets the group-calculation lists to the map's settings
' Private GetGroupCalcCombos          (ByVal oContainer As Object, _
'                                      ByRef oModeCombo As Object, _
'                                      ByRef oLevelCombo As Object, _
'                                      ByRef oWeightCombo As Object)                        : the three lists of a group-calculation frame
' Private SelectGroupCalcRow          (ByVal oCombo As Object, ByVal lColumn As Long, _
'                                      ByVal sKey As String, ByVal sToken As String)        : selects the row holding a key ; raises when none
' Private ShowGroupWeightState        (ByVal oModeCombo As Object, _
'                                      ByVal oWeightCombo As Object)                        : the weight list is enabled for a weighted average only
' Private ResolveLegendSource         (ByVal sName As String, _
'                                      ByRef sTypeUID As String, _
'                                      ByRef sToken As String, _
'                                      ByRef sLevel As String) As Boolean                   : the legend source (type, token, level) of a control or page
' Private SyncLegendControls          (ByRef oTokenPage As MSForms.Page)                    : sets a token page's legend controls to the model's state
' Private LegendsOfVisibilityBox      (ByVal sLvl As String, ByVal sTokID As String) As Collection
'                                                                                           : the legends a visibility box hides and shows with its shapes
' Private SetLegendOrderSpinMax       (ByVal oArgCtrl As MSForms.control)                   : the ceiling of a legend page's order spin = the shown legends count
' Private ApplySectorTextPart         (ByVal oArgCtrl As MSForms.control)                   : shows / hides the label or value part of a level's sector shapes
' Private RefreshLegendsOfControl     (ByVal oCtrl As MSForms.control)                      : redraws the legends of the type a control acts on
' Private MirrorChartPage             (ByVal oCtrl As MSForms.control)                      : puts a chart's data pages in line with its chart page
' Private CopyChartPageControls       (ByVal sLvl As String, _
'                                      ByVal sChartToken As String, _
'                                      ByVal sDataToken As String, _
'                                      ByVal bUnsavedOnly As Boolean)                       : copies a chart page's controls to one data page
' Private MirroredControlPrefixes     () As Variant                                         : the prefixes of the controls a chart page shares with its data pages
' Private PushLegendNumberFormat      (ByVal oArgCtrl As MSForms.control, _
'                                      ByVal bPercent As Boolean, _
'                                      Optional ByVal vDigits As Variant)                   : hands a level's number format to its legend
' Private SetControlPrefix            (ByVal eCtlType As peCTL_ALLUFS_CTLTYPES, _
'                                      Optional ByVal eFunctions As peCTL_ALLUFS_CTLFCTNS) As String : the control-name prefix for a type/function
' Private SetControl                  (ByVal eCtlType As peCTL_ALLUFS_CTLTYPES, _
'                                      ByVal eFunctions As peCTL_ALLUFS_CTLFCTNS, _
'                                      ByVal sLevelType As String) As MSForms.control       : the control for a type/function/level
' Private SetControlsEnabled          (ByRef oCtrls As Object, ByVal bEnabled As Boolean)   : sets Enabled on every control of a collection, at any depth
' Private UngroupMapForGeocoding      () As Boolean                                         : ungroups the map with the user's consent, or postpones
' Private PickBackFrameColor          (ByVal ePart As peFCT_CLRPCK_OBJTYPES) As Boolean     : the color dialog on the background frame
' Private TickVisibleBox              (ByVal eFunction As peCTL_ALLUFS_CTLFCTNS, _
'                                      ByVal oArgCtrl As MSForms.control)                   : ticks the box of a fill or line just colored
' Private GetText                     (ByVal sText As String)                               : localized text for a string ID (MapsLocalizer wrapper)
'--------------------------------------

Option Explicit

Implements mxUfCtrlEventsHandlerI


'----- Class properties variables
Private cpParentMxUForm                 As mxUForm

'---- Class variables
Private ctCtlPrpts As ctCtlProperties

'---- Class types
Private Type ctCtlProperties
    sCtlType                            As String
    sCtlFunction                        As String
    sDShpType                           As String
    sDShpTypeTokenID                    As String
    iDShpTypeTokenIDSerial              As Integer
    sLvl                                As String
End Type

'----- Class constants
'-- Selection-pane-free geometry of the classification zone, in points
Private Const ciMLTPG_INNERPADDING      As Single = 4
Private Const ciMLTPG_GAP               As Single = 6
'-- Palette swatches : the strip of the Fill page, and the hue swatches (OKLCH lightness and chroma
'   that show a hue plainly)
Private Const csngSWATCH_GAP            As Single = 2
Private Const csngSWATCH_MAXWIDTH       As Single = 18
Private Const cdblHUESWATCH_L           As Double = 0.7
Private Const cdblHUESWATCH_C           As Double = 0.14
Private Const csSCHEME_TEXTKEY          As String = "UFM_UFFORMTG_CTL_VLUE_SCHM"

Private Const ciCTL_UFFORMTG_CMBBOX_POSN_INDEXNOCHANGE As Integer = 0


'----------------------------------------------------------
' Properties (inherited)
'----------------------------------------------------------

''''''''''''''
' ParentMxUForm
''''''''''''''
Private Property Set mxUfCtrlEventsHandlerI_ParentMxUForm(ByVal mxUf As mxUForm)
    Set cpParentMxUForm = mxUf
End Property

Private Property Get mxUfCtrlEventsHandlerI_ParentMxUForm() As mxUForm
    Set mxUfCtrlEventsHandlerI_ParentMxUForm = cpParentMxUForm
End Property

Public Property Get ParentMxUForm() As mxUForm
    Set ParentMxUForm = cpParentMxUForm
End Property

''''''''''''''
' ParentMap
''''''''''''''
Private Property Get mxUfCtrlEventsHandlerI_ParentMap() As mxMap
    Set mxUfCtrlEventsHandlerI_ParentMap = cpParentMxUForm.ParentMap
End Property

Public Property Get ParentMap() As mxMap
    Set ParentMap = mxUfCtrlEventsHandlerI_ParentMap
End Property

''''''''''''''
' MapIDsHandler
''''''''''''''
Private Property Get mxUfCtrlEventsHandlerI_MapIDsHandler() As mxMapIDsHandler
    Set mxUfCtrlEventsHandlerI_MapIDsHandler = cpParentMxUForm.MapIDsHandler
End Property

Public Property Get MapIDsHandler() As mxMapIDsHandler
    Set MapIDsHandler = mxUfCtrlEventsHandlerI_MapIDsHandler
End Property


'----------------------------------------------------------
' Methods (inherited)
'----------------------------------------------------------

''''''''''''''
' HandleControlEvent
''''''''''''''
Private Sub mxUfCtrlEventsHandlerI_HandleControlEvent( _
    ByVal eventName As String, _
    ByVal oCtrl As MSForms.control, _
    Optional ByVal avArgs As Variant)

    On Error GoTo ErrH:

    If Me.ParentMxUForm.SuppressControlEvents Then
        If eventName <> "CMltpg_Change" Then Exit Sub
    End If
    
    With Me.MapIDsHandler
        ctCtlPrpts.sCtlType = .GetControlType(oCtrl.Name)
        ctCtlPrpts.sCtlFunction = .GetControlFunction(oCtrl.Name)
        ctCtlPrpts.sLvl = .GetLvlFromID(oCtrl.Name)
        ctCtlPrpts.sDShpTypeTokenID = .GetDataShapeTypeTokenID(oCtrl.Name)
        ctCtlPrpts.sDShpType = .GetDataShapeTypeFromID(oCtrl.Name)
        On Error Resume Next
        ctCtlPrpts.iDShpTypeTokenIDSerial = CInt(.GetIDSerialNumber(oCtrl.Name))
        Err.Clear: On Error GoTo ErrH:
    End With

    Select Case eventName

        Case "ChkBox_Click":             RouteChkBoxClick oCtrl
        Case "ChkBox_MouseUp":           RouteChkBoxMouseUp oCtrl, avArgs
        Case "CmbBox_Change":            RouteCmbBoxChange oCtrl
        Case "CmdBtn_Click":             RouteCmdBtnClick oCtrl
        Case "CLstBx_BeforeDragOver":    RouteCLstBxBeforeDragOver oCtrl
        Case "CLstBx_BeforeDropOrPaste": RouteCLstBxBeforeDropOrPaste oCtrl, avArgs
        Case "CLstBx_MouseMove":         RouteCLstBxMouseMove oCtrl, avArgs
        Case "CMltpg_Change":            RouteCMltpgChange oCtrl
        Case "CMltpg_MouseDown":         RouteCMltpgMouseDown oCtrl
        Case "COptBt_Click":             RouteCOptBtClick oCtrl
        Case "CSpBtn_Change":            RouteCSpBtnChange oCtrl
        Case "CSclBr_Change":            RouteCSclBrChange oCtrl
        Case "CTxBox_Change":            RouteCTxBoxChange oCtrl
        Case "CTxBox_KeyDown":           RouteCTxBoxKeyDown oCtrl, avArgs
    
    End Select

'---- What a chart page just did to all its series shows on their pages
    Select Case eventName
        Case "ChkBox_Click", "COptBt_Click", "CSpBtn_Change"
            MirrorChartPage oCtrl
        Case "CmdBtn_Click"     'a color button ticks its visibility box with events off
            If Me.MapIDsHandler.IsControlFunction(oCtrl.Name, peFillCol) _
               Or Me.MapIDsHandler.IsControlFunction(oCtrl.Name, peLineCol) Then MirrorChartPage oCtrl
    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.mxUfCtrlEventsHandlerI_HandleControlEvent", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Methods : sub-dispatchers
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Routes a checkbox Click to the ufFormatting2 action matching the
'                   control function (ctCtlPrpts.sCtlFunction).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl - the control that raised the event
'----------------------------------------------------------
Private Sub RouteChkBoxClick(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

    Select Case ctCtlPrpts.sCtlFunction

        Case "BackVis":  BackVis oCtrl
        Case "ClrRegm":  ClrRegm oCtrl
        Case "ClrRvrs":  ClrRvrs oCtrl
        Case "FillVis":  FillVis oCtrl
        Case "GObjLbl":  GObjLbl oCtrl
        Case "LDtaLgd":  LDtaLgd oCtrl
        Case "LDtaNme":  LDtaNme oCtrl
        Case "LblPcnt":  LblPcnt oCtrl
        Case "LblVlue":  LblVlue_ChkBox oCtrl
        Case "LblVisb":  LblVisb oCtrl
        Case "LFilVis":  LFilVis oCtrl
        Case "LgdUniq":  LgdUniq oCtrl
        Case "LgndVis":  LgndVis oCtrl
        Case "LineVis":  LineVis oCtrl
        Case "LLneVis":  LLneVis oCtrl
        Case "MainSct":  MainSct oCtrl
        Case "RvrsVis":  RvrsVis oCtrl
        Case "SeasVis":  SeasVis oCtrl
        Case "ShpVisb":  ShpVisb_Click oCtrl
        Case "TFilVis":  TFilVis oCtrl
        Case "TLneVis":  TLneVis oCtrl
        Case "TtlVisb":  TtlVisb oCtrl
        Case "TxtVisb":  TxtVisb oCtrl

    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.RouteChkBoxClick", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Routes a checkbox MouseUp to the ufFormatting2 action matching the
'                   control function (ctCtlPrpts.sCtlFunction).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl  - the control that raised the event
'                   avArgs - the extra event args (Variant array)
'----------------------------------------------------------
Private Sub RouteChkBoxMouseUp(ByVal oCtrl As MSForms.control, ByVal avArgs As Variant)

    On Error GoTo ErrH:

    Select Case ctCtlPrpts.sCtlFunction

        Case "ShpVisb":  ShpVisb_MouseUp oCtrl, avArgs

    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.RouteChkBoxMouseUp", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Routes a combobox Change to the ufFormatting2 action matching the
'                   control function (ctCtlPrpts.sCtlFunction).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl - the control that raised the event
'----------------------------------------------------------
Private Sub RouteCmbBoxChange(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

    Select Case ctCtlPrpts.sCtlFunction

        Case "ClasfTp":  ClasfTp oCtrl
        Case "ClrSchm":  ClrSchm oCtrl
        Case "LgdText":  LgdText oCtrl
        Case "PaletTp":  PaletTp oCtrl
        Case "GrpCalc", "GrpLevl", "GrpWght":  GrpList oCtrl
        Case "PositnH":  PositnH oCtrl
        Case "PositnP":  PositnP oCtrl
        Case "PositnV":  PositnV oCtrl
        Case "GObjSrc":  GObjSrc oCtrl

    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.RouteCmbBoxChange", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Routes a command-button Click to the ufFormatting2 action matching the
'                   control function (ctCtlPrpts.sCtlFunction).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl - the control that raised the event
'----------------------------------------------------------
Private Sub RouteCmdBtnClick(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

    Select Case ctCtlPrpts.sCtlFunction

        Case "BlnkSec":  BlnkSec oCtrl
        Case "FillCol":  FillCol oCtrl
        Case "FntColr":  FntColr oCtrl
        Case "GObjIns":  GObjIns oCtrl
        Case "GObjDel":  GObjDel oCtrl
        Case "GObjRep":  GObjRep oCtrl
        Case "GrpCalc":  GrpCalc oCtrl
        Case "LFilCol":  LFilCol oCtrl
        Case "LFntClr":  LFntClr oCtrl
        Case "LgdRlyt":  LgdRlyt oCtrl
        Case "LineCol":  LineCol oCtrl
        Case "LLneCol":  LLneCol oCtrl
        Case "ClcBnds":  ClcBnds oCtrl
        Case "SetPosn":  SetPosn oCtrl
        Case "ShapeUp":  ShapeUp oCtrl
        Case "ShpDown":  ShpDown oCtrl
        Case "TFilCol":  TFilCol oCtrl
        Case "TFntClr":  TFntClr oCtrl
        Case "TLneCol":  TLneCol oCtrl

    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.RouteCmdBtnClick", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Routes a listbox BeforeDragOver to the ufFormatting2 action matching the
'                   control function (ctCtlPrpts.sCtlFunction).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl - the control that raised the event
'----------------------------------------------------------
Private Sub RouteCLstBxBeforeDragOver(ByVal oCtrl As MSForms.control)
    
    On Error GoTo ErrH:
    
    Select Case ctCtlPrpts.sCtlFunction
    
        Case "ShpOrdr": ShpOrdr_BeforeDragOver oCtrl
    
    End Select
    
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.RouteCLstBxBeforeDragOver", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Routes a listbox BeforeDropOrPaste to the ufFormatting2 action matching the
'                   control function (ctCtlPrpts.sCtlFunction).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl  - the control that raised the event
'                   avArgs - the extra event args (Variant array)
'----------------------------------------------------------
Private Sub RouteCLstBxBeforeDropOrPaste(ByVal oCtrl As MSForms.control, ByVal avArgs As Variant)
    
    On Error GoTo ErrH:
    
    Select Case ctCtlPrpts.sCtlFunction
        
        Case "ShpOrdr"
            ShpOrdr_BeforeDropOrPaste oCtrl, avArgs
            ShpOrdr_AfterDragAndDrop oCtrl
    
    End Select
    
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.RouteCLstBxBeforeDropOrPaste", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Routes a listbox MouseMove to the ufFormatting2 action matching the
'                   control function (ctCtlPrpts.sCtlFunction).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl  - the control that raised the event
'                   avArgs - the extra event args (Variant array)
'----------------------------------------------------------
Private Sub RouteCLstBxMouseMove(ByVal oCtrl As MSForms.control, ByVal avArgs As Variant)

    On Error GoTo ErrH:

    Select Case ctCtlPrpts.sCtlFunction
        Case "ShpOrdr": ShpOrdr_MouseMove oCtrl, avArgs
    End Select
    
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.RouteCLstBxMouseMove", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Routes a multipage Change to the ufFormatting2 action matching the
'                   control function (ctCtlPrpts.sCtlFunction).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl - the control that raised the event
'----------------------------------------------------------
Private Sub RouteCMltpgChange(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

    Select Case ctCtlPrpts.sCtlFunction

        Case "Actions":  Actions_Change oCtrl
        Case "AllLvls":  AllLvls_Change oCtrl
        Case "AllShps":  AllShps_Change oCtrl
        'LblStgs : nothing to do for this function
        Case "Objects":  Objects_Change oCtrl

    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.RouteCMltpgChange", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Routes a multipage MouseDown to the ufFormatting2 action matching the
'                   control function (ctCtlPrpts.sCtlFunction).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl - the control that raised the event
'----------------------------------------------------------
Private Sub RouteCMltpgMouseDown(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

    Select Case ctCtlPrpts.sCtlFunction

        Case "Actions":  Actions_MouseDown oCtrl
        Case "AllShps":  AllShps_MouseDown oCtrl
        Case "AllLvls":  AllLvls_MouseDown oCtrl
        Case "Objects":  Objects_MouseDown oCtrl

    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.RouteCMltpgMouseDown", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Routes a option-button Click to the ufFormatting2 action matching the
'                   control function (ctCtlPrpts.sCtlFunction).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl - the control that raised the event
'----------------------------------------------------------
Private Sub RouteCOptBtClick(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

    Select Case ctCtlPrpts.sCtlFunction

        Case "LbAWdth":  LbAWdth oCtrl
        Case "LbMWdth":  LbMWdth oCtrl
        Case "LblPcnt":  LblPcnt_COptBt oCtrl
        Case "LblPos1":  LblPos1 oCtrl
        Case "LblPos2":  LblPos2 oCtrl
        Case "LblPos3":  LblPos3 oCtrl
        Case "LblPos4":  LblPos4 oCtrl
        Case "LgdZon1", "LgdZon2", "LgdZon3", "LgdZon4":  LgdZone oCtrl
        Case "LblVlue":  LblVlue_COptBt oCtrl
        Case "LongLbl":  LongLbl oCtrl
        Case "ShrtLbl":  ShrtLbl oCtrl

    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.RouteCOptBtClick", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Routes a spinbutton Change to the ufFormatting2 action matching the
'                   control function (ctCtlPrpts.sCtlFunction).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl - the control that raised the event
'----------------------------------------------------------
Private Sub RouteCSpBtnChange(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

    Select Case ctCtlPrpts.sCtlFunction

        Case "BChtGap":  BChtGap oCtrl
        Case "BrWidth":  BrWidth oCtrl
        Case "ColrCnt":  ColrCnt oCtrl
        Case "ColrLum":  ColrLum oCtrl
        Case "Complxt":  Complxt oCtrl
        Case "DgtsCnt":  DgtsCnt oCtrl
        Case "FntSize":  FntSize oCtrl
        Case "IntvCnt":  IntvCnt oCtrl
        Case "LbMWdth":  LbMWdth_CspBtn oCtrl
        Case "LFntSiz":  LFntSiz oCtrl
        Case "LgdOrdr":  LgdOrdr oCtrl
        Case "OffsetH":  OffsetH oCtrl
        Case "OffsetV":  OffsetV oCtrl
        Case "SetCoef":  SetCoef oCtrl
        Case "TFntSiz":  TFntSiz oCtrl

    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.RouteCSpBtnChange", Err.Description, Erl

End Sub


'----------------------------------------------------------
'-- Purpose       : Routes a scrollbar Change to the ufFormatting2 action matching the
'                   control function (ctCtlPrpts.sCtlFunction).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl - the control that raised the event
'----------------------------------------------------------
Private Sub RouteCSclBrChange(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

    Select Case ctCtlPrpts.sCtlFunction

        Case "ColrHue":  ColrHue oCtrl
        Case "ClrHue2":  ClrHue2 oCtrl

    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.RouteCSclBrChange", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Routes a textbox Change to the ufFormatting2 action matching the
'                   control function (ctCtlPrpts.sCtlFunction).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl - the control that raised the event
'----------------------------------------------------------
Private Sub RouteCTxBoxChange(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

    Select Case ctCtlPrpts.sCtlFunction

        Case "PivotVl":  PivotVl oCtrl
        Case "IntvSiz":  IntvSiz oCtrl
        Case Else
            If Left$(ctCtlPrpts.sCtlFunction, 6) = Me.MapIDsHandler.SetControlFunction(peBndVal) Then BndValN oCtrl

    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.RouteCTxBoxChange", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Routes a textbox KeyDown to the ufFormatting2 action matching the
'                   control function (ctCtlPrpts.sCtlFunction).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl  - the control that raised the event
'                   avArgs - Array(KeyCode, Shift)
'----------------------------------------------------------
Private Sub RouteCTxBoxKeyDown(ByVal oCtrl As MSForms.control, ByVal avArgs As Variant)

    On Error GoTo ErrH:

    Select Case ctCtlPrpts.sCtlFunction

        Case "LgdTitl":  LgdTitl oCtrl, avArgs

    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.RouteCTxBoxKeyDown", Err.Description, Erl

End Sub

'----------------------------------------------------------
' Methods : business processes
'----------------------------------------------------------

'--------------------------
' Actions - ChkBox_Click
'--------------------------

''''''''''''''
' BackVis
''''''''''''''
Private Sub BackVis(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    With Me.ParentMxUForm

        If Not .EventsEnabled Then Exit Sub
        
        If .ParentMap.BackgroundShapes.BackFrameShape Is Nothing Then Exit Sub

        .ParentMap.BackgroundShapes.BackFrameShape.Visible = oArgCtrl.Value

        .UpdateControlsTable oArgCtrl

        Dim oCtrl As control
        For Each oCtrl In SetControl( _
                peFrameC, peBackShp, _
                .MapIDsHandler.SetIDLevelID(peBackgroundShapesLevel) _
                & .MapIDsHandler.SetMapShapeType(peBackground, peShape) _
                & .MapIDsHandler.SetDataShapeTypeTokenSerialIDAll).Controls 'FrameC_BackShp_Z_bgdShp_AAA
            If Not oCtrl.Name = oArgCtrl.Name Then oCtrl.Enabled = oArgCtrl.Value
            .UpdateControlsTable oCtrl
        Next

    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.BackVis", Err.Description, Erl

End Sub

''''''''''''''
' ClrRegm
''''''''''''''
Private Sub ClrRegm(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim sLvl     As String
Dim sLvlType As String
Dim iSerial  As Integer
Dim bToGroup As Boolean

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub
    
    sLvl = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name)
    iSerial = CInt(Me.MapIDsHandler.GetIDSerialNumber(oArgCtrl.Name))
    sLvlType = sLvl & Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)
    bToGroup = CBool(oArgCtrl.Value)

'---- Asks only when a data coloring is actually on screen : the level's fill is displayed and
'     it carries class colors (_Color01 > 0). Switching a blank level does not deserve a question
    If bToGroup Then
        If Me.ParentMap.MapColoring.GetFillVisible(iSerial, sLvl) _
           And Me.ParentMap.MapColoring.GetSectorColor(iSerial, sLvl, 1) > 0 Then
            If MsgBox(GetText("UFM_UFFORMTG_MSG_TEXT_OVERWRITEDATACOLORS"), _
                      vbOKCancel + vbExclamation) = vbCancel Then
                Me.ParentMxUForm.EventsEnabled = False
                oArgCtrl.Value = False
                Me.ParentMxUForm.EventsEnabled = True
                Exit Sub
            End If
        End If
    End If

    Me.ParentMap.MapColoring.SetColorRegime iSerial, sLvl, _
        IIf(bToGroup, peFCT_UFFRMT_COLORREGIME_GROUP, peFCT_UFFRMT_COLORREGIME_DATA)

    SyncClassificationControls iSerial, sLvl
    Me.ParentMap.MapColoring.ApplyColoring iSerial, sLvl
    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.ClrRegm", Err.Description, Erl

End Sub

''''''''''''''
' ClrRvrs
''''''''''''''
Private Sub ClrRvrs(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim sLvl    As String
Dim iSerial As Integer

    If Me.ParentMxUForm.EventsEnabled = False Then Exit Sub

    sLvl = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name)
    iSerial = CInt(Me.MapIDsHandler.GetIDSerialNumber(oArgCtrl.Name))

    Me.ParentMap.MapColoring.SetReversed iSerial, sLvl, CBool(oArgCtrl.Value)
    ShowPaletteSwatches iSerial, sLvl
    Me.ParentMap.MapColoring.ApplyColoring CInt(iSerial), sLvl
    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.ClrRvrs", Err.Description, Erl

End Sub

''''''''''''''
' FillVis
''''''''''''''
Private Sub FillVis(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim mxSctShp As Variant 'mxSectorShape
Dim sLvl     As String
Dim sTokID   As String
Dim iSerial  As Integer

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    With Me.MapIDsHandler

        sLvl = .GetLvlFromID(oArgCtrl.Name)
        sTokID = .GetDataShapeTypeTokenID(oArgCtrl.Name)
        If .IsGroupLevel(sLvl) Then sTokID = .GetIDColorTokenFromGroupColorToken(sTokID)

        Select Case True

            Case .IsType(sTokID, peSector, peShape)
                Dim bFillVisible As Boolean
                bFillVisible = oArgCtrl.Value
                For Each mxSctShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sTokID)
                    mxSctShp.BuiltInShapeObj.Fill.Visible = bFillVisible
                Next
            
            Case .IsType(sTokID, peSector, peColor)
                iSerial = CInt(Me.MapIDsHandler.GetIDSerialNumber(oArgCtrl.Name))
                Me.ParentMap.MapColoring.SetFillVisible iSerial, sLvl, CBool(oArgCtrl.Value)
                If oArgCtrl.Value Then
                    Me.ParentMap.MapColoring.ColorSectorsAsSectors iSerial, sLvl, False
                    '-- the fill is back, so is its legend : the marker is the fill visibility
                    Me.ParentMap.LegendShapes.UpdateOneLegendType peOBJ_MTYPES_LGDTYPE_CLASSBOUNDS
                Else
                    Me.ParentMap.MapColoring.UnColorSectorShapes iSerial, sLvl
                End If

            Case .IsType(sTokID, peBackground, peShape)
                If Not Me.ParentMap.BackgroundShapes.BackFrameShape Is Nothing Then _
                    Me.ParentMap.BackgroundShapes.BackFrameShape.Fill.Visible = oArgCtrl.Value

            Case Else
                Me.ParentMap.DataShapes.DataShapesFormatter.SetDShapesFillVisible oArgCtrl

        End Select

    End With

    RefreshLegendsOfControl oArgCtrl

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.FillVis", Err.Description, Erl

End Sub

''''''''''''''
' GObjLbl
''''''''''''''
Private Sub GObjLbl(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    Me.ParentMap.GeocodedShapes.ShowLabels CBool(oArgCtrl.Value)
    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.GObjLbl", Err.Description, Erl

End Sub

''''''''''''''
' LDtaLgd
''''''''''''''
Private Sub LDtaLgd(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    Dim sTokID As String
    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)

    With Me.ParentMap.DataShapes
        If Me.MapIDsHandler.GetMapObjectType(sTokID) = peContainerObjType Then
            .DataShapesFormatter.SetDChartLabelsLegendVisible oArgCtrl, True
        ElseIf Me.MapIDsHandler.GetMapObjectType(sTokID) = peDataObjType Then
            .DataShapesFormatter.SetDChartLabelsLegendVisible oArgCtrl
        End If
    End With

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LDtaLgd", Err.Description, Erl

End Sub

''''''''''''''
' LDtaNme
''''''''''''''
Private Sub LDtaNme(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    Dim sTokID As String
    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)

    With Me.ParentMap.DataShapes
        If Me.MapIDsHandler.GetMapObjectType(sTokID) = peContainerObjType Then
            .DataShapesFormatter.SetDChartLabelsDataNameVisible oArgCtrl, True
        ElseIf Me.MapIDsHandler.GetMapObjectType(sTokID) = peDataObjType Then
            .DataShapesFormatter.SetDChartLabelsDataNameVisible oArgCtrl
        End If
    End With

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LDtaNme", Err.Description, Erl

End Sub

''''''''''''''
' LFilVis
''''''''''''''
Private Sub LFilVis(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    Dim sTokID As String
    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)

    Select Case True
    Case Me.MapIDsHandler.GetMapObjectType(sTokID) = peContainerObjType
        Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartLabelsFillVisible oArgCtrl, True
    Case Me.MapIDsHandler.GetMapObjectType(sTokID) = peDataObjType
        Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartLabelsFillVisible oArgCtrl
    End Select

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LFilVis", Err.Description, Erl

End Sub

''''''''''''''
' LgdUniq
''''''''''''''
Private Sub LgdUniq(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim sTypeUID    As String, sToken As String, sLvl As String
Dim oTokenPage  As MSForms.Page

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    If Not ResolveLegendSource(oArgCtrl.Name, sTypeUID, sToken, sLvl) Then _
        Err.Raise peERR_ERRHDL_CODENBR_LEGENDNOTFOUND, "mxUfCtrlEventsHFormatting2.LgdUniq", "Unregistered legend source : " & oArgCtrl.Name

    Me.ParentMap.LegendShapes.SetGraduatedScope sTypeUID, CBool(oArgCtrl.Value)

'---- The chart page controls address the unified item, or nothing : re-seed them
    Set oTokenPage = oArgCtrl.Parent.Parent.Parent       'Legends page > Actions multipage > token page
    SyncLegendControls oTokenPage
    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LgdUniq", Err.Description, Erl

End Sub

''''''''''''''
' LLneVis
''''''''''''''
Private Sub LLneVis(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    Dim sTokID As String
    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)

    Select Case True
    Case Me.MapIDsHandler.GetMapObjectType(sTokID) = peContainerObjType
        Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartLabelsLineVisible oArgCtrl, True
    Case Me.MapIDsHandler.GetMapObjectType(sTokID) = peDataObjType
        Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartLabelsLineVisible oArgCtrl
    End Select

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LLneVis", Err.Description, Erl

End Sub


''''''''''''''
' LineVis
''''''''''''''
Private Sub LineVis(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim mxSctShp As Variant 'mxSectorShape
Dim mxDShp   As Variant 'mxDataShape
Dim sLvl     As String
Dim sTokID   As String

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    With Me.MapIDsHandler

        sLvl = .GetLvlFromID(oArgCtrl.Name)
        sTokID = .GetDataShapeTypeTokenID(oArgCtrl.Name)
        If .IsGroupLevel(sLvl) Then sTokID = .GetIDColorTokenFromGroupColorToken(sTokID)

        Select Case True

            Case .IsType(sTokID, peSector, peShape)
                Dim bLineVisible As Boolean
                bLineVisible = oArgCtrl.Value
                For Each mxSctShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sTokID)
                    mxSctShp.BuiltInShapeObj.Line.Visible = bLineVisible
                Next

            Case .IsType(sTokID, peBackground, peShape)
                If Not Me.ParentMap.BackgroundShapes.BackFrameShape Is Nothing Then _
                    Me.ParentMap.BackgroundShapes.BackFrameShape.Line.Visible = oArgCtrl.Value
                    
            Case .GetMapObjectType(sTokID) = peContainerObjType, _
                 .IsType(sTokID, peSector, peLabel), _
                 .IsType(sTokID, peLabelShape, peLabel)
                Me.ParentMap.DataShapes.DataShapesFormatter.SetDShapesLineVisible oArgCtrl

            Case .GetMapObjectType(sTokID) = peDataObjType
                Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartSeriesLineVisible oArgCtrl

        End Select

    End With

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl
    
    RefreshLegendsOfControl oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LineVis", Err.Description, Erl

End Sub

''''''''''''''
' LgndVis
''''''''''''''
Private Sub LgndVis(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim sTypeUID    As String, sToken As String, sLvl As String
Dim cLegends    As Collection
Dim mxLeg       As mxLegendShape

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

'---- The control names its source ; an enabled control must find its legend (SyncLegendControls greys it otherwise)
    If Not ResolveLegendSource(oArgCtrl.Name, sTypeUID, sToken, sLvl) Then _
        Err.Raise peERR_ERRHDL_CODENBR_LEGENDNOTFOUND, "mxUfCtrlEventsHFormatting2.LgndVis", "Unregistered legend source : " & oArgCtrl.Name
    Set cLegends = Me.ParentMap.LegendShapes.FindBySource(sTypeUID, sToken, sLvl)
    If cLegends.Count = 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_LEGENDNOTFOUND, "mxUfCtrlEventsHFormatting2.LgndVis", "No legend answers to " & oArgCtrl.Name

'---- Applies, re-layouts (the zone re-packs when an item hides or shows) and persists
    For Each mxLeg In cLegends
        Me.ParentMap.LegendShapes.SetItemVisible mxLeg, CBool(oArgCtrl.Value)    'shown again : last among the shown
    Next
    Me.ParentMap.LegendShapes.OnZonePositionChanged
    '-- the order spin follows : greyed while hidden, its mirror value and ceiling reset (Me>SyncLegendControls)
    SyncLegendControls oArgCtrl.Parent.Parent.Parent        'Legends page > Actions multipage > token page

    mmodCustomRibbon.InvalidateLegendControls
    
    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LgndVis", Err.Description, Erl

End Sub

''''''''''''''
' LblPcnt
''''''''''''''
Private Sub LblPcnt(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim mxSctShp            As Variant 'mxSectorShape
Dim mxDShp              As Variant 'mxDataShape
Dim sLvl                As String
Dim sTokID              As String
Dim sLvlType            As String
Dim sDShpTypeTokenID    As String
Dim iDigits             As Integer
Dim bPercent            As Boolean

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    With Me.MapIDsHandler

        sLvl = .GetLvlFromID(oArgCtrl.Name)
        sTokID = .GetDataShapeTypeTokenID(oArgCtrl.Name)
        If .IsGroupLevel(sLvl) Then sTokID = .GetIDColorTokenFromGroupColorToken(sTokID)
        sLvlType = sLvl & sTokID

        '-- values, not controls : the shapes' SetNumberFormat take an Integer and a Boolean
        iDigits = CInt(SetControl(peCSpBtn, peDgtsCnt, sLvlType).Value)
        bPercent = CBool(oArgCtrl.Value)

        Select Case True

        Case .GetMapObjectType(sTokID) = peDataObjType
            'sectors text
            If .IsType(sTokID, peSector, peShape) Then
                For Each mxSctShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sTokID)
                    mxSctShp.MapShapeText.SetNumberFormat iDigits, bPercent
                Next
            'sectors text (sectors values)
            ElseIf .IsType(sTokID, peSector, peColor) Then
                sDShpTypeTokenID = .GetIDSectorShapeTokenFromColorToken(sTokID)
                For Each mxSctShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sDShpTypeTokenID)
                    mxSctShp.MapShapeText.SetNumberFormat iDigits, bPercent
                Next
                '-- the level's legend reads the format of the values it describes
                PushLegendNumberFormat oArgCtrl, bPercent
            'autonomous labels
            ElseIf .IsType(sTokID, peLabelShape, peLabel) Then
                For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sTokID)
                    mxDShp.SetNumberFormat iDigits, bPercent
                Next
            Else
            'Labels of one data in DataShapes charts
                Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartLabelsTextInPrct oArgCtrl
            End If

        'Labels of all data in DataShapes charts
        Case .GetMapObjectType(sTokID) = peContainerObjType
            Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartLabelsTextInPrct oArgCtrl, True

        End Select

    End With

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl
    
    RefreshLegendsOfControl oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LblPcnt", Err.Description, Erl

End Sub
''''''''''''''
' LblVlue_ChkBox
''''''''''''''
Private Sub LblVlue_ChkBox(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    Dim oCtrl    As MSForms.control
    Dim sTokID   As String
    Dim sLvlType As String

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)
    sLvlType = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name) & sTokID

    With Me.ParentMap.DataShapes

        If Me.MapIDsHandler.GetMapObjectType(sTokID) = peContainerObjType Then
            .DataShapesFormatter.SetDChartLabelsValueVisible oArgCtrl, True
            If oArgCtrl Then
                Set oCtrl = SetControl(peCSpBtn, peDgtsCnt, sLvlType)
                .DataShapesFormatter.SetDChartLabelsNumberFormat oCtrl, True
            End If

        ElseIf Me.MapIDsHandler.GetMapObjectType(sTokID) = peDataObjType Then
            .DataShapesFormatter.SetDChartLabelsValueVisible oArgCtrl
            If oArgCtrl Then
                Set oCtrl = SetControl(peCSpBtn, peDgtsCnt, sLvlType)
                .DataShapesFormatter.SetDChartLabelsNumberFormat oCtrl
            End If
        End If

    End With

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Set oCtrl = SetControl(peLabelC, peDgtsCnt, sLvlType)
    oCtrl.Enabled = oArgCtrl
    Me.ParentMxUForm.UpdateControlsTable oCtrl

    Set oCtrl = SetControl(peCSpBtn, peDgtsCnt, sLvlType)
    oCtrl.Enabled = oArgCtrl
    Me.ParentMxUForm.UpdateControlsTable oCtrl

    Set oCtrl = SetControl(peCLabel, peDgtsCnt, sLvlType)
    oCtrl.Enabled = oArgCtrl
    Me.ParentMxUForm.UpdateControlsTable oCtrl

    Set oCtrl = SetControl(peChkBox, peLblPcnt, sLvlType)
    oCtrl.Enabled = oArgCtrl
    Me.ParentMxUForm.UpdateControlsTable oCtrl
    
    RefreshLegendsOfControl oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LblVlue_ChkBox", Err.Description, Erl

End Sub

''''''''''''''
' LblVisb
''''''''''''''
Private Sub LblVisb(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    Dim oCtrl    As MSForms.control, oCtrl2 As MSForms.control, oCtrl3 As MSForms.control
    Dim oPage    As MSForms.Page
    Dim i        As Long, j As Long
    Dim sLvl     As String
    Dim sTokID   As String
    Dim sLvlType As String

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    sLvl = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name)
    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)
    sLvlType = sLvl & sTokID

    With Me.ParentMap.DataShapes
        'Case all chart labels
        If Me.MapIDsHandler.GetMapObjectType(sTokID) = peContainerObjType Then
            .DataShapesFormatter.SetDChartLabelsVisible oArgCtrl, True
        'Case specific chart labels
        ElseIf Me.MapIDsHandler.GetMapObjectType(sTokID) = peDataObjType Then
            .DataShapesFormatter.SetDChartLabelsVisible oArgCtrl
        End If
    End With

    Set oCtrl = SetControl(peCMltpg, peLblStgs, sLvlType)
    For Each oPage In oCtrl.Pages
        For Each oCtrl2 In oPage.Controls
            oCtrl2.Enabled = oArgCtrl
            Me.ParentMxUForm.UpdateControlsTable oCtrl2
        Next
    Next
    oCtrl.Enabled = oArgCtrl
    Me.ParentMxUForm.UpdateControlsTable oCtrl

    If Not IsNull(oArgCtrl.Value) Then
        Set oCtrl = SetControl(peCMltpg, peObjects, sLvl _
                                & Me.ParentMap.DataShapeTypes.DataShapeTypeTokenTypeIDs(sTokID))
        For i = 0 To oCtrl.Pages.Count - 1
            On Error Resume Next
            Set oCtrl2 = SetControl(peCMltpg, peActions, sLvl & _
                                        Me.MapIDsHandler.GetDataShapeTypeTokenID(oCtrl.Pages(i).Name))
            On Error GoTo ErrH:
            If Not oCtrl2 Is Nothing Then
                For j = 0 To oCtrl2.Pages.Count - 1
                    If Me.MapIDsHandler.GetControlFunction(oCtrl2.Pages(j).Name) = Me.MapIDsHandler.SetControlFunction(peLbelFmt) _
                      And Me.MapIDsHandler.GetDataShapeTypeTokenID(oCtrl2.Pages(j).Name) <> sTokID Then
                        For Each oCtrl3 In oCtrl2.Pages(j).Controls
                            oCtrl3.Enabled = True
                            oCtrl3.Enabled = oArgCtrl.Value
                            Me.ParentMxUForm.UpdateControlsTable oCtrl3
                        Next
                        oCtrl2.Pages(j).Enabled = oArgCtrl.Value
                        Me.ParentMxUForm.UpdateControlsTable oCtrl2
                        Exit For
                    End If
                Next
            End If
        Next
        Me.ParentMxUForm.UpdateControlsTable oCtrl
    End If

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl
    
    RefreshLegendsOfControl oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LblVisb", Err.Description, Erl

End Sub


''''''''''''''
' RvrsVis
''''''''''''''
Private Sub RvrsVis(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    Dim mxBckgrndShp As mxBackgroundShape

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    For Each mxBckgrndShp In Me.ParentMap.BackgroundShapes
        If mxBckgrndShp.BgdType = peOBJ_MTYPES_BGSTYPE_RIVER Or mxBckgrndShp.BgdType = peOBJ_MTYPES_BGSTYPE_LAKE Then
            mxBckgrndShp.Visible = oArgCtrl.Value
        End If
    Next

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.RvrsVis", Err.Description, Erl

End Sub

''''''''''''''
' SeasVis
''''''''''''''
Private Sub SeasVis(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    Dim mxBckgrndShp As mxBackgroundShape

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    For Each mxBckgrndShp In Me.ParentMap.BackgroundShapes
        If mxBckgrndShp.BgdType = peOBJ_MTYPES_BGSTYPE_OCEAN Then
            mxBckgrndShp.Visible = oArgCtrl.Value
        End If
    Next

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.SeasVis", Err.Description, Erl

End Sub


''''''''''''''
' TFilVis
''''''''''''''
Private Sub TFilVis(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartTitleFillVisible oArgCtrl

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.TFilVis", Err.Description, Erl

End Sub

''''''''''''''
' TLneVis
''''''''''''''
Private Sub TLneVis(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartTitleLineVisible oArgCtrl

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.TLneVis", Err.Description, Erl

End Sub

''''''''''''''
' MainSct
''''''''''''''
Private Sub MainSct(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    ApplySectorTextPart oArgCtrl

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.MainSct", Err.Description, Erl

End Sub

''''''''''''''
' TxtVisb
''''''''''''''
Private Sub TxtVisb(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    Dim oFrame   As MSForms.control
    Dim oCtrl    As MSForms.control
    Dim vFrame   As Variant
    Dim sTokID   As String
    Dim sLvlType As String
    Dim bShown   As Boolean

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)
    sLvlType = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name) & sTokID
    bShown = CBool(oArgCtrl.Value)

'---- Sector shapes : the box shows its page's part of the text (label or value) and enables "main / all".
'     Other shapes : the whole text
    If Me.MapIDsHandler.IsType(sTokID, peSector, peShape) _
       Or Me.MapIDsHandler.IsType(sTokID, peSector, peColor) Then
        ApplySectorTextPart oArgCtrl
        Set oCtrl = SetControl(peChkBox, peMainSct, sLvlType)
        oCtrl.Enabled = bShown
        Me.ParentMxUForm.UpdateControlsTable oCtrl
    Else
        Me.ParentMap.MapFormatter.DisplayMapShapesText oArgCtrl
    End If

'---- The format and font frames follow the box
    For Each vFrame In Array(peTxtFrmt, peFntStgs)
        Set oFrame = SetControl(peFrameC, vFrame, sLvlType)
        For Each oCtrl In oFrame.Controls
            oCtrl.Enabled = bShown
            Me.ParentMxUForm.UpdateControlsTable oCtrl
        Next
    Next

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.TxtVisb", Err.Description, Erl

End Sub

''''''''''''''
' ShpVisb_Click
''''''''''''''
Private Sub ShpVisb_Click(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim oCtrl               As control
Dim mxSctShp            As Variant 'mxSectorShape
Dim mxBgrdShp           As mxBackgroundShape
Dim mxDShp              As Variant 'mxDataShape
Dim sGenericDShpType    As String
Dim sLvl                As String
Dim sTokID              As String
Dim sLvlType            As String

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    With Me.MapIDsHandler

        sLvl = .GetLvlFromID(oArgCtrl.Name)
        sTokID = .GetDataShapeTypeTokenID(oArgCtrl.Name)
        If .IsGroupLevel(sLvl) Then sTokID = .GetIDColorTokenFromGroupColorToken(sTokID)
        sLvlType = sLvl & sTokID

        sGenericDShpType = .GetDataShapeTypeFromID(sTokID)

        Select Case True

            ' Sectors
            Case .IsType(sGenericDShpType, peSector, peShape)
                Dim bSctrVisible As Boolean
                bSctrVisible = oArgCtrl.Value
                For Each mxSctShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sTokID)
                    mxSctShp.Visible = bSctrVisible
                Next

            ' Background
            Case .IsType(sGenericDShpType, peBackground, peShape)
                For Each mxBgrdShp In Me.ParentMap.BackgroundShapes
                    mxBgrdShp.Visible = oArgCtrl.Value
                Next

            ' Other cases
            Case Else

                Select Case True

                    ' Sectors labels : one series per level, the generic type names it
                    Case .IsType(sGenericDShpType, peSector, peLabel)
                    For Each mxDShp In Me.ParentMap.DataShapes
                        If mxDShp.Level = sLvl And .HasIDPrefix(mxDShp.DataShapeTypeTokenID, sGenericDShpType) Then
                            mxDShp.Visible = oArgCtrl.Value
                        End If
                    Next

                    ' Autonomous labels : several series may share a level, the page's own token names its one
                    Case .IsType(sGenericDShpType, peLabelShape, peLabel)
                    Dim lMatched As Long
                    lMatched = 0
                    For Each mxDShp In Me.ParentMap.DataShapes
                        If mxDShp.Level = sLvl And mxDShp.DataShapeTypeTokenID = sTokID Then
                            mxDShp.Visible = oArgCtrl.Value
                            lMatched = lMatched + 1
                        End If
                    Next
                    If lMatched = 0 Then _
                        Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxUfCtrlEventsHFormatting2.ShpVisb_Click", _
                                  "No autonomous label of token " & sTokID & " on level " & sLvl

                    ' Containers
                    Case .GetMapObjectType(sTokID) = peContainerObjType
                    For Each mxDShp In Me.ParentMap.DataShapes
                        If mxDShp.Level = sLvl And mxDShp.DataShapeTypeTokenID = sTokID Then
                            mxDShp.Visible = oArgCtrl.Value
                        End If
                    Next

                    'Data
                    Case .GetMapObjectType(sTokID) = peDataObjType
                        With Me.ParentMap.DataShapes.DataShapesFormatter
                            .SetDChartSeriesFillVisible oArgCtrl
                            .SetDChartSeriesLineVisible oArgCtrl
                            .SetDChartLabelsVisible oArgCtrl
                        End With

                End Select

        End Select

    End With

'---- The legends the Legends page of this page pilots follow the shapes, and come back with them
'     whatever their state before. Synced before the Actions are greyed below
    If Not IsNull(oArgCtrl.Value) Then
        Dim cLegends As Collection, mxLeg As mxLegendShape
        Set cLegends = LegendsOfVisibilityBox(sLvl, sTokID)
        If cLegends.Count > 0 Then
            For Each mxLeg In cLegends
                '-- a chart page's legends are the type's, shared by every level : hidden only once no chart
                '   of the type is shown on any level - the shapes of this level are hidden above already.
                '   Any other page, and any showing, applies as is
                If CBool(oArgCtrl.Value) _
                   Or Me.MapIDsHandler.GetMapObjectType(sTokID) <> peContainerObjType Then
                    Me.ParentMap.LegendShapes.SetItemVisible mxLeg, CBool(oArgCtrl.Value) 'shown again : last among the shown
                ElseIf Not Me.ParentMap.DataShapes.HasVisibleChartsOfType(mxLeg.SourceDataShapeType.InstanceUID) Then
                    Me.ParentMap.LegendShapes.SetItemVisible mxLeg, False
                End If
            Next
            Me.ParentMap.LegendShapes.OnZonePositionChanged
            mmodCustomRibbon.InvalidateLegendControls
            SyncLegendControls oArgCtrl.Parent      'the token page the box sits on
        End If
    End If

    If Not IsNull(oArgCtrl.Value) Then
        Set oCtrl = SetControl(peCMltpg, peActions, sLvlType)
        Dim oCtrl2 As MSForms.control
        Dim i As Long
        For i = 0 To oCtrl.Pages.Count - 1
        For Each oCtrl2 In oCtrl.Pages(i).Controls: oCtrl2.Enabled = oArgCtrl.Value: Me.ParentMxUForm.UpdateControlsTable oCtrl2: Next
        Next
        oCtrl.Enabled = oArgCtrl.Value
        Me.ParentMxUForm.UpdateControlsTable oCtrl
        '-- a chart's data pages follow its visibility box, saved at once for the reloads
        '   (mxUForm>SetObjectsMultipageStartPage). The box sits on the chart page, the selected one
        If Me.MapIDsHandler.GetMapObjectType(sTokID) = peContainerObjType Then
            Set oCtrl = SetControl(peCMltpg, peObjects, sLvl & Me.ParentMap.DataShapeTypes.DataShapeTypeTokenTypeIDs(sTokID))
            For i = 0 To oCtrl.Pages.Count - 1
                If oCtrl.Pages(i).Visible And oCtrl.SelectedItem.index <> i Then
                    oCtrl.Pages(i).Enabled = oArgCtrl.Value
                    Me.ParentMxUForm.UpdateControlsTable oCtrl.Pages(i)
                End If
            Next
        End If
    End If

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.ShpVisb_Click", Err.Description, Erl

End Sub

''''''''''''''
' TtlVisb
''''''''''''''
Private Sub TtlVisb(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    Dim oCtrl As MSForms.control, oCtrl2 As MSForms.control
    Dim avTmp(0 To 2)
    Dim i As Long
    Dim sLvlType As String

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    sLvlType = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name) & Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)

    Me.ParentMap.MapFormatter.DisplayMapShapesText oArgCtrl
    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    avTmp(0) = peTtlFill
    avTmp(1) = peTtlFont
    avTmp(2) = peTtlLine
    For i = LBound(avTmp, 1) To UBound(avTmp, 1)
        Set oCtrl = SetControl(peFrameC, avTmp(i), sLvlType)
        For Each oCtrl2 In oCtrl.Controls
            oCtrl2.Enabled = oArgCtrl
            Me.ParentMxUForm.UpdateControlsTable oCtrl2
        Next
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.TtlVisb", Err.Description, Erl

End Sub


'--------------------------
' Actions - ChkBox_MouseUp
'--------------------------

''''''''''''''
' ShpVisb_MouseUp
''''''''''''''
Private Sub ShpVisb_MouseUp(ByVal oArgCtrl As MSForms.control, ByVal args As Variant)

    On Error GoTo ErrH:

    Dim Button As Integer
    Button = args(0)

    Dim sTokID As String
    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)

    If Me.MapIDsHandler.IsType(oArgCtrl.Name, peSector, peColor) Then Exit Sub 'N.B: event is meaningless for sectors colors
    If Me.MapIDsHandler.GetMapObjectType(sTokID) = peDataObjType _
       And Val(Me.MapIDsHandler.GetIDSerialNumber(sTokID)) <> 0 Then Exit Sub 'TOIMPROVE : handle for chart parts

    Dim uf   As ufShapesVisibility
    Dim mxUf As mxUForm
    If Button = 2 Then 'N.B: 2 = right click
        Set uf = New ufShapesVisibility
        Set mxUf = New mxUForm
        Set mxUf.UserForm = uf
        Set mxUf.Parent = Me.ParentMap.UForms
        Set mxUf.ParentMap = Me.ParentMap
        Me.ParentMap.UForms.AddUForm mxUf
        Set mxUf.CallerControl = oArgCtrl
        Set mxUf.CallerControlParentMxUForm = Me.ParentMxUForm
        uf.Show
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.ShpVisb_MouseUp", Err.Description, Erl

End Sub




'''''''CmdBtn_Click

'--------------------------
' Actions - CmdBtn_Click
'--------------------------

''''''''''''''
' BlnkSec
''''''''''''''
Private Sub BlnkSec(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim sLvl          As String
Dim iSerial       As Integer
Dim lDefaultColor As Long
    
    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    sLvl = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name)
    iSerial = CInt(Me.MapIDsHandler.GetIDSerialNumber(oArgCtrl.Name))
    If Not ValidateColoringInputs(iSerial, sLvl) Then Exit Sub

    lDefaultColor = Me.ParentMap.MapColoring.GetDefaultColor(iSerial, sLvl)

    lDefaultColor = ThisWorkbook.Maps.MapsDisplayUtils.PickNewColor(IIf(lDefaultColor = 0, vbWhite, lDefaultColor))
    Me.ParentMap.MapColoring.SetDefaultColor iSerial, sLvl, lDefaultColor
    SetControl(peCLabel, peBlnkSec, sLvl & Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)).BackColor = lDefaultColor

    Me.ParentMap.MapColoring.ApplyColoring CInt(iSerial), sLvl
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.BlnkSec", Err.Description, Erl

End Sub

''''''''''''''
' FillCol
''''''''''''''
Private Sub FillCol(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim sLvl     As String
Dim sTokenID As String
Dim iSerial  As Integer
Dim bPicked  As Boolean


    With Me.MapIDsHandler

        sLvl = .GetLvlFromID(oArgCtrl.Name)
        sTokenID = .GetDataShapeTypeTokenID(oArgCtrl.Name)

        Select Case True

            Case .IsType(sTokenID, peSector, peShape)
                iSerial = CInt(.GetIDSerialNumber(oArgCtrl.Name))
                Me.ParentMap.MapColoring.ApplyColoring iSerial, sLvl
                bPicked = True

            Case .IsType(sTokenID, peBackground, peShape)
                bPicked = PickBackFrameColor(peFCT_CLRPCK_OBJTYPE_FILL)

            Case Else
                If .GetMapObjectType(sTokenID) = peContainerObjType _
                 Or .IsType(sTokenID, peSector, peLabel) _
                 Or .IsType(sTokenID, peLabelShape, peLabel) Then
                    bPicked = Me.ParentMap.DataShapes.DataShapesFormatter.SetDShapesFillColor(oArgCtrl)
                ElseIf .GetMapObjectType(sTokenID) = peDataObjType Then
                    bPicked = Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartSeriesFillColor(oArgCtrl)
                End If

        End Select

    End With

    If Not bPicked Then Exit Sub
    TickVisibleBox peFillVis, oArgCtrl
    RefreshLegendsOfControl oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.FillCol", Err.Description, Erl

End Sub

''''''''''''''
' FntColr
''''''''''''''
Private Sub FntColr(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    Dim sTokID As String
    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)
    If Me.MapIDsHandler.IsType(oArgCtrl.Name, peSector, peColor) Then
        Me.ParentMap.SectorShapes.SetSctShapesValueFontColor oArgCtrl    'the value paragraph
    ElseIf Me.MapIDsHandler.IsType(sTokID, peSector, peShape) Then
        Me.ParentMap.SectorShapes.SetSctShapesFontColor oArgCtrl         'the label paragraph
    Else
        Me.ParentMap.DataShapes.DataShapesFormatter.SetDShapesFontColor oArgCtrl
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.FntColr", Err.Description, Erl

End Sub

''''''''''''''
' GObjDel
''''''''''''''
Private Sub GObjDel(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    Me.ParentMxUForm.InvalidateZOrderSnapshot    'live Z-order mutation : drop the session cache
    If MsgBox(GetText("MBX_USRWARNG_MSG_TEXT_DELETEGEOCODEDSHAPES"), vbQuestion + vbOKCancel) <> vbOK Then Exit Sub
    If Not UngroupMapForGeocoding Then Exit Sub
    Me.ParentMap.GeocodedShapes.DeleteAllObjects

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.GObjDel", Err.Description, Erl

End Sub

''''''''''''''
' GObjIns
''''''''''''''
Private Sub GObjIns(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim sSrcCodeName As String
Dim sWarning     As String
Dim bShowLabels  As Boolean

    Me.ParentMxUForm.InvalidateZOrderSnapshot    'live Z-order mutation : drop the session cache

'---- Checks if a geocoded source sheet has been designated
    sSrcCodeName = Me.ParentMap.GeocodedShapes.ObjectsCoordinatesSheetCodeName
    If sSrcCodeName = vbNullString Then
        MsgBox GetText("MBX_USRWARNG_MSG_TEXT_GEOCODEDSHAPESARRAY"), vbCritical
        GoTo ExitAfterDrawingFailed:
    End If

'---- Checks if the designated source matches the geocoded layout
    '   IsValidGeocodedSource fills sWarning with the i18n key of the failed control
    If Not Me.ParentMap.GeocodedShapes.IsValidGeocodedSource(sSrcCodeName, sWarning) Then
        MsgBox GetText(sWarning), vbExclamation
        GoTo ExitAfterDrawingFailed:
    End If

'---- Objects already drawn : replaced as a whole, never drawn twice ; asked before ungrouping
    With Me.ParentMap.GeocodedShapes
        If .AreGeocodedShapesDrawn Then
            If MsgBox(GetText("MBX_USRWARNG_MSG_TEXT_REPLACEGEOCODEDSHAPES"), vbQuestion + vbOKCancel) <> vbOK Then Exit Sub
        End If
        If Not UngroupMapForGeocoding Then Exit Sub
        If .AreGeocodedShapesDrawn Then .DeleteAllObjects
    End With

'---- Draws GCshape objects, their labels shown as the box of the page says
    bShowLabels = CBool(SetControl(peChkBox, peGObjLbl, Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name) & _
                                   Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)).Value)
    If Me.ParentMap.GeocodedShapes.DrawAllGCShapes(bShowLabels) = True Then
        MsgBox GetText("MBX_USRWARNG_MSG_TEXT_GEOCODINGDONE"), vbInformation
        Exit Sub
    End If

ExitAfterDrawingFailed:
        MsgBox GetText("MBX_USRWARNG_MSG_TEXT_NOTHINGDRAWN"), vbExclamation

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.GObjIns", Err.Description, Erl

End Sub

''''''''''''''
' GObjRep
''''''''''''''
Private Sub GObjRep(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    Me.ParentMxUForm.InvalidateZOrderSnapshot    'live Z-order mutation : drop the session cache
    If Not Me.ParentMap.GeocodedShapes.AreGeocodedShapesDrawn Then Exit Sub
    If Not UngroupMapForGeocoding Then Exit Sub
    Me.ParentMap.GeocodedShapes.ReplaceAllGCShapes

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.GObjRep", Err.Description, Erl

End Sub

''''''''''''''
' GrpCalc
''''''''''''''
Private Sub GrpCalc(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim mxDShpTypeToken     As mxDataShapeTypeToken
Dim oModeCombo          As Object
Dim oLevelCombo         As Object
Dim oWeightCombo        As Object
Dim sDShpTypeID         As String
Dim sLevel              As String
Dim sWeightTokenID      As String
Dim lMode               As Long

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

'---- The setting the three lists hold
    GetGroupCalcCombos oArgCtrl.Parent, oModeCombo, oLevelCombo, oWeightCombo
    lMode = CLng(oModeCombo.List(oModeCombo.ListIndex, peCTL_CLSTBX_COLINDX_UFFRMT_CALCMODE))
    sLevel = CStr(oLevelCombo.List(oLevelCombo.ListIndex, peCTL_CLSTBX_COLINDX_UFFRMT_CALCLVL))
    If lMode = peFCT_UFFRMT_GRPCALCN_WEIGHTEDAVERAGE Then
        If oWeightCombo.ListIndex < 0 Then
            MsgBox GetText("UFM_UFFORMTG_MSG_TEXT_GRPCALCNOWEIGHT"), vbExclamation
            Exit Sub
        End If
        sWeightTokenID = CStr(oWeightCombo.List(oWeightCombo.ListIndex, peCTL_CLSTBX_COLINDX_UFFRMT_CALCWEIGHT))
    End If
    sDShpTypeID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oModeCombo.Name)

    With Me.ParentMap.SectorsGroups

'---- Updates groups CalcSettings, token by token
        For Each mxDShpTypeToken In Me.ParentMap.DataShapeTypes(sDShpTypeID).Tokens
            If mxDShpTypeToken.IsUsedForCalculations Then
                .SetCalcMode mxDShpTypeToken.TokenID, lMode
                .SetCalcLevel mxDShpTypeToken.TokenID, sLevel
                .SetCalcWeightToken mxDShpTypeToken.TokenID, sWeightTokenID
            End If
        Next mxDShpTypeToken
        .SaveCalcSettings

'---- Calculates groups values and shows them : only what the groups change is repainted
        .RecalculateGroupValuesOfType sDShpTypeID

    End With

    With Me.ParentMxUForm
        .UpdateControlsTable oModeCombo
        .UpdateControlsTable oLevelCombo
        .UpdateControlsTable oWeightCombo
    End With

    RefreshLegendsOfControl oModeCombo

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.GrpCalc", Err.Description, Erl

End Sub

''''''''''''''
' LFilCol
''''''''''''''
Private Sub LFilCol(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    Dim sTokID As String
    Dim bPicked As Boolean
    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)

    Select Case True
    Case Me.MapIDsHandler.GetMapObjectType(sTokID) = peContainerObjType
        bPicked = Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartLabelsFillColor(oArgCtrl, True)
    Case Me.MapIDsHandler.GetMapObjectType(sTokID) = peDataObjType
        bPicked = Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartLabelsFillColor(oArgCtrl)
    End Select

    If bPicked Then TickVisibleBox peLFilVis, oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LFilCol", Err.Description, Erl

End Sub

''''''''''''''
' LFntClr
''''''''''''''
Private Sub LFntClr(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    Dim sTokID As String
    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)

    Select Case True
    Case Me.MapIDsHandler.GetMapObjectType(sTokID) = peContainerObjType
        Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartLabelsFontColor oArgCtrl, True
    Case Me.MapIDsHandler.GetMapObjectType(sTokID) = peDataObjType
        Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartLabelsFontColor oArgCtrl
    End Select

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LFntClr", Err.Description, Erl

End Sub

''''''''''''''
' LgdRlyt
''''''''''''''
Private Sub LgdRlyt(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    Me.ParentMap.LegendShapes.OnZonePositionChanged

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LgdRlyt", Err.Description, Erl

End Sub

''''''''''''''
' LineCol
''''''''''''''
Private Sub LineCol(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim sTokenID As String
Dim bPicked  As Boolean

    With Me.MapIDsHandler

        sTokenID = .GetDataShapeTypeTokenID(oArgCtrl.Name)

        Select Case True

            Case .IsType(sTokenID, peSector, peShape)
                bPicked = Me.ParentMap.SectorShapes.SetSctShapesLineColor(oArgCtrl)

            Case .IsType(sTokenID, peBackground, peShape)
                bPicked = PickBackFrameColor(peFCT_CLRPCK_OBJTYPE_LINE)

            Case Else
                If .GetMapObjectType(sTokenID) = peContainerObjType _
                 Or .IsType(sTokenID, peSector, peLabel) _
                 Or .IsType(sTokenID, peLabelShape, peLabel) Then
                    bPicked = Me.ParentMap.DataShapes.DataShapesFormatter.SetDShapesLineColor(oArgCtrl)
                ElseIf .GetMapObjectType(sTokenID) = peDataObjType Then
                    bPicked = Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartSeriesLineColor(oArgCtrl)
                End If

        End Select

    End With

    If bPicked Then TickVisibleBox peLineVis, oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LineCol", Err.Description, Erl

End Sub

''''''''''''''
' LLneCol
''''''''''''''
Private Sub LLneCol(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    Dim sTokID As String
    Dim bPicked As Boolean
    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)

    Select Case True
    Case Me.MapIDsHandler.GetMapObjectType(sTokID) = peContainerObjType
        bPicked = Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartLabelsLineColor(oArgCtrl, True)
    Case Me.MapIDsHandler.GetMapObjectType(sTokID) = peDataObjType
        bPicked = Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartLabelsLineColor(oArgCtrl)
    End Select

    If bPicked Then TickVisibleBox peLLneVis, oArgCtrl

    Exit Sub


ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LLneCol", Err.Description, Erl

End Sub

''''''''''''''
' ClcBnds
''''''''''''''
Private Sub ClcBnds(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim sLvl     As String
Dim iSerial  As Integer
Dim sLvlType As String

    sLvl = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name)
    iSerial = CInt(Me.MapIDsHandler.GetIDSerialNumber(oArgCtrl.Name))
    sLvlType = sLvl & Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)

    '-- hand-typed thresholds are about to be overwritten : say so
    If Me.ParentMap.MapColoring.GetDataDiscretizationType(iSerial, sLvl) _
       = peFCT_UFFRMT_DSCRETZN_MANUAL Then
        If MsgBox(ThisWorkbook.Maps.MapsLocalizer.GetText( _
                    "UFM_UFFORMTG_MSG_TEXT_OVERWRITEMANUALBOUNDS"), _
                  vbOKCancel + vbExclamation) = vbCancel Then Exit Sub
    End If

    ' Calculates quantiles
    Me.ParentMap.MapColoring.ApplyDiscretization iSerial, sLvl

    ' Updates the count (capped at the group level by ApplyDiscretization) and the TextBoxes
    Me.ParentMxUForm.EventsEnabled = False
    ShowColorsCount iSerial, sLvl
    UpdateColorsBoundsTextBoxes iSerial, sLvl
    Me.ParentMxUForm.EventsEnabled = True

    ' Colors sectors, and shows the scale (the count may have changed)
    Me.ParentMap.MapColoring.ApplyColoring CInt(iSerial), sLvl
    ShowPaletteSwatches iSerial, sLvl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.ClcBnds", Err.Description, Erl

End Sub

''''''''''''''
' SetPosn
''''''''''''''
Private Sub SetPosn(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim sControlID As String
Dim sLvl       As String
Dim sTokID     As String
Dim sLvlType   As String

    sLvl = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name)
    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)
    sLvlType = sLvl & sTokID

    'Exits sub if position has not been set or is set to 'No changes'
    sControlID = SetControlPrefix(peCmbBox, pePositnP) & sLvlType
    With Me.ParentMxUForm
        If .ControlsTable.RowsHeaders.Exists(sControlID) Then
            If .ReloadControlValue(sControlID) = ciCTL_UFFORMTG_CMBBOX_POSN_INDEXNOCHANGE Then Exit Sub
        Else
            Exit Sub
        End If
    End With
    
    PositnP oArgCtrl
    PositnH oArgCtrl
    PositnV oArgCtrl
    OffsetH oArgCtrl
    OffsetV oArgCtrl

    Me.ParentMap.DataShapes.DataShapesFormatter.SetDShapesPosition sLvl, sTokID

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.SetPosn", Err.Description, Erl

End Sub

''''''''''''''
' ShapeUp
''''''''''''''
Private Sub ShapeUp(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    Dim oLstBox     As MSForms.ListBox
    Dim mxSctShp    As mxSectorShape
    Dim avTmp()
    Dim vUIDInArray As Variant
    Dim sLayerID    As String
    Dim sShpLbl1    As String, sShpLbl2 As String
    Dim sShpUID1    As String, sShpUID2 As String
    Dim bSucceeded  As Boolean
    Dim lIndexFrom  As Long, lIndexTo As Long
    Dim lSteps      As Long, lHigherPos As Long, lLowerPos As Long, n As Long
    Dim sLvlType    As String


    Me.ParentMxUForm.InvalidateZOrderSnapshot    'live Z-order mutation : drop the session cache
    sLvlType = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name) & Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)

'---- Initializes variables
    n = 0
    bSucceeded = True
    Set oLstBox = Me.ParentMxUForm.UserForm.Controls(Me.MapIDsHandler.SetControlPrefix(peCLstBx, peShpOrdr) & sLvlType)

    With oLstBox

    If .ListIndex > 0 Then

        'shape1 UID
        lIndexFrom = .ListIndex
        sShpUID1 = .List(lIndexFrom, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2)    'UID
        'shape2 UID
        lIndexTo = lIndexFrom - 1
        sShpUID2 = .List(lIndexTo, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2)
        'LayerID
        sLayerID = Me.ParentMap.MapShapes(sShpUID1).LayerID

'---- modifies SectorShape objects ZOrderPosition
        '-- Selects shape(s) and defines offset beetween actual zOrderPosition and target zOrderPosition
        If Me.MapIDsHandler.IsType(sShpUID1, peSector, peShape) Then
            '- Handles SectorShape objects case
            For Each mxSctShp In Me.ParentMap.SectorShapes
                'stores sectorshape objects UID to move up in a temp array
                If mxSctShp.SectorParentedID = Me.ParentMap.SectorShapes(sShpUID1).SectorParentedID Then
                    If lLowerPos = 0 Then lLowerPos = mxSctShp.BuiltInShapeObj.ZOrderPosition
                    ReDim Preserve avTmp(0 To n)
                    avTmp(n) = mxSctShp.ShapeUID
                    n = n + 1
                    If mxSctShp.BuiltInShapeObj.ZOrderPosition < lLowerPos Then lLowerPos = mxSctShp.BuiltInShapeObj.ZOrderPosition
                'identifies the higher zOrderPosition of sector shapes to go over
                ElseIf mxSctShp.SectorParentedID = Me.ParentMap.SectorShapes(sShpUID2).SectorParentedID Then
                    If mxSctShp.BuiltInShapeObj.ZOrderPosition > lHigherPos Then lHigherPos = mxSctShp.BuiltInShapeObj.ZOrderPosition
                End If
            Next
            'offset
            lSteps = lHigherPos - lLowerPos

        Else
            '- Handles other cases
            ReDim avTmp(0)
            avTmp(0) = sShpUID1
            lSteps = .List(lIndexTo, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO3) - .List(lIndexFrom, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO3)
        End If
       '-- Moves shape(s) up
        For Each vUIDInArray In avTmp
            bSucceeded = bSucceeded And Me.ParentMap.Layers(sLayerID).ShapeUp(vUIDInArray, lSteps, False)
        Next
        Me.ParentMap.Layers(sLayerID).Invalidate    'lazy : rebuilt at the next MapShapesList read

'---- sets listbox order accordingly
        If bSucceeded Then
        '-- Switches values and keys in listbox.list
            'shapes labels
            sShpLbl1 = .List(lIndexFrom, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO1)
            sShpLbl2 = .List(lIndexTo, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO1)
            'switches labels
            .List(lIndexFrom, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO1) = sShpLbl2
            .List(lIndexTo, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO1) = sShpLbl1
            'switches UID
            .List(lIndexFrom, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2) = sShpUID2
            .List(lIndexTo, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2) = sShpUID1
            'switches zOrderPosition
            .List(lIndexFrom, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO3) = _
                Me.ParentMap.MapShapes(sShpUID2).BuiltInShapeObj.ZOrderPosition
            .List(lIndexTo, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO3) = _
                Me.ParentMap.MapShapes(sShpUID1).BuiltInShapeObj.ZOrderPosition
        '-- Sets listbox cursor
            .ListIndex = lIndexTo
            .Selected(lIndexTo) = True
            .Selected(lIndexFrom) = False
        End If

    End If

    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.ShapeUp", Err.Description, Erl

End Sub

''''''''''''''
' ShpDown
''''''''''''''
Private Sub ShpDown(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    Dim oLstBox     As MSForms.ListBox
    Dim mxSctShp    As mxSectorShape
    Dim avTmp()
    Dim sLayerID    As String
    Dim sShpLbl1    As String, sShpLbl2 As String
    Dim sShpUID1    As String, sShpUID2 As String
    Dim bSucceeded  As Boolean
    Dim lIndexFrom  As Long, lIndexTo As Long
    Dim lSteps      As Long, lHigherPos As Long, lLowerPos As Long, n As Long
    Dim i           As Long
    Dim sLvlType    As String

    Me.ParentMxUForm.InvalidateZOrderSnapshot    'live Z-order mutation : drop the session cache
    sLvlType = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name) & Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)

'---- Initializes variables
    n = 0
    ReDim avTmp(0 To 0, 0 To 1)
    bSucceeded = True
    Set oLstBox = Me.ParentMxUForm.UserForm.Controls(Me.MapIDsHandler.SetControlPrefix(peCLstBx, peShpOrdr) & sLvlType)

    With oLstBox

    If .ListIndex < .ListCount - 1 Then

        'shape1 UID
        lIndexFrom = .ListIndex
        sShpUID1 = .List(lIndexFrom, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2)
        'shape2 UID
        lIndexTo = lIndexFrom + 1
        sShpUID2 = .List(lIndexTo, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2)
        'LayerID
        sLayerID = Me.ParentMap.MapShapes(sShpUID1).LayerID

'---- modifies SectorShape objects ZOrderPosition
        '-- Selects shape(s) and defines offset beetween actual zOrderPosition and target zOrderPosition
        If Me.MapIDsHandler.IsType(sShpUID1, peSector, peShape) Then
            '- Handles SectorShape objects case
            For Each mxSctShp In Me.ParentMap.SectorShapes
                'stores sectorshape objects UID to move down in a temp array
                If mxSctShp.SectorParentedID = Me.ParentMap.SectorShapes(sShpUID1).SectorParentedID Then
                    If n > 0 Then fmodArraysFunctions.Redim2DDim1 avTmp, 1
                    avTmp(n, 0) = mxSctShp.ShapeUID: avTmp(n, 1) = mxSctShp.BuiltInShapeObj.ZOrderPosition
                    n = n + 1
                    If mxSctShp.BuiltInShapeObj.ZOrderPosition > lHigherPos Then lHigherPos = mxSctShp.BuiltInShapeObj.ZOrderPosition
                'identifies the lower zOrderPosition of sector shapes to go over
                ElseIf mxSctShp.SectorParentedID = Me.ParentMap.SectorShapes(sShpUID2).SectorParentedID Then
                    If lLowerPos = 0 Then lLowerPos = mxSctShp.BuiltInShapeObj.ZOrderPosition
                    If mxSctShp.BuiltInShapeObj.ZOrderPosition < lLowerPos Then lLowerPos = mxSctShp.BuiltInShapeObj.ZOrderPosition
                End If
            Next
            fmodArraysFunctions.SortWithColChoice avTmp, LBound(avTmp), UBound(avTmp), 1
           'offset
            lSteps = lHigherPos - lLowerPos
        Else
            '- Handles other cases
            avTmp(0, 0) = sShpUID1
            lSteps = .List(lIndexFrom, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO3) - .List(lIndexTo, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO3)
        End If
       '-- Moves shape(s) up
        For i = UBound(avTmp, 1) To LBound(avTmp, 1) Step -1
            bSucceeded = bSucceeded And Me.ParentMap.Layers(sLayerID).ShapeDown(avTmp(i, 0), lSteps, False)
        Next
        Me.ParentMap.Layers(sLayerID).Invalidate    'lazy : rebuilt at the next MapShapesList read

'---- sets listbox order accordingly
        If bSucceeded Then
        '-- Switches values and keys in listbox.list
            'shapes labels
            sShpLbl1 = .List(lIndexFrom, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO1)
            sShpLbl2 = .List(lIndexTo, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO1)
            'switches labels
            .List(lIndexFrom, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO1) = sShpLbl2
            .List(lIndexTo, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO1) = sShpLbl1
            'switches UID
            .List(lIndexFrom, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2) = sShpUID2
            .List(lIndexTo, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2) = sShpUID1
            'switches zOrderPosition
            .List(lIndexFrom, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO3) = _
                Me.ParentMap.MapShapes(sShpUID2).BuiltInShapeObj.ZOrderPosition
            .List(lIndexTo, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO3) = _
                Me.ParentMap.MapShapes(sShpUID1).BuiltInShapeObj.ZOrderPosition
        '-- Sets listbox cursor
            .ListIndex = lIndexTo
            .Selected(lIndexTo) = True
            .Selected(lIndexFrom) = False
        End If

    End If

    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.ShpDown", Err.Description, Erl

End Sub

''''''''''''''
' TFilCol
''''''''''''''
Private Sub TFilCol(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    If Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartTitleFillColor(oArgCtrl) Then TickVisibleBox peTFilVis, oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.TFilCol", Err.Description, Erl

End Sub

''''''''''''''
' TFntClr
''''''''''''''
Private Sub TFntClr(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartTitleFontColor oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.TFntClr", Err.Description, Erl

End Sub

''''''''''''''
' TLneCol
''''''''''''''
Private Sub TLneCol(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:
    
    If Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartTitleLineColor(oArgCtrl) Then TickVisibleBox peTLneVis, oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.TLneCol", Err.Description, Erl

End Sub


'--------------------------
' Actions - CmbBox_Change
'--------------------------

''''''''''''''
' ClasfTp
''''''''''''''
Private Sub ClasfTp(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim sLvl    As String
Dim iSerial As Integer

    If Me.ParentMxUForm.EventsEnabled = False Then Exit Sub
    If oArgCtrl.ListIndex = -1 Then Exit Sub

    sLvl = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name)
    iSerial = CInt(Me.MapIDsHandler.GetIDSerialNumber(oArgCtrl.Name))

    '-- the chosen method drives the recomputation ; manual computes nothing and keeps
    '   the thresholds the user typed
    Me.ParentMap.MapColoring.SetDataDiscretizationType iSerial, sLvl, _
        CInt(oArgCtrl.List(oArgCtrl.ListIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL))
    '-- fixed intervals chosen with no size yet (0, as seeded) : round defaults derived from the
    '   values, rather than two zeros and a refusal. A size already set is never overwritten
    With Me.ParentMap.MapColoring
        If .GetDataDiscretizationType(iSerial, sLvl) = peFCT_UFFRMT_DSCRETZN_FIXEDINTERVALS _
           And .GetIntervalSize(iSerial, sLvl) = 0 Then .SeedFixedIntervals iSerial, sLvl
    End With
    Me.ParentMap.MapColoring.ApplyDiscretization iSerial, sLvl
    SyncClassificationControls iSerial, sLvl

    If Me.ParentMap.MapColoring.GetDataDiscretizationType(iSerial, sLvl) _
                           <> peFCT_UFFRMT_DSCRETZN_CATEGORIES Then
        Me.ParentMxUForm.EventsEnabled = False
        UpdateColorsBoundsTextBoxes iSerial, sLvl
        Me.ParentMxUForm.EventsEnabled = True
    End If

    If Not ValidateColoringInputs(iSerial, sLvl) Then Exit Sub
    Me.ParentMap.MapColoring.ApplyColoring CInt(iSerial), sLvl
    ShowPaletteSwatches iSerial, sLvl
    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.ClasfTp", Err.Description, Erl

End Sub

''''''''''''''
' ClrSchm
''''''''''''''
Private Sub ClrSchm(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim sLvl    As String
Dim iSerial As Integer
Dim sScheme As String

    If Me.ParentMxUForm.EventsEnabled = False Then Exit Sub
    If oArgCtrl.ListIndex = -1 Then Exit Sub

    sLvl = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name)
    iSerial = CInt(Me.MapIDsHandler.GetIDSerialNumber(oArgCtrl.Name))
    sScheme = CStr(oArgCtrl.List(oArgCtrl.ListIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL))

    '-- Custom starts from the scheme on screen : its hues and contrast become the Custom values
    With Me.ParentMap.MapColoring
        If sScheme = .CustomSchemeID Then
            .AdoptSchemeAsCustom iSerial, sLvl
        Else
            .SetScheme iSerial, sLvl, sScheme
        End If
    End With
    SyncPaletteControls iSerial, sLvl
    Me.ParentMap.MapColoring.ApplyColoring CInt(iSerial), sLvl
    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.ClrSchm", Err.Description, Erl

End Sub

''''''''''''''
' GrpList
''''''''''''''
Private Sub GrpList(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim oModeCombo      As Object
Dim oLevelCombo     As Object
Dim oWeightCombo    As Object
Dim bEvtsEnbld      As Boolean

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub
    bEvtsEnbld = True

    If Me.MapIDsHandler.IsControlFunction(oArgCtrl.Name, peGrpCalc) Then
        GetGroupCalcCombos oArgCtrl.Parent, oModeCombo, oLevelCombo, oWeightCombo
        Me.ParentMxUForm.EventsEnabled = False
        ShowGroupWeightState oModeCombo, oWeightCombo
        Me.ParentMxUForm.EventsEnabled = bEvtsEnbld
        Me.ParentMxUForm.UpdateControlsTable oWeightCombo
    End If
    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number
    sErrSrc = Err.Source
    sErrDesc = Err.Description
    lErrLine = Erl
    Me.ParentMxUForm.EventsEnabled = bEvtsEnbld
    fmodErrors_RaiseError lErrN, sErrSrc, "mxUfCtrlEventsHFormatting2.GrpList", sErrDesc, lErrLine

End Sub

''''''''''''''
' LgdText
''''''''''''''
Private Sub LgdText(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim sTypeUID    As String, sToken As String, sLvl As String
Dim cLegends    As Collection
Dim mxLeg       As mxLegendShape

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub
    If oArgCtrl.ListIndex = -1 Then Exit Sub

    If Not ResolveLegendSource(oArgCtrl.Name, sTypeUID, sToken, sLvl) Then _
        Err.Raise peERR_ERRHDL_CODENBR_LEGENDNOTFOUND, "mxUfCtrlEventsHFormatting2.LgdText", "Unregistered legend source : " & oArgCtrl.Name
    Set cLegends = Me.ParentMap.LegendShapes.FindBySource(sTypeUID, sToken, sLvl)
    If cLegends.Count = 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_LEGENDNOTFOUND, "mxUfCtrlEventsHFormatting2.LgdText", "No legend answers to " & oArgCtrl.Name

'---- The item keeps the choice ; RefreshItem redraws it and persists it
    For Each mxLeg In cLegends
        mxLeg.GroupText = CLng(oArgCtrl.List(oArgCtrl.ListIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL))
        Me.ParentMap.LegendShapes.RefreshItem mxLeg.InstanceUID
    Next
    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LgdText", Err.Description, Erl

End Sub

''''''''''''''
' PaletTp
''''''''''''''
Private Sub PaletTp(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim sLvl        As String
Dim iSerial     As Integer
Dim sTokID      As String

    If Me.ParentMxUForm.EventsEnabled = False Then Exit Sub
    If oArgCtrl.ListIndex = -1 Then Exit Sub

    sLvl = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name)
    iSerial = CInt(Me.MapIDsHandler.GetIDSerialNumber(oArgCtrl.Name))

    '-- palette is an axis of its own : nothing to recompute, only to repaint
    Me.ParentMap.MapColoring.SetPaletteType iSerial, sLvl, _
        CInt(oArgCtrl.List(oArgCtrl.ListIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL))
    SyncPaletteControls iSerial, sLvl
    Me.ParentMap.MapColoring.ApplyColoring CInt(iSerial), sLvl

    '-- the group legend's text combo shows for a classified palette only (Me>SyncLegendControls) :
    '   the token page is the selected page of the level's Objects multipage, found as ShpVisb_Click does
    If Me.MapIDsHandler.IsGroupLevel(sLvl) Then
        sTokID = Me.MapIDsHandler.GetIDColorTokenFromGroupColorToken(Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name))
        SyncLegendControls SetControl(peCMltpg, peObjects, sLvl & Me.ParentMap.DataShapeTypes.DataShapeTypeTokenTypeIDs(sTokID)).SelectedItem
    End If

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.PaletTp", Err.Description, Erl

End Sub

''''''''''''''
' PositnH
''''''''''''''
Private Sub PositnH(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim oCtrl    As control
Dim mxDShp   As Variant 'mxDataShape
Dim sLvl     As String
Dim sTokID   As String
Dim sLvlType As String

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    sLvl = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name)
    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)
    sLvlType = sLvl & sTokID

    Set oCtrl = SetControl(peCmbBox, pePositnH, sLvlType)
    Dim vPositionKey As Variant
    vPositionKey = oCtrl.List(oCtrl.ListIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL)
    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sTokID)
        mxDShp.PositionH = vPositionKey
    Next
    Me.ParentMxUForm.UpdateControlsTable oCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.PositnH", Err.Description, Erl

End Sub

''''''''''''''
' PositnP
''''''''''''''
Private Sub PositnP(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim oPageControls       As Controls
Dim oCtrl               As control
Dim mxDShp              As Variant 'mxDataShape
Dim i                   As Long
Dim sLvl                As String
Dim sTokID              As String
Dim sLvlType            As String

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    sLvl = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name)
    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)
    sLvlType = sLvl & sTokID

'---- Sets 'position' page controls
    For i = 0 To SetControl(peCMltpg, peActions, sLvlType).Pages.Count - 1
        If Me.MapIDsHandler.HasControlPrefix(SetControl(peCMltpg, peActions, sLvlType).Pages(i).Name, peClPage, peShpPosn) Then
            Set oPageControls = SetControl(peCMltpg, peActions, sLvlType).Pages(i).Controls
            Exit For
        End If
    Next

'---- Deactivates all controls in the position page if the PositionP ComboBox index is set to "No changes"
    If SetControl(peCmbBox, pePositnP, sLvlType).ListIndex <= ciCTL_UFFORMTG_CMBBOX_POSN_INDEXNOCHANGE Then
        For Each oCtrl In oPageControls: oCtrl.Enabled = False: Next
        SetControl(peCmbBox, pePositnP, sLvlType).Enabled = True
        SetControl(peLabelC, pePositnP, sLvlType).Enabled = True

    Else
'---- Tests if there is no circularity within the objects positions if ComboBox have changed
        With SetControl(peCmbBox, pePositnP, sLvlType)
    '-- if one
        If TestCircularityInPositions(.Name, .List(.ListIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL)) Then
            '- a circularity has been detected and UForm was never saved
            If Me.ParentMap.MapBackupSheet.UfFormattingSaved = 0 Then
                'Reinitiates combobox to default value
                .ListIndex = ciCTL_UFFORMTG_CMBBOX_POSN_INDEXNOCHANGE
            '- a circularity has been detected and UForm was previously saved
            Else
                'Reinitiates combobox to previous value
                .ListIndex = Me.ParentMxUForm.ReloadControlValue(.Name)
            End If
    '-- if none
        Else
            '- Activates all controls in the position page
            For Each oCtrl In oPageControls: oCtrl.Enabled = True: Next
            '- Sets the PositionP property of all targeted DataShapes
            For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sTokID)
                Set oCtrl = SetControl(peCmbBox, pePositnP, sLvlType)
                mxDShp.PositionP = oCtrl.List(oCtrl.ListIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL)
            Next
        End If
        End With
    End If

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.PositnP", Err.Description, Erl

End Sub

''''''''''''''
' PositnV
''''''''''''''
Private Sub PositnV(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim oCtrl    As control
Dim mxDShp   As Variant 'mxDataShape
Dim sLvl     As String
Dim sTokID   As String
Dim sLvlType As String

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    sLvl = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name)
    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)
    sLvlType = sLvl & sTokID

    Set oCtrl = SetControl(peCmbBox, pePositnV, sLvlType)
    Dim vPositionKey As Variant
    vPositionKey = oCtrl.List(oCtrl.ListIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL)
    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sTokID)
        mxDShp.PositionV = vPositionKey
    Next
    
    Me.ParentMxUForm.UpdateControlsTable oCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.PositnV", Err.Description, Erl

End Sub

''''''''''''''
' GObjSrc
''''''''''''''
Private Sub GObjSrc(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    With Me.ParentMap
        .GeocodedShapes.ObjectsCoordinatesSheetCodeName = oArgCtrl.List(oArgCtrl.ListIndex, peCTL_CLSTBX_COLINDX_UFFRMT_GSHPSRCSHEET)
        .MapBackupSheet.SaveFlagsGObjectsCoordinatesSheetCodeName
    End With

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.GObjSrc", Err.Description, Erl

End Sub



'--------------------------
' Actions - COptBt_Click
'--------------------------

''''''''''''''
' LbAWdth
''''''''''''''
Private Sub LbAWdth(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim oCtrl    As MSForms.control
Dim mxDShp   As Variant 'mxDataShape
Dim avTmp()
Dim v        As Variant
Dim sLvl     As String
Dim sTokID   As String
Dim sLvlType As String

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    sLvl = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name)
    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)
    sLvlType = sLvl & sTokID

    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sTokID)
        mxDShp.AutonomousLabelSize = _
         IIf(oArgCtrl = True, -1, SetControl(peCSpBtn, peLbMWdth, sLvlType).Value)
        mxDShp.FormatTextWrapping
    Next
    Me.ParentMap.DataShapes.DataShapesFormatter.SetDShapesPosition sLvl, sTokID
    
    avTmp = Array(peLabelC, peCSpBtn, peCLabel)
    For Each v In avTmp
        Set oCtrl = SetControl(v, peLbMWdth, sLvlType)
        oCtrl.Enabled = Not oArgCtrl
        Me.ParentMxUForm.UpdateControlsTable oCtrl
    Next

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LbAWdth", Err.Description, Erl

End Sub

''''''''''''''
' LbMWdth
''''''''''''''
Private Sub LbMWdth(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim oCtrl    As MSForms.control
Dim mxDShp   As Variant 'mxDataShape
Dim avTmp()
Dim v        As Variant
Dim sLvl     As String
Dim sTokID   As String
Dim sLvlType As String

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    sLvl = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name)
    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)
    sLvlType = sLvl & sTokID

    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sTokID)
        mxDShp.AutonomousLabelSize = _
         IIf(oArgCtrl = False, -1, SetControl(peCSpBtn, peLbMWdth, sLvlType).Value)
        mxDShp.FormatTextWrapping
    Next
    Me.ParentMap.DataShapes.DataShapesFormatter.SetDShapesPosition sLvl, sTokID
    
    avTmp = Array(peLabelC, peCSpBtn, peCLabel)
    For Each v In avTmp
        Set oCtrl = SetControl(v, peLbMWdth, sLvlType)
        oCtrl.Enabled = oArgCtrl
        Me.ParentMxUForm.UpdateControlsTable oCtrl
    Next

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LbMWdth", Err.Description, Erl

End Sub


''''''''''''''
' LblPcnt_COptBt
''''''''''''''
Private Sub LblPcnt_COptBt(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim oCtrl               As MSForms.control
Dim mxDShp              As Variant 'mxDataShape
Dim sDShpTypeTokenID    As String, sSriesContainerID As String, sSrsID As String, sLblID As String
Dim bValue              As Boolean
Dim iLBnd               As Long, iUBnd As Long, i As Long
Dim sLvl                As String
Dim sLvlType            As String

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    sLvl = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name)
    sLvlType = sLvl & Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)

    With Me.MapIDsHandler
        sDShpTypeTokenID = .GetDataShapeTypeTokenID(oArgCtrl.Name)
        sSriesContainerID = Me.ParentMap.DataShapeTypes.DataShapeTypeTokenTypeIDs(sDShpTypeTokenID)
        sSriesContainerID = Replace(sSriesContainerID, .SetMapObjectType(peTypeObjType), .SetMapObjectType(peContainerObjType))
    End With

    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sSriesContainerID)

        With mxDShp.DataChart

        sSrsID = .Chart.FullSeriesCollection(1).Name
        If sDShpTypeTokenID = sSriesContainerID Then
            iLBnd = LBound(.Chart.FullSeriesCollection(1).Values)
            iUBnd = UBound(.Chart.FullSeriesCollection(1).Values)
        Else
            iLBnd = Me.MapIDsHandler.GetSeriesPointSerialNumber(.DataSeriesCollection(sSrsID).MxPoints(sDShpTypeTokenID).BuiltInObject.Name)
            iUBnd = iLBnd
        End If

        For i = iLBnd To iUBnd
            sLblID = sSrsID & "_" & i
            If .DataSeriesCollection(sSrsID).MxPoints(i).BuiltInObject.HasDataLabel Then
                bValue = Not SetControl(peCOptBt, peLblVlue, sLvlType)
                .DataSeriesLabels(sLblID).ShowPercentage = bValue
                .DataSeriesLabels(sLblID).ShowValue = Not bValue
                If .DataSeriesLabels(sLblID).NumberFormatInPercent = Not bValue Then _
                  .DataSeriesLabels(sLblID).NumberFormatInPercent = bValue
            End If
        Next i

        End With

    Next

    Set oCtrl = SetControl(peChkBox, peLblPcnt, sLvlType)
    If bValue = True Then: Me.ParentMxUForm.EventsEnabled = False: oCtrl.Value = Not bValue: Me.ParentMxUForm.EventsEnabled = True
    oCtrl.Enabled = Not bValue
    Me.ParentMxUForm.UpdateControlsTable oCtrl
    Set oCtrl = SetControl(peCOptBt, peLblPcnt, sLvlType)
    Me.ParentMxUForm.UpdateControlsTable oCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LblPcnt_COptBt", Err.Description, Erl

End Sub

''''''''''''''
' LblPos1   (N.B: SetDChartLabelsPosition depends on control name)
''''''''''''''
Private Sub LblPos1(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    Dim sTokID As String
    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)

    Select Case True
    Case Me.MapIDsHandler.GetMapObjectType(sTokID) = peContainerObjType
        Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartLabelsPosition oArgCtrl, True
    Case Me.MapIDsHandler.GetMapObjectType(sTokID) = peDataObjType
        Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartLabelsPosition oArgCtrl
    End Select

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LblPos1", Err.Description, Erl

End Sub

''''''''''''''
' LblPos2   (N.B: SetDChartLabelsPosition depends on control name)
''''''''''''''
Private Sub LblPos2(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    Dim sTokID As String
    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)

    Select Case True
    Case Me.MapIDsHandler.GetMapObjectType(sTokID) = peContainerObjType
        Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartLabelsPosition oArgCtrl, True
    Case Me.MapIDsHandler.GetMapObjectType(sTokID) = peDataObjType
        Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartLabelsPosition oArgCtrl
    End Select

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LblPos2", Err.Description, Erl

End Sub

''''''''''''''
' LblPos3   (N.B: SetDChartLabelsPosition depends on control name)
''''''''''''''
Private Sub LblPos3(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    Dim sTokID As String
    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)

    Select Case True
    Case Me.MapIDsHandler.GetMapObjectType(sTokID) = peContainerObjType
        Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartLabelsPosition oArgCtrl, True
    Case Me.MapIDsHandler.GetMapObjectType(sTokID) = peDataObjType
        Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartLabelsPosition oArgCtrl
    End Select

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LblPos3", Err.Description, Erl

End Sub

''''''''''''''
' LblPos4   (N.B: SetDChartLabelsPosition depends on control name)
''''''''''''''
Private Sub LblPos4(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    Dim sTokID As String
    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)

    Select Case True
    Case Me.MapIDsHandler.GetMapObjectType(sTokID) = peContainerObjType
        Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartLabelsPosition oArgCtrl, True
    Case Me.MapIDsHandler.GetMapObjectType(sTokID) = peDataObjType
        Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartLabelsPosition oArgCtrl
    End Select

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LblPos4", Err.Description, Erl

End Sub

''''''''''''''
' LblVlue_COptBt
''''''''''''''
Private Sub LblVlue_COptBt(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim oCtrl  As MSForms.control
Dim mxDShp As Variant 'mxDataShape
Dim sTokID   As String
Dim sLvlType As String

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)
    sLvlType = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name) & sTokID

    With Me.ParentMap.DataShapes.DataShapesFormatter

        If Me.MapIDsHandler.GetMapObjectType(sTokID) = peContainerObjType Then
            .SetDChartLabelsValueVisible oArgCtrl, True
            If oArgCtrl Then
                Set oCtrl = SetControl(peCSpBtn, peDgtsCnt, sLvlType)
                .SetDChartLabelsNumberFormat oCtrl, True
                If Me.MapIDsHandler.IsMxChartType(oArgCtrl.Name, pePie) Then LblPcnt_COptBt oArgCtrl
            End If

        ElseIf Me.MapIDsHandler.GetMapObjectType(sTokID) = peDataObjType Then
            .SetDChartLabelsValueVisible oArgCtrl
            If oArgCtrl Then
                Set oCtrl = SetControl(peCSpBtn, peDgtsCnt, sLvlType)
                .SetDChartLabelsNumberFormat oCtrl
                If Me.MapIDsHandler.IsMxChartType(oArgCtrl.Name, pePie) Then LblPcnt_COptBt oArgCtrl
            End If
        End If

    End With

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl
    
    RefreshLegendsOfControl oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LblVlue_COptBt", Err.Description, Erl

End Sub

''''''''''''''
' LgdZone   (COptBt_LgdZon<n>, Map tab : n = the peOBJ_LGDSHP_ZNPOSTNS value - left 1, right, top, bottom)
''''''''''''''
Private Sub LgdZone(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    Dim oCtrl As MSForms.control

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub
    If Not oArgCtrl.Value Then Exit Sub         'only the button turned on applies

'---- What the ribbon drop-down does (mmodCustomRibbon>RCbMapLayoutLegendPos), greyed while this form
'     is open : the Let re-lays out the legends
    With Me.ParentMap.MapLayout
        .LegendZonePosition = CLng(Me.MapIDsHandler.GetControlFunctionSerialNumber(oArgCtrl.Name))
        .SetPrintArea
        .SaveSettingsMapLayout
    End With
    mmodCustomRibbon.InvalidateLegendControls

'---- The four buttons of the frame changed together
    For Each oCtrl In oArgCtrl.Parent.Controls
        Me.ParentMxUForm.UpdateControlsTable oCtrl
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LgdZone", Err.Description, Erl

End Sub

''''''''''''''
' LongLbl
''''''''''''''
Private Sub LongLbl(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim mxDShp As Variant 'mxDataShape / mxSectorShape
Dim sLvl   As String
Dim sTokID As String

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    sLvl = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name)
    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)

    With Me.MapIDsHandler

        Select Case True

            Case .IsType(sTokID, peSector, peShape)
                For Each mxDShp In Me.ParentMap.SectorShapes
                    If mxDShp.Level = sLvl Then mxDShp.LabelSetting = peFCT_UFFRMT_LBLSETG_LONGLBL: mxDShp.SetText
                Next

            Case .IsType(sTokID, peSector, peLabel)
                'Sets label
                For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sTokID)
                    mxDShp.SetSectorLabelText peFCT_UFFRMT_LBLSETG_LONGLBL
                Next
                'Repositions label
                Me.ParentMap.DataShapes.DataShapesFormatter.SetDShapesPosition sLvl, sTokID

        End Select

    End With

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LongLbl", Err.Description, Erl

End Sub

''''''''''''''
' ShrtLbl
''''''''''''''
Private Sub ShrtLbl(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    Dim mxDShp As Variant 'mxDataShape

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    Dim sLvl   As String
    Dim sTokID As String
    sLvl = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name)
    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)

    With Me.MapIDsHandler

        Select Case True

            Case .IsType(sTokID, peSector, peShape)
                For Each mxDShp In Me.ParentMap.SectorShapes
                    If mxDShp.Level = sLvl Then mxDShp.LabelSetting = peFCT_UFFRMT_LBLSETG_SHORTLBL: mxDShp.SetText
                Next

            Case .IsType(sTokID, peSector, peLabel)
                'Sets label
                For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sTokID)
                    mxDShp.SetSectorLabelText peFCT_UFFRMT_LBLSETG_SHORTLBL
                Next
                'Repositions label
                Me.ParentMap.DataShapes.DataShapesFormatter.SetDShapesPosition sLvl, sTokID

        End Select

    End With

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.ShrtLbl", Err.Description, Erl

End Sub


''''''''''''''cspinbuton_change

'--------------------------
' Actions - CSpBtn_Change
'--------------------------

''''''''''''''
' BChtGap
''''''''''''''
Private Sub BChtGap(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    Dim sLvlType As String
    sLvlType = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name) & Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)

    Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartSeriesOverlap oArgCtrl
    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Dim oCtrl As MSForms.control
    Set oCtrl = SetControl(peCLabel, peBChtGap, sLvlType)
    oCtrl.Caption = oArgCtrl.Value
    Me.ParentMxUForm.UpdateControlsTable oCtrl

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl
    
    RefreshLegendsOfControl oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.BChtGap", Err.Description, Erl

End Sub

''''''''''''''
' BrWidth
''''''''''''''
Private Sub BrWidth(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    Dim sLvlType As String
    sLvlType = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name) & Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)

    Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartSeriesGapWidth oArgCtrl
    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Dim oCtrl As MSForms.control
    Set oCtrl = SetControl(peCLabel, peBrWidth, sLvlType)
    oCtrl.Caption = oArgCtrl.Value
    Me.ParentMxUForm.UpdateControlsTable oCtrl

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl
    
    RefreshLegendsOfControl oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.BrWidth", Err.Description, Erl

End Sub

''''''''''''''
' TFntSiz
''''''''''''''
Private Sub TFntSiz(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    Dim sLvlType As String
    sLvlType = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name) & Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)

    Me.ParentMap.DataShapes.DataShapesFormatter.SetDShapesFontSize oArgCtrl

    Dim oCtrl As MSForms.control
    Set oCtrl = SetControl(peCLabel, peTFntSiz, sLvlType)
    oCtrl.Caption = oArgCtrl.Value
    Me.ParentMxUForm.UpdateControlsTable oCtrl

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.TFntSiz", Err.Description, Erl

End Sub

''''''''''''''
' LFntSiz
''''''''''''''
Private Sub LFntSiz(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    Dim sTokID   As String
    Dim sLvlType As String
    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)
    sLvlType = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name) & sTokID

    Select Case True
    Case Me.MapIDsHandler.GetMapObjectType(sTokID) = peContainerObjType
        Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartLabelsFontSize oArgCtrl, True
    Case Me.MapIDsHandler.GetMapObjectType(sTokID) = peDataObjType
        Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartLabelsFontSize oArgCtrl
    End Select

    Dim oCtrl As MSForms.control
    Set oCtrl = SetControl(peCLabel, peLFntSiz, sLvlType)
    oCtrl.Caption = oArgCtrl.Value
    Me.ParentMxUForm.UpdateControlsTable oCtrl

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LFntSiz", Err.Description, Erl

End Sub

''''''''''''''
' SetCoef
''''''''''''''
Private Sub SetCoef(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    Dim sLvlType As String
    sLvlType = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name) & Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)

    Select Case True

        Case Me.MapIDsHandler.IsMxChartType(oArgCtrl.Name, peBar)
            Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartBarsHeightScale oArgCtrl
            
        Case Me.MapIDsHandler.IsMxChartType(oArgCtrl.Name, peCircle)
            Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartSeriesBubbleScale oArgCtrl

    End Select

'---- Updates coefficient label caption
    Dim oCtrl As MSForms.control
    Set oCtrl = SetControl(peCLabel, peSetCoef, sLvlType)
    oCtrl.Caption = oArgCtrl.Value
    Me.ParentMxUForm.UpdateControlsTable oCtrl

'---- Updates ControlsTable and exits
    Me.ParentMxUForm.UpdateControlsTable oArgCtrl
    
    RefreshLegendsOfControl oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.SetCoef", Err.Description, Erl

End Sub

''''''''''''''
' OffsetH
''''''''''''''
Private Sub OffsetH(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim oCtrl    As control
Dim mxDShp   As Variant 'mxDataShape
Dim sLvl     As String
Dim sTokID   As String
Dim sLvlType As String

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    sLvl = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name)
    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)
    sLvlType = sLvl & sTokID

    Set oCtrl = SetControl(peCSpBtn, peOffsetH, sLvlType)
    Dim vOffsetValue As Variant
    vOffsetValue = oCtrl.Value
    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sTokID)
        mxDShp.OffsetH = vOffsetValue
    Next
    Me.ParentMxUForm.UpdateControlsTable oCtrl

    Set oCtrl = SetControl(peCLabel, peOffsetH, sLvlType)
    oCtrl.Caption = SetControl(peCSpBtn, peOffsetH, sLvlType)
    Me.ParentMxUForm.UpdateControlsTable oCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.OffsetH", Err.Description, Erl

End Sub

''''''''''''''
' OffsetV
''''''''''''''
Private Sub OffsetV(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim oCtrl    As control
Dim mxDShp   As Variant 'mxDataShape
Dim sLvl     As String
Dim sTokID   As String
Dim sLvlType As String

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    sLvl = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name)
    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)
    sLvlType = sLvl & sTokID

    Set oCtrl = SetControl(peCSpBtn, peOffsetV, sLvlType)
    Dim vOffsetValue As Variant
    vOffsetValue = oCtrl.Value
    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sTokID)
        mxDShp.OffsetV = vOffsetValue
    Next
    Me.ParentMxUForm.UpdateControlsTable oCtrl

    Set oCtrl = SetControl(peCLabel, peOffsetV, sLvlType)
    oCtrl.Caption = SetControl(peCSpBtn, peOffsetV, sLvlType)
    Me.ParentMxUForm.UpdateControlsTable oCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.OffsetV", Err.Description, Erl

End Sub

''''''''''''''
' ColrLum
''''''''''''''
Private Sub ColrLum(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim sLvl     As String
Dim iSerial  As Integer

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    sLvl = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name)
    iSerial = CInt(Me.MapIDsHandler.GetIDSerialNumber(oArgCtrl.Name))
    If Not ValidateColoringInputs(iSerial, sLvl) Then Exit Sub

'---- Sets the contrast - a preset turns into Custom first, from its own values
    With Me.ParentMap.MapColoring
        .AdoptSchemeAsCustom iSerial, sLvl
        .SetLuminance iSerial, sLvl, oArgCtrl.Value
    End With

'---- Shows it before coloring : an error in the coloring would otherwise leave the model and the screen
'     apart
    SyncPaletteControls iSerial, sLvl
    Me.ParentMap.MapColoring.ApplyColoring CInt(iSerial), sLvl

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.ColrLum", Err.Description, Erl

End Sub
''''''''''''''
' Complxt
''''''''''''''
Private Sub Complxt(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim oCtrl As control
Dim mxSctShp As mxSectorShape

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    For Each mxSctShp In Me.ParentMap.SectorShapes
        If mxSctShp.IsMain = False Then
            With ActiveSheet.Shapes(mxSctShp.ShapeUID)
                If .Nodes.Count <= -oArgCtrl.Value Then .Visible = False Else .Visible = True
            End With
        End If
    Next

    With Me.MapIDsHandler
        Set oCtrl = SetControl(peCLabel, peComplxt, _
                    .SetIDLevelID(peGeocodedShapesLevel) & _
                    .SetMapShapeType(peBackground, peShape) & _
                    .SetDataShapeTypeTokenSerialIDAll)
    End With
    oCtrl.Caption = oArgCtrl.Value + 100 & GetText("UFM_UFFORMTG_CTL_VLUE_PERCENT")
    Me.ParentMxUForm.UpdateControlsTable oCtrl

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.Complxt", Err.Description, Erl

End Sub

''''''''''''''
' ColrCnt
''''''''''''''
Private Sub ColrCnt(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

Dim oCtrl    As MSForms.control
Dim sLvl     As String
Dim iSerial  As Integer
Dim sLvlType As String

    sLvl = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name)
    iSerial = CInt(Me.MapIDsHandler.GetIDSerialNumber(oArgCtrl.Name))
    sLvlType = sLvl & Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)

    Me.ParentMap.MapColoring.SetColorsCount iSerial, sLvl, oArgCtrl.Value

    Set oCtrl = SetControl(peCLabel, peColrCnt, sLvlType)
    oCtrl.Caption = oArgCtrl.Value
    Me.ParentMxUForm.UpdateControlsTable oCtrl

    ClcBnds oArgCtrl

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.ColrCnt", Err.Description, Erl

End Sub

''''''''''''''
' DgtsCnt
''''''''''''''
Private Sub DgtsCnt(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim mxSctShp    As Variant 'mxSectorShape
Dim mxDShp      As Variant 'mxDataShape
Dim sLvl        As String
Dim sTokID      As String
Dim sLvlType    As String

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    With Me.MapIDsHandler

        sLvl = .GetLvlFromID(oArgCtrl.Name)
        sTokID = .GetDataShapeTypeTokenID(oArgCtrl.Name)
        If .IsGroupLevel(sLvl) Then sTokID = .GetIDColorTokenFromGroupColorToken(sTokID)
        sLvlType = sLvl & sTokID

        Select Case True

        Case .GetMapObjectType(sTokID) = peDataObjType
            'sectors text (sectors labels)
            If .IsType(sTokID, peSector, peShape) Then
                For Each mxSctShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sTokID)
                    mxSctShp.MapShapeText.SetNumberFormat _
                        oArgCtrl.Value, SetControl(peChkBox, peLblPcnt, sLvlType)
                Next
            'sectors text (sectors values)
            ElseIf .IsType(sTokID, peSector, peColor) Then
                Dim sDShpTypeTokenID As String
                sDShpTypeTokenID = .GetIDSectorShapeTokenFromColorToken(sTokID)
                For Each mxSctShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sDShpTypeTokenID)
                    mxSctShp.MapShapeText.SetNumberFormat _
                        oArgCtrl.Value, SetControl(peChkBox, peLblPcnt, sLvlType)
                Next
                '-- the level's legend reads the format of the values it describes
                PushLegendNumberFormat oArgCtrl, CBool(SetControl(peChkBox, peLblPcnt, sLvlType).Value), CInt(oArgCtrl.Value)
            'autonomous labels
            ElseIf .IsType(sTokID, peLabelShape, peLabel) Then
                For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sTokID)
                    mxDShp.SetNumberFormat _
                     oArgCtrl.Value, SetControl(peChkBox, peLblPcnt, sLvlType)
                Next
            Else
            'Labels of one data in DataShapes charts
                Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartLabelsNumberFormat oArgCtrl
            End If

        'Labels of all data in DataShapes charts
        Case .GetMapObjectType(sTokID) = peContainerObjType
            Me.ParentMap.DataShapes.DataShapesFormatter.SetDChartLabelsNumberFormat oArgCtrl, True

        End Select

    End With

    Dim oCtrl As MSForms.control
    Set oCtrl = SetControl(peCLabel, peDgtsCnt, sLvlType)
    oCtrl.Caption = oArgCtrl.Value
    Me.ParentMxUForm.UpdateControlsTable oCtrl

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl
    
    RefreshLegendsOfControl oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.DgtsCnt", Err.Description, Erl

End Sub

''''''''''''''
' FntSize
''''''''''''''
Private Sub FntSize(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    Dim sTokID   As String
    Dim sLvlType As String
    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)
    sLvlType = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name) & sTokID

    Select Case True

    Case Me.MapIDsHandler.GetMapObjectType(sTokID) = peSectorObjType
        Me.ParentMap.SectorShapes.SetSctShapesFontSize oArgCtrl

    Case Me.MapIDsHandler.GetMapObjectType(sTokID) = peContainerObjType
        Me.ParentMap.DataShapes.DataShapesFormatter.SetDShapesFontSize oArgCtrl

    Case Me.MapIDsHandler.IsType(oArgCtrl.Name, peLabelShape, peLabel), Me.MapIDsHandler.IsType(oArgCtrl.Name, peSector, peLabel)
        Me.ParentMap.DataShapes.DataShapesFormatter.SetDShapesFontSize oArgCtrl

    Case Me.MapIDsHandler.IsType(oArgCtrl.Name, peSector, peColor)
        Me.ParentMap.SectorShapes.SetSctShapesValueFontSize oArgCtrl     'the value paragraph
    
    End Select

    Dim oCtrl As MSForms.control
    Set oCtrl = SetControl(peCLabel, peFntSize, sLvlType)
    oCtrl.Caption = oArgCtrl.Value
    Me.ParentMxUForm.UpdateControlsTable oCtrl

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.FntSize", Err.Description, Erl

End Sub

''''''''''''''
' IntvCnt
''''''''''''''
Private Sub IntvCnt(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim sLvl     As String
Dim sLvlType As String
Dim iSerial  As Integer

    If Me.ParentMxUForm.EventsEnabled = False Then Exit Sub

    sLvl = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name)
    iSerial = CInt(Me.MapIDsHandler.GetIDSerialNumber(oArgCtrl.Name))
    sLvlType = sLvl & Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)

    Me.ParentMap.MapColoring.SetIntervalsPerSide iSerial, sLvl, CInt(oArgCtrl.Value)
    SetControl(peCLabel, peIntvCnt, sLvlType).Caption = oArgCtrl.Value

    RecomputeFixedIntervals iSerial, sLvl
    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.IntvCnt", Err.Description, Erl

End Sub

''''''''''''''
' LbMWdth_CspBtn
''''''''''''''
Private Sub LbMWdth_CspBtn(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim mxDShp   As Variant 'mxDataShape
Dim sLvl     As String
Dim sTokID   As String
Dim sLvlType As String

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    sLvl = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name)
    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)
    sLvlType = sLvl & sTokID

    For Each mxDShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sTokID)
        mxDShp.AutonomousLabelSize = _
             IIf(SetControl(peCOptBt, peLbMWdth, sLvlType).Value = False, -1, oArgCtrl.Value)
        mxDShp.FormatTextWrapping
    Next

    ' Repositions label
    Me.ParentMap.DataShapes.DataShapesFormatter.SetDShapesPosition sLvl, sTokID

    Dim oCtrl As MSForms.control
    Set oCtrl = SetControl(peCLabel, peLbMWdth, sLvlType)
    oCtrl.Caption = oArgCtrl.Value
    Me.ParentMxUForm.UpdateControlsTable oCtrl

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl
    Me.ParentMxUForm.UpdateControlsTable SetControl(peCLabel, peLbMWdth, sLvlType)

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LbMWdth_CspBtn", Err.Description, Erl

End Sub


Private Sub LgdOrdr(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim sTypeUID As String, sToken As String, sLvl As String
Dim cLegends As Collection
Dim mxLeg    As mxLegendShape
Dim lNewRank As Long, lOldRank As Long

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    If Not ResolveLegendSource(oArgCtrl.Name, sTypeUID, sToken, sLvl) Then _
        Err.Raise peERR_ERRHDL_CODENBR_LEGENDNOTFOUND, "mxUfCtrlEventsHFormatting2.LgdOrdr", "Unregistered legend source : " & oArgCtrl.Name
    Set cLegends = Me.ParentMap.LegendShapes.FindBySource(sTypeUID, sToken, sLvl)
    If cLegends.Count = 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_LEGENDNOTFOUND, "mxUfCtrlEventsHFormatting2.LgdOrdr", "No legend answers to " & oArgCtrl.Name
    
    Set mxLeg = cLegends(1)                      'order is per item : the first answering item

    '-- the ceiling first : a click past the shown legends count is brought back to it before it is read
    SetLegendOrderSpinMax oArgCtrl

'---- The spin mirrors the rank among the shown legends (Me>SyncLegendControls) : value = shown count + 1
'     - rank, so that its down arrow moves the legend down. The spin is greyed while
'     the legend is hidden : a hidden legend here is a broken contract
    With Me.ParentMap.LegendShapes
        lOldRank = .VisibleRank(mxLeg)
        If lOldRank = 0 Then _
            Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxUfCtrlEventsHFormatting2.LgdOrdr", _
                      "Order of a hidden legend : " & mxLeg.InstanceUID
        lNewRank = .VisibleCount + 1 - CLng(oArgCtrl.Value)
        If lNewRank = lOldRank Then Exit Sub
        '-- the hidden legends are ignored : the move trades places with the shown ones only
        .MoveAmongVisible mxLeg, lNewRank - lOldRank
    End With

    Me.ParentMap.LegendShapes.OnZonePositionChanged

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LgdOrdr", Err.Description, Erl

End Sub


'''''''''''CSclBr_Change

'--------------------------
' Actions - CSclBr_Change
'--------------------------

''''''''''''''
' ColrHue
''''''''''''''
Private Sub ColrHue(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim sLvl     As String
Dim iSerial  As Integer

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    sLvl = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name)
    iSerial = CInt(Me.MapIDsHandler.GetIDSerialNumber(oArgCtrl.Name))
    If Not ValidateColoringInputs(iSerial, sLvl) Then Exit Sub

'---- Sets hue - a preset turns into Custom first, from its own values
    With Me.ParentMap.MapColoring
        .AdoptSchemeAsCustom iSerial, sLvl
        .SetHue iSerial, sLvl, oArgCtrl.Value
    End With
'---- Shows it (scheme list on Custom, swatches), then colors sectors
    SyncPaletteControls iSerial, sLvl
    Me.ParentMap.MapColoring.ApplyColoring CInt(iSerial), sLvl

    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.ColrHue", Err.Description, Erl

End Sub

''''''''''''''
' ClrHue2
''''''''''''''
Private Sub ClrHue2(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim sLvl     As String
Dim iSerial  As Integer

    If Me.ParentMxUForm.EventsEnabled = False Then Exit Sub

    sLvl = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name)
    iSerial = CInt(Me.MapIDsHandler.GetIDSerialNumber(oArgCtrl.Name))

'---- Sets the second hue - a preset turns into Custom first, from its own values
    With Me.ParentMap.MapColoring
        .AdoptSchemeAsCustom iSerial, sLvl
        .SetHue2 iSerial, sLvl, oArgCtrl.Value
    End With
    SyncPaletteControls iSerial, sLvl
    Me.ParentMap.MapColoring.ApplyColoring CInt(iSerial), sLvl
    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.ClrHue2", Err.Description, Erl

End Sub


''''''CTxBox_Change

'--------------------------
' Actions - CTxBox_Change
'--------------------------

''''''''''''''
' PivotVl
''''''''''''''
Private Sub PivotVl(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim sLvl    As String
Dim iSerial As Integer

    If Me.ParentMxUForm.EventsEnabled = False Then Exit Sub
    If oArgCtrl.Value = vbNullString Then Exit Sub
    If Not IsNumeric(oArgCtrl.Value) Then Exit Sub

    sLvl = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name)
    iSerial = CInt(Me.MapIDsHandler.GetIDSerialNumber(oArgCtrl.Name))

    Me.ParentMap.MapColoring.SetPivot iSerial, sLvl, CDbl(oArgCtrl.Value)
    RecomputeFixedIntervals iSerial, sLvl
    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.PivotVl", Err.Description, Erl

End Sub

''''''''''''''
' IntvSiz
''''''''''''''
Private Sub IntvSiz(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim sLvl    As String
Dim iSerial As Integer

    If Me.ParentMxUForm.EventsEnabled = False Then Exit Sub
    If oArgCtrl.Value = vbNullString Then Exit Sub
    If Not IsNumeric(oArgCtrl.Value) Then Exit Sub

    sLvl = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name)
    iSerial = CInt(Me.MapIDsHandler.GetIDSerialNumber(oArgCtrl.Name))

    Me.ParentMap.MapColoring.SetIntervalSize iSerial, sLvl, CDbl(oArgCtrl.Value)
    RecomputeFixedIntervals iSerial, sLvl
    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.IntvSiz", Err.Description, Erl

End Sub

''''''''''''''
' BndValN
''''''''''''''
Private Sub BndValN(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim sLvl    As String
Dim iSerial As Integer
Dim iQtlIdx As Integer

    If Me.ParentMxUForm.EventsEnabled = False Then Exit Sub
    If oArgCtrl.Value = vbNullString Then Exit Sub

    With Me.MapIDsHandler
    sLvl = .GetLvlFromID(oArgCtrl.Name)
    iSerial = CInt(.GetIDSerialNumber(oArgCtrl.Name))                 ' sectors layer (suffix serial)
    iQtlIdx = CInt(.GetControlFunctionSerialNumber(oArgCtrl.Name))    ' bound index (function trailing digit)
    End With

    With Me.ParentMap.MapColoring
    .SetClassBound iSerial, sLvl, iQtlIdx, oArgCtrl.Value
    .SetDataDiscretizationType iSerial, sLvl, peFCT_UFFRMT_DSCRETZN_MANUAL
    RefreshColorsBoundsLabels iSerial, sLvl
    If Not ValidateColoringInputs(iSerial, sLvl) Then Exit Sub
    .ApplyColoring CInt(iSerial), sLvl
    End With
    
    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.BndValN", Err.Description, Erl

End Sub


''''''CTxBox_KeyDown

'--------------------------
' Actions - CTxBox_KeyDown
'--------------------------

''''''''''''''
' LgdTitl
''''''''''''''
Private Sub LgdTitl(ByVal oArgCtrl As MSForms.control, ByVal avArgs As Variant)

    On Error GoTo ErrH:

Dim sTypeUID As String, sToken As String, sLvl As String
Dim cLegends As Collection
Dim mxLgdShp As mxLegendShape

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub
    If avArgs(0) <> vbKeyReturn Then Exit Sub            'the title applies on Enter, not per keystroke

    If Not ResolveLegendSource(oArgCtrl.Name, sTypeUID, sToken, sLvl) Then _
        Err.Raise peERR_ERRHDL_CODENBR_LEGENDNOTFOUND, "mxUfCtrlEventsHFormatting2.LgdTitl", "Unregistered legend source : " & oArgCtrl.Name
    Set cLegends = Me.ParentMap.LegendShapes.FindBySource(sTypeUID, sToken, sLvl)
    If cLegends.Count = 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_LEGENDNOTFOUND, "mxUfCtrlEventsHFormatting2.LgdTitl", "No legend answers to " & oArgCtrl.Name

'---- An empty text restores the default title
    For Each mxLgdShp In cLegends
        mxLgdShp.TitleOverride = Trim$(oArgCtrl.Text)
        Me.ParentMap.LegendShapes.RefreshItem mxLgdShp.InstanceUID
    Next
    Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LgdTitl", Err.Description, Erl

End Sub


'--------------------------
' Actions - CMltpg_Change
'--------------------------

''''''CMltpg_Change
''''''''''''''If Not Me.MapIDsHandler.HasIDSuffix(.PreviousPageName, Me.MapIDsHandler.SetDataShapeTypeTokenSerialIDTemplate) Then 'skips template page
' Actions_Change
''''''''''''''
Private Sub Actions_Change(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim oAllUfControls      As Controls
Dim oCurrentMultipage   As MultiPage
Dim oPage               As MSForms.Page

    Set oAllUfControls = Me.ParentMxUForm.UserForm.Controls
    Set oCurrentMultipage = Me.ParentMxUForm.UserForm.Controls(oArgCtrl.Name)

    Dim sTokID As String
    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name)

'---- Handles previous page : registers controls values and deletes all controls on page
    If Not Me.ParentMxUForm.LoadingInProgress Then
        If Not Me.MapIDsHandler.HasIDSuffix(Me.ParentMxUForm.PreviousPageName, Me.MapIDsHandler.SetDataShapeTypeTokenSerialIDTemplate) Then 'skips template page
            If Me.ParentMxUForm.PreviousMultipageName = oCurrentMultipage.Name Then
                HandlePreviousPageControls oCurrentMultipage
            Else
                HandlePreviousPageControls oAllUfControls(Me.ParentMxUForm.PreviousMultipageName)
            End If
        End If
    End If

'---- Initializes datahape objects labels positions option buttons captions
    With Me.MapIDsHandler
        If _
         (.IsMxChartType(sTokID, peBar) _
          Or .IsMxChartType(sTokID, peCircle) _
          Or .IsMxChartType(sTokID, pePie)) _
         And _
          (.GetMapObjectType(sTokID) = peDataObjType _
           Or .GetMapObjectType(sTokID) = peContainerObjType) Then InitDShapeLabelPositionOptBtns
    End With

'---- Highlights current pages
    For Each oPage In oCurrentMultipage.Pages
        oPage.Caption = Replace(Replace(oPage.Caption, "--", ""), "|", "")
    Next
    oCurrentMultipage.SelectedItem.Caption = "--|" & oCurrentMultipage.SelectedItem.Caption & "|--"

    If Not Me.ParentMxUForm.LoadingInProgress Then Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.Actions_Change", Err.Description, Erl

End Sub

'''''CMltpg_Change
''''''''''''''
' Objects_Change
''''''''''''''
Private Sub Objects_Change(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim mxParentUForm        As mxUForm
Dim oAllUfControls       As Controls
Dim oCurrentMultipage    As MultiPage
Dim sTargetDShpTypeToken As String
Dim sCurrentControlName  As String
Dim sDShpType            As String
Dim sLvl                 As Integer
Dim i                    As Long

    Set mxParentUForm = Me.ParentMxUForm

    sCurrentControlName = oArgCtrl.Name
    sLvl = Me.MapIDsHandler.GetLvlFromID(sCurrentControlName)
    sDShpType = Me.MapIDsHandler.GetDataShapeTypeFromID(sCurrentControlName)
    Set oAllUfControls = mxParentUForm.UserForm.Controls
    Set oCurrentMultipage = oAllUfControls(sCurrentControlName)
    sTargetDShpTypeToken = _
      Me.MapIDsHandler.GetDataShapeTypeTokenID(oAllUfControls(sCurrentControlName).SelectedItem.Name)

    With mxParentUForm

'---- Handles previous page : registers controls values and deletes all controls on page
        If Not .LoadingInProgress Then
        If Not Me.MapIDsHandler.HasIDSuffix(.PreviousPageName, Me.MapIDsHandler.SetDataShapeTypeTokenSerialIDTemplate) Then 'skips template page
            If .PreviousMultipageName = oCurrentMultipage.Name Then
                HandlePreviousPageControls oCurrentMultipage
            Else
                HandlePreviousPageControls oAllUfControls(mxParentUForm.PreviousMultipageName)
            End If
        End If
        End If

    End With

    With oCurrentMultipage

'---- Transition
        Dim oPage As MSForms.Page
        For Each oPage In .Pages
            oPage.Caption = Replace(Replace(oPage.Caption, "--", ""), "|", "")
        Next
        With .SelectedItem
            .TransitionEffect = fmTransitionEffectCoverRightDown
            .TransitionPeriod = 7000
            .Caption = "--|" & .Caption & "|--"
        End With

'---- Handles current page

        If .Value > peOBJ_UFFRMT_PGETYPE_OBJTEMPLATE Then

        '-- Copies controls
            mxParentUForm.CopyControls _
                oAllUfControls, .Pages(peOBJ_UFFRMT_PGETYPE_OBJTEMPLATE), .Pages(.Value), sTargetDShpTypeToken, sLvl

        '-- Hides unnecessary pages
            Dim oActionsMltpg As MSForms.MultiPage
            Dim sLvlAndTargetTypeToken As String
            sLvlAndTargetTypeToken = sLvl & sTargetDShpTypeToken
            With Me.MapIDsHandler
            Set oActionsMltpg = oAllUfControls(.SetControlPrefix(peCMltpg, peActions) & sLvlAndTargetTypeToken) 'CMltpg_Actions_L_XXXXXX_ZZZ"
            If .GetMapObjectType(sTargetDShpTypeToken) = peDataObjType And _
              Not .HasIDPrefix(sTargetDShpTypeToken, .SetMapShapeType(peLabelShape, peNone)) And _
              Not .HasIDPrefix(sTargetDShpTypeToken, .SetMapShapeType(peSector, peNone)) And _
              Not .HasIDPrefix(sTargetDShpTypeToken, .SetMapShapeType(peColorShape, peNone)) Then
              For i = 0 To oActionsMltpg.Pages.Count - 1
                    Set oPage = oActionsMltpg.Pages(i)
                    'ClPage_ShpOrdr_L_XXXXXX_ZZZ', 'ClPage_ShpPosn_L_XXXXXX_ZZZ', 'ClPage_TtleFmt_L_XXXXXX_ZZZ'
                    If oPage.Name = .SetControlPrefix(peClPage, peShpOrdr) & sLvlAndTargetTypeToken _
                     Or oPage.Name = .SetControlPrefix(peClPage, peShpPosn) & sLvlAndTargetTypeToken _
                     Or oPage.Name = .SetControlPrefix(peClPage, peTtleFmt) & sLvlAndTargetTypeToken _
                     Then oActionsMltpg.Pages(i).Visible = False
                Next
            End If
            '-- group colors : no sector text to pilot at the group level
            If .IsType(sTargetDShpTypeToken, peGroup, peColor) Then
                For i = 0 To oActionsMltpg.Pages.Count - 1
                    If oActionsMltpg.Pages(i).Name = .SetControlPrefix(peClPage, peDataFmt) & sLvlAndTargetTypeToken _
                        Then oActionsMltpg.Pages(i).Visible = False
                Next
            End If
            End With

        '-- Initiates page controls
            If Not Me.ParentMxUForm.LoadingInProgress Then
                SetControlsAtPageLoading oCurrentMultipage, oArgCtrl
            Else
                If Me.MapIDsHandler.IsType(sDShpType, peSector, peColor) Or Me.MapIDsHandler.IsType(sDShpType, peGroup, peColor) Then _
                    InitColoringComboBoxes oCurrentMultipage
                Me.ParentMxUForm.EventsEnabled = False
                If Not (Me.MapIDsHandler.IsType(sDShpType, peSector, peColor) Or Me.MapIDsHandler.IsType(sDShpType, peGroup, peColor)) And _
                   Not Me.MapIDsHandler.IsType(sDShpType, peSector, peShape) Then _
                    InitPositionComboBoxes oCurrentMultipage
                If Not (Me.MapIDsHandler.IsType(sDShpType, peSector, peColor) Or Me.MapIDsHandler.IsType(sDShpType, peGroup, peColor)) Then _
                    InitOrderListBoxes oCurrentMultipage
                For i = 0 To oCurrentMultipage.Pages.Count - 1
                    If oCurrentMultipage.Pages(i).Visible Then mxParentUForm.ReloadPageControlsProperties oCurrentMultipage.Pages(i)
                Next i
                SyncPageWithModel oCurrentMultipage, sDShpType
                Me.ParentMxUForm.EventsEnabled = True
            End If

        '-- Legend controls follow the model, never the controls table
            SyncLegendControls oCurrentMultipage.SelectedItem

        '-- Adds page in mxParentUForm.LoadedPages as true
            With oCurrentMultipage.SelectedItem
            If Not mxParentUForm.LoadedPages.Exists(.Name) Then
                mxParentUForm.LoadedPages.Add .Name, True
            End If
            End With


            If Not oActionsMltpg Is Nothing Then
                mxParentUForm.PreviousPageName = oActionsMltpg.SelectedItem.Name
                mxParentUForm.PreviousMultipageName = oActionsMltpg.Name
            Else
                mxParentUForm.PreviousPageName = oCurrentMultipage.SelectedItem.Name
                mxParentUForm.PreviousMultipageName = oCurrentMultipage.Name
            End If


        End If

    End With

    If Not Me.ParentMxUForm.LoadingInProgress Then Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.Objects_Change", Err.Description, Erl

End Sub

'''''
''''''''''''''
' AllShps_Change
''''''''''''''
Private Sub AllShps_Change(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim oAllUfControls       As Controls
Dim oCurrentMultipage    As MultiPage, oObjectsMltpg As MultiPage
Dim oPage                As MSForms.Page
Dim mxParentUForm        As mxUForm
Dim bEventsEnabled       As Boolean
Dim sLvl                 As String
Dim sTargetDShpTypeToken As String
Dim i                    As Long
Dim sDShpType            As String

    Set mxParentUForm = Me.ParentMxUForm
    sDShpType = Me.MapIDsHandler.GetDataShapeTypeFromID(oArgCtrl.Name)

    With mxParentUForm

    bEventsEnabled = .EventsEnabled
    .EventsEnabled = False

    Set oAllUfControls = mxParentUForm.UserForm.Controls
    Set oCurrentMultipage = oAllUfControls(oArgCtrl.Name)
    
    '-- lazy keyboard fallback : a Ctrl+Tab switch fires no MouseDown ; correctness first
    '   (the entered page may then show the old unpainted symptom - niche case)
    If mxParentUForm.HasPendingReloads Then mxParentUForm.ReloadAllPendingPages oCurrentMultipage

    If Not Me.ParentMxUForm.LoadingInProgress Then
        If .PreviousMultipageName = oCurrentMultipage.Name Then
            HandlePreviousPageControls oCurrentMultipage
        Else
            HandlePreviousPageControls oAllUfControls(.PreviousMultipageName)
        End If
    End If

    End With

    If oCurrentMultipage.SelectedItem.Controls.Count <> 0 Then

        Dim sMltpName As String
        With Me.MapIDsHandler
            sMltpName = .SetControlPrefix(peCMltpg, peAllLvls) _
                        & .SetIDLevelID(peAllLevels) _
                        & .GetDataShapeTypeTokenID(oArgCtrl.SelectedItem.Name)
            sLvl = .GetLvlFromID(oAllUfControls(sMltpName).SelectedItem.Name)
        End With

        On Error Resume Next
        Set oObjectsMltpg = SetControl(peCMltpg, peObjects, sLvl & Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.SelectedItem.Name))
        Err.Clear: On Error GoTo ErrH:
            
        If Not oObjectsMltpg Is Nothing Then
            If oObjectsMltpg.SelectedItem.Controls.Count = 0 Then
                sTargetDShpTypeToken = Me.MapIDsHandler.GetDataShapeTypeTokenID(oObjectsMltpg.SelectedItem.Name)

        '---- Handles previous page : registers controls values and deletes all controls on page
                If Not Me.ParentMxUForm.LoadingInProgress Then
                If Not Me.MapIDsHandler.HasIDSuffix(mxParentUForm.PreviousPageName, _
                  Me.MapIDsHandler.SetDataShapeTypeTokenSerialIDTemplate) Then 'skips template page
                    If mxParentUForm.PreviousMultipageName = oCurrentMultipage.Name Then
                        HandlePreviousPageControls oCurrentMultipage
                    Else
                        HandlePreviousPageControls oAllUfControls(mxParentUForm.PreviousMultipageName)
                    End If
                End If
                End If

                With oObjectsMltpg

        '---- Handles current page

                If .Value > peOBJ_UFFRMT_PGETYPE_OBJTEMPLATE Then

                '-- Copies controls
                    mxParentUForm.CopyControls _
                        oAllUfControls, .Pages(peOBJ_UFFRMT_PGETYPE_OBJTEMPLATE), .Pages(.Value), sTargetDShpTypeToken, sLvl

                '-- Hides unnecessary pages
                    Dim oMltpg As MSForms.MultiPage
                    Dim sLvlAndTargetTypeToken As String
                    sLvlAndTargetTypeToken = sLvl & sTargetDShpTypeToken
                    With Me.MapIDsHandler
                    If .GetMapObjectType(sTargetDShpTypeToken) = peDataObjType And _
                      Not .HasIDPrefix(sTargetDShpTypeToken, .SetMapShapeType(peLabelShape, peNone)) And _
                      Not .HasIDPrefix(sTargetDShpTypeToken, .SetMapShapeType(peSector, peNone)) And _
                      Not .HasIDPrefix(sTargetDShpTypeToken, .SetMapShapeType(peColorShape, peNone)) Then
                        Set oMltpg = oAllUfControls(.SetControlPrefix(peCMltpg, peActions) & sLvlAndTargetTypeToken)
                        For i = 0 To oMltpg.Pages.Count - 1
                            Set oPage = oMltpg.Pages(i)
                            If oPage.Name = .SetControlPrefix(peClPage, peShpOrdr) & sLvlAndTargetTypeToken _
                             Or oPage.Name = .SetControlPrefix(peClPage, peShpPosn) & sLvlAndTargetTypeToken _
                             Or oPage.Name = .SetControlPrefix(peClPage, peTtleFmt) & sLvlAndTargetTypeToken _
                             Then oMltpg.Pages(i).Visible = False
                        Next
                    End If
                    '-- group colors : no sector text to pilot at the group level
                    If .IsType(sTargetDShpTypeToken, peGroup, peColor) Then
                        Set oMltpg = oAllUfControls(.SetControlPrefix(peCMltpg, peActions) & sLvlAndTargetTypeToken)
                        For i = 0 To oMltpg.Pages.Count - 1
                            If oMltpg.Pages(i).Name = .SetControlPrefix(peClPage, peDataFmt) & sLvlAndTargetTypeToken _
                                Then oMltpg.Pages(i).Visible = False
                        Next
                    End If
                    End With
                    
                '-- Initiates page controls
                    If Not Me.ParentMxUForm.LoadingInProgress Then
                        SetControlsAtPageLoading oCurrentMultipage, oArgCtrl
                    Else
                        Me.ParentMxUForm.EventsEnabled = False
                        If Me.MapIDsHandler.IsType(sDShpType, peSector, peColor) Or Me.MapIDsHandler.IsType(sDShpType, peGroup, peColor) Then _
                            InitColoringComboBoxes oObjectsMltpg
                        If Not (Me.MapIDsHandler.IsType(sDShpType, peSector, peColor) Or Me.MapIDsHandler.IsType(sDShpType, peGroup, peColor)) And _
                           Not Me.MapIDsHandler.IsType(sDShpType, peSector, peShape) Then _
                            InitPositionComboBoxes oObjectsMltpg
                        If Not (Me.MapIDsHandler.IsType(sDShpType, peSector, peColor) Or Me.MapIDsHandler.IsType(sDShpType, peGroup, peColor)) Then _
                            InitOrderListBoxes oObjectsMltpg
                        For i = 0 To oObjectsMltpg.Pages.Count - 1
                            If oObjectsMltpg.Pages(i).Visible Then mxParentUForm.ReloadPageControlsProperties oObjectsMltpg.Pages(i)
                        Next i
                        SyncPageWithModel oObjectsMltpg, sDShpType
                        Me.ParentMxUForm.EventsEnabled = True
                    End If

                '-- Legend controls follow the model, never the controls table
                    SyncLegendControls oObjectsMltpg.SelectedItem
                    
                '-- Adds page in mxParentUForm.LoadedPages as true
                    With oObjectsMltpg.SelectedItem
                    If Not mxParentUForm.LoadedPages.Exists(.Name) Then
                        mxParentUForm.LoadedPages.Add .Name, True
                    End If
                    End With

                End If

                mxParentUForm.PreviousPageName = oObjectsMltpg.SelectedItem.Name
                mxParentUForm.PreviousMultipageName = oObjectsMltpg.Name

                End With

            End If

        Else

            Err.Clear
            On Error GoTo ErrH:
        '-- Initiates page controls
            If Not Me.ParentMxUForm.LoadingInProgress Then
                SetControlsAtPageLoading oCurrentMultipage, oArgCtrl
            Else
                Me.ParentMxUForm.EventsEnabled = False
                If Me.MapIDsHandler.IsType(sDShpType, peSector, peColor) Or Me.MapIDsHandler.IsType(sDShpType, peGroup, peColor) Then _
                    InitColoringComboBoxes oCurrentMultipage
                If Not (Me.MapIDsHandler.IsType(sDShpType, peSector, peColor) Or Me.MapIDsHandler.IsType(sDShpType, peGroup, peColor)) And _
                   Not Me.MapIDsHandler.IsType(sDShpType, peSector, peShape) Then _
                    InitPositionComboBoxes oCurrentMultipage
                If Not (Me.MapIDsHandler.IsType(sDShpType, peSector, peColor) Or Me.MapIDsHandler.IsType(sDShpType, peGroup, peColor)) Then _
                    InitOrderListBoxes oCurrentMultipage
                For i = 0 To oCurrentMultipage.Pages.Count - 1
                    If oCurrentMultipage.Pages(i).Visible Then mxParentUForm.ReloadPageControlsProperties oCurrentMultipage.Pages(i)
                Next i
                SyncPageWithModel oCurrentMultipage, sDShpType
                Me.ParentMxUForm.EventsEnabled = True
            End If

        '-- Adds page in mxParentUForm.LoadedPages as false = controls are hard coded in user form
            With oCurrentMultipage.SelectedItem
                If Not mxParentUForm.LoadedPages.Exists(.Name) Then mxParentUForm.LoadedPages.Add .Name, False
            End With

            mxParentUForm.PreviousPageName = oCurrentMultipage.SelectedItem.Name
            mxParentUForm.PreviousMultipageName = oCurrentMultipage.Name
        End If

    End If

'---- The legend zone (Map tab) follows the model, never the controls table : the ribbon sets it
'     too, while the form is closed - so after any reload of that tab (the pending reload above)
    If Me.MapIDsHandler.IsType(oCurrentMultipage.SelectedItem.Name, peGeneric, peNone) Then _
        Me.ParentMxUForm.UserForm.SyncLegendZoneControls

    For Each oPage In oCurrentMultipage.Pages
        oPage.Caption = Replace(Replace(oPage.Caption, "--", ""), "|", "")
    Next
    oCurrentMultipage.SelectedItem.Caption = "--|" & oCurrentMultipage.SelectedItem.Caption & "|--"

    mxParentUForm.EventsEnabled = bEventsEnabled

    If Not Me.ParentMxUForm.LoadingInProgress Then Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.AllShps_Change", Err.Description, Erl

End Sub

''''''''''''''
' AllLvls_Change
''''''''''''''
Private Sub AllLvls_Change(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim oAllUfControls          As Controls
Dim oTemplatePageControls   As Controls
Dim oCurrentMultipage       As MultiPage, oObjectsMltpg As MultiPage

Dim mxParentUForm           As mxUForm
Dim mxDShpType              As mxDataShapeType

Dim sCurrentDShpTypeTokenID As String
Dim sCurrentControlName     As String, sObjectsMtlpgName As String
Dim iPagesCount             As Integer, i As Long

Dim sTargetDShpTypeToken    As String
Dim sLvl                    As Variant
Dim iPageIndex              As Integer

Dim sTokID                  As String
Dim sLvlType                As String
Dim sDShpType               As String

    Set mxParentUForm = Me.ParentMxUForm
    
    sCurrentControlName = oArgCtrl.Name
    sCurrentDShpTypeTokenID = Me.MapIDsHandler.GetDataShapeTypeTokenID(sCurrentControlName)
    sLvl = Me.MapIDsHandler.GetLvlFromID(sCurrentControlName)
    sTokID = Me.MapIDsHandler.GetDataShapeTypeTokenID(sCurrentControlName)
    sLvlType = sLvl & sTokID
    sDShpType = Me.MapIDsHandler.GetDataShapeTypeFromID(sCurrentControlName)
    Set oAllUfControls = mxParentUForm.UserForm.Controls
    Set oCurrentMultipage = oAllUfControls(sCurrentControlName)

    With oCurrentMultipage


'---- Handles previous page : registers controls values and deletes all controls on page
        If Not Me.ParentMxUForm.LoadingInProgress Then
        If Val(Me.MapIDsHandler.GetLvlFromID(mxParentUForm.PreviousPageName)) <= Val(Me.MapIDsHandler.SetIDLevelID(peLevel4)) Then
            If mxParentUForm.PreviousMultipageName = oCurrentMultipage.Name Then
                HandlePreviousPageControls oCurrentMultipage
            Else
                HandlePreviousPageControls oAllUfControls(mxParentUForm.PreviousMultipageName)
            End If
        End If
        End If

'---- Transition
        Dim oPage As MSForms.Page
        For Each oPage In .Pages
            oPage.Caption = Replace(Replace(oPage.Caption, "--", ""), "|", "")
        Next
        With .SelectedItem
            .TransitionEffect = fmTransitionEffectCoverRightDown
            .TransitionPeriod = 7000
            .Caption = "--|" & .Caption & "|--"
            mxParentUForm.UserForm.Repaint
        End With

'---- Handles current page
        If oCurrentMultipage.Pages(oCurrentMultipage.Value).Controls.Count = 0 Then
            sLvl = Me.MapIDsHandler.GetLvlFromID(.SelectedItem.Name)
            If IsNumeric(sLvl) Then
            
            '-- Copies controls
                Dim oMp As MSForms.MultiPage
                If Not Me.MapIDsHandler.IsType(sCurrentDShpTypeTokenID, peSector, peLabel) _
                  And Not Me.MapIDsHandler.IsType(sCurrentDShpTypeTokenID, peSector, peShape) Then
                    iPageIndex = 0
                    Set oMp = SetControl(peCMltpg, peAllLvls, _
                     Replace(sLvlType, Me.MapIDsHandler.GetIDSerialID(sLvlType), Me.MapIDsHandler.SetDataShapeTypeTokenSerialIDTemplate))
                Else
                    iPageIndex = peOBJ_UFFRMT_PGETYPE_LVLTEMPLATE
                    Set oMp = oCurrentMultipage
                End If
                mxParentUForm.CopyControls _
                    oAllUfControls, _
                    oMp.Pages(iPageIndex), _
                    .Pages(.Value), _
                    sCurrentDShpTypeTokenID, _
                    sLvl

            '-- Duplicates Mltpg_Objects pages if necessary
                Dim sTokenID As String
                Dim asTmp() As String
                sTokenID = sTokID
                sLvl = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.SelectedItem.Name)
                ReDim asTmp(0 To 0)
                sObjectsMtlpgName = _
                    SetControl(peCMltpg, peObjects, sLvl & sTokenID).Name 'CMltpg_Objects_L_xxXxxx_AAA
                Set oObjectsMltpg = oAllUfControls(sObjectsMtlpgName)
                Set oTemplatePageControls = oObjectsMltpg.Pages(peOBJ_UFFRMT_PGETYPE_OBJTEMPLATE).Controls
                With oObjectsMltpg
                    'Sets Mltpg_Objects pages count according to count of sectors layers for sectors, or else according to DShpType.Tokens count
                    iPagesCount = 0
                    If Me.MapIDsHandler.IsType(sDShpType, peSector, peShape) Then
                        For i = 1 To Me.ParentMap.SectorsLayersCount
                            asTmp(iPagesCount) = Me.MapIDsHandler.SetSuffix(peSector, peShape, peSectorObjType, Me.MapIDsHandler.MakeTwoDigitsSerial(i))
                            iPagesCount = iPagesCount + 1
                            ReDim Preserve asTmp(0 To iPagesCount)
                        Next
                    Else
                        '-- the type instance of the page. The sector-labels page alone is static, named with the
                        '   "all" token (_sctLbl_AAA) : its instance is the single _sctLbl_T00
                        If Me.MapIDsHandler.IsType(sTokID, peSector, peLabel) Then
                            Set mxDShpType = Me.ParentMap.DataShapeTypes(Me.MapIDsHandler.SetSectorLabelTypeID)
                        Else
                            Set mxDShpType = Me.ParentMap.DataShapeTypes(sTokID)
                        End If
                        For i = mxDShpType.Tokens.Count To 1 Step -1
                            asTmp(iPagesCount) = mxDShpType.Tokens.Item(i).TokenID
                            iPagesCount = iPagesCount + 1
                            ReDim Preserve asTmp(0 To iPagesCount)
                        Next
                    End If
                    'Adds pages
                    Dim sPgeCption As String
                    Dim sTipTxt As String
                    Dim bGrpClrLvl As Boolean
                    '-- at the group level a color page is named grpClr, not sctClr : that name
                    '   is what CopyControls then propagates to every control it clones, so the
                    '   whole chain addresses the group. asTmp keeps the original token, which
                    '   is what resolves the caption below - the data is the same, only aggregated
                    bGrpClrLvl = Me.MapIDsHandler.IsGroupLevel(CStr(sLvl)) _
                                 And (Me.MapIDsHandler.IsType(sDShpType, peSector, peColor) _
                                      Or Me.MapIDsHandler.IsType(sDShpType, peGroup, peColor))
                    For i = 1 To iPagesCount
                        .Pages.Add
                        .Pages(i).Name = Me.MapIDsHandler.GetIDWithoutSuffix(.Pages(peOBJ_UFFRMT_PGETYPE_OBJTEMPLATE).Name) _
                            & IIf(bGrpClrLvl, Me.MapIDsHandler.GetIDGroupColorTokenFromColorToken(asTmp(i - 1)), asTmp(i - 1))
                            If Me.MapIDsHandler.GetMapObjectType(asTmp(i - 1)) = peContainerObjType Then
                            sPgeCption = GetText("UFM_UFFORMTG_CTL_CPTN_CHARTPAGE")
                            sTipTxt = sPgeCption
                        Else
                            If Me.MapIDsHandler.GetMapObjectType(asTmp(i - 1)) = peDataObjType Then
                                '-- the sector labels carry no data : their page is named after their type
                                If Me.MapIDsHandler.IsType(asTmp(i - 1), peSector, peLabel) Then
                                    sTipTxt = Me.MapIDsHandler.GetLabelFromSuffix(Me.MapIDsHandler.GetDataShapeTypeFromID(asTmp(i - 1)))
                                Else
                                    sTipTxt = Me.ParentMap.DataShapeTypes(Me.ParentMap.DataShapeTypes.DataShapeTypeTokenTypeIDs(asTmp(i - 1))).Tokens.Item(asTmp(i - 1)).DataLabel
                                End If
                                If Len(sTipTxt) > 12 Then sPgeCption = Left(sTipTxt, 12) & "..." Else sPgeCption = sTipTxt
                            Else
                                sPgeCption = GetText("UFM_UFFORMTG_CTL_CPTN_SECTORSPAGE")
                            End If
                        End If
                        .Pages(i).Caption = sPgeCption
                        .Pages(i).ControlTipText = sTipTxt
                    Next

                    'Selects the start page, then hides the template page (mxUForm>SetObjectsMultipageStartPage)
                    mxParentUForm.SetObjectsMultipageStartPage oObjectsMltpg
                    oObjectsMltpg.Pages(peOBJ_UFFRMT_PGETYPE_OBJTEMPLATE).Visible = False
                    For i = 0 To oObjectsMltpg.Pages.Count - 1
                        If oObjectsMltpg.Pages(i).Visible Then mxParentUForm.ReloadPageControlsProperties oObjectsMltpg.Pages(i)
                    Next i
                End With

            '-- Adds page in mxParentUForm.LoadedPages as true = controls are dynamically added
                With oCurrentMultipage.SelectedItem
                If Not mxParentUForm.LoadedPages.Exists(.Name) Then mxParentUForm.LoadedPages.Add .Name, True
                End With

            End If


        ElseIf oCurrentMultipage.SelectedItem.Controls.Count <> 0 Then 'if active page of Objects multipage is empty then ...

            sLvl = Me.MapIDsHandler.GetLvlFromID(oArgCtrl.SelectedItem.Name)

            On Error Resume Next
            Set oObjectsMltpg = SetControl(peCMltpg, peObjects, sLvl & sTokID)
            Err.Clear: On Error GoTo ErrH:

            If Not oObjectsMltpg Is Nothing Then

                If oObjectsMltpg.SelectedItem.Controls.Count = 0 Then

                    sTargetDShpTypeToken = _
                        Me.MapIDsHandler.GetDataShapeTypeTokenID(oObjectsMltpg.SelectedItem.Name)
                    With oObjectsMltpg

            '---- Handles previous page : registers controls values and deletes all controls on page
                    If Not Me.ParentMxUForm.LoadingInProgress Then
                    If Not Me.MapIDsHandler.HasIDSuffix(Me.ParentMxUForm.PreviousPageName, Me.MapIDsHandler.SetDataShapeTypeTokenSerialIDTemplate) Then 'skips template page
                        If mxParentUForm.PreviousMultipageName = oCurrentMultipage.Name Then
                            HandlePreviousPageControls oCurrentMultipage
                        Else
                            HandlePreviousPageControls oAllUfControls(mxParentUForm.PreviousMultipageName)
                        End If
                    End If
                    End If


            '---- Handles current page

                    If .Value > peOBJ_UFFRMT_PGETYPE_OBJTEMPLATE Then

                    '-- Copies controls
                        mxParentUForm.CopyControls _
                            oAllUfControls, .Pages(peOBJ_UFFRMT_PGETYPE_OBJTEMPLATE), .Pages(.Value), sTargetDShpTypeToken, sLvl

                    '-- Hides unnecessary pages
                        Dim oActionsMltpg As MSForms.MultiPage
                        Dim sLvlAndTargetTypeToken As String
                        sLvlAndTargetTypeToken = sLvl & sTargetDShpTypeToken
                        With Me.MapIDsHandler
                        Set oActionsMltpg = oAllUfControls(.SetControlPrefix(peCMltpg, peActions) & sLvlAndTargetTypeToken)
                        If .GetMapObjectType(sTargetDShpTypeToken) = peDataObjType And _
                          Not .HasIDPrefix(sTargetDShpTypeToken, .SetMapShapeType(peLabelShape, peNone)) And _
                          Not .HasIDPrefix(sTargetDShpTypeToken, .SetMapShapeType(peSector, peNone)) And _
                          Not .HasIDPrefix(sTargetDShpTypeToken, .SetMapShapeType(peColorShape, peNone)) Then
                            For i = 0 To oActionsMltpg.Pages.Count - 1
                                Set oPage = oActionsMltpg.Pages(i)
                                If oPage.Name = .SetControlPrefix(peClPage, peShpOrdr) & sLvlAndTargetTypeToken _
                                 Or oPage.Name = .SetControlPrefix(peClPage, peShpPosn) & sLvlAndTargetTypeToken _
                                 Or oPage.Name = .SetControlPrefix(peClPage, peTtleFmt) & sLvlAndTargetTypeToken _
                                 Then oActionsMltpg.Pages(i).Visible = False
                            Next
                        End If
                        End With


                    '-- Initiates page controls
                        Me.ParentMxUForm.EventsEnabled = False
                        If Not Me.ParentMxUForm.LoadingInProgress Then
                            SetControlsAtPageLoading oCurrentMultipage, oArgCtrl
                        Else
                            If Me.MapIDsHandler.IsType(sDShpType, peSector, peColor) Or Me.MapIDsHandler.IsType(sDShpType, peGroup, peColor) Then _
                                InitColoringComboBoxes oCurrentMultipage
                            If Not (Me.MapIDsHandler.IsType(sDShpType, peSector, peColor) Or Me.MapIDsHandler.IsType(sDShpType, peGroup, peColor)) And _
                               Not Me.MapIDsHandler.IsType(sDShpType, peSector, peShape) Then _
                                InitPositionComboBoxes oObjectsMltpg
                            If Not (Me.MapIDsHandler.IsType(sDShpType, peSector, peColor) Or Me.MapIDsHandler.IsType(sDShpType, peGroup, peColor)) Then _
                                InitOrderListBoxes oObjectsMltpg
                        End If
                        For i = 0 To oObjectsMltpg.Pages.Count - 1
                            If oObjectsMltpg.Pages(i).Visible Then mxParentUForm.ReloadPageControlsProperties oObjectsMltpg.Pages(i)
                        Next i
                        SyncPageWithModel oCurrentMultipage, sDShpType
                        Me.ParentMxUForm.EventsEnabled = True
                    
                    '-- Legend controls follow the model, never the controls table
                        SyncLegendControls oObjectsMltpg.SelectedItem

                    '-- Adds page in mxParentUForm.LoadedPages as true
                        With oObjectsMltpg.SelectedItem
                        If Not mxParentUForm.LoadedPages.Exists(.Name) Then
                            mxParentUForm.LoadedPages.Add .Name, True
                        End If
                        End With

                    End If

                    mxParentUForm.PreviousPageName = oActionsMltpg.SelectedItem.Name
                    mxParentUForm.PreviousMultipageName = oActionsMltpg.Name

                    End With

                End If

            '-- group colors : the token page follows the regime each time the Groupe tab is shown,
            '   available once a level of the layer is colored by group, greyed otherwise
                If Me.MapIDsHandler.IsGroupLevel(CStr(sLvl)) And _
                   (Me.MapIDsHandler.IsType(sDShpType, peSector, peColor) Or Me.MapIDsHandler.IsType(sDShpType, peGroup, peColor)) Then _
                    SetControlsEnabled oObjectsMltpg.SelectedItem.Controls, _
                                       IsAnyLevelColoredByGroup(CInt(Me.MapIDsHandler.GetIDSerialNumber(sTokID)))

            Else
            
                Err.Clear
                On Error GoTo ErrH:

            '-- Adds page in mxParentUForm.LoadedPages as false = controls are hard coded in user form

                With oCurrentMultipage.SelectedItem
                If Not mxParentUForm.LoadedPages.Exists(.Name) Then mxParentUForm.LoadedPages.Add .Name, False
                End With

                mxParentUForm.PreviousPageName = oCurrentMultipage.SelectedItem.Name
                mxParentUForm.PreviousMultipageName = oCurrentMultipage.Name
            End If

        End If

    End With

    If Not Me.ParentMxUForm.LoadingInProgress Then Me.ParentMxUForm.UpdateControlsTable oArgCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.AllLvls_Change", Err.Description, Erl

End Sub

'--------------------------
' Actions - CMltpg_MouseDown
'--------------------------

'''''''''' CMltpg_MouseDown
''''''''''''''
' AllShps_MouseDown
''''''''''''''
Private Sub AllShps_MouseDown(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    With Me.ParentMxUForm
        If .PreviousMultipageName = oArgCtrl.Name Then .PreviousPageName = oArgCtrl.SelectedItem.Name
        '-- Lazy : pays the deferred page reloads here, before the Change fires - the
        '   target pages are still hidden, same conditions as the Activate-time reload
        If .HasPendingReloads Then .ReloadAllPendingPages oArgCtrl
    End With

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.AllShps_MouseDown", Err.Description, Erl

End Sub

''''''''''''''
' AllLvls_MouseDown
''''''''''''''
Private Sub AllLvls_MouseDown(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    With Me.ParentMxUForm
        If .PreviousMultipageName = oArgCtrl.Name Then .PreviousPageName = oArgCtrl.SelectedItem.Name
    End With

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.AllLvls_MouseDown", Err.Description, Erl

End Sub

''''''''''''''
' Objects_MouseDown
''''''''''''''
Private Sub Objects_MouseDown(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    With Me.ParentMxUForm
        If .PreviousMultipageName = oArgCtrl.Name Then .PreviousPageName = oArgCtrl.SelectedItem.Name
    End With

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.Objects_MouseDown", Err.Description, Erl

End Sub

''''''''''''''
' Actions_MouseDown
''''''''''''''
Private Sub Actions_MouseDown(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    With Me.ParentMxUForm
        If .PreviousMultipageName = oArgCtrl.Name Then .PreviousPageName = oArgCtrl.SelectedItem.Name
    End With

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.Actions_MouseDown", Err.Description, Erl

End Sub


'--------------------------
' Actions - CLstBx drag&drop (shape order)
'--------------------------

''''''''''''''
' ShpOrdr_BeforeDragOver
''''''''''''''
Private Sub ShpOrdr_BeforeDragOver(ByVal ctrl As MSForms.control)

    On Error GoTo ErrH:
    Me.ParentMxUForm.CtrlEventsBridge.AllLstBxes_BeforeDragOver ctrl
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.ShpOrdr_BeforeDragOver", Err.Description, Erl

End Sub
''''''''''''''
' ShpOrdr_BeforeDropOrPaste
''''''''''''''
Private Sub ShpOrdr_BeforeDropOrPaste(ByVal oCtrl As MSForms.control, ByVal avArgs As Variant)
    
    On Error GoTo ErrH:
    Me.ParentMxUForm.CtrlEventsBridge.AllLstBxes_BeforeDropOrPaste oCtrl, avArgs(0), avArgs(1), avArgs(2), avArgs(3), avArgs(4)
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.ShpOrdr_BeforeDropOrPaste", Err.Description, Erl

End Sub

''''''''''''''
' ShpOrdr_MouseMove
''''''''''''''
Private Sub ShpOrdr_MouseMove(ByVal oCtrl As MSForms.control, ByVal avArgs As Variant)

    On Error GoTo ErrH:
    Me.ParentMxUForm.CtrlEventsBridge.AllLstBxes_MouseMove oCtrl, avArgs(0), avArgs(1), avArgs(2), avArgs(3)
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.ShpOrdr_MouseMove", Err.Description, Erl

End Sub

''''''''''''''
' ShpOrdr_AfterDragAndDrop
''''''''''''''
Private Sub ShpOrdr_AfterDragAndDrop(ByVal ctrl As MSForms.control)

    On Error GoTo ErrH:

Dim sShpUID1    As String, sShpUID2 As String
Dim sLayerID    As String
Dim mxSctShp    As mxSectorShape
Dim avTmp()
Dim vUIDInArray As Variant
Dim lSteps      As Long, lHigherPos As Long, lLowerPos As Long, n As Long
Dim bDone       As Boolean
Dim i           As Long, j As Long

    Me.ParentMxUForm.InvalidateZOrderSnapshot    'live Z-order mutation : drop the session cache

    bDone = True

    For i = LBound(ctrl.List) To UBound(ctrl.List)

        sShpUID1 = ctrl.List(i, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2)
        sShpUID2 = Me.ParentMxUForm.ListBoxFromList(i, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2)
        sLayerID = Me.ParentMap.MapShapes(sShpUID1).LayerID
        lSteps = Me.ParentMap.MapShapes(sShpUID2).BuiltInShapeObj.ZOrderPosition _
                  - Me.ParentMap.MapShapes(sShpUID1).BuiltInShapeObj.ZOrderPosition

'---- Moves shapes

    If Me.MapIDsHandler.IsType(sShpUID1, peSector, peShape) Then
    '-- SectorShape objects
        
        ' Reset per-iteration accumulators
        lLowerPos = 0
        lHigherPos = 0
        
        If lSteps > 0 Then
        '-- up
            n = 0
            ReDim avTmp(0 To 0)
            For Each mxSctShp In Me.ParentMap.SectorShapes
                'stores sectorshape objects UID to move up in a temp array
                If mxSctShp.SectorParentedID = Me.ParentMap.SectorShapes(sShpUID1).SectorParentedID Then
                    If lLowerPos = 0 Then lLowerPos = mxSctShp.BuiltInShapeObj.ZOrderPosition
                    ReDim Preserve avTmp(0 To n)
                    avTmp(n) = mxSctShp.ShapeUID
                    n = n + 1
                    If mxSctShp.BuiltInShapeObj.ZOrderPosition < lLowerPos Then lLowerPos = mxSctShp.BuiltInShapeObj.ZOrderPosition
                'identifies the higher zOrderPosition of sector shapes to go over
                ElseIf mxSctShp.SectorParentedID = Me.ParentMap.SectorShapes(sShpUID2).SectorParentedID Then
                    If mxSctShp.BuiltInShapeObj.ZOrderPosition > lHigherPos Then lHigherPos = mxSctShp.BuiltInShapeObj.ZOrderPosition
                End If
            Next
            'sets offset
            lSteps = lHigherPos - lLowerPos
            'Moves shape(s) up
            For Each vUIDInArray In avTmp
                bDone = bDone And Me.ParentMap.Layers(sLayerID).ShapeUp(vUIDInArray, lSteps, False)
            Next
        ElseIf lSteps < 0 Then
        '-- down
            n = -1
            ReDim avTmp(0 To 0, 0 To 1)
            For Each mxSctShp In Me.ParentMap.SectorShapes
                If mxSctShp.SectorParentedID = Me.ParentMap.SectorShapes(sShpUID1).SectorParentedID Then
                    n = n + 1
                    If n > 0 Then fmodArraysFunctions.Redim2DDim1 avTmp, 1
                    avTmp(n, 0) = mxSctShp.ShapeUID: avTmp(n, 1) = mxSctShp.BuiltInShapeObj.ZOrderPosition
                    If mxSctShp.BuiltInShapeObj.ZOrderPosition > lHigherPos Then lHigherPos = mxSctShp.BuiltInShapeObj.ZOrderPosition
                ElseIf mxSctShp.SectorParentedID = Me.ParentMap.SectorShapes(sShpUID2).SectorParentedID Then
                    If lLowerPos = 0 Then lLowerPos = mxSctShp.BuiltInShapeObj.ZOrderPosition
                    If mxSctShp.BuiltInShapeObj.ZOrderPosition < lLowerPos Then lLowerPos = mxSctShp.BuiltInShapeObj.ZOrderPosition
                End If
            Next
            fmodArraysFunctions.SortWithColChoice avTmp, LBound(avTmp), UBound(avTmp), 1
            lSteps = lHigherPos - lLowerPos
            For j = UBound(avTmp, 1) To LBound(avTmp, 1) Step -1
                bDone = bDone And Me.ParentMap.Layers(sLayerID).ShapeDown(avTmp(j, 0), lSteps, False)
            Next
        End If

    Else
    '-- other shapes
        If lSteps > 0 Then
            bDone = Me.ParentMap.Layers(sLayerID).ShapeUp(sShpUID1, lSteps, False)
        ElseIf lSteps < 0 Then
            bDone = Me.ParentMap.Layers(sLayerID).ShapeDown(sShpUID1, Abs(lSteps), False)
        End If

    End If

    Next

'---- Updates layers
    Me.ParentMap.Layers(sLayerID).Invalidate

'---- Updates zOrderPosition fields in list
    If bDone Then
        For j = LBound(ctrl.List) To UBound(ctrl.List)
            ctrl.List(j, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO3) = _
             Me.ParentMap.MapShapes(ctrl.List(j, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2)).BuiltInShapeObj.ZOrderPosition
        Next j
    End If

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.ShpOrdr_AfterDragAndDrop", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Helpers
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Stores the previous multipage page's control properties in the parent
'                   userform's ControlsTable, then removes its dynamically-loaded controls.
'-- Prerequisites : none
'-- Invoked       : Me>Actions_Change, >AllLvls_Change, >AllShps_Change, >Objects_Change
'-- Args          : oProcessedMultiPage - the multipage whose previous page is processed
'----------------------------------------------------------
Private Sub HandlePreviousPageControls(ByRef oProcessedMultiPage As MSForms.MultiPage)

    On Error GoTo ErrH:
    
Dim oPageControls   As Controls
Dim oCtrl           As control
 
    With Me.ParentMxUForm
        
    Set oPageControls = oProcessedMultiPage.Pages(.PreviousPageName).Controls
                
'---- Stores controls properties in Me.ParentMxUForm.ControlsTable
        .PopulateControlsTable oProcessedMultiPage.Pages(.PreviousPageName)
                       
'---- Removes controls on previous page and deletes controls from UserFormMxControls if page was dynamically loaded
        If .LoadedPages(.PreviousPageName) Then 'N.B:".LoadedPages(.PreviousPageName) = true" means that controls are dynamically added on this page
            
            For Each oCtrl In oPageControls
        '-- Deletes control from page
                If oPageControls.Count > 0 Then 'could happen after a control container was deleted. Therefore must be placed here and not before the loop
                oPageControls.Remove oCtrl.Name
                End If
        '--Removes control from UserFormMxControls
                On Error Resume Next
                .UserFormMxControls.Remove oCtrl.Name
                Err.Clear
                On Error GoTo ErrH:
        '--Removes control from
                On Error Resume Next
                .LoadedControls.Remove oCtrl.Name
                Err.Clear
                On Error GoTo ErrH:
            Next
        End If
    
    End With
    
    Exit Sub
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.HandlePreviousPageControls", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Initializes the selected page's controls the first time it is shown, or
'                   reloads their properties on later visits. A chart's data page then takes from
'                   its chart page what it never saved itself (Me>CopyChartPageControls).
'-- Prerequisites : none
'-- Invoked       : Me>AllLvls_Change, >AllShps_Change, >Objects_Change
'-- Args          : oCurrentMultipage - the multipage whose selected page is (re)loaded
'                   oArgCtrl          - the control that triggered the page change
'----------------------------------------------------------
Private Sub SetControlsAtPageLoading(ByRef oCurrentMultipage As MSForms.MultiPage, ByRef oArgCtrl As MSForms.control)

    On Error GoTo ErrH:
    
Dim oCurntPage      As MSForms.Page
Dim mxParentUForm   As mxUForm
Dim sCurntPageName  As String
Dim sCtrlName       As String
Dim sTokID          As String
Dim bPageLoaded     As Boolean
Dim bEventsEnabled  As Boolean
Dim i               As Long


'---- Disables controls events
    bEventsEnabled = Me.ParentMxUForm.EventsEnabled
    Me.ParentMxUForm.EventsEnabled = False

'---- Sets procedure variables
    Set mxParentUForm = Me.ParentMxUForm
    Set oCurntPage = oCurrentMultipage.SelectedItem
    sCurntPageName = oCurntPage.Name
    bPageLoaded = mxParentUForm.LoadedPages.Exists(sCurntPageName)
    
'---- Initalizes page controls if never registered i.e. at first loading, or ...
    If Not bPageLoaded Then

        With Me.MapIDsHandler
    
    '-- for all types : initializes SpinButtons Labels
        InitSpinButtonsLabels oCurrentMultipage
        
        If Not (.IsType(ctCtlPrpts.sDShpType, peSector, peColor) Or .IsType(ctCtlPrpts.sDShpType, peGroup, peColor)) Then InitOrderListBoxes oCurrentMultipage
 
    
    '-- In multipages 'Actions' for sector color type :
        ' initializes coloring comboboxes
        If Me.MapIDsHandler.IsType(ctCtlPrpts.sDShpType, peSector, peColor) _
           Or .IsType(ctCtlPrpts.sDShpType, peGroup, peColor) Then

        InitColoringComboBoxes oCurrentMultipage
        
        End If
        
    '-- In multipages 'Objects'
        
        '-- Container pages or autonomous label pages
        If _
            .GetMapObjectType(sCurntPageName) = peContainerObjType _
            Or sCurntPageName Like "*" & .SetSuffix(peLabelShape, peLabel, peDataObjType, vbNullString) & "*" _
            Or .HasIDSuffix(sCurntPageName, .SetSectorLabelSuffix) Then
                
        '- for all types except ...
        ' ... except for color sector type : initializes OrderListBoxes
            If Not (.IsType(ctCtlPrpts.sDShpType, peSector, peColor) Or .IsType(ctCtlPrpts.sDShpType, peGroup, peColor)) Then _
               InitOrderListBoxes oCurrentMultipage
        ' ... except for color sector and sector shape types : initializes position and coloring ComboBoxes
            If Not (.IsType(ctCtlPrpts.sDShpType, peSector, peColor) Or .IsType(ctCtlPrpts.sDShpType, peGroup, peColor)) And _
              Not .IsType(ctCtlPrpts.sDShpType, peSector, peShape) Then
               InitPositionComboBoxes oCurrentMultipage
            End If
            
        End If
        
        '-- Data pages
        If _
            .GetMapObjectType(sCurntPageName) = peDataObjType Then

        '- specifics for data types
            
        'Nothing
        
        End If

        For i = 0 To oCurrentMultipage.Pages.Count - 1
            If oCurrentMultipage.Pages(i).Visible Then mxParentUForm.ReloadPageControlsProperties oCurrentMultipage.Pages(i)
        Next i
        SyncPageWithModel oCurrentMultipage, ctCtlPrpts.sDShpType

        End With


 '---- ... reloads controls properties
 '         after page was opened at least one time since userform (re)opening or at userform reopening
   
    ElseIf bPageLoaded Or Me.ParentMap.MapBackupSheet.UfFormattingSaved > 0 Then
    
        With Me.MapIDsHandler
    
    '-- Except for color sector and sector shape types : initializes position and coloring ComboBoxes
        If Not (.IsType(ctCtlPrpts.sDShpType, peSector, peColor) Or .IsType(ctCtlPrpts.sDShpType, peGroup, peColor)) _
          And Not .IsType(ctCtlPrpts.sDShpType, peSector, peShape) Then
            InitPositionComboBoxes oCurrentMultipage
        End If
    '-- Except for color sector : initializes order ListBoxes
        If Not (.IsType(ctCtlPrpts.sDShpType, peSector, peColor) Or .IsType(ctCtlPrpts.sDShpType, peGroup, peColor)) Then _
            InitOrderListBoxes oCurrentMultipage
    '-- Initializes coloring comboboxes
        If .IsType(ctCtlPrpts.sDShpType, peSector, peColor) Or .IsType(ctCtlPrpts.sDShpType, peGroup, peColor) Then _
            InitColoringComboBoxes oCurrentMultipage
    '-- Reloads control, then puts the color controls back in accord with the map
        For i = 0 To oCurrentMultipage.Pages.Count - 1
            If oCurrentMultipage.Pages(i).Visible Then mxParentUForm.ReloadPageControlsProperties oCurrentMultipage.Pages(i) 'all pages
        Next i
        SyncPageWithModel oCurrentMultipage, ctCtlPrpts.sDShpType

        End With
    
    End If

'---- A chart's data page : what it never saved comes from its chart page, which acts on all series.
'     After both branches : reloading a saved objects multipage marks its pages as loaded before
'     they are (mxUForm>ReloadPageControlsProperties), so a never-opened page can come by the second
    With Me.MapIDsHandler
        If .GetMapObjectType(sCurntPageName) = peDataObjType _
           And (.IsMxChartType(sCurntPageName, peBar) _
                Or .IsMxChartType(sCurntPageName, peCircle) _
                Or .IsMxChartType(sCurntPageName, pePie)) Then
            sTokID = .GetDataShapeTypeTokenID(sCurntPageName)
            CopyChartPageControls .GetLvlFromID(sCurntPageName), _
                Me.ParentMap.DataShapeTypes(Me.ParentMap.DataShapeTypes.DataShapeTypeTokenTypeIDs(sTokID)).GetContainerTokenID, _
                sTokID, True
        End If
    End With
            
    mxParentUForm.EventsEnabled = bEventsEnabled
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.SetControlsAtPageLoading", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Fills the absolute and relative position comboboxes of the current page.
'-- Prerequisites : none
'-- Invoked       : Me>AllLvls_Change, >AllShps_Change, >Objects_Change, >SetControlsAtPageLoading
'-- Args          : oCurrentMultipage - the multipage whose selected page holds the comboboxes
'----------------------------------------------------------
Private Sub InitPositionComboBoxes(ByRef oCurrentMultipage As Object)

    On Error GoTo ErrH:
    

Dim oCtrl           As MSForms.control
Dim oCmbBox         As MSForms.ComboBox
Dim mxDShpType      As mxDataShapeType
Dim mxDShpTypeToken As mxDataShapeTypeToken
Dim bEvtsEnbld      As Boolean
Dim i               As Long

    With Me.ParentMxUForm
        bEvtsEnbld = .EventsEnabled
        If .LoadingInProgress Then .EventsEnabled = False
    End With

    For Each oCtrl In oCurrentMultipage.Pages(oCurrentMultipage.Value).Controls
    If TypeOf oCtrl Is MSForms.ComboBox Then

        Set oCmbBox = oCtrl
        
        Select Case True

'---- Absolute position ComboBox
        Case Me.MapIDsHandler.HasControlPrefix(oCmbBox.Name, peCmbBox, pePositnP)
            i = 0
            With oCmbBox
                If .ListCount = 0 Then
                '- Adds 'unchanged position' value
                .AddItem GetText("UFM_UFFORMTG_CTL_VLUE_POSNUNCHANGED")
                .List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = Me.ParentMap.DataShapes.DataShapesFormatter.DEFAULTDSHAPEPOSITION 'N.B: position 'don't change'
                i = i + 1
                '- Adds SectorShapes suffix
                .AddItem GetText("PJT_DATATYPE_OBJ_LBEL_SECT")
                .List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = Me.MapIDsHandler.SetSuffixDefaultSectorShapeSuffix 'TOIMPROVE(feat.): sectors layers
                i = i + 1
                '- Adds other suffixes except sector suffix, which has been added previously (and color suffix, that is without shape)
                'N.B.: possible positions have either a (Sector/Autonomous)Label suffix (which pattern is '*Lbl*') or a '_Cxx' suffix
                For Each mxDShpType In Me.ParentMap.DataShapeTypes
                    If Not Me.MapIDsHandler.IsType(mxDShpType.DType, peSector, peColor) Then
                        For Each mxDShpTypeToken In mxDShpType.Tokens
                            If _
                              (Me.MapIDsHandler.IsType(mxDShpTypeToken.TokenID, peSector, peLabel) _
                               And Me.ParentMap.AreSectorLabelsDrawn) Or _
                              Me.MapIDsHandler.IsType(mxDShpTypeToken.TokenID, peLabelShape, peLabel) Or _
                              Me.MapIDsHandler.GetMapObjectType(mxDShpTypeToken.TokenID) = peContainerObjType Then
                .AddItem Me.MapIDsHandler.GetLabelFromSuffix(mxDShpType.DType)
                .List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = mxDShpTypeToken.TokenID
                i = i + 1
                            End If
                        Next
                    End If
                Next
                .ListIndex = 0
                End If
            End With

'---- Relative position ComboBox : vertical
       Case Me.MapIDsHandler.HasControlPrefix(oCmbBox.Name, peCmbBox, pePositnV)
            i = 0
            With oCmbBox
                If .ListCount = 0 Then
                .AddItem GetText("UFM_UFFORMTG_CTL_VLUE_POSVMIDDLE"):   .List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = peFCT_UFFRMT_POSITNSV_MIDDLE: i = i + 1
                .AddItem GetText("UFM_UFFORMTG_CTL_VLUE_POSVBOTTOM"):   .List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = peFCT_UFFRMT_POSITNSV_BOTTOM: i = i + 1
                .AddItem GetText("UFM_UFFORMTG_CTL_VLUE_POSVBENEATH"):  .List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = peFCT_UFFRMT_POSITNSV_UNDER:  i = i + 1
                .AddItem GetText("UFM_UFFORMTG_CTL_VLUE_POSVABOVE"):    .List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = peFCT_UFFRMT_POSITNSV_ABOVE:  i = i + 1
                .AddItem GetText("UFM_UFFORMTG_CTL_VLUE_POSVTOP"):      .List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = peFCT_UFFRMT_POSITNSV_TOP
                .ListIndex = 0
                End If
            End With

'---- Relative position ComboBox : horizontal
        Case Me.MapIDsHandler.HasControlPrefix(oCmbBox.Name, peCmbBox, pePositnH)
            i = 0
            With oCmbBox
                If .ListCount = 0 Then
                .AddItem GetText("UFM_UFFORMTG_CTL_VLUE_POSHCENTER"):   .List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = peFCT_UFFRMT_POSITNSH_CENTER: i = i + 1
                .AddItem GetText("UFM_UFFORMTG_CTL_VLUE_POSHRIGHT"):    .List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = peFCT_UFFRMT_POSITNSH_RIGHT:  i = i + 1
                .AddItem GetText("UFM_UFFORMTG_CTL_VLUE_POSHLEFT"):     .List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = peFCT_UFFRMT_POSITNSH_LEFT
                .ListIndex = 0
                End If
            End With

        End Select

    End If
    Next

    Me.ParentMxUForm.EventsEnabled = bEvtsEnbld

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.InitPositionComboBoxes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Fills the shape-order listboxes of the current page, sorted by z-order
'                   position and without duplicates (a gpcSortableList is used).
'-- Prerequisites : none
'-- Invoked       : Me>AllLvls_Change, >AllShps_Change, >Objects_Change, >SetControlsAtPageLoading
'-- Args          : oCurrentMultipage - the multipage whose selected page holds the listboxes
'----------------------------------------------------------
Private Sub InitOrderListBoxes(ByRef oCurrentMultipage As MultiPage)

    On Error GoTo ErrH:

Dim oCtrls          As Controls
Dim oCtrl           As control
Dim vMpShp          As Variant 'mxMapShape
Dim gpcSLst         As gpcSortableList
Dim avTmp()         As Variant
Dim sLvl            As String, sTypeTokenID As String
Dim sCtrlDShpType   As String
Dim sShapeDShpType  As String
Dim sSctrShpType    As String
Dim sAllLevelsID    As String
Dim lPostn          As Long
Dim iLstCnt         As Long
Dim i               As Long, j As Long

    Set oCtrls = oCurrentMultipage.Pages(oCurrentMultipage.Value).Controls
    Set gpcSLst = New gpcSortableList
    
    With Me.MapIDsHandler
    
    sSctrShpType = .SetMapShapeType(peSector, peShape)
    sAllLevelsID = .SetIDLevelID(peAllLevels)
    
    For Each oCtrl In oCtrls
    
        If .HasControlPrefix(oCtrl.Name, peCLstBx, peShpOrdr) Then
        
            sTypeTokenID = .GetDataShapeTypeTokenID(oCtrl.Name)
            
            'N.B: skips template controls
            If .GetIDSerialID(sTypeTokenID) = .SetDataShapeTypeTokenSerialIDTemplate Then GoTo NextCtrl:
        
            'N.B: skips data included in a chart
            If .GetMapObjectType(sTypeTokenID) = peDataObjType _
             And ( _
                       .IsMxChartType(oCtrl.Name, peBar) _
                    Or .IsMxChartType(oCtrl.Name, peCircle) _
                    Or .IsMxChartType(oCtrl.Name, pePie) _
                  ) _
             Then GoTo NextCtrl:
        
            'N.B:skips if list is already set
            iLstCnt = -1
            iLstCnt = oCtrl.ListCount - 1    'same -1-when-empty semantics
            If iLstCnt = -1 Then
        
            gpcSLst.Clear
            i = 0
            sLvl = .GetLvlFromID(oCtrl.Name)
            '-- hoisted : invariant per control
            sCtrlDShpType = .GetDataShapeTypeFromID(oCtrl.Name)
            
            If .GetIDSerialID(sTypeTokenID) = .SetDataShapeTypeTokenSerialIDAll _
              Or .GetMapObjectType(sTypeTokenID) = peSectorObjType Then
                For Each vMpShp In Me.ParentMap.MapShapes
                    '-- one type parse per shape instead of two
                    sShapeDShpType = .GetDataShapeTypeFromID(vMpShp.InstanceUID)
                    If sShapeDShpType = sCtrlDShpType Then
                        If sShapeDShpType = sSctrShpType Then
                            If vMpShp.IsMain And _
                               (sLvl = sAllLevelsID Or .GetLvlFromID(vMpShp.InstanceUID) = sLvl) Then
                                lPostn = vMpShp.BuiltInShapeObj.ZOrderPosition
                                'N.B:gpcSortableList is used so as to add items to the listbox in a sorted order and to avoid duplicates
                                If Not gpcSLst.ContainsKey(lPostn) Then gpcSLst.Add lPostn, vMpShp.InstanceUID
                            End If
                        Else
                            lPostn = vMpShp.BuiltInShapeObj.ZOrderPosition
                            'N.B:gpcSortableList is used so as to add items to the listbox in a sorted order and to avoid duplicates
                            If Not gpcSLst.ContainsKey(lPostn) Then gpcSLst.Add lPostn, vMpShp.InstanceUID
                        End If
                    End If
                Next
            Else
                avTmp = Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sTypeTokenID)
                If Not fmodArraysFunctions.IsArrayEmpty(avTmp) Then
                    For Each vMpShp In avTmp
                        sShapeDShpType = .GetDataShapeTypeFromID(vMpShp.InstanceUID)
                        If sShapeDShpType = sSctrShpType Then
                            If vMpShp.IsMain Then
                                lPostn = Me.ParentMxUForm.ShapeZOrder(vMpShp.InstanceUID)
                                'N.B:gpcSortableList is used so as to add items to the listbox in a sorted order and to avoid duplicates
                                If Not gpcSLst.ContainsKey(lPostn) Then gpcSLst.Add lPostn, vMpShp.InstanceUID
                            End If
                        Else
                            lPostn = vMpShp.BuiltInShapeObj.ZOrderPosition
                            'N.B:gpcSortableList is used so as to add items to the listbox in a sorted order and to avoid duplicates
                            If Not gpcSLst.ContainsKey(lPostn) Then gpcSLst.Add lPostn, vMpShp.InstanceUID
                        End If
                    Next
                End If
            End If
               
            gpcSLst.Sort , , 1
               
            If gpcSLst.Count > 0 Then
            ReDim avRows(0 To gpcSLst.Count - 1, 0 To 9)
                For j = gpcSLst.Count To 1 Step -1
                    avRows(i, 0) = Me.ParentMap.MapShapes(gpcSLst.GetByIndex(j)).GetLabelFromShapeID
                    avRows(i, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2) = gpcSLst.GetByIndex(j)
                    avRows(i, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO3) = gpcSLst.GetKey(j)
                    i = i + 1
                Next
                oCtrl.List = avRows
            End If
        
            End If
            
NextCtrl:
        
        End If
    
    Next
    
    End With
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.InitOrderListBoxes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets each spinbutton's companion label caption to the spinbutton value.
'-- Prerequisites : none
'-- Invoked       : Me>SetControlsAtPageLoading
'-- Args          : oCurrentMultipage - the multipage whose selected page holds the spinbuttons
'----------------------------------------------------------
Private Sub InitSpinButtonsLabels(ByRef oCurrentMultipage As MultiPage)

    On Error GoTo ErrH:

Dim oCtrls      As Controls
Dim oCtrl       As control, oCtrl2 As control
Dim sFunction   As String, sLvlType As String, sTargetCtlName As String

    Set oCtrls = oCurrentMultipage.Pages(oCurrentMultipage.Value).Controls

    With Me.MapIDsHandler
        For Each oCtrl In oCurrentMultipage.SelectedItem.Controls
            If TypeOf oCtrl Is MSForms.SpinButton Then
                sLvlType = .GetLvlFromID(oCtrl.Name) & .GetDataShapeTypeTokenID(oCtrl.Name)
                sFunction = .GetControlFunction(oCtrl.Name)
                sTargetCtlName = SetControlPrefix(peCLabel) & Me.MapIDsHandler.IDsDefaultSeparator & _
                                 sFunction & Me.MapIDsHandler.IDsDefaultSeparator & sLvlType
                On Error Resume Next
                Set oCtrl2 = oCtrls(sTargetCtlName)
                On Error GoTo ErrH::  Err.Clear
                If Not oCtrl2 Is Nothing Then oCtrl2.Caption = oCtrl.Value
            End If
        Next
    End With
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.InitSpinButtonsLabels", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets the data-label position option buttons' captions and enabled state
'                   according to the data shape's chart type.
'-- Prerequisites : none
'-- Invoked       : Me>Actions_Change
'-- Args          : none
'----------------------------------------------------------
Private Sub InitDShapeLabelPositionOptBtns()

    On Error GoTo ErrH:

Dim oPge         As MSForms.Page
Dim oCtrl        As MSForms.control
Dim mxDShpType   As mxDataShapeType
Dim bCtrlEnabled As Boolean


'---- Sets option button default availability
    bCtrlEnabled = True

'---- Exits if current page name is not *LbelStg*
    For Each oPge In SetControl(peCMltpg, peLblStgs, ctCtlPrpts.sLvl & ctCtlPrpts.sDShpTypeTokenID).Pages
        If Me.MapIDsHandler.IsControlFunction(oPge.Name, peLbelStg) Then

        Set mxDShpType = Me.ParentMap.DataShapeTypes( _
                    Me.ParentMap.DataShapeTypes.DataShapeTypeTokenTypeIDs(Me.MapIDsHandler.GetDataShapeTypeTokenID(oPge.Name)))
        If _
          mxDShpType.BuiltInShapeType = xlDoughnut _
          Or mxDShpType.BuiltInShapeType = xl3DColumnClustered _
        Then _
          bCtrlEnabled = False
    
    
'---- Sets option buttons text and enables option buttons depending on DataShape type

        For Each oCtrl In oPge.Controls
        
            With oCtrl
                        
            '-- peLblPos is the prefix of the four buttons' functions (LblPos1 .. LblPos4) : an equality never held
            If TypeName(oCtrl) = "OptionButton" _
               And Me.MapIDsHandler.GetControlFunction(.Name) Like Me.MapIDsHandler.SetControlFunction(peLblPos) & "#" Then
                Select Case True
               
                Case Me.MapIDsHandler.IsMxChartType(.Name, pePie)
                    Select Case Me.MapIDsHandler.GetControlFunctionSerialNumber(.Name)
                    Case 1
                        .Caption = GetText("UFM_UFFORMTG_CTL_CPTN_LBLOUTSIDEEND")
                        .Enabled = bCtrlEnabled
                    Case 2
                        .Caption = GetText("UFM_UFFORMTG_CTL_CPTN_LBLINSIDEEND")
                        .Enabled = bCtrlEnabled
                    Case 3
                        .Caption = GetText("UFM_UFFORMTG_CTL_CPTN_LBLCENTER")
                        .Enabled = bCtrlEnabled 'a doughnut takes no label position at all, not even Center, its default
                    Case 4
                        .Caption = GetText("UFM_UFFORMTG_CTL_CPTN_LBLBESTFIT")
                        .Enabled = bCtrlEnabled
                    End Select
                
                 Case Me.MapIDsHandler.IsMxChartType(.Name, peBar)
                    Select Case Me.MapIDsHandler.GetControlFunctionSerialNumber(.Name)
                    Case 1
                        .Caption = GetText("UFM_UFFORMTG_CTL_CPTN_LBLOUTSIDEEND")
                        .Enabled = True
                    Case 2
                        .Caption = GetText("UFM_UFFORMTG_CTL_CPTN_LBLINSIDEEND")
                        .Enabled = bCtrlEnabled
                    Case 3
                        .Caption = GetText("UFM_UFFORMTG_CTL_CPTN_LBLINSIDEBASE")
                        .Enabled = bCtrlEnabled
                    Case 4
                        .Caption = GetText("UFM_UFFORMTG_CTL_CPTN_LBLCENTER")
                        .Enabled = bCtrlEnabled
                    End Select
               
                Case Me.MapIDsHandler.IsMxChartType(.Name, peCircle)
                    Select Case Me.MapIDsHandler.GetControlFunctionSerialNumber(.Name)
                    Case 1
                        .Caption = GetText("UFM_UFFORMTG_CTL_CPTN_LBLABOVE")
                        .Enabled = True
                    Case 2
                        .Caption = GetText("UFM_UFFORMTG_CTL_CPTN_LBLBELOW")
                        .Enabled = True
                    Case 3
                        .Caption = GetText("UFM_UFFORMTG_CTL_CPTN_LBLRIGHT")
                        .Enabled = True
                    Case 4
                        .Caption = GetText("UFM_UFFORMTG_CTL_CPTN_LBLLEFT")
                        .Enabled = True
                    End Select
               
                End Select
            End If
            End With
            
        Next
        End If
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.InitDShapeLabelPositionOptBtns", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Fills the classification and palette combos found under a container
'-- Prerequisites : the controls exist (called after any cloning / page duplication)
'-- Invoked       : Me>AllLvls_Change, >AllShps_Change, >Objects_Change, >SetControlsAtPageLoading
'-- Args          : oContainer - a MultiPage, a Page or a Frame
'-- N.B           : Idempotent, like InitPositionComboBoxes : it fills only an empty combo,
'                   which is what makes calling it from every construction point harmless.
'                   Recursive, unlike it : these combos sit two levels down (Objects page ->
'                   Actions multipage -> classes / colors pages), so scanning one level
'                   would never reach them
'----------------------------------------------------------
Private Sub InitColoringComboBoxes(ByRef oContainer As Object)

    On Error GoTo ErrH:

Dim bEvtsEnbld As Boolean

    With Me.ParentMxUForm
        bEvtsEnbld = .EventsEnabled
        If .LoadingInProgress Then .EventsEnabled = False
    End With

    If TypeOf oContainer Is MSForms.MultiPage Then
        FillColoringCombos oContainer.Pages(oContainer.Value).Controls
    Else
        FillColoringCombos oContainer.Controls
    End If

    Me.ParentMxUForm.EventsEnabled = bEvtsEnbld

    Exit Sub

ErrH:
    Me.ParentMxUForm.EventsEnabled = bEvtsEnbld
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.InitColoringComboBoxes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Recursive worker of InitColoringComboBoxes : fills the two coloring
'                   combos of a controls collection, then walks down into pages and frames
'-- Prerequisites : none
'-- Invoked       : Me>InitColoringComboBoxes
'-- Args          : oCtrls - a Controls collection
'----------------------------------------------------------
Private Sub FillColoringCombos(ByRef oCtrls As Object)

    On Error GoTo ErrH:

Dim oCtrl   As MSForms.control
Dim oCmbBox As MSForms.ComboBox
Dim oPage   As MSForms.Page
Dim sLvl    As String
Dim iSerial As Integer
Dim i       As Long

    For Each oCtrl In oCtrls

        If TypeOf oCtrl Is MSForms.ComboBox Then

            Set oCmbBox = oCtrl

            Select Case True

'---- Classification method
            Case Me.MapIDsHandler.HasControlPrefix(oCmbBox.Name, peCmbBox, peClasfTp)
                i = 0
                With oCmbBox
                    If .ListCount = 0 Then
                    .AddItem GetText("UFM_UFFORMTG_CTL_VLUE_CLASSIFQUANTILES"):  .List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = peFCT_UFFRMT_DSCRETZN_QUANTILES:      i = i + 1
                    .AddItem GetText("UFM_UFFORMTG_CTL_VLUE_CLASSIFEQUALINTV"):  .List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = peFCT_UFFRMT_DSCRETZN_EQUALINTERVALS: i = i + 1
                    .AddItem GetText("UFM_UFFORMTG_CTL_VLUE_CLASSIFFIXEDINTV"):  .List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = peFCT_UFFRMT_DSCRETZN_FIXEDINTERVALS: i = i + 1
                    .AddItem GetText("UFM_UFFORMTG_CTL_VLUE_CLASSIFSTDDEV"):     .List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = peFCT_UFFRMT_DSCRETZN_STDDEVIATION:   i = i + 1
                    .AddItem GetText("UFM_UFFORMTG_CTL_VLUE_CLASSIFMANUAL"):     .List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = peFCT_UFFRMT_DSCRETZN_MANUAL:         i = i + 1
                    .AddItem GetText("UFM_UFFORMTG_CTL_VLUE_CLASSIFCATEG"):      .List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = peFCT_UFFRMT_DSCRETZN_CATEGORIES
                    .ListIndex = 0
                    End If
                End With

'---- Palette family
            Case Me.MapIDsHandler.HasControlPrefix(oCmbBox.Name, peCmbBox, pePaletTp)
                i = 0
                With oCmbBox
                    If .ListCount = 0 Then
                    .AddItem GetText("UFM_UFFORMTG_CTL_VLUE_PALETTESEQUENTIAL"): .List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = peFCT_UFFRMT_CPALETTE_SEQUENTIAL:    i = i + 1
                    .AddItem GetText("UFM_UFFORMTG_CTL_VLUE_PALETTEDIVERGING"):  .List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = peFCT_UFFRMT_CPALETTE_DIVERGING:     i = i + 1
                    .AddItem GetText("UFM_UFFORMTG_CTL_VLUE_PALETTEQUALIT"):     .List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = peFCT_UFFRMT_CPALETTE_QUALITATIVE
                    .ListIndex = 0
                    End If
                End With

'---- What a group-level legend writes : listed before the reload too, which restores its index
            Case Me.MapIDsHandler.HasControlPrefix(oCmbBox.Name, peCmbBox, peLgdText)
                FillLegendTextCombo oCmbBox

            '-- the schemes depend on the family : listed here so that the reload that follows finds
            '   the index it restores (an empty combo raises 380 on it) ; SyncPaletteControls relists
            '   and selects from the model
            Case Me.MapIDsHandler.HasControlPrefix(oCmbBox.Name, peCmbBox, peClrSchm)
                If oCmbBox.ListCount = 0 Then
                    sLvl = Me.MapIDsHandler.GetLvlFromID(oCmbBox.Name)
                    iSerial = CInt(Me.MapIDsHandler.GetIDSerialNumber(oCmbBox.Name))
                    FillSchemeComboBox oCmbBox, Me.ParentMap.MapColoring.GetPaletteType(iSerial, sLvl)
                End If

            End Select

        End If

        '-- walks down : these combos live under the Actions multipage of an Objects page
        If TypeOf oCtrl Is MSForms.MultiPage Then
            For Each oPage In oCtrl.Pages
                FillColoringCombos oPage.Controls
            Next
        ElseIf TypeOf oCtrl Is MSForms.Frame Then
            FillColoringCombos oCtrl.Controls
        End If

    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.FillColoringCombos", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Lists the three texts a group-level legend can write, the model value in the key
'                   column ; a list already filled is left as it is
'-- Prerequisites : the combo has two columns, the key one hidden (as CmbBox_ClrSchm)
'-- Invoked       : Me>FillColoringCombos, >SyncLegendControls
'-- Args          : oCmbBox - a CmbBox_LgdText_* combo
'----------------------------------------------------------
Private Sub FillLegendTextCombo(ByRef oCmbBox As MSForms.ComboBox)

    On Error GoTo ErrH:

    With oCmbBox
        If .ListCount > 0 Then Exit Sub
        .AddItem GetText("UFM_UFFORMTG_CTL_VLUE_LGDTEXTBOTH"):   .List(0, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = peOBJ_LGDSHP_GRPTEXT_BOTH
        .AddItem GetText("UFM_UFFORMTG_CTL_VLUE_LGDTEXTVALUES"): .List(1, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = peOBJ_LGDSHP_GRPTEXT_VALUES
        .AddItem GetText("UFM_UFFORMTG_CTL_VLUE_LGDTEXTNAMES"):  .List(2, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = peOBJ_LGDSHP_GRPTEXT_NAMES
        .ListIndex = 0
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.FillLegendTextCombo", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Puts a just (re)loaded page back in accord with the map : the color controls of a
'                   color page (combos on the stored method and palette, then what depends on them),
'                   and the group calculation combos of any page
'-- Prerequisites : the page's controls are reloaded (mxUForm>ReloadPageControlsProperties)
'-- Invoked       : Me>AllLvls_Change, >AllShps_Change, >Objects_Change, >SetControlsAtPageLoading
'-- Args          : oContainer - the multipage whose selected page was (re)loaded
'                   sDShpType  - the page's data shape type ; the color controls for a color one only
'-- N.B           : After the reload, never before : the controls table restores what was saved -
'                   a palette combo on its first item, a second hue left visible under a sequential
'                   palette, a luminance never shown, a group calculation combo on "Sum" while the map averages.
'                   The map's state wins. Reads only : nothing is recomputed (see Me>ShowClassificationState)
'----------------------------------------------------------
Private Sub SyncPageWithModel(ByRef oContainer As Object, ByVal sDShpType As String)

    On Error GoTo ErrH:

Dim bEvtsEnbld As Boolean

    If Me.MapIDsHandler.IsType(sDShpType, peSector, peColor) _
       Or Me.MapIDsHandler.IsType(sDShpType, peGroup, peColor) Then SyncColoringControls oContainer

    bEvtsEnbld = Me.ParentMxUForm.EventsEnabled
    Me.ParentMxUForm.EventsEnabled = False
    If TypeOf oContainer Is MSForms.MultiPage Then
        SyncGroupCalcCombos oContainer.Pages(oContainer.Value).Controls
    Else
        SyncGroupCalcCombos oContainer.Controls
    End If
    Me.ParentMxUForm.EventsEnabled = bEvtsEnbld

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    Me.ParentMxUForm.EventsEnabled = bEvtsEnbld
    fmodErrors_RaiseError lErrN, sErrSrc, "mxUfCtrlEventsHFormatting2.SyncPageWithModel", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Puts the coloring controls found under a container in accord with the
'                   state the map stored : selects the combos on the recorded method and
'                   palette, then syncs the controls that depend on them
'-- Prerequisites : the combos are filled (InitColoringComboBoxes has run)
'-- Invoked       : Me>SyncPageWithModel
'-- Args          : oContainer - a MultiPage, a Page or a Frame
'-- N.B           : the twin of InitColoringComboBoxes, called after the page reload that follows it (Me>SyncPageWithModel)
'                   Level and layer are derived from each combo's own name, exactly as the
'                   handlers do, so the caller needs to know neither
'----------------------------------------------------------
Private Sub SyncColoringControls(ByRef oContainer As Object)

    On Error GoTo ErrH:

Dim bEvtsEnbld As Boolean

    With Me.ParentMxUForm
        bEvtsEnbld = .EventsEnabled
        .EventsEnabled = False
    End With

    If TypeOf oContainer Is MSForms.MultiPage Then
        SyncColoringCombos oContainer.Pages(oContainer.Value).Controls
    Else
        SyncColoringCombos oContainer.Controls
    End If

    Me.ParentMxUForm.EventsEnabled = bEvtsEnbld

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    Me.ParentMxUForm.EventsEnabled = bEvtsEnbld
    fmodErrors_RaiseError lErrN, sErrSrc, "mxUfCtrlEventsHFormatting2.SyncColoringControls", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Recursive worker of SyncColoringControls
'-- Prerequisites : none
'-- Invoked       : Me>SyncColoringControls
'-- Args          : oCtrls - a Controls collection
'-- N.B           : events are already suspended by the caller : selecting a combo would
'                   otherwise fire its handler and repaint the map at every page load
'----------------------------------------------------------
Private Sub SyncColoringCombos(ByRef oCtrls As Object)

    On Error GoTo ErrH:

Dim oCtrl   As MSForms.control
Dim oPage   As MSForms.Page
Dim sLvl    As String
Dim iSerial As Integer
Dim i       As Long

    For Each oCtrl In oCtrls

        If TypeOf oCtrl Is MSForms.ComboBox Then
            If Me.MapIDsHandler.HasControlPrefix(oCtrl.Name, peCmbBox, peClasfTp) _
              Or Me.MapIDsHandler.HasControlPrefix(oCtrl.Name, peCmbBox, pePaletTp) Then

                sLvl = Me.MapIDsHandler.GetLvlFromID(oCtrl.Name)
                iSerial = CInt(Me.MapIDsHandler.GetIDSerialNumber(oCtrl.Name))

                '-- selects the stored value
                With Me.ParentMap.MapColoring
                    For i = 0 To oCtrl.ListCount - 1
                        If Me.MapIDsHandler.HasControlPrefix(oCtrl.Name, peCmbBox, peClasfTp) Then
                            If CInt(oCtrl.List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL)) _
                               = .GetDataDiscretizationType(iSerial, sLvl) Then oCtrl.ListIndex = i: Exit For
                        Else
                            If CInt(oCtrl.List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL)) _
                               = .GetPaletteType(iSerial, sLvl) Then oCtrl.ListIndex = i: Exit For
                        End If
                    Next i
                End With

                '-- then the controls that depend on it
                If Me.MapIDsHandler.HasControlPrefix(oCtrl.Name, peCmbBox, peClasfTp) Then
                    ShowClassificationState iSerial, sLvl
                    SyncClassificationControls iSerial, sLvl
                Else
                    SyncPaletteControls iSerial, sLvl
                End If

            End If
        End If

        If TypeOf oCtrl Is MSForms.MultiPage Then
            For Each oPage In oCtrl.Pages
                SyncColoringCombos oPage.Controls
            Next
        ElseIf TypeOf oCtrl Is MSForms.Frame Then
            SyncColoringCombos oCtrl.Controls
        End If

    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.SyncColoringCombos", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : True if every threshold row of a level carries a value
'-- Prerequisites : the rows exist (BuildColorsBoundsTextBoxes has run)
'-- Invoked       : Me>BlnkSec, >BndValN, >ClasfTp, >ColrHue, >ColrLum, >RecomputeFixedIntervals
'-- Args          : iSctrsLayerNbr  - the sectors color layer number
'                   sLvl            - the level ID
'-- Returns       : True if the inputs are valid ; False on a void field (or while loading).
'                   True at once for categories : a category has no threshold, and its rows are never built (Me>ClasfTp)
'-- N.B           : walks the N-1 rows actually built, whatever the colors count
'----------------------------------------------------------
Private Function ValidateColoringInputs(ByVal iSctrsLayerNbr As Integer, ByVal sLvl As String) As Boolean

    On Error GoTo ErrH:

Dim iClrCnt     As Integer
Dim sLvlType    As String, sSep As String
Dim i           As Long

    ValidateColoringInputs = True
    If Me.ParentMap.MapColoring.GetDataDiscretizationType(iSctrsLayerNbr, sLvl) = _
        peFCT_UFFRMT_DSCRETZN_CATEGORIES Then Exit Function

    With Me.MapIDsHandler
    sSep = .IDsDefaultSeparator
    sLvlType = sLvl & .SetSuffix(peSector, peColor, peDataObjType, .MakeTwoDigitsSerial(iSctrsLayerNbr), .IsGroupLevel(sLvl))

    iClrCnt = SetControl(peCSpBtn, peColrCnt, sLvlType).Value

    For i = 1 To iClrCnt - 1
        If Me.ParentMxUForm.UserForm.Controls( _
             .SetControlType(peCTxBox) & sSep & Me.MapIDsHandler.SetControlFunction(peBndVal) & i & sSep & sLvlType).Value = vbNullString Then
            MsgBox GetText("UFM_UFFORMTG_MSG_TEXT_VOIDCOLORFIELD"), vbExclamation
            ValidateColoringInputs = False
            Exit Function
        End If
    Next i
    End With

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.ValidateColoringInputs", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Lists a palette family's schemes in a combo : the names (map-independent
'                   interface text), the IDs in the key column
'-- Prerequisites : the combo has the key column (it is a copy of the palette combo)
'-- Invoked       : Me>FillColoringCombos, >SyncPaletteControls
'-- Args          : oCmbBox  - the scheme combo
'                   ePalette - the family
'-- N.B           : always rebuilt, never appended : the family may have changed
'----------------------------------------------------------
Private Sub FillSchemeComboBox( _
    ByRef oCmbBox As MSForms.ComboBox, _
    ByVal ePalette As peFCT_UFFRMT_CPALETTE_OPTIONS)

    On Error GoTo ErrH:

Dim vScheme As Variant

    oCmbBox.Clear
    For Each vScheme In Me.ParentMap.MapColoring.SchemesOfFamily(ePalette)
        oCmbBox.AddItem GetText(csSCHEME_TEXTKEY & vScheme)
        oCmbBox.List(oCmbBox.ListCount - 1, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = vScheme
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.FillSchemeComboBox", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Shows the level's color scale as a row of swatches, one per class, in the strip
'                   of the Fill page
'-- Prerequisites : the strip frame exists for that level (FrameC_ClrSwts, NoLoc)
'-- Invoked       : Me>ClasfTp, >ClcBnds, >ClrRvrs, >RecomputeFixedIntervals, >SyncPaletteControls
'-- Args          : iSctrsLayerNbr  - sectors layer
'                   sLvl            - level key
'-- N.B           : Reads the scale (mxMapColoring>LevelColorsCalculation), writes nothing. The
'                   swatches are rebuilt each time, like the threshold rows : the count follows the
'                   classes. A grouped map with no real group has no scale : nothing to show
'----------------------------------------------------------
Private Sub ShowPaletteSwatches(ByVal iSctrsLayerNbr As Integer, ByVal sLvl As String)

    On Error GoTo ErrH:

Dim oFrame      As MSForms.Frame
Dim oSwatch     As MSForms.Label
Dim avColors    As Variant
Dim sLvlType    As String
Dim sSep        As String
Dim sngWidth    As Single
Dim lCount      As Long
Dim i           As Long

    With Me.MapIDsHandler
    sSep = .IDsDefaultSeparator
    sLvlType = sLvl & .SetSuffix(peSector, peColor, peDataObjType, .MakeTwoDigitsSerial(iSctrsLayerNbr), .IsGroupLevel(sLvl))
    End With
    Set oFrame = SetControl(peFrameC, peClrSwts, sLvlType)

'---- The strip holds swatches only : all of them go
    For i = oFrame.Controls.Count - 1 To 0 Step -1
        oFrame.Controls.Remove i
    Next i

    If Me.MapIDsHandler.IsGroupLevel(sLvl) And Not Me.ParentMap.AreGroupsDefined Then Exit Sub
    avColors = Me.ParentMap.MapColoring.LevelColorsCalculation(iSctrsLayerNbr, sLvl)
    lCount = UBound(avColors) - LBound(avColors) + 1

    sngWidth = (oFrame.InsideWidth - (lCount - 1) * csngSWATCH_GAP) / lCount
    If sngWidth > csngSWATCH_MAXWIDTH Then sngWidth = csngSWATCH_MAXWIDTH

    For i = 1 To lCount
        Set oSwatch = oFrame.Controls.Add("Forms.Label.1", _
            Me.MapIDsHandler.SetControlType(peCLabel) & sSep & Me.MapIDsHandler.SetControlFunction(peClrSwts) & i & sSep & sLvlType, True)
        With oSwatch
            .Left = (i - 1) * (sngWidth + csngSWATCH_GAP)
            .top = 1
            .Width = sngWidth
            .Height = oFrame.InsideHeight - 2
            .Caption = vbNullString
            .BorderStyle = fmBorderStyleSingle
            .BackColor = avColors(LBound(avColors) + i - 1)
        End With
    Next i

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.ShowPaletteSwatches", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Puts the palette controls of a level in accord with the map : the family's
'                   schemes listed and the current one selected, the reverse box, the hues and
'                   contrast the scheme paints with, their swatches, and the strip
'-- Prerequisites : the controls exist for that level
'-- Invoked       : Me>ClrHue2, >ClrSchm, >ColrHue, >ColrLum, >PaletTp, >SyncColoringCombos
'-- Args          : iSctrsLayerNbr  - sectors layer
'                   sLvl            - level key
'-- N.B           : a control is shown only where the family reads it, hidden otherwise :
'                     sequential, diverging : hue, second hue, contrast
'                     qualitative           : hue alone (the first of the circle)
'                   A preset shows its own values : touching one turns it into Custom from there
'                   (mxMapColoring>AdoptSchemeAsCustom). Hues show as swatches, not numbers
'----------------------------------------------------------
Private Sub SyncPaletteControls(ByVal iSctrsLayerNbr As Integer, ByVal sLvl As String)

    On Error GoTo ErrH:

Dim oCmbBox      As MSForms.ComboBox
Dim sLvlType     As String
Dim sScheme      As String
Dim ePalette     As peFCT_UFFRMT_CPALETTE_OPTIONS
Dim bRamp        As Boolean
Dim lHue         As Long, lHue2 As Long
Dim iContrast    As Integer
Dim lNoDataColor As Long
Dim i            As Long

    sLvlType = sLvl & Me.MapIDsHandler.SetSuffix(peSector, peColor, peDataObjType, _
                        Me.MapIDsHandler.MakeTwoDigitsSerial(iSctrsLayerNbr), _
                        Me.MapIDsHandler.IsGroupLevel(sLvl))

    With Me.ParentMap.MapColoring
        ePalette = .GetPaletteType(iSctrsLayerNbr, sLvl)
        sScheme = .GetScheme(iSctrsLayerNbr, sLvl)
        .GetSchemeParameters iSctrsLayerNbr, sLvl, lHue, lHue2, iContrast
        lNoDataColor = .GetDefaultColor(iSctrsLayerNbr, sLvl)
    End With
    bRamp = (ePalette <> peFCT_UFFRMT_CPALETTE_QUALITATIVE)

    Me.ParentMxUForm.EventsEnabled = False

'---- Schemes : the family's, the current one selected
    Set oCmbBox = SetControl(peCmbBox, peClrSchm, sLvlType)
    FillSchemeComboBox oCmbBox, ePalette
    For i = 0 To oCmbBox.ListCount - 1
        If CStr(oCmbBox.List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL)) = sScheme Then oCmbBox.ListIndex = i: Exit For
    Next i
    SetControl(peChkBox, peClrRvrs, sLvlType).Value = Me.ParentMap.MapColoring.GetReversed(iSctrsLayerNbr, sLvl)

'---- Hue : every family - the start of the circle for the qualitative one
    SetControl(peCSclBr, peColrHue, sLvlType).Value = lHue
    With SetControl(peCLabel, peColrHue, sLvlType)
        .Caption = vbNullString
        .BackColor = ThisWorkbook.Maps.MapsDisplayUtils.OklchToRGB(cdblHUESWATCH_L, cdblHUESWATCH_C, lHue)
    End With

'---- Second hue and contrast : the ramps only. A qualitative scheme has neither
    If bRamp Then
        SetControl(peCSclBr, peClrHue2, sLvlType).Value = lHue2
        With SetControl(peCLabel, peClrHue2, sLvlType)
            .Caption = vbNullString
            .BackColor = ThisWorkbook.Maps.MapsDisplayUtils.OklchToRGB(cdblHUESWATCH_L, cdblHUESWATCH_C, lHue2)
        End With
        SetControl(peCSpBtn, peColrLum, sLvlType).Value = iContrast
        SetControl(peCLabel, peColrLum, sLvlType).Caption = iContrast
    End If
    SetControl(peCLabel, peClrHue2, sLvlType).Visible = bRamp
    SetControl(peCSclBr, peClrHue2, sLvlType).Visible = bRamp
    SetControl(peLabelC, peClrHue2, sLvlType).Visible = bRamp

    SetControl(peCSpBtn, peColrLum, sLvlType).Visible = bRamp
    SetControl(peCLabel, peColrLum, sLvlType).Visible = bRamp
    SetControl(peLabelC, peColrLum, sLvlType).Visible = bRamp

'---- The no-data color, as a swatch by its button
    SetControl(peCLabel, peBlnkSec, sLvlType).BackColor = IIf(lNoDataColor = 0, vbWhite, lNoDataColor)

    Me.ParentMxUForm.EventsEnabled = True

'---- The scale itself
    ShowPaletteSwatches iSctrsLayerNbr, sLvl

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    Me.ParentMxUForm.EventsEnabled = True
    fmodErrors_DisplayError lErrN, sErrSrc, "mxUfCtrlEventsHFormatting2.SyncPaletteControls", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Shows the stored classification state of a level : class count, method,
'                   parameters and thresholds
'-- Prerequisites : the classes page controls exist for that level
'-- Invoked       : Me>SyncColoringCombos
'-- Args          : iSctrsLayerNbr  - sectors layer
'                   sLvl            - level key
'-- N.B           : Reads, never recomputes. The map computes at drawing time
'                   (mxSectorShapes>ColorAllSectors) and the thresholds are persisted with it,
'                   so recomputing here would be a defensive rebuild at load - and it would
'                   silently overwrite hand-typed bounds. Recomputing has one trigger : the
'                   Recalculer button
'----------------------------------------------------------
Private Sub ShowClassificationState(ByVal iSctrsLayerNbr As Integer, ByVal sLvl As String)

    On Error GoTo ErrH:

    ShowColorsCount iSctrsLayerNbr, sLvl
    UpdateColorsBoundsTextBoxes iSctrsLayerNbr, sLvl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.ShowClassificationState", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Shows a level's colors count on its spin button and label. At the group level
'                   the spin is capped at the groups carrying a value
'-- Prerequisites : the classes page controls exist for that level ; events suspended by the caller
'-- Invoked       : Me>ClcBnds, >RecomputeFixedIntervals, >ShowClassificationState,
'                   >SyncClassificationControls
'-- Args          : iSctrsLayerNbr - sectors layer ; sLvl = level key
'-- N.B           : Max is set before Value, and never below the stored count : a count above the
'                   cap - saved before the cap existed, or the 2N of fixed intervals - would make the
'                   spin raise 380. Showing a count never changes it : the next computation brings
'                   it down (mxMapColoring>ApplyDiscretization). Min = 1 on the template (designer)
'----------------------------------------------------------
Private Sub ShowColorsCount(ByVal iSctrsLayerNbr As Integer, ByVal sLvl As String)

    On Error GoTo ErrH:

Dim sLvlType As String
Dim iClrCnt  As Integer
Dim iMax     As Integer

    sLvlType = sLvl & Me.MapIDsHandler.SetSuffix(peSector, peColor, peDataObjType, _
                        Me.MapIDsHandler.MakeTwoDigitsSerial(iSctrsLayerNbr), _
                        Me.MapIDsHandler.IsGroupLevel(sLvl))
    iClrCnt = Me.ParentMap.MapColoring.GetColorsCount(iSctrsLayerNbr, sLvl)

    With SetControl(peCSpBtn, peColrCnt, sLvlType)
        If Me.MapIDsHandler.IsGroupLevel(sLvl) Then
            iMax = Me.ParentMap.MapColoring.CountClassifiedGroups(iSctrsLayerNbr)
            If iMax < iClrCnt Then iMax = iClrCnt
            If iMax < 1 Then iMax = 1
            .Max = iMax
        End If
        .Value = iClrCnt
    End With
    SetControl(peCLabel, peColrCnt, sLvlType).Caption = iClrCnt

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.ShowColorsCount", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Whether a level of a sectors layer is colored by group - what the group
'                   colors need to paint anything
'-- Prerequisites : none
'-- Invoked       : Me>AllLvls_Change, >SyncClassificationControls
'-- Args          : iSctrsLayerNbr - the sectors layer
'-- Returns       : True when a level other than the group level has the group regime
'----------------------------------------------------------
Private Function IsAnyLevelColoredByGroup(ByVal iSctrsLayerNbr As Integer) As Boolean

    On Error GoTo ErrH:

Dim vLevel As Variant

    For Each vLevel In Me.ParentMap.MapLevels.Keys
        If Not Me.MapIDsHandler.IsGroupLevel(CStr(vLevel)) Then
            If Me.ParentMap.MapColoring.GetColorRegime(iSctrsLayerNbr, CStr(vLevel)) = peFCT_UFFRMT_COLORREGIME_GROUP Then
                IsAnyLevelColoredByGroup = True
                Exit Function
            End If
        End If
    Next

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.IsAnyLevelColoredByGroup", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Puts the classification controls of a level in the state its method
'                   requires : values loaded, and the ones the method derives disabled
'-- Prerequisites : the controls exist for that level
'-- Invoked       : Me>ClasfTp, >ClrRegm, >SyncColoringCombos
'-- Args          : iSctrsLayerNbr  - sectors layer
'                   sLvl            - level key
'-- N.B           : the coloring pages follow the regime : a level colored by group has them greyed,
'                   and the group level has them greyed while no level of the layer is colored by group
'----------------------------------------------------------
Private Sub SyncClassificationControls(ByVal iSctrsLayerNbr As Integer, ByVal sLvl As String)

    On Error GoTo ErrH:

Dim oMltpg      As MSForms.MultiPage
Dim sLvlType    As String
Dim bFixed      As Boolean
Dim bCategories As Boolean

    sLvlType = sLvl & Me.MapIDsHandler.SetSuffix(peSector, peColor, peDataObjType, _
                        Me.MapIDsHandler.MakeTwoDigitsSerial(iSctrsLayerNbr), _
                        Me.MapIDsHandler.IsGroupLevel(sLvl))
    bFixed = (Me.ParentMap.MapColoring.GetDataDiscretizationType(iSctrsLayerNbr, sLvl) _
              = peFCT_UFFRMT_DSCRETZN_FIXEDINTERVALS)
    bCategories = (Me.ParentMap.MapColoring.GetDataDiscretizationType(iSctrsLayerNbr, sLvl) _
              = peFCT_UFFRMT_DSCRETZN_CATEGORIES)

    Me.ParentMxUForm.EventsEnabled = False

'---- Loads the values, on both pages : a parameter still holds its value while its page is
'     hidden, and switching method must show what was last set, not a blank
    ShowColorsCount iSctrsLayerNbr, sLvl
    With Me.ParentMap.MapColoring
        SetControl(peCTxBox, pePivotVl, sLvlType).Value = .GetPivot(iSctrsLayerNbr, sLvl)
                SetControl(peCTxBox, peIntvSiz, sLvlType).Value = .GetIntervalSize(iSctrsLayerNbr, sLvl)
        SetControl(peCSpBtn, peIntvCnt, sLvlType).Value = .GetIntervalsPerSide(iSctrsLayerNbr, sLvl)
        SetControl(peCLabel, peIntvCnt, sLvlType).Caption = .GetIntervalsPerSide(iSctrsLayerNbr, sLvl)
    End With

'---- Shows the one page the method uses. Fixed intervals derive the colors count (2N), the other methods
'     derive nothing
    Set oMltpg = SetControl(peCMltpg, peClsPrms, sLvlType)
    oMltpg.Value = IIf(bFixed, 1, 0)
    FitClassificationParameters oMltpg, sLvlType
    
'---- The categories method derives everything it needs : the classes count is the number of distinct
'     values found, still shown but not a choice, and there is no threshold to type, so the thresholds
'     frame is hidden
    SetControl(peCSpBtn, peColrCnt, sLvlType).Enabled = Not bCategories
    SetControl(peFrameC, peClrsBds, sLvlType).Visible = Not bCategories
    SetControl(peLabelC, peClrsBds, sLvlType).Visible = Not bCategories

'---- Sets colors controls visibility
    Dim oActMltpg As MSForms.MultiPage
    Dim oActPage  As MSForms.Page
    Dim bByGroup  As Boolean
    Set oActMltpg = SetControl(peCMltpg, peActions, sLvlType)
    If Me.MapIDsHandler.IsGroupLevel(sLvl) Then
        SetControl(peChkBox, peClrRegm, sLvlType).Visible = False
        '-- the group colors paint nothing until a level of the layer is colored by group : the whole token
        '   page stays greyed until then, its Actions pages with it. Read on the regime setting
        SetControlsEnabled oActMltpg.Parent.Controls, IsAnyLevelColoredByGroup(iSctrsLayerNbr)    'the token page : Actions multipage > token page
    Else
        bByGroup = (Me.ParentMap.MapColoring.GetColorRegime(iSctrsLayerNbr, sLvl) = peFCT_UFFRMT_COLORREGIME_GROUP)
        oActMltpg.Enabled = True
        '-- per level, not per map : four groups on the map but all the regions in the same one
        '   would still paint this level in one flat color
        SetControl(peChkBox, peClrRegm, sLvlType).Visible = _
            (Me.ParentMap.SectorsGroups.DistinctGroupsAtLevel(sLvl) > 1)
        '-- the coloring pages follow the regime ; the Text page is left alone, both ways : its
        '   controls keep the state its own "show" box gives them (Me>TxtVisb)
        For Each oActPage In oActMltpg.Pages
            If oActPage.Name = SetControlPrefix(peClPage, peDataFmt) & sLvlType Then
                SyncTextPageEnabled sLvlType
            Else
                SetControlsEnabled oActPage.Controls, Not bByGroup
            End If
        Next
    End If

    Me.ParentMxUForm.EventsEnabled = True

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    Me.ParentMxUForm.EventsEnabled = True
    fmodErrors_RaiseError lErrN, sErrSrc, "mxUfCtrlEventsHFormatting2.SyncClassificationControls", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Enables the controls of a sector-colors Text page as its "show" box says : the box
'                   always, "main / all" and the contents of the Font and Format frames when the text is shown
'-- Prerequisites : the Text page's controls are copied
'-- Invoked       : Me>SyncClassificationControls
'-- Args          : sLvlType - level & sector-colors token of the page
'-- N.B           : the same rule as Me>TxtVisb ; the Text page does not depend on the coloring regime
'----------------------------------------------------------
Private Sub SyncTextPageEnabled(ByVal sLvlType As String)

    On Error GoTo ErrH:

Dim oFrame          As MSForms.control
Dim oCtrl           As MSForms.control
Dim vFrame          As Variant
Dim bShown          As Boolean
Dim bEventsEnabled  As Boolean

    bEventsEnabled = Me.ParentMxUForm.EventsEnabled
    Me.ParentMxUForm.EventsEnabled = False

    With SetControl(peChkBox, peTxtVisb, sLvlType)
        .Enabled = True
        bShown = CBool(.Value)
    End With
    SetControl(peChkBox, peMainSct, sLvlType).Enabled = bShown
    For Each vFrame In Array(peTxtFrmt, peFntStgs)
        Set oFrame = SetControl(peFrameC, vFrame, sLvlType)
        oFrame.Enabled = True
        For Each oCtrl In oFrame.Controls
            oCtrl.Enabled = bShown
        Next
    Next

    Me.ParentMxUForm.EventsEnabled = bEventsEnabled

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    Me.ParentMxUForm.EventsEnabled = bEventsEnabled
    fmodErrors_RaiseError lErrN, sErrSrc, "mxUfCtrlEventsHFormatting2.SyncTextPageEnabled", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Shrinks the parameters multipage to its active page's content, then slides
'                   the thresholds caption and frame up against it
'-- Prerequisites : the multipage, the thresholds caption and frame exist for that level
'-- Invoked       : Me>SyncClassificationControls
'-- Args          : oMltpg   - the classification parameters multipage
'                   sLvlType - level key + sector/color suffix
'-- N.B           : a MultiPage keeps the height of its largest page, so without this the
'                   one-row page would still reserve the three-row one's space and the whole
'                   point would be lost. Height is derived from the content, never a constant :
'                   a constant would silently drift the first time the template is retouched
'----------------------------------------------------------
Private Sub FitClassificationParameters(ByRef oMltpg As MSForms.MultiPage, ByVal sLvlType As String)

    On Error GoTo ErrH:

Dim oCtrl           As MSForms.control
Dim oThresholds     As MSForms.control
Dim oThresholdsLbl  As MSForms.control
Dim sngContent      As Single
Dim sngBottom       As Single
Dim sngLblToFrame   As Single

'---- The active page's content height = the lowest edge among its controls
    For Each oCtrl In oMltpg.Pages(oMltpg.Value).Controls
        If oCtrl.Visible Then
            If oCtrl.top + oCtrl.Height > sngContent Then sngContent = oCtrl.top + oCtrl.Height
        End If
    Next

'---- Keeps the bottom of the zone where it is : the thresholds frame gets back what the
'     multipage gives up. Its caption is a label of its own, aligned on the other captions (a
'     frame's caption is drawn indented) : it slides with the frame, at the template's spacing
    Set oThresholds = SetControl(peFrameC, peClrsBds, sLvlType)
    Set oThresholdsLbl = SetControl(peLabelC, peClrsBds, sLvlType)
    sngBottom = oThresholds.top + oThresholds.Height
    sngLblToFrame = oThresholds.top - oThresholdsLbl.top

    oMltpg.Height = sngContent + ciMLTPG_INNERPADDING
    oThresholdsLbl.top = oMltpg.top + oMltpg.Height + ciMLTPG_GAP
    oThresholds.top = oThresholdsLbl.top + sngLblToFrame
    oThresholds.Height = sngBottom - oThresholds.top

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.FitClassificationParameters", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Recomputes a level after one fixed-intervals parameter changed, then
'                   refreshes what the method derives : the colors count and the thresholds
'-- Prerequisites : the level's method is FIXEDINTERVALS
'-- Invoked       : Me>IntvCnt, >IntvSiz, >PivotVl
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key
'-- N.B           : the colors count is not a free choice in this method - it is 2N, written
'                   by the producer, so its spin button and label must be re-read, never typed
'----------------------------------------------------------
Private Sub RecomputeFixedIntervals(ByVal iSctrsLayerNbr As Integer, ByVal sLvl As String)

    On Error GoTo ErrH:

    '-- one of the three parameters changed : the method becomes fixed intervals
    Me.ParentMap.MapColoring.SetDataDiscretizationType iSctrsLayerNbr, sLvl, _
        peFCT_UFFRMT_DSCRETZN_FIXEDINTERVALS
    Me.ParentMap.MapColoring.ApplyDiscretization iSctrsLayerNbr, sLvl

    Me.ParentMxUForm.EventsEnabled = False
    ShowColorsCount iSctrsLayerNbr, sLvl
    UpdateColorsBoundsTextBoxes iSctrsLayerNbr, sLvl

    Me.ParentMxUForm.EventsEnabled = True

    If Not ValidateColoringInputs(iSctrsLayerNbr, sLvl) Then Exit Sub
    Me.ParentMap.MapColoring.ApplyColoring CInt(iSctrsLayerNbr), sLvl
    ShowPaletteSwatches iSctrsLayerNbr, sLvl

    Exit Sub

ErrH:
    '-- capture first : restoring the events flag must not be what Err reports
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    Me.ParentMxUForm.EventsEnabled = True
    fmodErrors_RaiseError lErrN, sErrSrc, "mxUfCtrlEventsHFormatting2.RecomputeFixedIntervals", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : (Re)builds the threshold rows of a sectors layer and level : for each of the
'                   N-1 bounds, a label - the percentile while the thresholds are quantiles, #i
'                   otherwise - and a threshold textbox registered as an mx control
'-- Prerequisites : the level's colors frame exists
'-- Invoked       : Me>UpdateColorsBoundsTextBoxes
'-- Args          : iSctrsLayerNbr - the sectors layer
'                   sLvl           - the level
'                   iColorsCount   - the colors count ; N-1 rows are built
'----------------------------------------------------------
Private Sub BuildColorsBoundsTextBoxes(ByVal iSctrsLayerNbr As Integer, ByVal sLvl As String, ByVal iColorsCount As Integer)

    On Error GoTo ErrH:

Dim oFrame   As MSForms.Frame
Dim oTb      As MSForms.TextBox
Dim oLbl     As MSForms.Label
Dim sLvlType As String, sSep As String, sTail As String
Dim i        As Long
Const iROWH  As Integer = 22

    With Me.MapIDsHandler
    sSep = .IDsDefaultSeparator
    sLvlType = sLvl & .SetSuffix(peSector, peColor, peDataObjType, .MakeTwoDigitsSerial(iSctrsLayerNbr), .IsGroupLevel(sLvl))
    Set oFrame = SetControl(peFrameC, peClrsBds, sLvlType)

'-- Purge previous rows (labels + textboxes share the "BndVal" function base)
    For i = oFrame.Controls.Count - 1 To 0 Step -1
        If Left$(Me.MapIDsHandler.GetControlFunction(oFrame.Controls(i).Name), 6) = _
            Me.MapIDsHandler.SetControlFunction(peBndVal) Then oFrame.Controls.Remove i
    Next i
    End With

'-- (Re)build N-1 rows : generic-percentile label (left) + threshold textbox (right)
    For i = 1 To iColorsCount - 1
        sTail = Me.MapIDsHandler.SetControlFunction(peBndVal) & i & sSep & sLvlType

        Set oLbl = oFrame.Controls.Add("Forms.Label.1", Me.MapIDsHandler.SetControlType(peLabelC) & sSep & sTail, True)
        With oLbl
            .Left = 4: .top = 4 + (i - 1) * iROWH: .Width = 56: .Height = 16
            .TextAlign = fmTextAlignRight
            '-- the percentile only means something while the thresholds are percentiles, not hand-typed
            '   values
            If Me.ParentMap.MapColoring.GetDataDiscretizationType(iSctrsLayerNbr, sLvl) _
               = peFCT_UFFRMT_DSCRETZN_QUANTILES Then
                .Caption = Format$(i / iColorsCount, "0%")
            Else
                .Caption = "#" & i
            End If
        End With

        Set oTb = oFrame.Controls.Add("Forms.TextBox.1", Me.MapIDsHandler.SetControlType(peCTxBox) & sSep & sTail, True)
        With oTb
            .Left = 66: .top = 4 + (i - 1) * iROWH: .Width = oFrame.InsideWidth - 74: .Height = 18
        End With
        Me.ParentMxUForm.RegisterControlAsMxControl Me.ParentMxUForm.UserFormMxControls, oTb
    Next i

    oFrame.ScrollHeight = 8 + (iColorsCount - 1) * iROWH

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.BuildColorsBoundsTextBoxes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Refreshes the threshold labels in place, without rebuilding the rows
'-- Prerequisites : the rows exist (BuildColorsBoundsTextBoxes has run)
'-- Invoked       : Me>BndValN
'-- Args          : iSctrsLayerNbr = sectors layer ; sLvl = level key
'-- N.B           : rebuilding here would destroy the textbox the user is typing in
'----------------------------------------------------------
Private Sub RefreshColorsBoundsLabels(ByVal iSctrsLayerNbr As Integer, ByVal sLvl As String)

    On Error GoTo ErrH:

Dim sLvlType As String, sSep As String
Dim iClrCnt  As Integer
Dim i        As Long

    iClrCnt = Me.ParentMap.MapColoring.GetColorsCount(iSctrsLayerNbr, sLvl)
    sSep = Me.MapIDsHandler.IDsDefaultSeparator
    sLvlType = sLvl & Me.MapIDsHandler.SetSuffix(peSector, peColor, peDataObjType, _
                        Me.MapIDsHandler.MakeTwoDigitsSerial(iSctrsLayerNbr), _
                        Me.MapIDsHandler.IsGroupLevel(sLvl))

    For i = 1 To iClrCnt - 1
        Me.ParentMxUForm.UserForm.Controls( _
            Me.MapIDsHandler.SetControlType(peLabelC) & sSep & Me.MapIDsHandler.SetControlFunction(peBndVal) & i & sSep & sLvlType _
            ).Caption = "#" & i
    Next i

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.RefreshColorsBoundsLabels", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Fills the colors bounds textboxes from the computed colors bounds, unless the values were already reloaded
'-- Prerequisites : none
'-- Invoked       : Me>ClasfTp, >ClcBnds, >RecomputeFixedIntervals, >ShowClassificationState
'-- Args          : iSctrsLayerNbr  - the sectors color layer number
'                   sLvl            - the sector level ID
'----------------------------------------------------------
Private Sub UpdateColorsBoundsTextBoxes(ByVal iSctrsLayerNbr As Integer, ByVal sLvl As String)

    On Error GoTo ErrH:

Dim sLvlType As String
Dim sSep     As String
Dim iClrCnt  As Integer
Dim i        As Long
    
    With Me.MapIDsHandler
    
    iClrCnt = Me.ParentMap.MapColoring.GetColorsCount(iSctrsLayerNbr, sLvl)
    sSep = .IDsDefaultSeparator
    sLvlType = sLvl & .SetSuffix(peSector, peColor, peDataObjType, .MakeTwoDigitsSerial(iSctrsLayerNbr), .IsGroupLevel(sLvl))

    BuildColorsBoundsTextBoxes iSctrsLayerNbr, sLvl, iClrCnt

    For i = 1 To iClrCnt - 1
        Me.ParentMxUForm.UserForm.Controls(.SetControlType(peCTxBox) & _
                sSep & Me.MapIDsHandler.SetControlFunction(peBndVal) & i & sSep & sLvlType).Value = _
            Me.ParentMap.MapColoring.GetClassBound(iSctrsLayerNbr, sLvl, i)
    Next i
    
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.UpdateColorsBoundsTextBoxes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Follows the relative-position chain starting from a combobox and detects
'                   a circular reference (warns the user when one is found).
'-- Prerequisites : none
'-- Invoked       : Me>PositnP
'-- Args          : sCurrentPosCmbBoxName - the position combobox being set
'                   sTargetPosID          - the position it currently points to
'-- Returns       : True if a circular reference is found
'-- N.B           : the chain ends on a sector, on a shape positioned on itself or set to 'no change',
'                   or on a shape whose position was never chosen : its combobox is not on the form,
'                   not filled or not saved yet (a page not opened), and the shape stays on its
'                   sector. A chain longer than the combobox's list can only be a loop that does not
'                   come back to the start, which this test never lets the user build : it raises
'----------------------------------------------------------
Private Function TestCircularityInPositions(ByVal sCurrentPosCmbBoxName As String, ByVal sTargetPosID As String) As Boolean

    On Error GoTo ErrH:

Dim oTargetPosCmbBox        As Object
Dim sCurrentPosID           As String
Dim sTargetPosCmbBoxPrefix  As String
Dim sTargetPosCmbBoxName    As String
Dim sTargetPosPositionID    As String
Dim lSavedIndex             As Long
Dim lMaxLinks               As Long
Dim i                       As Long

    With Me.MapIDsHandler
    sCurrentPosID = .GetDataShapeTypeTokenID(sCurrentPosCmbBoxName)
    sTargetPosCmbBoxPrefix = SetControlPrefix(peCmbBox, pePositnP) & .GetLvlFromID(sCurrentPosCmbBoxName)
    End With

'---- Exits function in case of self-reference, which is not treated as circularity
    If sCurrentPosID = sTargetPosID Then Exit Function

'---- Follows the chain, one target after the other, until it ends or comes back to the combobox being set
    lMaxLinks = Me.ParentMxUForm.UserForm.Controls(sCurrentPosCmbBoxName).ListCount

    Do

        i = i + 1
        If i > lMaxLinks Then _
            Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxUfCtrlEventsHFormatting2.TestCircularityInPositions", _
                      "The chain of positions does not end, from " & sCurrentPosCmbBoxName

        '-- a sector : all shapes can be positioned relatively to sectors
        If Me.MapIDsHandler.IsType(sTargetPosID, peSector, peShape) Then Exit Function

        '-- a shape whose position was never chosen
        sTargetPosCmbBoxName = sTargetPosCmbBoxPrefix & sTargetPosID
        Set oTargetPosCmbBox = Me.ParentMxUForm.GetLiveControl(sTargetPosCmbBoxName)
        If oTargetPosCmbBox Is Nothing Then Exit Function
        If oTargetPosCmbBox.ListCount = 0 Then Exit Function
        If Not Me.ParentMxUForm.ControlsTable.RowsHeaders.Exists(sTargetPosCmbBoxName) Then Exit Function
        lSavedIndex = Me.ParentMxUForm.ReloadControlValue(sTargetPosCmbBoxName)
        If lSavedIndex < 0 Then Exit Function

        '-- a shape set to 'no change' (vbNullString), or positioned on itself
        sTargetPosPositionID = oTargetPosCmbBox.List(lSavedIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL)
        If sTargetPosPositionID = Me.ParentMap.DataShapes.DataShapesFormatter.DEFAULTDSHAPEPOSITION _
           Or sTargetPosPositionID = sTargetPosID Then Exit Function

        '-- back to the combobox being set : circular
        If sTargetPosPositionID = sCurrentPosID Then
            TestCircularityInPositions = True
            If i = 1 Then '2 items are positioned relatively to one another
                MsgBox _
                 GetText("UFM_UFFORMTG_MSG_TEXT_CIRCULARREFERENCE1") _
                 & "'" & Me.ParentMxUForm.UserForm.Controls(sCurrentPosCmbBoxName).Value & "'" _
                 & GetText("UFM_UFFORMTG_MSG_TEXT_CIRCULARREFERENCE2") _
                 & "'" & Me.ParentMxUForm.UserForm.Controls(sTargetPosCmbBoxName).Value & "'" _
                 & ", " _
                 & "'" & Me.ParentMxUForm.UserForm.Controls(sTargetPosCmbBoxName).Value & "'" _
                 & GetText("UFM_UFFORMTG_MSG_TEXT_CIRCULARREFERENCE3") _
                 & "'" & Me.ParentMxUForm.UserForm.Controls(sCurrentPosCmbBoxName).Value & "'", vbExclamation
            Else 'more than two items are positioned relatively to one antoher
                MsgBox GetText("UFM_UFFORMTG_MSG_TEXT_CIRCULARPOSITIONS"), vbInformation
            End If
            Exit Function
        End If

        '-- next link
        sTargetPosID = sTargetPosPositionID

    Loop

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.TestCircularityInPositions", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Sets every group-calculation frame of a controls collection to the map's settings - mode,
'                   level, weight - and enables the weight list for a weighted average ; walks down pages and frames
'-- Prerequisites : the lists are filled (ufFormatting2>InitGroupCalculationComboBoxes) ; events suspended
'                   by the caller
'-- Invoked       : Me>SyncGroupCalcCombos, >SyncPageWithModel
'-- Args          : oCtrls - a controls collection
'-- N.B           : the type's first used token speaks for all : GrpCalc sets them together. The template's
'                   lists name no type, and are skipped. A setting no row can show raises : the lists and the
'                   model would disagree in silence
'-- N.B           : the weight row is found by its data column, not by its token : two tokens reading one
'                   column weigh alike, and the list offers each column once
'----------------------------------------------------------
Private Sub SyncGroupCalcCombos(ByRef oCtrls As Object)

    On Error GoTo ErrH:

Dim oCtrl           As MSForms.control
Dim oPage           As MSForms.Page
Dim oModeCombo      As Object
Dim oLevelCombo     As Object
Dim oWeightCombo    As Object
Dim mxTkn           As mxDataShapeTypeToken
Dim sTypeID         As String
Dim sToken          As String
Dim sWeightTokenID  As String
Dim lWeightColumn   As Long
Dim i               As Long

    For Each oCtrl In oCtrls

        If TypeOf oCtrl Is MSForms.ComboBox Then
            If Me.MapIDsHandler.HasControlPrefix(oCtrl.Name, peCmbBox, peGrpCalc) Then
                sTypeID = Me.MapIDsHandler.GetDataShapeTypeTokenID(oCtrl.Name)
                If Me.ParentMap.DataShapeTypes.Exists(sTypeID) Then
                    sToken = vbNullString
                    For Each mxTkn In Me.ParentMap.DataShapeTypes(sTypeID).Tokens
                        If mxTkn.IsUsedForCalculations Then
                            sToken = mxTkn.TokenID
                            Exit For
                        End If
                    Next mxTkn
                    If Len(sToken) > 0 Then

                        GetGroupCalcCombos oCtrl.Parent, oModeCombo, oLevelCombo, oWeightCombo
                        With Me.ParentMap.SectorsGroups
                            SelectGroupCalcRow oModeCombo, peCTL_CLSTBX_COLINDX_UFFRMT_CALCMODE, CStr(CLng(.GetCalcMode(sToken))), sToken
                            SelectGroupCalcRow oLevelCombo, peCTL_CLSTBX_COLINDX_UFFRMT_CALCLVL, CStr(.GetCalcLevel(sToken)), sToken
                            sWeightTokenID = .GetCalcWeightToken(sToken)
                        End With

                    '-- the weight : the row reading the same data column
                        oWeightCombo.ListIndex = -1
                        If Len(sWeightTokenID) > 0 Then
                            Set mxTkn = Me.ParentMap.DataShapeTypes.GetTokenFromTokenID(sWeightTokenID)
                            If mxTkn Is Nothing Then _
                                Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxUfCtrlEventsHFormatting2.SyncGroupCalcCombos", _
                                          "The weight token " & sWeightTokenID & " of " & sToken & " is not on the map"
                            lWeightColumn = mxTkn.DataColumnIndexInSource
                            For i = 0 To oWeightCombo.ListCount - 1
                                If Me.ParentMap.DataShapeTypes.GetTokenFromTokenID(CStr(oWeightCombo.List(i, _
                                   peCTL_CLSTBX_COLINDX_UFFRMT_CALCWEIGHT))).DataColumnIndexInSource = lWeightColumn Then
                                    oWeightCombo.ListIndex = i
                                    Exit For
                                End If
                            Next i
                            If oWeightCombo.ListIndex = -1 Then _
                                Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxUfCtrlEventsHFormatting2.SyncGroupCalcCombos", _
                                          "No row for the weight " & sWeightTokenID & " of " & sToken
                        End If
                        ShowGroupWeightState oModeCombo, oWeightCombo

                    End If
                End If
            End If
        ElseIf TypeOf oCtrl Is MSForms.MultiPage Then
            For Each oPage In oCtrl.Pages
                SyncGroupCalcCombos oPage.Controls
            Next oPage
        ElseIf TypeOf oCtrl Is MSForms.Frame Then
            SyncGroupCalcCombos oCtrl.Controls
        End If

    Next oCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.SyncGroupCalcCombos", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The three lists of a group-calculation frame
'-- Prerequisites : none
'-- Invoked       : Me>GrpCalc, >GrpList, >SyncGroupCalcCombos
'-- Args          : oContainer   - the frame holding them (As Object : a frame or a page, see the
'                                  multipage page lesson)
'                   oModeCombo   - [out] the mode list
'                   oLevelCombo  - [out] the level list
'                   oWeightCombo - [out] the weight list
'-- N.B           : a frame missing one of them raises : the three lists come together
'                   (xdevAddGroupCalcLists)
'----------------------------------------------------------
Private Sub GetGroupCalcCombos( _
    ByVal oContainer As Object, _
    ByRef oModeCombo As Object, _
    ByRef oLevelCombo As Object, _
    ByRef oWeightCombo As Object)

    On Error GoTo ErrH:

Dim oCtrl   As Object

    Set oModeCombo = Nothing
    Set oLevelCombo = Nothing
    Set oWeightCombo = Nothing

    For Each oCtrl In oContainer.Controls
        If TypeName(oCtrl) = "ComboBox" Then
            If Me.MapIDsHandler.HasControlPrefix(oCtrl.Name, peCmbBox, peGrpCalc) Then
                Set oModeCombo = oCtrl
            ElseIf Me.MapIDsHandler.HasControlPrefix(oCtrl.Name, peCmbBox, peGrpLevl) Then
                Set oLevelCombo = oCtrl
            ElseIf Me.MapIDsHandler.HasControlPrefix(oCtrl.Name, peCmbBox, peGrpWght) Then
                Set oWeightCombo = oCtrl
            End If
        End If
    Next oCtrl

    If oModeCombo Is Nothing Or oLevelCombo Is Nothing Or oWeightCombo Is Nothing Then _
        Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxUfCtrlEventsHFormatting2.GetGroupCalcCombos", _
                  "The group-calculation frame " & oContainer.Name & " lacks one of its three lists"

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.GetGroupCalcCombos", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Selects the row of a group-calculation list whose key column holds a given key
'-- Prerequisites : the list is filled ; events suspended by the caller
'-- Invoked       : Me>SyncGroupCalcCombos
'-- Args          : oCombo  - the list
'                   lColumn - its key column
'                   sKey    - the key the map's setting holds
'                   sToken  - the token the setting belongs to, for the message
'-- N.B           : no row raises : the list and the model would disagree in silence
'----------------------------------------------------------
Private Sub SelectGroupCalcRow( _
    ByVal oCombo As Object, _
    ByVal lColumn As Long, _
    ByVal sKey As String, _
    ByVal sToken As String)

    On Error GoTo ErrH:

Dim i   As Long

    For i = 0 To oCombo.ListCount - 1
        If CStr(oCombo.List(i, lColumn)) = sKey Then
            oCombo.ListIndex = i
            Exit Sub
        End If
    Next i

    Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxUfCtrlEventsHFormatting2.SelectGroupCalcRow", _
              "No row for the group calculation of " & sToken & " in " & oCombo.Name & " : " & sKey

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.SelectGroupCalcRow", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The weight list is enabled for a weighted average only ; for any other mode it is
'                   emptied, so that no weight is applied with it
'-- Prerequisites : events suspended by the caller
'-- Invoked       : Me>GrpList, >SyncGroupCalcCombos
'-- Args          : oModeCombo   - the mode list
'                   oWeightCombo - the weight list
'----------------------------------------------------------
Private Sub ShowGroupWeightState(ByVal oModeCombo As Object, ByVal oWeightCombo As Object)

    On Error GoTo ErrH:

Dim bWeighted   As Boolean

    If oModeCombo.ListIndex >= 0 Then _
        bWeighted = (CLng(oModeCombo.List(oModeCombo.ListIndex, peCTL_CLSTBX_COLINDX_UFFRMT_CALCMODE)) _
                     = peFCT_UFFRMT_GRPCALCN_WEIGHTEDAVERAGE)
    If Not bWeighted Then oWeightCombo.ListIndex = -1
    oWeightCombo.Enabled = bWeighted And Me.ParentMap.AreGroupsDefined

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.ShowGroupWeightState", Err.Description, Erl

End Sub


'----------------------------------------------------------
'-- Purpose       : Derives, from a ufFormatting2 control or page name, the legend source it
'                   stands for : the DataShapeType, the token and the level. A group-level color
'                   token (grpClr) is brought back to its sector-color twin, the one the model keys.
'-- Prerequisites : none
'-- Invoked       : Me>LgdOrdr, >LgdTitl, >LgdUniq, >LgndVis, >PushLegendNumberFormat,
'                   >RefreshLegendsOfControl, >SyncLegendControls
'-- Args          : sName    - the control or page name
'                   sTypeUID - [out] the DataShapeType InstanceUID
'                   sToken   - [out] the token as the model keys it
'                   sLevel   - [out] the level
'-- Returns       : False when the name carries neither a registered token nor a type (template, static page)
'----------------------------------------------------------
Private Function ResolveLegendSource( _
    ByVal sName As String, _
    ByRef sTypeUID As String, _
    ByRef sToken As String, _
    ByRef sLevel As String) As Boolean

    On Error GoTo ErrH:

    With Me.MapIDsHandler
        sLevel = .GetLvlFromID(sName)
        sToken = .GetDataShapeTypeTokenID(sName)
        If .IsType(sToken, peGroup, peColor) Then _
            sToken = Replace(sToken, .SetMapShapeType(peGroup, peColor), .SetMapShapeType(peSector, peColor))
    End With
    If Me.ParentMap.DataShapeTypes.DataShapeTypeTokenTypeIDs.Exists(sToken) Then
        sTypeUID = Me.ParentMap.DataShapeTypes.DataShapeTypeTokenTypeIDs(sToken)
    ElseIf Me.ParentMap.DataShapeTypes.Exists(sToken) Then
        sTypeUID = sToken                            'an all-levels page control names the type itself
        sToken = ""
    Else
        Exit Function                                'template, static or non-data page
    End If
    ResolveLegendSource = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.ResolveLegendSource", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Puts the legend controls of a token page (chart page or data page of an
'                   Objects multipage) in the state of the model : shows the "Legends" page where
'                   a legend can answer, seeds visibility and order from the item, greys the
'                   controls when no item answers yet. Never reads the controls table : the model
'                   is the only truth for legends.
'-- Prerequisites : the token page's controls are copied (Objects_Change)
'-- Invoked       : Me>AllLvls_Change, >AllShps_Change, >LgdUniq, >LgndVis, >Objects_Change, >PaletTp, >ShpVisb_Click
'-- Args          : oTokenPage - the selected page of an Objects multipage
'----------------------------------------------------------
Private Sub SyncLegendControls(ByRef oTokenPage As MSForms.Page)

    On Error GoTo ErrH:

Dim sTypeUID    As String, sToken As String, sLvl As String, sLvlType As String
Dim oActions    As MSForms.MultiPage
Dim oLgdPage    As MSForms.Page
Dim oVis        As MSForms.control, oOrd As MSForms.control
Dim oUniq       As MSForms.control, oTtl As MSForms.control
Dim oText       As MSForms.control
Dim i           As Long
Dim cLegends    As Collection
Dim eLgdType    As peOBJ_MTYPES_LGDTYPES
Dim bChartPage  As Boolean
Dim bWasEnabled As Boolean

'---- Template and static pages carry no registered token : nothing to sync
    If Not ResolveLegendSource(oTokenPage.Name, sTypeUID, sToken, sLvl) Then Exit Sub
    'the page's own token names its controls (grpClr kept here, the model side got sctClr above)
    sLvlType = sLvl & Me.MapIDsHandler.GetDataShapeTypeTokenID(oTokenPage.Name)

'---- The "Legends" page of this token page's Actions multipage ; none = no legend UI for the type
    Set oActions = SetControl(peCMltpg, peActions, sLvlType)
    Set oLgdPage = Nothing
    On Error Resume Next
    Set oLgdPage = oActions.Pages(SetControlPrefix(peClPage, peLegends) & sLvlType)
    On Error GoTo ErrH:
    If oLgdPage Is Nothing Then Exit Sub

    eLgdType = Me.ParentMap.LegendShapes.LegendTypeOfDataShapeType(sTypeUID)
    bChartPage = (Me.MapIDsHandler.GetMapObjectType(sToken) = peContainerObjType)

'---- Composition legends live on the chart page only
    oLgdPage.Visible = Not (eLgdType = peOBJ_MTYPES_LGDTYPE_COMPOSITION And Not bChartPage)
    If Not oLgdPage.Visible Then Exit Sub

    bWasEnabled = Me.ParentMxUForm.EventsEnabled
    Me.ParentMxUForm.EventsEnabled = False

    Set oVis = SetControl(peChkBox, peLgndVis, sLvlType)
    Set oOrd = SetControl(peCSpBtn, peLgdOrdr, sLvlType)
    Set oTtl = SetControl(peCTxBox, peLgdTitl, sLvlType)

    Set cLegends = Me.ParentMap.LegendShapes.FindBySource(sTypeUID, sToken, sLvl)
    '-- a data page of a chart running in unified scope has nothing of its own to pilot
    If eLgdType = peOBJ_MTYPES_LGDTYPE_GRADUATED And Not bChartPage Then _
        If Me.ParentMap.LegendShapes.IsUnifiedLegend(sTypeUID) Then Set cLegends = New Collection
    If cLegends.Count = 0 Then
        oVis.Enabled = False: oOrd.Enabled = False: oTtl.Enabled = False
    Else
        With cLegends(1)
            oVis.Value = .Visible
            '-- the order spin mirrors the rank among the shown legends (value = shown count + 1 - rank :
            '   its down arrow moves the legend down - Me>LgdOrdr) ; greyed while the legend is hidden,
            '   which has no place among the shown ones
            oOrd.Min = 1
            oOrd.Max = IIf(Me.ParentMap.LegendShapes.VisibleCount >= 1, Me.ParentMap.LegendShapes.VisibleCount, 1)
            If .Visible Then _
                oOrd.Value = Me.ParentMap.LegendShapes.VisibleCount + 1 - Me.ParentMap.LegendShapes.VisibleRank(cLegends(1))
            oTtl.Text = .TitleOverride  'empty = default title
            oOrd.Enabled = .Visible
        End With
        oVis.Enabled = True: oTtl.Enabled = True
    End If

'---- Single-legend switch : graduated types, chart page only
    Set oUniq = Nothing
    On Error Resume Next
    Set oUniq = SetControl(peChkBox, peLgdUniq, sLvlType)
    On Error GoTo ErrH:
    If Not oUniq Is Nothing Then
        oUniq.Visible = (eLgdType = peOBJ_MTYPES_LGDTYPE_GRADUATED And bChartPage)
        If oUniq.Visible Then oUniq.Value = Me.ParentMap.LegendShapes.IsUnifiedLegend(sTypeUID)
    End If

'---- What the group-level legend writes on its lines : the classes legend of a classified group level
'     only. A qualitative one draws one swatch per group and never reads the choice
'     (mxLegendShapes>ComputeClassBoundsInputs) : the combo would act on nothing
    Set oText = Nothing
    On Error Resume Next
    Set oText = SetControl(peCmbBox, peLgdText, sLvlType)
    On Error GoTo ErrH:
    If Not oText Is Nothing Then
        oText.Visible = Me.MapIDsHandler.IsGroupLevel(sLvl) And eLgdType = peOBJ_MTYPES_LGDTYPE_CLASSBOUNDS
        If oText.Visible Then _
            oText.Visible = (Me.ParentMap.MapColoring.GetPaletteType(CInt(Me.MapIDsHandler.GetIDSerialNumber(sTypeUID)), sLvl) _
                             <> peFCT_UFFRMT_CPALETTE_QUALITATIVE)
                             SetControl(peLabelC, peLgdText, sLvlType).Visible = oText.Visible
        If oText.Visible Then
            oText.Enabled = (cLegends.Count > 0)
            If oText.Enabled Then
                FillLegendTextCombo oText
                oText.ListIndex = -1
                For i = 0 To oText.ListCount - 1
                    If CLng(oText.List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL)) = cLegends(1).GroupText Then oText.ListIndex = i
                Next
                If oText.ListIndex = -1 Then _
                    Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxUfCtrlEventsHFormatting2.SyncLegendControls", _
                              "No row of " & oText.Name & " for the group legend text " & cLegends(1).GroupText
            End If
        End If
    End If

    If bWasEnabled Then Me.ParentMxUForm.EventsEnabled = True

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    If bWasEnabled Then Me.ParentMxUForm.EventsEnabled = True
    fmodErrors_RaiseError lErrN, sErrSrc, "mxUfCtrlEventsHFormatting2.SyncLegendControls", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : The legend items a visibility box ("Afficher / Masquer") hides and shows with its
'                   shapes : the ones the Legends page of the same page pilots
'-- Prerequisites : none - an empty Collection when the page has no legend
'-- Invoked       : Me>ShpVisb_Click
'-- Args          : sLvl   - the level of the box
'                   sTokID - its token, as ShpVisb_Click resolved it (a group-level color token
'                            brought back to its sector twin)
'-- Returns       : Collection of mxLegendShape
'-- N.B           : a chart page takes every legend of its type ; a data page, the scale of its data
'                   only (hiding a pie slice leaves the pie legend) ; a sectors page, the color classes
'                   of its level ; an autonomous-labels page, its level's item
'----------------------------------------------------------
Private Function LegendsOfVisibilityBox(ByVal sLvl As String, ByVal sTokID As String) As Collection

    On Error GoTo ErrH:

Dim cLegends    As Collection
Dim mxLeg       As mxLegendShape
Dim mxSrcType   As mxDataShapeType
Dim sTypeUID    As String
Dim bTaken      As Boolean

    Set cLegends = New Collection

'---- The source type : the colors type of the layer for a sectors page, the token's type otherwise
    With Me.MapIDsHandler
    If .IsType(sTokID, peSector, peShape) Then
        Set mxSrcType = Me.ParentMap.DataShapeTypes.GetSectorColorDShapeType(CInt(.GetIDSerialNumber(sTokID)))
        If Not mxSrcType Is Nothing Then sTypeUID = mxSrcType.InstanceUID
    ElseIf Me.ParentMap.DataShapeTypes.DataShapeTypeTokenTypeIDs.Exists(sTokID) Then
        sTypeUID = Me.ParentMap.DataShapeTypes.DataShapeTypeTokenTypeIDs(sTokID)
    End If
    If Len(sTypeUID) = 0 Then GoTo ExitFunction             'no colors on the map, or no data type

'---- Its legends, scoped the way the page is
    For Each mxLeg In Me.ParentMap.LegendShapes
        If Not mxLeg.SourceDataShapeType Is Nothing Then
            If mxLeg.SourceDataShapeType.InstanceUID = sTypeUID Then
                Select Case True
                    Case mxLeg.LegendType = peOBJ_MTYPES_LGDTYPE_CLASSBOUNDS, _
                         mxLeg.LegendType = peOBJ_MTYPES_LGDTYPE_CATEGORICAL    'one item per level
                        bTaken = (mxLeg.SourceLevel = sLvl)
                    Case .GetMapObjectType(sTokID) = peDataObjType              'a data page : its own scale
                        bTaken = (mxLeg.SourceToken = sTokID)
                    Case Else                                                   'a chart page : the whole type
                        bTaken = True
                End Select
                If bTaken Then cLegends.Add mxLeg
            End If
        End If
    Next mxLeg
    End With

ExitFunction:
    Set LegendsOfVisibilityBox = cLegends

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.LegendsOfVisibilityBox", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Sets the ceiling of a legend page's order spin to the shown legends count : the
'                   spin moves a legend among the shown ones only (Me>LgdOrdr)
'-- Prerequisites : the spin sits on the same page as oArgCtrl (same level and token)
'-- Invoked       : Me>LgdOrdr
'-- Args          : oArgCtrl - a control of the Legends page
'-- N.B           : the floor is 1 by design (the spin templates) ; the ceiling follows the count when the
'                   user acts on a legend, not at every creation or deletion
'----------------------------------------------------------
Private Sub SetLegendOrderSpinMax(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim oSpin           As MSForms.control
Dim bEventsEnabled  As Boolean

    Set oSpin = SetControl(peCSpBtn, peLgdOrdr, _
        Me.MapIDsHandler.GetLvlFromID(oArgCtrl.Name) & Me.MapIDsHandler.GetDataShapeTypeTokenID(oArgCtrl.Name))
    bEventsEnabled = Me.ParentMxUForm.EventsEnabled
    Me.ParentMxUForm.EventsEnabled = False
    If Me.ParentMap.LegendShapes.VisibleCount >= 1 Then oSpin.Max = Me.ParentMap.LegendShapes.VisibleCount
    Me.ParentMxUForm.EventsEnabled = bEventsEnabled

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    Me.ParentMxUForm.EventsEnabled = bEventsEnabled
    fmodErrors_RaiseError lErrN, sErrSrc, "mxUfCtrlEventsHFormatting2.SetLegendOrderSpinMax", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Shows or hides the part of the sector shapes' text a page pilots - the label on the
'                   Sectors page, the value on the Colors page - from its two boxes : "show" and "main shapes / all"
'-- Prerequisites : oArgCtrl is the "show" or the "main / all" box of a sector or sector-colors text page
'-- Invoked       : Me>MainSct, >TxtVisb
'-- Args          : oArgCtrl - one of the two boxes (its name carries the level and the token)
'-- N.B           : a shape shows the part when "show" is ticked, and it is a main shape or "all" is
'                   ticked ; mxSectorShape>SetText then composes the two parts
'----------------------------------------------------------
Private Sub ApplySectorTextPart(ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim mxSctShp    As Variant 'mxSectorShape
Dim sLvl        As String, sTokID As String, sLvlType As String, sShpTokenID As String
Dim bShow       As Boolean, bAll As Boolean, bValuePart As Boolean, bShown As Boolean

    With Me.MapIDsHandler
        sLvl = .GetLvlFromID(oArgCtrl.Name)
        sTokID = .GetDataShapeTypeTokenID(oArgCtrl.Name)
        sLvlType = sLvl & sTokID
        bValuePart = .IsType(sTokID, peSector, peColor)
        If bValuePart Then sShpTokenID = .GetIDSectorShapeTokenFromColorToken(sTokID) Else sShpTokenID = sTokID
    End With
    bShow = CBool(SetControl(peChkBox, peTxtVisb, sLvlType).Value)
    bAll = CBool(SetControl(peChkBox, peMainSct, sLvlType).Value)

    For Each mxSctShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sShpTokenID)
        bShown = bShow And (mxSctShp.IsMain Or bAll)
        If bValuePart Then mxSctShp.IsValueVisibleInShape = bShown Else mxSctShp.IsLabelVisibleInShape = bShown
        mxSctShp.SetText
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.ApplySectorTextPart", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Redraws the legends bound to the type a control acts on, once its action ran.
'                   Sector-color types are left to their own path : ApplyColoring refreshes
'                   them, PushLegendNumberFormat carries their format
'-- Prerequisites : none - a control naming no data source (background, sectors) is a no-op
'-- Invoked       : Me (12 procedures)
'-- Args          : oCtrl - the control whose action just ran
'----------------------------------------------------------
Private Sub RefreshLegendsOfControl(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim sTypeUID As String
Dim sToken   As String
Dim sLvl     As String

    If Not ResolveLegendSource(oCtrl.Name, sTypeUID, sToken, sLvl) Then Exit Sub
    If Me.ParentMap.LegendShapes.LegendTypeOfDataShapeType(sTypeUID) = peOBJ_MTYPES_LGDTYPE_CLASSBOUNDS Then Exit Sub
    Me.ParentMap.LegendShapes.RefreshItemsOfType sTypeUID

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.RefreshLegendsOfControl", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Puts the data pages of a chart in line with its chart page, once one of its
'                   controls has acted : a chart page acts on every series, so their pages must
'                   say the same
'-- Prerequisites : oCtrl's action has run
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl - the control that raised the event ; any but a chart page's is ignored
'-- N.B           : a value written by code (events off) stops here. A color button ticks its
'                   visibility box that way : the copy then runs on the button's own click, once
'                   its action is over (Me>mxUfCtrlEventsHandlerI_HandleControlEvent)
'----------------------------------------------------------
Private Sub MirrorChartPage(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim mxDShpType      As mxDataShapeType
Dim mxDShpTypeToken As mxDataShapeTypeToken
Dim sLvl            As String
Dim sTokID          As String

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    With Me.MapIDsHandler
        sTokID = .GetDataShapeTypeTokenID(oCtrl.Name)
        If .GetMapObjectType(sTokID) <> peContainerObjType Then Exit Sub
        sLvl = .GetLvlFromID(oCtrl.Name)
    End With

    Set mxDShpType = Me.ParentMap.DataShapeTypes(Me.ParentMap.DataShapeTypes.DataShapeTypeTokenTypeIDs(sTokID))
    For Each mxDShpTypeToken In mxDShpType.Tokens
        If mxDShpTypeToken.MapObjectType = peDataObjType Then _
            CopyChartPageControls sLvl, sTokID, mxDShpTypeToken.TokenID, False
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.MirrorChartPage", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Copies to one data page the chart page's controls it shares with it
'-- Prerequisites : none - a control found nowhere is skipped (mxUForm>CopyControlValue)
'-- Invoked       : Me>MirrorChartPage, >SetControlsAtPageLoading
'-- Args          : sLvl         - the level of both pages
'                   sChartToken  - the chart page's token
'                   sDataToken   - the data page's token
'                   bUnsavedOnly - True when a page is opened : what it saved stays. A control
'                                  changed on a data page has a row from that moment on
'-- N.B           : the whole list each time, never the control clicked alone : an option button
'                   deselects its siblings, a color button ticks a box. Values only : the Enabled
'                   state of the label controls is LblVisb's. Events suppressed : writing a value
'                   fires the control's event
'----------------------------------------------------------
Private Sub CopyChartPageControls( _
    ByVal sLvl As String, _
    ByVal sChartToken As String, _
    ByVal sDataToken As String, _
    ByVal bUnsavedOnly As Boolean)

    On Error GoTo ErrH:

Dim vPrefix     As Variant
Dim bSuppress   As Boolean

    With Me.ParentMxUForm

        bSuppress = .SuppressControlEvents
        .SuppressControlEvents = True

        For Each vPrefix In MirroredControlPrefixes
            If Not bUnsavedOnly Or Not .ControlsTable.RowsHeaders.Exists(vPrefix & sLvl & sDataToken) Then _
                .CopyControlValue vPrefix & sLvl & sChartToken, vPrefix & sLvl & sDataToken
        Next

        .SuppressControlEvents = bSuppress

    End With

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    Me.ParentMxUForm.SuppressControlEvents = bSuppress
    fmodErrors_RaiseError lErrN, sErrSrc, "mxUfCtrlEventsHFormatting2.CopyChartPageControls", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Lists the controls a chart page holds for all its series and a data page for
'                   one : the label settings, and the line and fill boxes
'-- Prerequisites : none
'-- Invoked       : Me>CopyChartPageControls
'-- Returns       : an array of control-name prefixes
'-- N.B           : one list for the three chart types : a pie alone has the option buttons for
'                   value and percentage, the others have none, and a control a type lacks is
'                   simply found nowhere. A spin goes with its read-out label. The color buttons
'                   hold no state : there is nothing to copy
'----------------------------------------------------------
Private Function MirroredControlPrefixes() As Variant

    On Error GoTo ErrH:

    MirroredControlPrefixes = Array( _
        SetControlPrefix(peChkBox, peLblVisb), _
        SetControlPrefix(peChkBox, peLblVlue), SetControlPrefix(peChkBox, peLblPcnt), _
        SetControlPrefix(peCOptBt, peLblVlue), SetControlPrefix(peCOptBt, peLblPcnt), _
        SetControlPrefix(peChkBox, peLDtaNme), SetControlPrefix(peChkBox, peLDtaLgd), _
        SetControlPrefix(peChkBox, peLFilVis), SetControlPrefix(peChkBox, peLLneVis), _
        SetControlPrefix(peCOptBt, peLblPos1), SetControlPrefix(peCOptBt, peLblPos2), _
        SetControlPrefix(peCOptBt, peLblPos3), SetControlPrefix(peCOptBt, peLblPos4), _
        SetControlPrefix(peCSpBtn, peLFntSiz), SetControlPrefix(peCLabel, peLFntSiz), _
        SetControlPrefix(peCSpBtn, peDgtsCnt), SetControlPrefix(peCLabel, peDgtsCnt), _
        SetControlPrefix(peChkBox, peLineVis), SetControlPrefix(peChkBox, peFillVis))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.MirroredControlPrefixes", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Hands the number format of a level's values to the legend that describes
'                   them, and redraws it. Nothing to do when no legend answers (fill hidden)
'-- Prerequisites : oArgCtrl sits on a sector-color token page
'-- Invoked       : Me>DgtsCnt, >LblPcnt
'-- Args          : oArgCtrl - the control that changed (names the level and the layer)
'                   bPercent - values shown as percentages
'                   vDigits  - decimal digits ; omitted, the legend keeps its own count, set or automatic
'----------------------------------------------------------
Private Sub PushLegendNumberFormat(ByVal oArgCtrl As MSForms.control, ByVal bPercent As Boolean, Optional ByVal vDigits As Variant)

    On Error GoTo ErrH:

Dim sTypeUID As String
Dim sToken   As String
Dim sLvl     As String
Dim mxLgdShp As mxLegendShape

    If Not ResolveLegendSource(oArgCtrl.Name, sTypeUID, sToken, sLvl) Then Exit Sub
    For Each mxLgdShp In Me.ParentMap.LegendShapes.FindBySource(sTypeUID, sToken, sLvl)
        With mxLgdShp
            If Not IsMissing(vDigits) Then .DigitsCount = CInt(vDigits)
            .IsNumberFormatInPercent = bPercent
            Me.ParentMap.LegendShapes.RefreshItem .InstanceUID
        End With
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.PushLegendNumberFormat", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Builds the control-name prefix for a control type and optional function.
'-- Prerequisites : ParentMxUForm.MapIDsHandler available.
'-- Invoked       : Me>InitSpinButtonsLabels, >MirroredControlPrefixes, >SetControl, >SetPosn,
'                   >SyncLegendControls, >TestCircularityInPositions
'-- Args          : eCtlType   - the control type
'                   eFunctions - optional control function
'-- Returns       : the control-name prefix (String)
'----------------------------------------------------------
Private Function SetControlPrefix(ByVal eCtlType As peCTL_ALLUFS_CTLTYPES, Optional ByVal eFunctions As peCTL_ALLUFS_CTLFCTNS) As String

    On Error GoTo ErrH:
    
    SetControlPrefix = Me.ParentMxUForm.MapIDsHandler.SetControlPrefix(eCtlType, eFunctions)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.SetControlPrefix", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Returns the userform control identified by a type, function and level/ID
'                   suffix.
'-- Prerequisites : the control exists on the userform.
'-- Invoked       : Me (44 procedures)
'-- Args          : eCtlType   - the control type
'                   eFunctions - the control function
'                   sLevelType - the level/ID suffix appended to the prefix
'-- Returns       : the matching MSForms.control
'----------------------------------------------------------
Private Function SetControl( _
    ByVal eCtlType As peCTL_ALLUFS_CTLTYPES, _
    ByVal eFunctions As peCTL_ALLUFS_CTLFCTNS, _
    ByVal sLevelType As String) As MSForms.control

    On Error GoTo ErrH:
    
    Dim s As String
    s = SetControlPrefix(eCtlType, eFunctions) & sLevelType
    Set SetControl = Me.ParentMxUForm.UserForm.Controls(s)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.SetControl" & " [" & s & "]", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Opens the color dialog on the background frame and shows its fill or line as chosen
'-- Prerequisites : none - no frame is a no-op
'-- Invoked       : Me>FillCol, >LineCol
'-- Args          : ePart - the fill or the line
'-- Returns       : True when something was chosen
'----------------------------------------------------------
Private Function PickBackFrameColor(ByVal ePart As peFCT_CLRPCK_OBJTYPES) As Boolean

    On Error GoTo ErrH:

Dim oFrame          As Shape
Dim oPart           As Object   'FillFormat or LineFormat
Dim lColor          As Long
Dim sglTransparency As Single

    Set oFrame = Me.ParentMap.BackgroundShapes.BackFrameShape
    If oFrame Is Nothing Then Exit Function
    If Not ThisWorkbook.Maps.MapsDisplayUtils.PickColorAndTransparency( _
        Me.ParentMap, oFrame, Nothing, ePart, lColor, sglTransparency) Then Exit Function

    If ePart = peFCT_CLRPCK_OBJTYPE_FILL Then Set oPart = oFrame.Fill Else Set oPart = oFrame.Line
    oPart.Visible = msoTrue
    oPart.ForeColor.RGB = lColor
    oPart.Transparency = sglTransparency
    PickBackFrameColor = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.PickBackFrameColor", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Ticks the box of a fill or line a color was just chosen for, its own action left out
'-- Prerequisites : the box carries the same level and type suffix as the color button
'-- Invoked       : Me>FillCol, >LFilCol, >LineCol, >LLneCol, >TFilCol, >TLneCol
'-- Args          : eFunction - the box's function ; oArgCtrl - the color button
'----------------------------------------------------------
Private Sub TickVisibleBox(ByVal eFunction As peCTL_ALLUFS_CTLFCTNS, ByVal oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim oCtrl As MSForms.control

    With Me.MapIDsHandler
        Set oCtrl = SetControl(peChkBox, eFunction, .GetLvlFromID(oArgCtrl.Name) & .GetDataShapeTypeTokenID(oArgCtrl.Name))
    End With

    With Me.ParentMxUForm
        .EventsEnabled = False
        oCtrl.Value = True
        .UpdateControlsTable oCtrl
        .EventsEnabled = True
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.TickVisibleBox", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Geocoded actions need an ungrouped map : on a grouped one, the user either
'                   ungroups it now or postpones the action
'-- Prerequisites : none
'-- Invoked       : Me>GObjDel, >GObjIns, >GObjRep
'-- Args          : none
'-- Returns       : True when the map is ungrouped ; False when the user postpones
'----------------------------------------------------------
Private Function UngroupMapForGeocoding() As Boolean

    On Error GoTo ErrH:

    If Me.ParentMap.Grouped Then
        If MsgBox(GetText("MBX_USRWARNG_MSG_TEXT_UNGROUPFORGEOCODING"), vbQuestion + vbOKCancel) <> vbOK Then Exit Function
        Me.ParentMap.MapFormatter.UnGroupShapes
    End If
    UngroupMapForGeocoding = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.UngroupMapForGeocoding", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Sets Enabled on every control of a collection, at any depth
'-- Prerequisites : none
'-- Invoked       : Me>SyncClassificationControls, >SyncClassificationControls
'-- Args          : oCtrls   - a controls collection (a page's, a frame's)
'                   bEnabled - the state to apply
'-- N.B           : Never touches a Page's own Enabled. Disabling the active page of a
'                   MultiPage makes MSForms switch page, which fires the multipage Change
'                   event - and Actions_Change deletes the previous page's controls there.
'                   Walking the contents is also mandatory : MSForms disables a container's
'                   children without greying them, so they would look live and refuse clicks
'----------------------------------------------------------
Private Sub SetControlsEnabled(ByRef oCtrls As Object, ByVal bEnabled As Boolean)

    On Error GoTo ErrH:

Dim oCtrl As MSForms.control
Dim oPage As MSForms.Page

    Me.ParentMxUForm.EventsEnabled = False

    For Each oCtrl In oCtrls
        oCtrl.Enabled = bEnabled
        If TypeOf oCtrl Is MSForms.MultiPage Then
            For Each oPage In oCtrl.Pages
                SetControlsEnabled oPage.Controls, bEnabled
            Next
        ElseIf TypeOf oCtrl Is MSForms.Frame Then
            SetControlsEnabled oCtrl.Controls, bEnabled
        End If
    Next
    
    Me.ParentMxUForm.EventsEnabled = True

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    Me.ParentMxUForm.EventsEnabled = True
    fmodErrors_RaiseError lErrN, sErrSrc, "mxUfCtrlEventsHFormatting2.SetControlsEnabled", sErrDesc, lErrLine
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Wrapper for ThisWorkbook.Maps.MapsLocalizer.GetText.
'-- Prerequisites : none
'-- Invoked       : Me (10 procedures)
'-- Args          : sText - the string ID to localize
'-- Returns       : the localized text
'----------------------------------------------------------
Private Function GetText(ByVal sText As String) As String
    
    On Error GoTo ErrH:
    
    GetText = ThisWorkbook.Maps.MapsLocalizer.GetText(sText)
   
    Exit Function
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHFormatting2.GetText", Err.Description, Erl
   
End Function

