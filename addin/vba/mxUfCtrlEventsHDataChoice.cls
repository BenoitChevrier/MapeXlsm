VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxUfCtrlEventsHDataChoice"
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
' Class name    :   mxUfCtrlEventsHDataChoice
' Hierarchy     :   ThisWorkbook > mxMaps > mxMap > mxUForms > mxUForm > mxUfCtrlEventsHDataChoice
' Purpose       :   Per-userform control-event action handler for ufDataChoice
' Depends on    :   mxUfCtrlEventsHandlerI, mxUForm, mxMap, mxMapIDsHandler, mxMapDataSheet,
'                   mxMapsLocalizer, gpcSortableList, MSForms
' Implements    :   mxUfCtrlEventsHandlerI
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Private Type ctCtlProperties                                                          : the segments read off a control name : type, function, data-shape type, token, level
'--------------------------------------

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
'
' === Interface entry (mxUfCtrlEventsHandlerI) ===
' Private mxUfCtrlEventsHandlerI_HandleControlEvent  : dispatches a control event, by eventName, to a Route* router
'
' === Routers ===
' Private RouteChkBoxClick            (ByVal oCtrl As MSForms.control)                  : routes a checkbox Click to its action
' Private RouteCmbBoxChange           (ByVal oCtrl As MSForms.control)                  : routes a combobox Change to its action
' Private RouteCmdBtnClick            (ByVal oCtrl As MSForms.control)                  : routes a command-button Click to its action
' Private RouteCSpBtnChange           (ByVal oCtrl As MSForms.control)                  : routes a spinbutton Change to its action
'
' === Actions ===
' Private DatActv                     (ByRef oArgCtrl As MSForms.control)               : ChkBox_Click : activates / deactivates a data series
' Private SLblVis                     (ByRef oArgCtrl As MSForms.control)               : sector-label visibility action
' Private DSrcSht                     (ByRef oArgCtrl As MSForms.control)               : CmbBox_Change : selects the data source sheet
' Private DrwDShp                     ()                                                : CmdBtn_Click : closes the userform to draw the data shapes
' Private ObjtCnt                     (ByRef oArgCtrl As MSForms.control)               : CSpBtn_Change : adds / removes data comboboxes
' Private SersCnt                     (ByRef oArgCtrl As MSForms.control)               : CSpBtn_Change : adds / removes data-series frames
'
' === Helpers ===
' Private ResetDShpTypesCmbBoxes      ()                                                : clears every combobox except the data-source ones
' Private IsDataSheetAccepted         (ByVal sSheetName As String) As Boolean           : judges a chosen data sheet and says so : refused / warned / accepted
' Private IsSeriesDrawn               (ByVal sDShpTypeTokenID As String) As Boolean     : True when a series frame has its data-shape type on the map
' Private HasInactiveSeriesFrame      () As Boolean                                     : True when one series frame at least is not ticked
' Private RestorePreviousDataSource   (ByRef oArgCtrl As MSForms.control)               : puts the data-source combo back on the map's sheet, events off
' Private RenameUfComboBoxesAndLabels ()                                                : renumbers the DataChoice comboboxes and labels top-to-bottom
' Private SetControlPrefix            (ByVal eCtlType As peCTL_ALLUFS_CTLTYPES, _
'                                      Optional ByVal eFunctions As peCTL_ALLUFS_CTLFCTNS) As String _
'                                                                                       : the control-name prefix for a type/function
' Private SetControl                  (ByVal eCtlType As peCTL_ALLUFS_CTLTYPES, _
'                                      ByVal eFunctions As peCTL_ALLUFS_CTLFCTNS, _
'                                      ByVal sLevelType As String) As MSForms.control   : the control matching a type/function/level
' Private DeregisterControl           (ByVal oControl As MSForms.control)               : releases and deregisters the dispatcher of a control about to be destroyed
' Private DeregisterControlByKey      (ByVal sKey As String)                            : releases and deregisters whatever dispatcher is registered under a key, whether or not
' Private GetText                     (ByVal sText As String)                           : localized text for a string ID (MapsLocalizer wrapper)
'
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
Private Const ciCTL_UFFORMTG_CMBBOX_POSN_INDEXNOCHANGE  As Integer = 0
Private Const ciCTL_UFDCHOIC_CMBBOX_VSPACING            As Integer = 4  'vertical gap between two data comboboxes of a series frame : Me>ObjtCnt adds / removes it, Me>SersCnt removes it from a copied frame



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

'----------------------------------------------------------
'-- Purpose       : Interface contract implementation : reads the control's IDs
'                   then dispatches the event, by eventName, to the matching Route* router.
'-- Prerequisites : ParentMxUForm set.
'-- Invoked       : mxUfCtrlEventsDispatcher (control WithEvents sinks),
'                   mxUfCtrlEventsBridge (textbox pseudo-events)
'-- Args          : eventName - the event key (e.g. "CmbBox_Change")
'                   oCtrl     - the control that raised it
'                   avArgs    - optional extra event args (Variant)
'----------------------------------------------------------
Private Sub mxUfCtrlEventsHandlerI_HandleControlEvent( _
    ByVal eventName As String, _
    ByVal oCtrl As MSForms.control, _
    Optional ByVal avArgs As Variant)

    On Error GoTo ErrH:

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

        Case "ChkBox_Click":   RouteChkBoxClick oCtrl
        Case "CmbBox_Change":  RouteCmbBoxChange oCtrl
        Case "CmdBtn_Click":   RouteCmdBtnClick oCtrl
        Case "CSpBtn_Change":  RouteCSpBtnChange oCtrl
    
    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHDataChoice.mxUfCtrlEventsHandlerI_HandleControlEvent", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Routes a checkbox Click to the ufDataChoice action matching
'                   the control function (ctCtlPrpts.sCtlFunction).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl - the control that raised the event
'----------------------------------------------------------
Private Sub RouteChkBoxClick(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

    Select Case ctCtlPrpts.sCtlFunction

        Case "DatActv": DatActv oCtrl
        Case "SLblVis": SLblVis oCtrl

    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHDataChoice.RouteChkBoxClick", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Routes a combobox Change to the ufDataChoice action matching
'                   the control function (ctCtlPrpts.sCtlFunction).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl - the control that raised the event
'----------------------------------------------------------
Private Sub RouteCmbBoxChange(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

    Select Case ctCtlPrpts.sCtlFunction

        Case "DSrcSht": DSrcSht oCtrl
        'ChrtTyp : nothing to do for those function
        'DChoice : nothing to do for those function

    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHDataChoice.RouteCmbBoxChange", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Routes a command-button Click to the ufDataChoice action matching
'                   the control function (ctCtlPrpts.sCtlFunction).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl - the control that raised the event
'----------------------------------------------------------
Private Sub RouteCmdBtnClick(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

    Select Case ctCtlPrpts.sCtlFunction
        
        Case "DrwDShp": DrwDShp
        
    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHDataChoice.RouteCmdBtnClick", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Routes a spinbutton Change to the ufDataChoice action matching
'                   the control function (ctCtlPrpts.sCtlFunction).
'-- Prerequisites : none
'-- Invoked       : Me>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : oCtrl - the control that raised the event
'----------------------------------------------------------
Private Sub RouteCSpBtnChange(ByVal oCtrl As MSForms.control)

    On Error GoTo ErrH:

    Select Case ctCtlPrpts.sCtlFunction

        Case "SersCnt": SersCnt oCtrl
        Case "ObjtCnt": ObjtCnt oCtrl

    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxUfCtrlEventsHDataChoice.RouteCSpBtnChange", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : ChkBox_Click action : activates or deactivates a data series,
'                   enabling/disabling its controls and updating the series counter.
'-- Prerequisites : ParentMxUForm.EventsEnabled.
'-- Invoked       : Me>RouteChkBoxClick
'-- Args          : oArgCtrl - the DatActv checkbox that raised the event
'----------------------------------------------------------
Private Sub DatActv(ByRef oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim oCtrl                    As MSForms.control
Dim oControlsContainer       As Frame
Dim oDataCountControl        As SpinButton
Dim asDataHeaders()
Dim avChartTypes()
Dim sDShpTypeTokenID         As String
Dim bState                   As Boolean
Dim bDataSheetAlive          As Boolean
Dim i                        As Long

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    bState = oArgCtrl.Value
    
'---- On unticking : ask whether to deactivate the series (its choices are kept, it leaves the map) or
'     cancel (re-tick). Asked only for a series already drawn : the message says it "will no longer be
'     drawn"
    If bState = False Then
        If IsSeriesDrawn(ctCtlPrpts.sDShpTypeTokenID) Then
            If MsgBox(GetText("UFM_UFDCHOIC_MSG_TEXT_DEACTIVATESERIES"), vbOKCancel + vbQuestion) = vbCancel Then
                Me.ParentMxUForm.EventsEnabled = False
                oArgCtrl.Value = True
                Me.ParentMxUForm.EventsEnabled = True
                Exit Sub
            End If
        End If
    End If

'---- Enables/Disables controls associated with current checkbox
    
    sDShpTypeTokenID = Me.MapIDsHandler.SetIDLevelID(peAllLevels) & ctCtlPrpts.sDShpTypeTokenID
    
    If Not Me.MapIDsHandler.HasIDSuffix(ctCtlPrpts.sDShpTypeTokenID, Me.MapIDsHandler.SetSectorsColorsFrameSerialID) Then
    'TO IMPROVE : allow multiple colors choice when function exists
        SetControl(peLabelC, peObjtCnt, sDShpTypeTokenID).Enabled = bState
        SetControl(peCLabel, peObjtCnt, sDShpTypeTokenID).Enabled = bState
        SetControl(peCSpBtn, peObjtCnt, sDShpTypeTokenID).Enabled = bState
    End If
    
    Set oControlsContainer = SetControl(peFrameC, peCmbBxes, sDShpTypeTokenID)
    oControlsContainer.Enabled = bState

    With Me.MapIDsHandler

'---- Initializes/clears ChartType Comboboxes with chart types
    
    If Not .HasIDSuffix(ctCtlPrpts.sDShpTypeTokenID, .SetSectorsColorsFrameSerialID) Then
  
        Set oCtrl = SetControl(peCmbBox, peChrtTyp, .SetIDLevelID(peAllLevels) & ctCtlPrpts.sDShpTypeTokenID)
        avChartTypes = Me.ParentMap.Parent.MapsChartTypes.GetChartTypesLabelsArray
        With oCtrl
            .Enabled = bState
            If bState And .ListCount = 0 Then
                 For i = LBound(avChartTypes, 1) To UBound(avChartTypes, 1) Step 2
                    .AddItem avChartTypes(i) 'N.B: GetChartTypesLabelsArray gives a label/type pairs array => i = chart type label and ...
                    .List(i / 2, peCTL_CLSTBX_COLINDX_UFDCHC_CHARTTYPE) = avChartTypes(i + 1) ' i+1 = excel ChartType (or pseudo-chart-type for autonomous label)
                    .List(i / 2, peCTL_CLSTBX_COLINDX_UFDCHC_DSHAPETYPE) = Me.ParentMap.DataShapeTypes.GetMapShapeTypeFromXlShapeType(avChartTypes(i + 1)) 'DataShapeType associated with ChartType
                Next
            End If
        End With

    End If
    
    
'---- Handles Data ComboBoxes
    Set oDataCountControl = SetControl(peCSpBtn, peObjtCnt, .SetIDLevelID(peAllLevels) & ctCtlPrpts.sDShpTypeTokenID)

    '-- Data headers only exist while the data sheet does : it may have been deleted, in which
    '   case the combos stay empty until the user designates a new source
    bDataSheetAlive = ThisWorkbook.Maps.MapsSheets.SheetExistsByCodeName(ActiveWorkbook, Me.ParentMap.DataSheetCodeName)

    For Each oCtrl In oControlsContainer.Controls
        With oCtrl
        '-- Enables/disables controls
            .Enabled = bState
            If Me.MapIDsHandler.HasControlPrefix(oCtrl.Name, peCmbBox, peDChoice) Then
        '-- Initializes comboboxes once : an unticked series keeps its list, so a re-tick must not refill it
                If bState And bDataSheetAlive And .ListCount = 0 Then
                    asDataHeaders = Me.ParentMap.MapDataSheet.GetDataArrayHeaders
                    For i = LBound(asDataHeaders, 1) To UBound(asDataHeaders, 1)
                        .AddItem asDataHeaders(i, peFCT_DTHDRS_COLINDX_LABEL)
                        .List(i - 1, peCTL_CLSTBX_COLINDX_UFDCHC_DATACOLMNINDEX) = asDataHeaders(i, peFCT_DTHDRS_COLINDX_COLUMN)
                        .List(i - 1, peCTL_CLSTBX_COLINDX_UFDCHC_DATAFRAMESUFFIX) = ctCtlPrpts.sDShpTypeTokenID 'active frame suffix
                    Next
                    'Increments data counter
                    Me.ParentMxUForm.DataCounter = Me.ParentMxUForm.DataCounter + 1
                End If
            End If
        End With
    Next
        
    End With
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHDataChoice.DatActv", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sector-label visibility action : nothing to do on this form
'-- Prerequisites : none
'-- Invoked       : Me>RouteChkBoxClick
'-- Args          : oArgCtrl - the control that raised the event
'----------------------------------------------------------
Private Sub SLblVis(ByRef oArgCtrl As MSForms.control)
    
    On Error GoTo ErrH:
    
    'Nothing
    
    Exit Sub
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHDataChoice.SLblVis", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : CmbBox_Change action : selects (or creates) the map data
'                   source sheet and resets the data-shape-type comboboxes.
'-- Prerequisites : ParentMxUForm.EventsEnabled.
'-- Invoked       : Me>RouteCmbBoxChange
'-- Args          : oArgCtrl - the data-source combobox that raised the event
'-- N.B           : an existing sheet is judged the moment it is chosen (Me>IsDataSheetAccepted),
'                   in both branches - and, on a later change, before the confirmation : a sheet
'                   about to be refused is not offered to confirm
'----------------------------------------------------------
Private Sub DSrcSht(ByRef oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim oCtrl           As control
Dim vLstIndex       As Variant
Dim sSheetName      As String

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub
    If oArgCtrl.Value = vbNullString Then Exit Sub      'avoids a null choice

    vLstIndex = oArgCtrl.ListIndex
    If vLstIndex < 0 Then Exit Sub

    Select Case Me.ParentMap.DataShapeTypes.Count

'---- First initialization
    Case Is <= 0


    '-- If new data source sheet is choosen
        If oArgCtrl.List(vLstIndex, peCTL_CLSTBX_COLINDX_UFDCHC_DATASOURCE) = peOBJ_MTYPES_SHTTYPE_DATA Then
            Me.ParentMap.MapDataSheet.AddNewDataSheet
            'Closes UForm in order to make new sheet available for data entry
            Me.ParentMxUForm.UnloadCreatingNewDataSource = True
            Unload Me.ParentMxUForm.UserForm
            Exit Sub

    '-- if existing data source sheet is choosen
        Else

            sSheetName = oArgCtrl.Value

        '- the sheet is judged before it is adopted : refused, the combo returns to no choice
            If Not IsDataSheetAccepted(sSheetName) Then
                oArgCtrl.ListIndex = -1
                Exit Sub
            End If

        '- Sets source data sheet code name
            Me.ParentMap.DataSheetCodeName = ThisWorkbook.Maps.MapsSheets.GetSheetCodeNameFromName(ActiveWorkbook, sSheetName)

        '- Resets datatypes comboboxes
            ResetDShpTypesCmbBoxes

        End If

        '- Enables frames and ActivateData controls
        For Each oCtrl In Me.ParentMxUForm.UserForm.Controls
            With oCtrl
            Select Case True
                Case Me.MapIDsHandler.HasControlPrefix(oCtrl.Name, peChkBox, peDatActv)
                    .Value = False
                    .Enabled = True
                Case Me.MapIDsHandler.HasControlPrefix(oCtrl.Name, peChkBox, peSLblVis), Me.MapIDsHandler.HasControlPrefix(oCtrl.Name, peFrameC, peSLblVis)
                    .Enabled = True
                Case Me.MapIDsHandler.HasControlPrefix(oCtrl.Name, peFrameC, peDChoice)
                    .Enabled = True
                Case Me.MapIDsHandler.HasControlPrefix(oCtrl.Name, peLabelC, peSersCnt) Or _
                     Me.MapIDsHandler.HasControlPrefix(oCtrl.Name, peCLabel, peSersCnt) Or _
                     Me.MapIDsHandler.HasControlPrefix(oCtrl.Name, peCSpBtn, peSersCnt)
                    .Enabled = True
                End Select
            End With
        Next


'---- Next initializations
    Case Is >= 1

        ' Handles data source sheet change

        If Me.ParentMxUForm.PreviousValue = vbNullString Then Me.ParentMxUForm.PreviousValue = Me.ParentMap.DataSheetCodeName

        If oArgCtrl.Value <> vbNullString And _
           oArgCtrl.List(vLstIndex, peCTL_CLSTBX_COLINDX_UFDCHC_DATASOURCE) <> Me.ParentMxUForm.PreviousValue Then

            '-- an existing sheet is judged first : refused, the previous one comes back, nothing asked
            If oArgCtrl.List(vLstIndex, peCTL_CLSTBX_COLINDX_UFDCHC_DATASOURCE) <> peOBJ_MTYPES_SHTTYPE_DATA Then
                If Not IsDataSheetAccepted(CStr(oArgCtrl.Value)) Then
                    RestorePreviousDataSource oArgCtrl
                    Exit Sub
                End If
            End If

            Select Case MsgBox(GetText("UFM_UFDCHOIC_MSG_TEXT_CONFIRMNEWSRCSHEET"), vbYesNo + vbQuestion)

            Case vbNo
                RestorePreviousDataSource oArgCtrl

            Case vbYes

                If oArgCtrl.List(vLstIndex, peCTL_CLSTBX_COLINDX_UFDCHC_DATASOURCE) = peOBJ_MTYPES_SHTTYPE_DATA Then
                    oArgCtrl.List(vLstIndex, peCTL_CLSTBX_COLINDX_UFDCHC_DATASOURCE) = Me.ParentMap.MapDataSheet.AddNewDataSheet
                    Me.ParentMxUForm.UnloadCreatingNewDataSource = True
                    Unload Me.ParentMxUForm.UserForm
                    Exit Sub

                Else
                    sSheetName = oArgCtrl.Value
                    Me.ParentMap.DataSheetCodeName = _
                        ThisWorkbook.Maps.MapsSheets.GetSheetCodeNameFromName(ActiveWorkbook, sSheetName)
                    Me.ParentMxUForm.PreviousValue = Me.ParentMap.DataSheetCodeName   'compared against the key column (a codename) l. 518
                    ResetDShpTypesCmbBoxes
                End If

            End Select

         End If

    End Select

'---- Command button activation
    Me.ParentMxUForm.UserForm.Controls( _
        Me.MapIDsHandler.SetControlNameWithGenericLevelAndSuffix(peCmdBtn, peDrwDShp)).Enabled = True

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHDataChoice.DSrcSht", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : CmdBtn_Click action : closes the userform so the data shapes
'                   get drawn.
'-- Prerequisites : none
'-- Invoked       : Me>RouteCmdBtnClick
'-- Args          : none
'----------------------------------------------------------
Private Sub DrwDShp()

    On Error GoTo ErrH:
    Unload Me.ParentMxUForm.UserForm
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHDataChoice.DrwDShp", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : CSpBtn_Change action : adds or removes a data combobox (and
'                   its label) for a data-shape type, keeping the frame layout consistent.
'-- Prerequisites : ParentMxUForm.EventsEnabled.
'-- Invoked       : Me>RouteCSpBtnChange
'-- Args          : oArgCtrl - the ObjtCnt spinbutton that raised the event
'----------------------------------------------------------
Private Sub ObjtCnt(ByRef oArgCtrl As MSForms.control)
    
    On Error GoTo ErrH:

Dim oCtrls               As Controls
Dim oCtrl                As control, oTargetCtl As control
Dim oTargetFrame         As Frame
Dim asDataHeaders()
Dim sTargetCtlParentName As String, sPreviousCBoxName As String
Dim sCBoxName            As String, sCLblName As String, sSuffix As String
Dim sAll                 As String
Dim iCmbBoxCount         As Long, iCounter As Long, iPreviousCmbBoxSerial As Long
Dim i                    As Long

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

'---- Sets variables
    sAll = Me.MapIDsHandler.SetIDLevelID(peAllLevels)
    Set oCtrls = Me.ParentMxUForm.UserForm.Controls
    sTargetCtlParentName = SetControlPrefix(peFrameC, peCmbBxes) & sAll & ctCtlPrpts.sDShpTypeTokenID
    Set oTargetFrame = oCtrls(sTargetCtlParentName)

'---- Increments counter if necessary (when reloading previous UForm)
    If Me.ParentMxUForm.DataCounter = 0 Then
        For Each oCtrl In Me.ParentMxUForm.UserForm.Controls
            If TypeName(oCtrl) = "ComboBox" _
              And Me.MapIDsHandler.GetMapObjectType(oCtrl.Name) = peDataObjType Then
                Me.ParentMxUForm.DataCounter = Me.ParentMxUForm.DataCounter + 1
            End If
        Next
    End If
    iCounter = Me.ParentMxUForm.DataCounter

'---- Sets count of data comboboxes of specified DataShapeType
    For Each oCtrl In oTargetFrame.Controls
        If TypeName(oCtrl) = "ComboBox" Then
            If Val(Me.MapIDsHandler.GetIDSerialNumber(oCtrl.Name)) > iPreviousCmbBoxSerial Then
                iPreviousCmbBoxSerial = Val(Me.MapIDsHandler.GetIDSerialNumber(oCtrl.Name))
            End If
            iCmbBoxCount = iCmbBoxCount + 1
        End If
    Next

    With Me.MapIDsHandler

    If oArgCtrl.Value > iCmbBoxCount Then
    
'---- Adds a new data combobox and associated label
    
    '-- Increments UForm data objects counter
        Me.ParentMxUForm.DataCounter = iCounter + 1
        iCounter = Me.ParentMxUForm.DataCounter
    
    '-- Sets up variables
        sPreviousCBoxName = .SetControlName(peCmbBox, peDChoice, peAllLevels, peSeries, peNone, peDataObjType, .MakeTwoDigitsSerial(iPreviousCmbBoxSerial))
        sCBoxName = .SetControlName(peCmbBox, peDChoice, peAllLevels, peSeries, peNone, peDataObjType, .MakeTwoDigitsSerial(iCounter))
    
    '-- Adds ComboBox
        Set oTargetCtl = oTargetFrame.Add("Forms.ComboBox.1", sCBoxName)
        With oTargetCtl
            .top = oCtrls(sPreviousCBoxName).top + oCtrls(sPreviousCBoxName).Height + ciCTL_UFDCHOIC_CMBBOX_VSPACING
            .Left = oCtrls(sPreviousCBoxName).Left
            .Height = oCtrls(sPreviousCBoxName).Height
            .Width = oCtrls(sPreviousCBoxName).Width
            .Visible = oCtrls(sPreviousCBoxName).Visible
            .Enabled = oCtrls(sPreviousCBoxName).Enabled
        End With
        Me.ParentMxUForm.RegisterControlAsMxControl Me.ParentMxUForm.UserFormMxControls, oCtrls(sCBoxName)
    
    '-- Initializes new comboBox with data headers. Data headers only exist while the
    '   data sheet does : it may have been deleted, in which case the new combo stays
    '   empty until the user designates a new source (same guard as the enable flow)
        If ThisWorkbook.Maps.MapsSheets.SheetExistsByCodeName(ActiveWorkbook, Me.ParentMap.DataSheetCodeName) Then
        
            asDataHeaders = Me.ParentMap.MapDataSheet.GetDataArrayHeaders
    
            For i = LBound(asDataHeaders, 1) To UBound(asDataHeaders, 1)
                With oCtrls(sCBoxName)
                    .AddItem asDataHeaders(i, peFCT_DTHDRS_COLINDX_LABEL)
                    .List(i - 1, peCTL_CLSTBX_COLINDX_UFDCHC_DATACOLMNINDEX) = asDataHeaders(i, peFCT_DTHDRS_COLINDX_COLUMN)
                    .List(i - 1, peCTL_CLSTBX_COLINDX_UFDCHC_DATAFRAMESUFFIX) = ctCtlPrpts.sDShpTypeTokenID 'active frame suffix
                End With
            Next
        
        End If
        
    '-- Increases control container scrollbar height
        oTargetFrame.ScrollHeight = oTargetFrame.ScrollHeight + oTargetCtl.Height + ciCTL_UFDCHOIC_CMBBOX_VSPACING
        oTargetFrame.ScrollTop = oTargetFrame.ScrollTop + oTargetCtl.Height + ciCTL_UFDCHOIC_CMBBOX_VSPACING
    
    '-- Adds a new combobox label
        '- Sets up variables
        sPreviousCBoxName = SetControlPrefix(peLabelC, peObjSerl) & sAll _
                                & .SetSuffix(peSeries, peNone, peDataObjType, .MakeTwoDigitsSerial(iPreviousCmbBoxSerial))
        sCLblName = SetControlPrefix(peLabelC, peObjSerl) & sAll _
                        & .SetSuffix(peSeries, peNone, peDataObjType, .MakeTwoDigitsSerial(iCounter))
        '- Adds label
        Set oTargetCtl = oTargetFrame.Add("Forms.Label.1", sCLblName)
        With oTargetCtl
            .top = oCtrls(sPreviousCBoxName).top + oCtrls(sPreviousCBoxName).Height + (ciCTL_UFDCHOIC_CMBBOX_VSPACING * 2)
            .Left = oCtrls(sPreviousCBoxName).Left
            .Height = oCtrls(sPreviousCBoxName).Height
            .Width = oCtrls(sPreviousCBoxName).Width
            .Visible = oCtrls(sPreviousCBoxName).Visible
            .Enabled = oCtrls(sPreviousCBoxName).Enabled
            .TextAlign = fmTextAlignCenter
            .Caption = GetText("UFM_UFDCHOIC_CTL_CPTN_NUMBER") & iCmbBoxCount + 1
        End With
        Me.ParentMxUForm.RegisterControlAsMxControl Me.ParentMxUForm.UserFormMxControls, oCtrls(sCLblName)
      
    Else
    
'---- Deletes added controls

    '-- Decrements UForm objects counter
        Me.ParentMxUForm.DataCounter = iCounter - 1

    '-- Deletes last added label
        'Identifies label
        Dim iCtrlMaxSerial As Long
        sTargetCtlParentName = SetControlPrefix(peFrameC, peCmbBxes) & sAll & ctCtlPrpts.sDShpTypeTokenID
        Set oTargetFrame = oCtrls(sTargetCtlParentName)
        For Each oCtrl In oTargetFrame.Controls
            If Val(.GetIDSerialNumber(oCtrl.Name)) > iCtrlMaxSerial Then _
             iCtrlMaxSerial = Val(.GetIDSerialNumber(oCtrl.Name))
        Next
        sSuffix = .SetSuffix(peSeries, peNone, peDataObjType, .MakeTwoDigitsSerial(iCtrlMaxSerial))
        sCLblName = SetControlPrefix(peLabelC, peObjSerl) & sAll & sSuffix
        'Removes label
        DeregisterControl oCtrls(sCLblName)
        oCtrls.Remove sCLblName

    '-- Decreases control container scrollbar height
        sCBoxName = SetControlPrefix(peCmbBox, peDChoice) & sAll & sSuffix
        oTargetFrame.ScrollHeight = oTargetFrame.ScrollHeight - oCtrls(sCBoxName).Height - (ciCTL_UFDCHOIC_CMBBOX_VSPACING)
        oTargetFrame.ScrollTop = oTargetFrame.ScrollTop - oCtrls(sCBoxName).Height - (ciCTL_UFDCHOIC_CMBBOX_VSPACING)
    
    '-- Deletes last added ComboBox
        DeregisterControl oCtrls(sCBoxName)
        oCtrls.Remove sCBoxName

    End If

    End With

'---- Counter labels written from what they count
    Me.ParentMxUForm.UserForm.RefreshCounters


'---- Renames all comboboxes and lables according to order from top to bottom in userform
    'RenameUfComboBoxesAndLabels

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHDataChoice.ObjtCnt", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : CSpBtn_Change action : adds or removes a data-series frame
'                   (with all its controls), extending or shrinking the userform.
'-- Prerequisites : ParentMxUForm.EventsEnabled.
'-- Invoked       : Me>RouteCSpBtnChange
'-- Args          : oArgCtrl - the SersCnt spinbutton that raised the event
'----------------------------------------------------------
Private Sub SersCnt(ByRef oArgCtrl As MSForms.control)

    On Error GoTo ErrH:
    
Dim oCtrls              As Controls
Dim oCtrl               As control
Dim oNewFrame           As Frame
Dim sSourceFrameName    As String, sTargetFrameName As String, sTargetCtlParentName As String
Dim sSuffix             As String
Dim sSerialNumber       As String
Dim iFramesCount        As Integer
Dim i                   As Long
Dim oSourceBox          As Frame, oNewBox As Frame
Dim lSourceCmbBoxCount  As Long
Dim dblCmbBoxHeight     As Double
Const iSTANDARDOFFSET   As Integer = 8

    If Not Me.ParentMxUForm.EventsEnabled Then Exit Sub

    Set oCtrls = Me.ParentMxUForm.UserForm.Controls

'---- Sets count of data series frames
    For Each oCtrl In oCtrls
        If Me.MapIDsHandler.HasControlPrefix(oCtrl.Name, peFrameC, peDChoice) _
          And Not Me.MapIDsHandler.HasIDSuffix(oCtrl.Name, Me.MapIDsHandler.SetSectorsColorsFrameSerialID) Then 'N.B: skips sectors colors frame
            iFramesCount = iFramesCount + 1
        End If
    Next
    
    If oArgCtrl.Value >= iFramesCount Then
    
'---- Exits if previous datatype frames are not being used (unless UForm loading is in progress)
        If Not Me.ParentMxUForm.LoadingInProgress Then
        If HasInactiveSeriesFrame Then
            Me.ParentMxUForm.EventsEnabled = False
            oArgCtrl.Value = oArgCtrl.Value - 1
            Me.ParentMxUForm.EventsEnabled = True
            MsgBox GetText("UFM_UFDCHOIC_MSG_TEXT_USEEXISTINGSERIES"), vbExclamation
            Exit Sub
        End If
        End If
    
'---- Adds frame and controls

    '-- Sets variables
        With Me.MapIDsHandler
            sSerialNumber = .MakeTwoDigitsSerial(iFramesCount)
            sSourceFrameName = _
                .SetControlName(peFrameC, peDChoice, peAllLevels, peSeries, peNone, peContainerObjType, sSerialNumber)
            sSerialNumber = .MakeTwoDigitsSerial(iFramesCount + 1)
            sTargetFrameName = _
                .SetControlName(peFrameC, peDChoice, peAllLevels, peSeries, peNone, peContainerObjType, sSerialNumber)
        End With

    '-- Adds a new frame
        Set oNewFrame = Me.ParentMxUForm.UserForm.Add("Forms.Frame.1", sTargetFrameName)
        With oNewFrame
            .top = oCtrls(sSourceFrameName).top + oCtrls(sSourceFrameName).Height + iSTANDARDOFFSET
            .Left = oCtrls(sSourceFrameName).Left
            .Height = oCtrls(sSourceFrameName).Height
            .Width = oCtrls(sSourceFrameName).Width
            .Visible = oCtrls(sSourceFrameName).Visible
            .Enabled = oCtrls(sSourceFrameName).Enabled
            .Caption = GetText("UFM_UFDCHOIC_CTL_CPTN_DATASERIES") & sSerialNumber
        End With
        'Registers frame in Me.ParentMxUForm.UserFormMxControls as mxUfCtrlEventsDispatcher
        Me.ParentMxUForm.RegisterControlAsMxControl Me.ParentMxUForm.UserFormMxControls, oNewFrame
        
    '-- Extends userform
        Me.ParentMxUForm.UserForm.Height = Me.ParentMxUForm.UserForm.Height + oNewFrame.Height + iSTANDARDOFFSET
    
    '-- Moves down command button
        Set oCtrl = Me.ParentMxUForm.UserForm.Controls( _
            Me.MapIDsHandler.SetControlNameWithGenericLevelAndSuffix(peCmdBtn, peDrwDShp))
        oCtrl.top = oCtrl.top + oNewFrame.Height + iSTANDARDOFFSET
    
    '-- Copies controls
        Me.ParentMxUForm.CopyControls oCtrls, oCtrls(sSourceFrameName), oNewFrame, Me.MapIDsHandler.SetSuffix(peSeries, peNone, peContainerObjType, sSerialNumber)

    '-- Sets the comboboxes container of the copy back to a one-combobox frame, scrolled to the top :
    '   CopyControls keeps one combobox only, but the copy inherits the scroll extent and position of a source
    '   that may hold several. The extent removed is exactly what Me>ObjtCnt adds per combobox
        With Me.MapIDsHandler
        Set oSourceBox = oCtrls(.SetControlName(peFrameC, peCmbBxes, peAllLevels, peSeries, peNone, peContainerObjType, _
                                                .GetIDSerialNumber(sSourceFrameName)))
        Set oNewBox = oCtrls(.SetControlName(peFrameC, peCmbBxes, peAllLevels, peSeries, peNone, peContainerObjType, _
                                             .GetIDSerialNumber(oNewFrame.Name)))
        End With
        For Each oCtrl In oSourceBox.Controls
            If TypeName(oCtrl) = "ComboBox" Then
                lSourceCmbBoxCount = lSourceCmbBoxCount + 1
                dblCmbBoxHeight = oCtrl.Height
            End If
        Next oCtrl
        If lSourceCmbBoxCount > 1 Then _
            oNewBox.ScrollHeight = oSourceBox.ScrollHeight _
                                   - (lSourceCmbBoxCount - 1) * (dblCmbBoxHeight + ciCTL_UFDCHOIC_CMBBOX_VSPACING)
        oNewBox.ScrollTop = 0
        Me.ParentMxUForm.EventsEnabled = False
        With Me.MapIDsHandler
        sSuffix = .SetSuffix(peSeries, peNone, peContainerObjType, .GetIDSerialNumber(oNewFrame.Name))
        Set oCtrl = SetControl(peChkBox, peDatActv, .SetIDLevelID(peAllLevels) & sSuffix)
        oCtrl.Value = False
        End With
        Me.ParentMxUForm.EventsEnabled = True
    
    
    '-- Resets objects count spinbutton if necessary
        Me.ParentMxUForm.EventsEnabled = False
        With Me.MapIDsHandler
        sSuffix = .SetSuffix(peSeries, peNone, peContainerObjType, .GetIDSerialNumber(oNewFrame.Name))
        Set oCtrl = SetControl(peCSpBtn, peObjtCnt, .SetIDLevelID(peAllLevels) & sSuffix)
        oCtrl.Value = 1
        End With
        Me.ParentMxUForm.EventsEnabled = True
        
    '-- Increments counter if necessary (when reloading previous UForm)
        If Me.ParentMxUForm.DataCounter = 0 Then
            For Each oCtrl In Me.ParentMxUForm.UserForm.Controls
                If TypeName(oCtrl) = "ComboBox" _
                  And Me.MapIDsHandler.GetMapObjectType(oCtrl.Name) = peDataObjType Then
                    Me.ParentMxUForm.DataCounter = Me.ParentMxUForm.DataCounter + 1
                End If
            Next
        End If
        
    '-- Renames new DataChoice comboboxes ad labels according to count of datachoice comboboxes previously included in userform
        RenameUfComboBoxesAndLabels
        
    '-- Disables all controls in new frame except Activate Data CheckBox
        For Each oCtrl In oNewFrame.Controls
            If Not Me.MapIDsHandler.HasControlPrefix(oCtrl.Name, peChkBox, peDatActv) Then oCtrl.Enabled = False
        Next
        
    '-- Activates new DataActivate checkbox
        SetControl(peChkBox, peDatActv, Me.MapIDsHandler.SetIDLevelID(peAllLevels) & _
           Me.MapIDsHandler.SetSuffix(peSeries, peNone, peContainerObjType, _
                                    Me.MapIDsHandler.GetIDSerialNumber(oNewFrame.Name))).Value = True
            
    Else
    
'---- Deletes last frame
    
    '-- Deletes frame from UForm controls collection and deletes frame and all inside controls from mxParentUform controls collection
        Dim dblFrameHeight As Double
        Dim oSpnBtn As SpinButton
        Dim iObjMaxCnt As Integer
        With Me.MapIDsHandler
            sSerialNumber = .MakeTwoDigitsSerial(iFramesCount)
            sSourceFrameName = .SetControlName(peFrameC, peDChoice, peAllLevels, peSeries, peNone, peContainerObjType, sSerialNumber)
            dblFrameHeight = oCtrls(sSourceFrameName).Height
            'Deletes comboboxes using spinbutton ObjctCnt subroutine till only there is only one combobox left
            Set oSpnBtn = oCtrls(.SetControlName(peCSpBtn, peObjtCnt, peAllLevels, peSeries, peNone, peContainerObjType, sSerialNumber))
            iObjMaxCnt = oSpnBtn.Value
            For i = 1 To iObjMaxCnt - 1
                oSpnBtn.Value = oSpnBtn.Value - 1
            Next
            'Deletes other controls from UserFormMxControls, and decrements DataCounter after deleting the last combobox
            For Each oCtrl In oCtrls(sSourceFrameName).Controls
                Me.ParentMxUForm.UserFormMxControls.Remove oCtrl.Name
            Next
            Me.ParentMxUForm.DataCounter = Me.ParentMxUForm.DataCounter - 1
            'Deletes frame and all controls in it from userform, and deletes frame from UserFormMxControls
            oCtrls.Remove sSourceFrameName
            Me.ParentMxUForm.UserFormMxControls.Remove sSourceFrameName
        End With
    
    '-- Renames new DataChoice comboboxes ad labels according to count of datachoice comboboxes previously included in userform
        RenameUfComboBoxesAndLabels
            
    '-- Reduces userform height
        Me.ParentMxUForm.UserForm.Height = Me.ParentMxUForm.UserForm.Height - dblFrameHeight - iSTANDARDOFFSET
    
    '-- Moves up command button
        Set oCtrl = Me.ParentMxUForm.UserForm.Controls( _
                        Me.MapIDsHandler.SetControlNameWithGenericLevelAndSuffix(peCmdBtn, peDrwDShp))
        oCtrl.top = oCtrl.top - dblFrameHeight - iSTANDARDOFFSET


    End If

'---- Counter labels written from what they count : a frame added or removed
    Me.ParentMxUForm.UserForm.RefreshCounters

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHDataChoice.SersCnt", Err.Description, Erl

End Sub

'----------------------------------------------------------
' Helpers
'----------------------------------------------------------

'----------------------------------------------------------
' UfDataChoice Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Clears every combobox except the data-source-sheet comboboxes.
'-- Prerequisites : none
'-- Invoked       : Me>DSrcSht
'-- Args          : none
'----------------------------------------------------------
Private Sub ResetDShpTypesCmbBoxes()

    On Error GoTo ErrH:
    
Dim oCtrl    As MSForms.control

'---- Voids Comboboxes
    For Each oCtrl In Me.ParentMxUForm.UserForm.Controls
        If TypeName(oCtrl) = "ComboBox" And Not Me.MapIDsHandler.HasControlPrefix(oCtrl.Name, peCmbBox, peDSrcSht) Then oCtrl.Clear
    Next
    
    Exit Sub
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHDataChoice.ResetDShpTypesCmbBoxes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Judges a data sheet the user has just chosen, and says so : refused when it holds
'                   no key of this map or no value at all ; accepted with a warning that names them
'                   when some of its data columns are empty
'-- Prerequisites : none
'-- Invoked       : Me>DSrcSht
'-- Args          : sSheetName - the visible name of the chosen sheet
'-- Returns       : True when the sheet may be adopted
'-- N.B           : the judgement itself is mxMapDataSheet>DataSheetFillState ; this only turns its
'                   verdict into a message
'----------------------------------------------------------
Private Function IsDataSheetAccepted(ByVal sSheetName As String) As Boolean

    On Error GoTo ErrH:

Dim cEmptyHeaders   As Collection
Dim vHeader         As Variant
Dim sHeaders        As String

    Select Case Me.ParentMap.MapDataSheet.DataSheetFillState(sSheetName, cEmptyHeaders)

    Case peFCT_DTASHT_FLSTATE_FILLED
        IsDataSheetAccepted = True

    Case peFCT_DTASHT_FLSTATE_SOMEEMPTY
        For Each vHeader In cEmptyHeaders
            sHeaders = sHeaders & IIf(Len(sHeaders) > 0, ", ", vbNullString) & vHeader
        Next vHeader
        MsgBox ThisWorkbook.Maps.MapsLocalizer.GetTextWith( _
            "UFM_UFDCHOIC_MSG_TEXT_EMPTYCOLUMNSINSELECTEDSHEET", sHeaders), vbExclamation
        IsDataSheetAccepted = True

    Case peFCT_DTASHT_FLSTATE_ALLEMPTY
        MsgBox GetText("UFM_UFDCHOIC_MSG_TEXT_NOVALUEINSELECTEDSHEET"), vbInformation

    Case peFCT_DTASHT_FLSTATE_NOKEYMATCH
        MsgBox GetText("UFM_UFDCHOIC_MSG_TEXT_NODATAINSELECTEDSHEET"), vbInformation

    Case Else
        Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxUfCtrlEventsHDataChoice.IsDataSheetAccepted", _
            "Unexpected data sheet fill state."

    End Select

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHDataChoice.IsDataSheetAccepted", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : True when a series frame has its data-shape type on the map : the series has
'                   been drawn, and is drawn now
'-- Prerequisites : none
'-- Invoked       : Me>DatActv
'-- Args          : sDShpTypeTokenID - the data-shape type token of the series frame (Cnn), with or
'                   without its level ID
'-- Returns       : True when Me>ParentMap>DataShapeTypes holds the type of that frame
'-- N.B           : frame Cnn draws the type of serial nn + 1 (T00 being the sectors labels) - the rule
'                   of mxDataShapeTypes>InitDTypesAndDTypeTokens. The type is matched on its serial,
'                   never on its chart type : the chart-type combo may have changed since the drawing
'-- N.B           : DataShapeTypes is rebuilt only when the form closes : while the form is open it is
'                   the map as drawn, which is exactly what "already drawn" means
'----------------------------------------------------------
Private Function IsSeriesDrawn(ByVal sDShpTypeTokenID As String) As Boolean

    On Error GoTo ErrH:

Dim mxDShpType      As mxDataShapeType
Dim lTypeSerial     As Long

    lTypeSerial = Val(Me.MapIDsHandler.GetIDSerialNumber(sDShpTypeTokenID)) + 1
    For Each mxDShpType In Me.ParentMap.DataShapeTypes
        If Val(Me.MapIDsHandler.GetIDSerialNumber(mxDShpType.InstanceUID)) = lTypeSerial Then
            IsSeriesDrawn = True
            Exit Function
        End If
    Next mxDShpType

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHDataChoice.IsSeriesDrawn", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : True when one series frame at least is not ticked - the condition under which
'                   adding a series is refused ("use the existing series first")
'-- Prerequisites : none
'-- Invoked       : Me>SersCnt
'-- Args          : none
'-- Returns       : True as soon as the DatActv checkbox of a series frame is unticked
'-- N.B           : the sectors colors frame is left out : it is not a series
'----------------------------------------------------------
Private Function HasInactiveSeriesFrame() As Boolean

    On Error GoTo ErrH:

Dim oCtrl       As MSForms.control
Dim sSerial     As String

    With Me.MapIDsHandler
    For Each oCtrl In Me.ParentMxUForm.UserForm.Controls
        If .HasControlPrefix(oCtrl.Name, peFrameC, peDChoice) _
           And Not .HasIDSuffix(oCtrl.Name, .SetSectorsColorsFrameSerialID) Then
            sSerial = .GetIDSerialNumber(oCtrl.Name)
            If Not Me.ParentMxUForm.UserForm.Controls(.SetControlName( _
                       peChkBox, peDatActv, peAllLevels, peSeries, peNone, peContainerObjType, sSerial)).Value Then
                HasInactiveSeriesFrame = True
                Exit Function
            End If
        End If
    Next oCtrl
    End With

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHDataChoice.HasInactiveSeriesFrame", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Puts the data-source combo back on the sheet the map uses, without the change
'                   re-entering Me>DSrcSht
'-- Prerequisites : Me>ParentMxUForm>PreviousValue holds the codename of the map's data sheet
'-- Invoked       : Me>DSrcSht (a refused sheet, and the "No" of the confirmation)
'-- Args          : oArgCtrl - the data-source combobox
'----------------------------------------------------------
Private Sub RestorePreviousDataSource(ByRef oArgCtrl As MSForms.control)

    On Error GoTo ErrH:

    Me.ParentMxUForm.EventsEnabled = False 'avoids loop
    oArgCtrl = ThisWorkbook.Maps.MapsSheets.GetSheetNameFromCodeName( _
        ActiveWorkbook, Me.ParentMxUForm.PreviousValue)
    Me.ParentMxUForm.EventsEnabled = True

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHDataChoice.RestorePreviousDataSource", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Renumbers the DataChoice comboboxes and their labels from top
'                   to bottom and re-registers each renamed control as a dispatcher.
'-- Prerequisites : none
'-- Invoked       : Me>SersCnt
'-- Args          : none
'----------------------------------------------------------
Private Sub RenameUfComboBoxesAndLabels()

    On Error GoTo ErrH:

Dim oCtls           As Controls
Dim oCtrl           As control
Dim gpcCmbBoxSLst   As gpcSortableList, gpcLabelCSLst As gpcSortableList
Dim sStem           As String, sTargetName As String
Dim sglCtlTop       As Single
Dim i               As Long


'---- Sets variables
    Set gpcCmbBoxSLst = New gpcSortableList
    Set gpcLabelCSLst = New gpcSortableList
    Set oCtls = Me.ParentMxUForm.UserForm.Controls

'---- Stores ComboBoxes or Labels IDs in a dedicated list sorted from min top to max top
    For Each oCtrl In oCtls
        With oCtrl
            If Me.MapIDsHandler.HasControlPrefix(oCtrl.Name, peCmbBox, peDChoice) _
              And Not Me.MapIDsHandler.HasIDSuffix(.Name, Me.MapIDsHandler.MakeTwoDigitsSerial(Me.MapIDsHandler.SetFirstDataSerialNumber)) Then
                sglCtlTop = .top + .Parent.top + .Parent.Parent.top
                .Name = .Name & "x"
                gpcCmbBoxSLst.Add sglCtlTop, .Name
            ElseIf Me.MapIDsHandler.HasControlPrefix(oCtrl.Name, peLabelC, peObjSerl) _
              And Not Me.MapIDsHandler.HasIDSuffix(.Name, Me.MapIDsHandler.MakeTwoDigitsSerial(Me.MapIDsHandler.SetFirstDataSerialNumber)) Then
                sglCtlTop = .top + .Parent.top + .Parent.Parent.top
                .Name = .Name & "x"
                gpcLabelCSLst.Add sglCtlTop, .Name
            End If
        End With
    Next

'---- Renames ComboBoxes and registers renamed control as mxUfCtrlEventsDispatcher
    For i = 1 To gpcCmbBoxSLst.Count
        Set oCtrl = oCtls(gpcCmbBoxSLst.GetByIndex(i))
        With Me.MapIDsHandler
        sStem = .GetIDWithoutSerialID(Left(oCtrl.Name, Len(oCtrl.Name) - 1)) 'N.B:string
        sTargetName = .GetIDWithoutSerialID(sStem) & .SetMapObjectType(peDataObjType) _
                        & .MakeTwoDigitsSerial(i + Me.MapIDsHandler.SetFirstDataSerialNumber) 'N.B:string
        End With
        With Me.ParentMxUForm
    '-- The control is renamed, not destroyed : its old dispatcher would survive outside the collection, still
    '   hooked on a live control and holding ParentMap. Two deregistrations are required : the control's own
    '   dispatcher, found by identity since it is registered under a previous name, and whatever dispatcher
    '   holds the target key, on which RegisterControlAsMxControl would do nothing
        DeregisterControl oCtrl
        DeregisterControlByKey sTargetName
        oCtrl.Name = sTargetName
        .RegisterControlAsMxControl .UserFormMxControls, oCtrl
        End With
    Next

    '---- Renames Labels and registers renamed control as mxUfCtrlEventsDispatcher
    For i = 1 To gpcLabelCSLst.Count
        Set oCtrl = oCtls(gpcLabelCSLst.GetByIndex(i))
        With Me.MapIDsHandler
        sStem = .GetIDWithoutSerialID(Left(oCtrl.Name, Len(oCtrl.Name) - 1)) 'N.B:string
        sTargetName = Left(sStem, Len(sStem) - 2) & .SetMapObjectType(peDataObjType) _
                        & .MakeTwoDigitsSerial(i + Me.MapIDsHandler.SetFirstDataSerialNumber) 'N.B:string
        End With
        With Me.ParentMxUForm
        DeregisterControl oCtrl
        DeregisterControlByKey sTargetName
        oCtrl.Name = sTargetName
        .RegisterControlAsMxControl .UserFormMxControls, oCtrl
        End With
    Next

    Exit Sub
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHDataChoice.RenameUfComboBoxesAndLabels", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Builds the control-name prefix for a control type and optional function
'-- Prerequisites : ParentMxUForm.MapIDsHandler available
'-- Invoked       : Me>ObjtCnt, >SetControl
'-- Args          : eCtlType   - the control type
'                   eFunctions - optional control function
'-- Returns       : the control-name prefix (String)
'----------------------------------------------------------
Private Function SetControlPrefix(ByVal eCtlType As peCTL_ALLUFS_CTLTYPES, Optional ByVal eFunctions As peCTL_ALLUFS_CTLFCTNS) As String

    On Error GoTo ErrH:
    
    SetControlPrefix = Me.ParentMxUForm.MapIDsHandler.SetControlPrefix(eCtlType, eFunctions)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHDataChoice.SetControlPrefix", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Returns the userform control identified by a type, function andlevel/ID suffix
'-- Prerequisites : the control exists on the userform
'-- Invoked       : Me>DatActv, >ObjtCnt, >SersCnt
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
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHDataChoice.SetControl", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Releases and deregisters the dispatcher of a control about to be destroyed
'-- Prerequisites : the control still exists on the form
'-- Invoked       : Me>ObjtCnt, >RenameUfDChoiceCmbBoxesAndLbls
'-- Args          : oControl - the control being removed from the form
'-- N.B           : searched by identity, not by name : a dispatcher is registered under the name its
'                   control bore at that time, and RenameUfDChoiceCmbBoxesAndLbls renames controls
'                   afterwards. The sinks are unhooked while the control is still alive, hence the call
'                   before oCtrls.Remove
'----------------------------------------------------------
Private Sub DeregisterControl(ByVal oControl As MSForms.control)

    On Error GoTo ErrH:

Dim mxCtrl  As mxUfCtrlEventsDispatcher
Dim lIndex  As Long, lFound As Long

    lFound = 0
    lIndex = 0
    For Each mxCtrl In Me.ParentMxUForm.UserFormMxControls
        lIndex = lIndex + 1
        If mxCtrl.CurrentControl Is oControl Then lFound = lIndex: Exit For
    Next

    If lFound = 0 Then
        Exit Sub
    End If

    Me.ParentMxUForm.UserFormMxControls(lFound).ReleaseControls
    Me.ParentMxUForm.UserFormMxControls.Remove lFound

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHDataChoice.DeregisterControl", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Releases and deregisters whatever dispatcher is registered under a key,
'                   whether or not its control is the one being processed
'-- Prerequisites : none - an absent key is a normal case
'-- Invoked       : Me>RenameUfDChoiceCmbBoxesAndLbls
'-- Args          : sKey - the registration key to free
'-- N.B           : companion of DeregisterControl, which searches by identity. This one frees
'                   the key : registration keys are the names controls bore at registration
'                   time, so a renumbering makes a control claim a key that still belongs to
'                   another one. The victim stays alive and gets a fresh dispatcher on its own
'                   turn in the loop
'----------------------------------------------------------
Private Sub DeregisterControlByKey(ByVal sKey As String)

    On Error GoTo ErrH:

Dim mxCtrl  As mxUfCtrlEventsDispatcher

    On Error Resume Next
    Set mxCtrl = Me.ParentMxUForm.UserFormMxControls(sKey)
    On Error GoTo ErrH:

    If mxCtrl Is Nothing Then Exit Sub

    mxCtrl.ReleaseControls
    Me.ParentMxUForm.UserFormMxControls.Remove sKey

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHDataChoice.DeregisterControlByKey", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Wrapper for ThisWorkbook.Maps.MapsLocalizer.GetText function
'-- Prerequisites : None
'-- Invoked       : Me>DatActv, >DSrcSht, >IsDataSheetAccepted, >ObjtCnt, >SersCnt
'-- Args          : text ID
'-- Returns       : localized text
'----------------------------------------------------------
Private Function GetText(ByVal sText As String) As String
    
    On Error GoTo ErrH:
    
    GetText = ThisWorkbook.Maps.MapsLocalizer.GetText(sText)
   
    Exit Function
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUfCtrlEventsHDataChoice.GetText", Err.Description, Erl
   
End Function


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
    #If mxDEBUG Then
    plCtrlHandlerInstances = plCtrlHandlerInstances + 1
    #End If
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plCtrlHandlerInstances = plCtrlHandlerInstances - 1
    #End If
End Sub
