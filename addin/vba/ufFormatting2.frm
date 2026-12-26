VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ufFormatting2 
   Caption         =   "Mise en forme"
   ClientHeight    =   5370
   ClientLeft      =   50
   ClientTop       =   380
   ClientWidth     =   9680.001
   OleObjectBlob   =   "ufFormatting2.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "ufFormatting2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False






'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.0
' Licensed under the MapeXlsm License 1.0
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Class name    : ufFormatting2
' Purpose       : UI for handling map formatting
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Public Enum peOBJ_UFFRMT_PGETYPES
'--------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' MxControls                            Collection                          Read Only   : collection of uf controls as mxControls
' UfI18nID                              peI18N_CONTAINER_NAMES              Read Only   : uf as peI18N_CONTAINER_NAME
'--------------------------------------

'--------------------------------------
' Events (UserForm)
'--------------------------------------
' Private UserForm_Initialize         ()                                                : uf initialization : creates the mxControls collection, registers the active uf
' Private UserForm_Activate           ()                                                : uf activation : localizes, builds pages, initializes controls, loads saved state
' Private UserForm_QueryClose         (Cancel As Integer, CloseMode As Integer)         : uf closing : saves controls + shape-attributes tables, regroups the map
' Private UserForm_Terminate          ()                                                : uf termination : removes the mxUForm companion, restores the ribbon
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Private DataTypesPagesVisibility    ()                                                : sets the top-level multipage pages per the map's DataShapeTypes
' Private LevelPagesVisibility        ()                                                : sets the level pages' visibility per DataShapeType
' Private GroupCalcPagesVisibility    ()                                                : hides the group calculation pages of a map without groups
' Private MapComplexityPageVisibility ()                                                : shows / hides the complexity page
' Private GeocodingButtonVisibility   ()                                                : enables / fills the geocoding controls
' Private SyncLegendZoneControls      ()                                                : sets the legend zone buttons (Map tab) to the model
' Private InitGroupCalcComboBoxes     ()                                                : fills the three lists of the group-calculation frames
' Private SetGroupCalcListShape       (ByVal oCombo As Object)                          : empties a group-calculation list, label + hidden key
' Private InitSectorsOrderListBoxes   ()                                                : fills the sectors order listbox
' Private InitOrderListBoxes          (ByRef oCurrentMultipage As MultiPage)            : fills the order listbox of a multipage's active page
' Private InitCLabelsCaptions         ()                                                : sets CLabel captions from their paired spin buttons
' Public  CalibrateLegendOrderSpins   (Optional bIfCountChanged As Boolean)             : sets the legend order spins to 1..legends count
'--------------------------------------

Option Explicit

'----- Class property variables
Private cpMxControls As Collection ' collection of uf controls as mxControls

'---- Class variables
Private cbHasFormBeenActivated          As Boolean
Private cbMapGroupedOnOpening           As Boolean
Private clCalibratedLegendsCount        As Long         'the legends count the order spins were last set to (Me>CalibrateLegendOrderSpins)

'----- Public enumerations
Public Enum peOBJ_UFFRMT_PGETYPES
    peOBJ_UFFRMT_PGETYPE_OBJTEMPLATE = 0
    peOBJ_UFFRMT_PGETYPE_LVLTEMPLATE = 6
    peOBJ_UFFRMT_PGETYPE_LVLSTMPLATE = 7
End Enum


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get MxControls() As Collection
    Set MxControls = cpMxControls
End Property

Public Property Get UfI18nID() As peI18N_CONTAINER_NAMES
    UfI18nID = peI18N_CONTAINER_NAME_UFFORMATTING
End Property


'----------------------------------------------------------
' Events (UserForm)
'----------------------------------------------------------

Private Sub UserForm_Initialize()

    On Error GoTo ErrH:
    
'---- Initializes cpMxControls
    Set cpMxControls = New Collection
    
'---- Initializes Map>UForms.ActiveUForm
    Set ThisWorkbook.Maps.ActiveMap.UForms.ActiveUForm = Me
    
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Initialize", Err.Description, Erl

End Sub

Private Sub UserForm_Activate()

    On Error GoTo ErrH:

Dim oTopLvlMltpg    As MSForms.MultiPage
Dim i               As Long
    
    With ThisWorkbook.Maps.ActiveMap
    Set oTopLvlMltpg = Me.Controls(.MapIDsHandler.SetControlName( _
                            peCMltpg, peAllShps, peAllLevels, peTopLevel, peNone, _
                            peNoneObjType, .MapIDsHandler.SetDataShapeTypeTokenSerialIDAll)) 'CMltpg_AllShps_A_toplvl_AAA
   

'---- Skips procedure if userform is activated after ufShapesVisibility is unloaded
    If cbHasFormBeenActivated Then
        Set .UForms.ActiveUForm = Me
        Exit Sub
    End If

'---- Updates layers
    .Layers.ReAnchorLayers

'---- Localizes form
    ThisWorkbook.Maps.MapsLocalizer.LocalizeForm Me

'---- Ungroups the map : formatting a grouped map deforms its shapes. It is not regrouped at
'     closing - grouping is an explicit user act - and QueryClose says so once
    If .Grouped Then
        cbMapGroupedOnOpening = True
        .MapFormatter.UnGroupShapes
    End If
    
    With .UForms(Me.Name)

'---- Initializes Map>UForms(Me) properties
    .EventsEnabled = False
    Set .UserFormMxControls = Me.MxControls

'---- Sets DataTypes multipage (=top level multipage) pages visibility according to DataShapeTypes on map
    DataTypesPagesVisibility

'---- Initializes specific _sector DataShapeType controls
    MapComplexityPageVisibility
    GeocodingButtonVisibility
    InitSectorsOrderListBoxes

'---- Initializes other DataShapeTypes controls
    LevelPagesVisibility
    GroupCalcPagesVisibility
    InitGroupCalcComboBoxes
    InitCLabelsCaptions

'---- Handles controls properties
    If ThisWorkbook.Maps.ActiveMap.MapBackupSheet.UfFormattingSaved <= 0 Then
        
        .RegisterControlsAsMxControl Me.MxControls
        .PreviousMultipageName = oTopLvlMltpg.Name
        .PreviousPageName = oTopLvlMltpg.SelectedItem.Name
        .PopulateControlsTable

    Else

        .LoadingInProgress = True
        Set .ControlsTable = ThisWorkbook.Maps.ActiveMap.MapBackupSheet.LoadUfControlsTableUfFrmtng
        .PreviousMultipageName = oTopLvlMltpg.Name
        .PreviousPageName = oTopLvlMltpg.SelectedItem.Name
        oTopLvlMltpg.Value = .ReloadControlValue(oTopLvlMltpg.Name)
        .RegisterControlsAsMxControl Me.MxControls
        For i = 0 To oTopLvlMltpg.Pages.Count - 1
            If oTopLvlMltpg.Pages(i).Visible Then
                If oTopLvlMltpg.Pages(i).Name = oTopLvlMltpg.SelectedItem.Name Then
                    .ReloadPageControlsProperties oTopLvlMltpg.Pages(i)
                Else
                    .MarkPageReloadPending oTopLvlMltpg.Pages(i).Name
                End If
            End If
        Next i
        .LoadingInProgress = False

    End If

'---- The legend zone (Map tab) follows the model, never the controls table (Me>SyncLegendZoneControls)
    SyncLegendZoneControls

'---- The legend order spins span 1..legends count (Me>CalibrateLegendOrderSpins)
    CalibrateLegendOrderSpins

'---- Sets controls events
    .EventsEnabled = True

    End With '.Uforms(Me.Name)

    End With 'ThisWorkbook.Maps.ActiveMap

'--- Sets cbHasFormBeenActivated flag
    cbHasFormBeenActivated = True

'--- Disables ribbon controls
    mmodCustomRibbon.SetControlsEnabled False
    mmodCustomRibbon.DisplayMapeXlsmTab

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Activate", Err.Description, Erl

End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)

    On Error GoTo ErrH:

    With ThisWorkbook.Maps.ActiveMap

    Dim t As Single, sPerf As String

'---- Saves UForm controls values on sheet
    '-- lazy : pays any still-deferred reload before reading control values back
    .UForms(Me.Name).ReloadAllPendingPages Me.Controls(.MapIDsHandler.SetControlName( _
        peCMltpg, peAllShps, peAllLevels, peTopLevel, peNone, _
        peNoneObjType, .MapIDsHandler.SetDataShapeTypeTokenSerialIDAll))
    .UForms(Me.Name).PopulateControlsTable
    .MapBackupSheet.SaveUfControlsTableUfFrmtng .UForms(Me.Name).ControlsTable

'---- Saves table of MapShape objects attributes
    .MapShapes.SaveMapShapesAttributesTable

'---- The map ungrouped at opening stays ungrouped : the user is told once
    If cbMapGroupedOnOpening Then _
        MsgBox ThisWorkbook.Maps.MapsLocalizer.GetText("MBX_USRWARNG_MSG_TEXT_MAPLEFTUNGROUPED"), _
               vbInformation, ThisWorkbook.Maps.MapsLocalizer.GetText("MBX_USRWARNG_MSG_TITL_MAPGROUPING")
    End With '.ActiveMap

    GoTo ExitSub:

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_QueryClose", Err.Description, Erl

ExitSub:
'---- Unhooks the control event sinks while the controls are still alive : QueryClose is the last VBA event before Unload destroys them.
'     Releases nothing - the wrapper's teardown is deferred by mxUForms>Remove to a clean stack.
'     Without this call the flag stays False and DrainUFormsToRelease is a silent no-op
    If Cancel = 0 Then
        On Error Resume Next
        t = Timer
        ThisWorkbook.Maps.ActiveMap.UForms(Me.Name).ReleaseControls
        On Error GoTo 0
    End If

End Sub

Private Sub UserForm_Terminate()

    On Error GoTo ErrH:
        
    ThisWorkbook.Maps.ActiveMap.UForms.Remove Me.Name
    Set ThisWorkbook.Maps.ActiveMap.UForms.ActiveUForm = Nothing

'--- Enables ribbon controls
    mmodCustomRibbon.SetControlsEnabled True
    mmodCustomRibbon.DisplayMapeXlsmTab

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Terminate", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Sets the top-level multipage pages according to the DataShapeTypes on the map
'                   (duplicates template pages as needed).
'-- Prerequisites : an active map.
'-- Invoked       : Me>UserForm_Activate
'-- Args          : none
'----------------------------------------------------------
Private Sub DataTypesPagesVisibility()

    On Error GoTo ErrH:
    
Dim oTopLvlMltpg    As MSForms.MultiPage
Dim oPage           As MSForms.Page
Dim mxDShpType      As mxDataShapeType
Dim mxIDsHdler      As mxMapIDsHandler
Dim sPageName       As String, sLvlType As String

    Set mxIDsHdler = ThisWorkbook.Maps.ActiveMap.MapIDsHandler
    Set oTopLvlMltpg = Me.Controls(mxIDsHdler.SetControlName( _
                            peCMltpg, peAllShps, peAllLevels, peTopLevel, peNone, _
                            peNoneObjType, mxIDsHdler.SetDataShapeTypeTokenSerialIDAll)) 'CMltpg_AllShps_A_toplvl_AAA
   

    For Each mxDShpType In ThisWorkbook.Maps.ActiveMap.DataShapeTypes
        If Val(mxIDsHdler.GetIDSerialNumber(mxDShpType.InstanceUID)) > 0 Then
        sLvlType = mxIDsHdler.SetIDLevelID(peAllLevels) & mxDShpType.InstanceUID
        sPageName = mxIDsHdler.SetControlPrefix(peClPage, peAllShps) & sLvlType
        With oTopLvlMltpg.Pages
            .Add sPageName, mxDShpType.DType, .Count - 1 + 1
            With .Item(.Count - 1).Controls.Add( _
                            "Forms.Multipage.1", mxIDsHdler.SetControlPrefix(peCMltpg, peAllLvls) & sLvlType)                                     'CMltpg_AllLvls_A_cclCht_T01
            .Style = fmTabStyleTabs
            .TabOrientation = fmTabOrientationLeft
            .Enabled = True
            .Value = 1
            .TabFixedHeight = 0
            .TabFixedWidth = 70
            .Height = 246
            .Left = 4
            .top = 4
            .Width = 395
            While .Pages.Count > 0: .Pages.Remove 0: Wend
            End With
        End With
        End If
    Next

    Dim sTipTxt As String, sPgeCption As String
    For Each oPage In oTopLvlMltpg.Pages
        'Hides template pages
        If mxIDsHdler.HasIDSuffix(oPage.Name, mxIDsHdler.SetDataShapeTypeTokenSerialIDTemplate) Then
            oPage.Visible = False
        ElseIf mxIDsHdler.IsType(oPage.Name, peSector, peLabel) _
          And Not ThisWorkbook.Maps.ActiveMap.AreSectorLabelsDrawn Then
            oPage.Visible = False
        Else
            With mxIDsHdler
            oPage.Visible = True
            If .IsType(oPage.Name, peSector, peShape) Then
                oPage.Caption = ThisWorkbook.Maps.MapsLocalizer.GetText("PJT_DATATYPE_OBJ_LBEL_SECT")
            Else
                sTipTxt = .GetLabelFromSuffix(.GetDataShapeTypeFromID(oPage.Name))
                If Len(sTipTxt) > 0 Then   'real datatype page -> dynamic caption ; static page (e.g. "All objects") left to LocalizeForm
                    If Len(sTipTxt) > 12 Then sPgeCption = Left(sTipTxt, 12) & "..." Else sPgeCption = sTipTxt
                    oPage.Caption = sPgeCption
                    oPage.ControlTipText = sTipTxt
                End If
            End If
            End With
        End If
    Next

    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".DataTypesPagesVisibility", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets the DataShapeTypes multipage pages' Visible property, level by level,
'                   according to the map properties (default value is Visible = False).
'-- Prerequisites : an active map.
'-- Invoked       : Me>UserForm_Activate
'-- Args          : none
'----------------------------------------------------------
Private Sub LevelPagesVisibility()

    On Error GoTo ErrH:
    
Dim oCtrl               As MSForms.control, oMltpg As MSForms.MultiPage
Dim oPage               As MSForms.Page, oPage2 As MSForms.Page
Dim sCtrlLvl            As String
Dim sDShpTypeTokenID    As String
Dim sTargetMltpgName    As String, sPageName As String
Dim sTmplateMltpgName   As String
Dim iPagePstn           As Integer
Dim i                   As Long

    With ThisWorkbook.Maps.ActiveMap.MapIDsHandler

    For Each oPage In Me.CMltpg_AllShps_A_toplvl_AAA.Pages
        
        If oPage.Visible = True Then 'N.B: skips hidden template pages

'---- Handles user's choosed types pages
            If .GetMapObjectType(oPage.Name) = peTypeObjType Then
                
                sDShpTypeTokenID = .GetDataShapeTypeTokenID(oPage.Name)
            
            '-- Adds level pages
                sTargetMltpgName = .SetControlPrefix(peCMltpg, peAllLvls) & .SetIDLevelID(peAllLevels) & sDShpTypeTokenID
                Set oMltpg = oPage.Controls(sTargetMltpgName)
                
                'N.B: only the levels present in MapLevels get a page (partial drawing owns a
                '     subset of the source levels). Exists guard is mandatory : reading a
                '     missing key would create it in MapLevels (Dictionary auto-vivification).
                '     Page position is a separate counter : it does not equal the level.
                iPagePstn = 0
                For i = 0 To CInt(ThisWorkbook.Maps.ActiveMap.GetMinLevel)
                    If ThisWorkbook.Maps.ActiveMap.MapLevels.Exists(i & vbNullString) Then
                        sPageName = .SetControlPrefix(peClPage, peAllLvls) & i & sDShpTypeTokenID
                        If Not (.IsGroupLevel(.GetLvlFromID(sPageName)) And .IsType(sPageName, peSector, peColor) And ThisWorkbook.Maps.ActiveMap.GroupsCount < 2) Then
                        oMltpg.Pages.Add sPageName, ThisWorkbook.Maps.ActiveMap.MapLevels(i & vbNullString), iPagePstn
                        iPagePstn = iPagePstn + 1
                        End If
                    End If
                Next
                '- page for all levels controls
                sPageName = .SetControlPrefix(peClPage, peAllLvls) & .SetIDLevelID(peAllLevels) & sDShpTypeTokenID
                oMltpg.Pages.Add sPageName, ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFFORMTG_CTL_CPTN_ALLLEVELS"), iPagePstn
            
            '-- Copies controls from template page to new alllevels page
            '   N.B:other level pages are populated when activated
                sTmplateMltpgName = Replace(sTargetMltpgName, _
                                            .GetIDSerialID(sTargetMltpgName), _
                                            .SetDataShapeTypeTokenSerialIDTemplate)
                ThisWorkbook.Maps.ActiveMap.UForms(Me.Name).CopyControls _
                    Me.Controls, _
                    Me.Controls(sTmplateMltpgName).Pages(peOBJ_UFFRMT_PGETYPE_LVLSTMPLATE - peOBJ_UFFRMT_PGETYPE_LVLTEMPLATE), _
                    oMltpg.Pages(oMltpg.Pages.Count - 1), _
                    sDShpTypeTokenID, _
                    .SetIDLevelID(peAllLevels)
            
            '-- Displays alllevels page (necessary because x level pages are blank)
                oMltpg.Value = oMltpg.Pages.Count - 1

                InitOrderListBoxes oMltpg

            Else
 
 '---- Handles sectors page and sectors labels page
                sDShpTypeTokenID = .GetDataShapeTypeTokenID(oPage.Name)
                For Each oPage2 In oPage.Controls(.SetControlPrefix(peCMltpg, peAllLvls) & .SetIDLevelID(peAllLevels) & sDShpTypeTokenID).Pages
                    sCtrlLvl = .GetLvlFromID(oPage2.Name)
                    If ThisWorkbook.Maps.ActiveMap.MapLevels.Exists(sCtrlLvl) Then
                        If .IsGroupLevel(sCtrlLvl) Then
                            oPage2.Visible = IIf( _
                                  .IsType(oPage.Name, peSector, peShape) Or _
                                  .IsType(oPage.Name, peColorShape, peLabel), False, True)
                        End If
                        oPage2.Caption = ThisWorkbook.Maps.ActiveMap.MapLevels(sCtrlLvl)
                    ElseIf sCtrlLvl = .SetIDLevelID(peAllLevels) Then
                        oPage2.Visible = True
                        oPage2.Caption = ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFFORMTG_CTL_CPTN_ALLLEVELS")
                    Else
                        oPage2.Visible = False
                    End If
                Next
            
            End If
        
        End If
    
    Next
    
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".LevelPagesVisibility", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Hides the group calculation pages (ClPage_GrpStgs) when the map has no group :
'                   their lists would only show disabled
'-- Prerequisites : the all-levels pages hold their controls (Me>LevelPagesVisibility)
'-- Invoked       : Me>UserForm_Activate
'-- Args          : none
'-- N.B           : the pages live on the all-levels page of each type only
'----------------------------------------------------------
Private Sub GroupCalcPagesVisibility()

    On Error GoTo ErrH:

Dim oCtrl   As MSForms.control
Dim oPage   As MSForms.Page

    If ThisWorkbook.Maps.ActiveMap.AreGroupsDefined Then Exit Sub

    With ThisWorkbook.Maps.ActiveMap.MapIDsHandler
    For Each oCtrl In Me.Controls
        If TypeOf oCtrl Is MSForms.MultiPage Then
            If .HasControlPrefix(oCtrl.Name, peCMltpg, peActions) _
               And .GetLvlFromID(oCtrl.Name) = .SetIDLevelID(peAllLevels) Then
                For Each oPage In oCtrl.Pages
                    If .HasControlPrefix(oPage.Name, peClPage, peGrpStgs) Then oPage.Visible = False
                Next oPage
            End If
        End If
    Next oCtrl
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".GroupCalcPagesVisibility", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Handles the complexity frame controls (shows the page only if secondary
'                   sector shapes exist).
'-- Prerequisites : an active map.
'-- Invoked       : Me>UserForm_Activate
'-- Args          : none
'----------------------------------------------------------
Private Sub MapComplexityPageVisibility()

    On Error GoTo ErrH:
    
Dim mxSctShp        As mxSectorShape
Dim bHasSdrySctShp  As Boolean

    For Each mxSctShp In ThisWorkbook.Maps.ActiveMap.SectorShapes
        If mxSctShp.IsMain = False Then
            bHasSdrySctShp = True
            Exit For
        End If
    Next

    With ThisWorkbook.Maps.ActiveMap.MapIDsHandler
    Me.Controls(.SetControlNameWithGenericLevelAndSuffix(peCMltpg, peActions)).Pages( _
                .SetControlNameWithGenericLevelAndSuffix(peClPage, peComplxt)).Visible = bHasSdrySctShp
    End With
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".MapComplexityPageVisibility", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets the geocoding controls (page visibility, source-sheet combobox) according
'                   to whether geocoding is available for the map.
'-- Prerequisites : an active map.
'-- Invoked       : Me>UserForm_Activate
'-- Args          : none
'----------------------------------------------------------
Private Sub GeocodingButtonVisibility()

    On Error GoTo ErrH:
    
Dim oCtrl               As MSForms.control
Dim oSheet              As Worksheet
Dim mxActvMp            As mxMap
Dim mxGObjShps          As mxGeoCodedShapes
Dim sObjectsSheetName   As String
Dim bIsGCodingAvailable As Boolean
Dim n                   As Long

    bIsGCodingAvailable = IIf(ThisWorkbook.Maps.ActiveMap.IsGeocodingAvailable, True, False)
    Set mxActvMp = ThisWorkbook.Maps.ActiveMap
    
    With mxActvMp.MapIDsHandler
        Me.Controls(.SetControlNameWithGenericLevelAndSuffix(peCMltpg, peActions)).Pages( _
                    .SetControlNameWithGenericLevelAndSuffix(peClPage, peGeoCodg)).Visible = bIsGCodingAvailable
    End With

    If bIsGCodingAvailable Then
            
        Set mxGObjShps = mxActvMp.GeocodedShapes
    
        If mxGObjShps.Count <> 0 Then 'N.B: if true means that geocoded objects are drawn on map
                
            On Error Resume Next
            sObjectsSheetName = ThisWorkbook.Maps.MapsSheets.GetSheetNameFromCodeName(ActiveWorkbook, mxGObjShps.ObjectsCoordinatesSheetCodeName)
            If sObjectsSheetName = vbNullString Then
                MsgBox ThisWorkbook.Maps.MapsLocalizer.GetText("MBX_USRWARNG_MSG_TEXT_PREVIOUSSHEETNOTFOUND")
            End If
            Err.Clear
            On Error GoTo ErrH:
        
        End If
        
        Set oCtrl = Me.Controls(mxActvMp.MapIDsHandler.SetControlName( _
                peCmbBox, peGObjSrc, peGeocodedShapesLevel, peGeocodedObject, peShape, peNoneObjType, mxActvMp.MapIDsHandler.SetDataShapeTypeTokenSerialIDAll))
        For Each oSheet In ThisWorkbook.Maps.MapsSheets.SheetsOfType(peOBJ_MTYPES_SHTTYPE_STANDARDXL, ActiveWorkbook)
            With oCtrl
                .AddItem oSheet.Name
                .List(n, peCTL_CLSTBX_COLINDX_UFFRMT_GSHPSRCSHEET) = oSheet.CodeName
                n = n + 1
            End With
        Next
        
        If Not sObjectsSheetName = vbNullString Then
            'N.B. : ThisWorkbook.Maps.ActiveMap.UForms(Me.Name).EventsEnabled already equals False
            oCtrl.Value = mxGObjShps.GetObjectsCoordinatesSheetName
        End If
        
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".GeocodingButtonVisibility", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets the legend zone option buttons of the Map tab to the position the map holds
'-- Prerequisites : an active map
'-- Invoked       : Me>UserForm_Activate ; mxUfCtrlEventsHFormatting2>AllShps_Change
'-- Args          : none
'-- N.B           : the buttons follow the model, never the controls table : the ribbon moves the zone
'                   too, while the form is closed, and a reload would bring a stale position back.
'                   Public : the events handler calls it through mxUForm>UserForm, after a reload
'----------------------------------------------------------
Public Sub SyncLegendZoneControls()

    On Error GoTo ErrH:

Dim oCtrl           As MSForms.control
Dim bEventsEnabled  As Boolean

    With ThisWorkbook.Maps.ActiveMap
    bEventsEnabled = .UForms(Me.Name).EventsEnabled
    .UForms(Me.Name).EventsEnabled = False
    For Each oCtrl In Me.Controls(.MapIDsHandler.SetControlNameWithGenericLevelAndSuffix(peFrameC, peLgdZone)).Controls
        oCtrl.Value = (CLng(.MapIDsHandler.GetControlFunctionSerialNumber(oCtrl.Name)) = .MapLayout.LegendZonePosition)
    Next
    .UForms(Me.Name).EventsEnabled = bEventsEnabled
    End With

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    ThisWorkbook.Maps.ActiveMap.UForms(Me.Name).EventsEnabled = bEventsEnabled
    fmodErrors_RaiseError lErrN, sErrSrc, Me.Name & ".SyncLegendZoneControls", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Fills the three lists of every group-calculation frame : the calc modes, the levels the
'                   groups can aggregate, and the data that can weigh a weighted average
'-- Prerequisites : an active map
'-- Invoked       : Me>UserForm_Activate
'-- Args          : none
'-- N.B           : each list shows its label in column 0 and holds its key in column 1 - the mode, the
'                   level, the weight token (mxUfCtrlEventsHFormatting2>GrpCalc reads the keys)
'-- N.B           : a weight is a data column : one row per column a calc token reads, the columns of the
'                   list's own type excluded (a data weighed by itself means nothing). The row's key is the
'                   token mxDataShapeTypes>CalcTokenReadingColumn names for that column
'-- N.B           : the selections, and whether the weight list is enabled, follow the map's settings
'                   (mxUfCtrlEventsHFormatting2>SyncGroupCalcCombos)
'----------------------------------------------------------
Private Sub InitGroupCalcComboBoxes()

    On Error GoTo ErrH:

Dim ocB         As MSForms.control
Dim mxDShpType  As mxDataShapeType
Dim mxTkn       As mxDataShapeTypeToken
Dim dctOwn      As gpcDictionary                'columns the list's own type reads
Dim dctListed   As gpcDictionary                'columns already offered
Dim vLvl        As Variant
Dim avModes     As Variant
Dim sTypeID     As String
Dim sColumn     As String
Dim bGroupCalc  As Boolean
Dim bPie        As Boolean
Dim bOffered    As Boolean
Dim i           As Long

'---- The modes, in the order they are offered : value, then label key
    avModes = Array( _
        peFCT_UFFRMT_GRPCALCN_SUM, "UFM_UFFORMTG_CTL_VLUE_CALCSUM", _
        peFCT_UFFRMT_GRPCALCN_AVERAGE, "UFM_UFFORMTG_CTL_VLUE_CALCAVERAGE", _
        peFCT_UFFRMT_GRPCALCN_MEDIAN, "UFM_UFFORMTG_CTL_VLUE_CALCMEDIAN", _
        peFCT_UFFRMT_GRPCALCN_MINIMUM, "UFM_UFFORMTG_CTL_VLUE_CALCMINIMUM", _
        peFCT_UFFRMT_GRPCALCN_MAXIMUM, "UFM_UFFORMTG_CTL_VLUE_CALCMAXIMUM", _
        peFCT_UFFRMT_GRPCALCN_COUNT, "UFM_UFFORMTG_CTL_VLUE_CALCCOUNT", _
        peFCT_UFFRMT_GRPCALCN_WEIGHTEDAVERAGE, "UFM_UFFORMTG_CTL_VLUE_CALCWEIGHTEDAVERAGE")

    With ThisWorkbook.Maps.ActiveMap

    For Each ocB In Me.Controls
        If TypeName(ocB) = "ComboBox" Then

            bGroupCalc = True

        '-- the calc modes
            If .MapIDsHandler.HasControlPrefix(ocB.Name, peCmbBox, peGrpCalc) Then
                SetGroupCalcListShape ocB
                bPie = .MapIDsHandler.IsType(ocB.Name, pePie, peChart)
                For i = LBound(avModes) To UBound(avModes) Step 2
                    Select Case avModes(i)
                        Case peFCT_UFFRMT_GRPCALCN_SUM, peFCT_UFFRMT_GRPCALCN_AVERAGE, peFCT_UFFRMT_GRPCALCN_WEIGHTEDAVERAGE
                            bOffered = True
                        Case Else
                            bOffered = Not bPie
                    End Select
                    If bOffered Then
                        ocB.AddItem ThisWorkbook.Maps.MapsLocalizer.GetText(CStr(avModes(i + 1)))
                        ocB.List(ocB.ListCount - 1, peCTL_CLSTBX_COLINDX_UFFRMT_CALCMODE) = avModes(i)
                    End If
                Next i
                ocB.ListIndex = 0

        '-- the levels the groups can aggregate
            ElseIf .MapIDsHandler.HasControlPrefix(ocB.Name, peCmbBox, peGrpLevl) Then
                SetGroupCalcListShape ocB
                For Each vLvl In .MapLevels.Keys
                    If Not .MapIDsHandler.IsGroupLevel(vLvl) Then
                        ocB.AddItem .MapLevels(vLvl)
                        ocB.List(ocB.ListCount - 1, peCTL_CLSTBX_COLINDX_UFFRMT_CALCLVL) = vLvl
                    End If
                Next vLvl
                If ocB.ListCount > 0 Then ocB.ListIndex = 0

        '-- the data that can weigh : one row per column, the type's own columns excluded
            ElseIf .MapIDsHandler.HasControlPrefix(ocB.Name, peCmbBox, peGrpWght) Then
                SetGroupCalcListShape ocB
                Set dctOwn = New gpcDictionary
                sTypeID = .MapIDsHandler.GetDataShapeTypeTokenID(ocB.Name)
                If .DataShapeTypes.Exists(sTypeID) Then
                    For Each mxTkn In .DataShapeTypes(sTypeID).Tokens
                        If mxTkn.IsUsedForCalculations Then dctOwn(CStr(mxTkn.DataColumnIndexInSource)) = True
                    Next mxTkn
                End If
                Set dctListed = New gpcDictionary
                For Each mxDShpType In .DataShapeTypes
                    For Each mxTkn In mxDShpType.Tokens
                        If mxTkn.IsUsedForCalculations Then
                            sColumn = CStr(mxTkn.DataColumnIndexInSource)
                            If Not dctOwn.Exists(sColumn) And Not dctListed.Exists(sColumn) Then
                                dctListed.Add sColumn, True
                                ocB.AddItem mxTkn.DataLabel
                                ocB.List(ocB.ListCount - 1, peCTL_CLSTBX_COLINDX_UFFRMT_CALCWEIGHT) = _
                                    .DataShapeTypes.GetTokenIDFromDataColumn(mxTkn.DataColumnIndexInSource)
                            End If
                        End If
                    Next mxTkn
                Next mxDShpType
                ocB.Enabled = False

            Else
                bGroupCalc = False
            End If

        '-- no group, no calculation
            If bGroupCalc And Not .AreGroupsDefined Then ocB.Enabled = False

        End If
    Next ocB

    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".InitGroupCalcComboBoxes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Empties a group-calculation list and gives it its shape : a drop-down list showing
'                   its label column, its key column hidden
'-- Prerequisites : none
'-- Invoked       : Me>InitGroupCalculationComboBoxes
'-- Args          : oCmbBox - the list
'-- N.B           : set here rather than in the designer : the three lists of six frames stay alike
'----------------------------------------------------------
Private Sub SetGroupCalcListShape(ByVal oCmbBox As Object)

    On Error GoTo ErrH:

    With oCmbBox
        .Clear
        .ColumnCount = 2
        .ColumnWidths = ";0"
        .TextColumn = 1
        .BoundColumn = 1
        .Style = fmStyleDropDownList
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".SetGroupCalcListShape", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Fills the sectors order listbox with the main sector shapes, sorted by Z-order.
'-- Prerequisites : an active map.
'-- Invoked       : Me>UserForm_Activate
'-- Args          : none
'----------------------------------------------------------
Private Sub InitSectorsOrderListBoxes()

    On Error GoTo ErrH:

Dim gpcSLst         As New gpcSortableList
Dim vMpShp          As Variant
Dim oCtrl           As MSForms.control
Dim sTypeTokenID    As String
Dim lPostn          As Long
Dim i               As Long, j As Long

    With ThisWorkbook.Maps.ActiveMap
    
    Set oCtrl = Me.Controls(.MapIDsHandler.SetControlName( _
        peCLstBx, peShpOrdr, peAllLevels, peSector, peShape, peNoneObjType, .MapIDsHandler.SetDataShapeTypeTokenSerialIDAll)) 'CLstBx_ShpOrdr_A_sctShp_AAA

'---- Sets a gcSortableLIst of sectorshape objects
'     N.B: iterates the levels present on the map (MapLevels) - a partial drawing does not
'     own every source level, so no counter from 1
    Dim vLvl As Variant
    For Each vLvl In .MapLevels.Keys
        If Val(vLvl) > 0 Then 'level 0 (group) has no shape
            For j = 1 To .SectorsLayersCount
            sTypeTokenID = .MapIDsHandler.SetSuffix(peSector, peShape, peSectorObjType, .MapIDsHandler.MakeTwoDigitsSerial(j))
                For Each vMpShp In .MapShapes.ByLevelAndTypeTokenID(CStr(vLvl), sTypeTokenID)
                    'only main sectorshape objects
                    If vMpShp.IsMain Then
                        lPostn = vMpShp.BuiltInShapeObj.ZOrderPosition
                        'N.B:gpcSortableList is used so as to add items to the listbox in a sorted order and to avoid duplicates
                        If Not gpcSLst.ContainsKey(lPostn) Then gpcSLst.Add lPostn, vMpShp.InstanceUID
                    End If
                Next
            Next
        End If
    Next
            
    gpcSLst.Sort , , 1
            
'---- Uses gpcSList to populate listbox
    i = 0
    For j = gpcSLst.Count To 1 Step -1
        oCtrl.AddItem .MapShapes(gpcSLst.GetByIndex(j)).GetLabelFromShapeID                 'text in list = sector label
        oCtrl.List(i, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2) = gpcSLst.GetByIndex(j)   'value = MapShape.InstanceUID
        oCtrl.List(i, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO3) = gpcSLst.GetKey(j)       'key = ZOrderPosition
        i = i + 1
    Next

    End With
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".InitSectorsOrderListBoxes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Fills the order listbox on the current multipage's active page with the relevant
'                   map shapes, sorted by Z-order (skips charts and lists already filled).
'-- Prerequisites : an active map.
'-- Invoked       : Me>LevelPagesVisibility
'-- Args          : oCurrentMultipage - the multipage whose active page's listbox to fill
'----------------------------------------------------------
Private Sub InitOrderListBoxes(ByRef oCurrentMultipage As MultiPage)

    On Error GoTo ErrH:
    
Dim oCtrls          As Controls
Dim oCtrl           As control
Dim avTmp()         As Variant
Dim vMpShp          As Variant 'mxMapShape
Dim gpcSLst         As gpcSortableList
Dim mxDSTypeToken   As mxDataShapeTypeToken
Dim sTypeTokenID    As String
Dim sLvl            As String
Dim lPostn          As Long
Dim iLstCnt         As Integer
Dim i               As Long, j As Long

    Set oCtrls = oCurrentMultipage.Pages(oCurrentMultipage.Value).Controls
    Set gpcSLst = New gpcSortableList
    
    With ThisWorkbook.Maps.ActiveMap.MapIDsHandler
    
    For Each oCtrl In oCtrls
    
        If .HasControlPrefix(oCtrl.Name, peCLstBx, peShpOrdr) Then
        
        '-- Sets TyTokenID and sLvl
            sTypeTokenID = .GetDataShapeTypeTokenID(oCtrl.Name)
            sLvl = .GetLvlFromID(oCtrl.Name)
        
        '-- Goes to next control if data is included in a chart
            'N.B:skips data included in a chart
            If .GetMapObjectType(sTypeTokenID) = peDataObjType _
             And ( _
                    .IsMxChartType(oCtrl.Name, peBar) _
                    Or .IsMxChartType(oCtrl.Name, peCircle) _
                    Or .IsMxChartType(oCtrl.Name, pePie) _
                  ) _
             Then GoTo NextCtrl:
        
        '-- Verifies if list is empty
            'N.B:skips if list is already set
            iLstCnt = -1
            On Error Resume Next
            iLstCnt = UBound(oCtrl.List, 1)
            On Error GoTo ErrH:
            If iLstCnt = -1 Then
        
        '-- Sets list
            'Clears list
            gpcSLst.Clear
            'Adds pairs of key/MapShapeUID to a temporary gpcSortableList: allows to sort items and to avoid duplicates
            'Case of SectorShapes
            If .GetIDSerialID(sTypeTokenID) = .SetDataShapeTypeTokenSerialIDAll _
              Or .GetMapObjectType(sTypeTokenID) = peSectorObjType Then
                'Parses map shapes using ThisWorkbook.Maps.ActiveMap.MapShapes collection
                For Each vMpShp In ThisWorkbook.Maps.ActiveMap.MapShapes
                    If .GetDataShapeTypeFromID(vMpShp.InstanceUID) = .GetDataShapeTypeFromID(oCtrl.Name) Then
                        If .GetDataShapeTypeFromID(vMpShp.InstanceUID) = .SetMapShapeType(peSector, peShape) Then
                            If vMpShp.IsMain And _
                               (sLvl = .SetIDLevelID(peAllLevels) Or .GetLvlFromID(vMpShp.InstanceUID) = sLvl) Then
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
            'Case of DataShapes
            Else
                'Parses map shapes using a temp array and ThisWorkbook.Maps.ActiveMap.MapShapes.ByLevelAndTypeTokenID dictionary
                For i = CInt(ThisWorkbook.Maps.ActiveMap.GetMaxLevel) To CInt(ThisWorkbook.Maps.ActiveMap.GetMinLevel)
                    For Each mxDSTypeToken In ThisWorkbook.Maps.ActiveMap.DataShapeTypes(sTypeTokenID).Tokens
                        If .IsType(mxDSTypeToken.TypeID, peLabelShape, peLabel) Or mxDSTypeToken.MapObjectType = peContainerObjType Then
                            avTmp = ThisWorkbook.Maps.ActiveMap.MapShapes.ByLevelAndTypeTokenID(CStr(i), mxDSTypeToken.TokenID)
                            Exit For
                        End If
                    Next
                    'Fills temp gpcSList
                    If Not fmodArraysFunctions.IsArrayEmpty(avTmp) Then
                        For Each vMpShp In avTmp
                            lPostn = vMpShp.BuiltInShapeObj.ZOrderPosition
                            If Not gpcSLst.ContainsKey(lPostn) Then gpcSLst.Add lPostn, vMpShp.InstanceUID
                        Next
                    End If
                Next i
            End If
            'Sorts temporary list
            gpcSLst.Sort , , 1
            'Adds values to ListBox
            i = 0
            For j = gpcSLst.Count To 1 Step -1
                oCtrl.AddItem ThisWorkbook.Maps.ActiveMap.MapShapes(gpcSLst.GetByIndex(j)).GetLabelFromShapeID
                oCtrl.List(i, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2) = gpcSLst.GetByIndex(j)
                oCtrl.List(i, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO3) = gpcSLst.GetKey(j)
                i = i + 1
            Next
        
            End If
            
NextCtrl:
        End If
    
    Next
    
    End With
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".InitOrderListBoxes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets each CLabel caption to the value of its paired spin-button control.
'-- Prerequisites : an active map.
'-- Invoked       : Me>UserForm_Activate
'-- Args          : none
'----------------------------------------------------------
Private Sub InitCLabelsCaptions()

    On Error GoTo ErrH:

Dim oCtrl As control, oCtrl2 As control

    For Each oCtrl In Me.Controls
    
        If TypeOf oCtrl Is Label Then
        
        With ThisWorkbook.Maps.ActiveMap.MapIDsHandler
            Set oCtrl2 = Nothing
            On Error Resume Next
            Set oCtrl2 = Me.Controls( _
                .SetControlPrefix(peCSpBtn, .GetControlFunction(oCtrl.Name)) _
                & .GetLvlFromID(oCtrl.Name) _
                & .GetDataShapeTypeTokenID(oCtrl.Name))
            Err.Clear: On Error GoTo ErrH
            If Not oCtrl2 Is Nothing Then
                oCtrl.Caption = oCtrl2.Value
            End If
        End With
        
        End If
    
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".InitCLabelsCaptions", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets every legend order spin of the form to the range 1..legends count
'-- Prerequisites : an active map
'-- Invoked       : Me>UserForm_Activate ; mxUfCtrlEventsHFormatting2>mxUfCtrlEventsHandlerI_HandleControlEvent
'-- Args          : bIfCountChanged - True : only when the legends count changed since the last calibration
'                   (the handler asks after every event : one comparison, and no action can forget it)
'----------------------------------------------------------
Public Sub CalibrateLegendOrderSpins(Optional ByVal bIfCountChanged As Boolean = False)

    On Error GoTo ErrH:

Dim oCtrl           As MSForms.control
Dim lCount          As Long
Dim bEventsEnabled  As Boolean

    With ThisWorkbook.Maps.ActiveMap

    lCount = .LegendShapes.Count
    If bIfCountChanged And lCount = clCalibratedLegendsCount Then Exit Sub

    bEventsEnabled = .UForms(Me.Name).EventsEnabled
    .UForms(Me.Name).EventsEnabled = False
    For Each oCtrl In Me.Controls
        If .MapIDsHandler.HasControlPrefix(oCtrl.Name, peCSpBtn, peLgdOrdr) Then
            If Not .MapIDsHandler.HasIDSuffix(oCtrl.Name, .MapIDsHandler.SetDataShapeTypeTokenSerialIDTemplate) Then
                oCtrl.Min = 1
                If lCount < 1 Then oCtrl.Max = 1 Else oCtrl.Max = lCount
            End If
        End If
    Next oCtrl
    .UForms(Me.Name).EventsEnabled = bEventsEnabled
    clCalibratedLegendsCount = lCount

    End With

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    ThisWorkbook.Maps.ActiveMap.UForms(Me.Name).EventsEnabled = bEventsEnabled
    fmodErrors_RaiseError lErrN, sErrSrc, Me.Name & ".CalibrateLegendOrderSpins", sErrDesc, lErrLine

End Sub

