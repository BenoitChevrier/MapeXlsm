Attribute VB_Name = "mmodCustomMenus"
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
' Licensed under the MapeXlsm License 1.1
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Module name   : mmodCustomMenus
' Purpose       : contextual menus controls customization
' Depends on    : mxMaps, mxMap, mxAppEventsManager, ufDataChoice, mmodCustomRibbon
'
'------------------------------------------------------------------------------


'--------------------------------------
' Methods
'--------------------------------------
' Naming : RCb<Control><Event> = context-menu callback (customUI). onAction procs
'          carry a full header ; getLabel procs are one-line 'Callback for... procs.
'
' === Ply (sheet tab) context menu ===
' RCbCustomizedDelete              : repurposed SheetDelete : MapeXlsm sheets deleted with care, others left to Excel
' RCbCustomizedInsert              : bootstraps Maps and inserts a new MapeXlsm sheet
'
' === Chart context menu ===
' RCbCustomizedChangeChartType     : chart-type dialog, applies the new type to the data shapes
' RCbCustomizedChartEditDataSource : repurposed Select Data : the choice of the editor on a map chart, Excel's dialog elsewhere
' RCbCustomizedCut                 : repurposed Cut : refused on a map chart, left to Excel elsewhere
' RCbCustomizedChartDelete         : repurposed Delete : refused on the series of a map chart, left to Excel elsewhere
'
' === Helpers ===
' IsActiveChartAMapChart           : True if the active chart belongs to the active map
' GetText                          : localized text for a string ID (MapsLocalizer wrapper)
'--------------------------------------

Option Explicit


'----------------------------------------------------------
' Ply contextual menu customization
'----------------------------------------------------------


'----------------------------------------------------------
'-- Purpose       : Excel's "Delete sheet" command, repurposed : a MapeXlsm sheet is deleted with its
'                   map / data / source-specific confirmation and cleanup ; any other sheet is left to
'                   Excel's own command
'-- Prerequisites : none
'-- Invoked       : customUI <command idMso="SheetDelete"> - the sheet-tab menu and the ribbon alike
'-- Args          : control       - the command (IRibbonControl)
'                   cancelDefault - [out] True : Excel's own deletion does not run
'-- N.B           : several sheets selected with a MapeXlsm one among them are refused : each MapeXlsm
'                   sheet needs its own confirmation, and Excel would delete them all at once
'----------------------------------------------------------
Private Sub RCbCustomizedDelete(control As IRibbonControl, ByRef cancelDefault)

    On Error GoTo ErrH:

Dim mxMp            As mxMap
Dim mxLinkedMap     As mxMap
Dim oSheet          As Object
Dim sSheetCodeName  As String
Dim bAnyMapeXlsm    As Boolean
Dim bDeleteResult   As Boolean

'---- Excel's own deletion unless a MapeXlsm sheet is selected
    cancelDefault = False
    If ThisWorkbook.Maps Is Nothing Then Exit Sub
    For Each oSheet In ActiveWindow.SelectedSheets
        If ThisWorkbook.Maps.MapsSheets.IsAMapeXlsmSheet(oSheet.CodeName) Then
            bAnyMapeXlsm = True
            Exit For
        End If
    Next oSheet
    If Not bAnyMapeXlsm Then Exit Sub

    cancelDefault = True
    If ActiveWindow.SelectedSheets.Count > 1 Then
        MsgBox GetText("MNU_SHEETMNU_MSG_TEXT_ONEMAPEXLSMSHEETATATIME"), vbExclamation
        Exit Sub
    End If

    sSheetCodeName = ActiveSheet.CodeName

    With ThisWorkbook.Maps

        If Not .CloseUFormsBeforeLeaving Then Exit Sub    'deleting the active sheet leaves it

        Select Case True

        '-- Case sheet is a data sheet
        Case .MapsSheets.IsADataSheet(sSheetCodeName)
            'Looks for the map this data sheet feeds, if any.
            Set mxLinkedMap = Nothing
            For Each mxMp In ThisWorkbook.Maps
                If sSheetCodeName = mxMp.DataSheetCodeName Then
                    Set mxLinkedMap = mxMp
                    Exit For
                End If
            Next

            If mxLinkedMap Is Nothing Then
                'Not linked to any map : Excel's own prompt is enough
                bDeleteResult = .MapsSheets.DeleteSheet(ActiveSheet, False)
            Else
                'Linked : warns about the map, then deletes silently once confirmed
                If MsgBox( _
                   GetText("MNU_SHEETMNU_MSG_TEXT_SHEETLINKEDTOMAPPART1") & mxLinkedMap.SheetName _
                   & GetText("MNU_SHEETMNU_MSG_TEXT_SHEETLINKEDTOMAPPART2"), vbOKCancel) = vbOK Then
                    bDeleteResult = .MapsSheets.DeleteSheet(ActiveSheet)
                End If
            End If

        '-- Case sheet is a map sheet
        Case .MapsSheets.IsAMapSheet(sSheetCodeName)
            bDeleteResult = .MapsSheets.DeleteSheet(ActiveSheet, False)

        '-- Case sheet is a map source sheet
        Case .MapsSheets.IsAMapSourceSheet(sSheetCodeName), .MapsSheets.IsAMapTranslationSheet(sSheetCodeName)
            If Not ThisWorkbook.IsAddin Then
                If MsgBox(GetText("MNU_SHEETMNU_MSG_TEXT_CONFIRMMAPSOURCEDELETE"), _
                    vbCritical + vbOKCancel) = vbOK Then
                bDeleteResult = .MapsSheets.DeleteSheet(ActiveSheet)
                End If
            Else
                bDeleteResult = .MapsSheets.DeleteSheet(ActiveSheet, False)
            End If

        '-- Case sheet is a new map source sheet
        Case .MapsSheets.IsAProcessedMapSourceSheet(ActiveSheet)
            bDeleteResult = .MapsSheets.DeleteSheet(ActiveSheet, False)

        '-- Case sheet is a groups list matrix sheet or a groups list sheet
        Case .MapsSheets.IsAGroupsListSheet(sSheetCodeName), .MapsSheets.IsAGroupsMatrixSheet(sSheetCodeName)
            bDeleteResult = .MapsSheets.DeleteSheet(ActiveSheet, False)

        '-- A MapeXlsm sheet type this command does not know : deleted the plain way, never a click
        '   that does nothing
        Case Else
            bDeleteResult = .MapsSheets.DeleteSheet(ActiveSheet, False)

        End Select

'---- Final tweaks
    If bDeleteResult = True Then
        '-- Removes sheet from ThisWorkBook.Maps collection if deleted
        .RemoveOrphanMaps
        '-- Handles custom tab
        mmodCustomRibbon.DisplayMapeXlsmTab
    End If

    End With

    Exit Sub

ErrH:
    If Err.Number = 1004 Then
        MsgBox GetText("MNU_SHEETMNU_MSG_TEXT_ATLEASTONESHEETVISIBLE"), vbExclamation
    Else
        fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomMenus.RCbCustomizedDelete", Err.Description, Erl
    End If

End Sub

'----------------------------------------------------------
'-- Purpose       : Context-menu onAction : bootstraps ThisWorkbook.Maps and inserts a new
'                   MapeXlsm sheet.
'-- Prerequisites : none
'-- Invoked       : Excel sheet-tab context-menu onAction (customUI)
'-- Args          : control - the menu control (IRibbonControl)
'----------------------------------------------------------
Private Sub RCbCustomizedInsert(control As IRibbonControl)
    
    On Error GoTo ErrH:
    
    With ThisWorkbook
    
'---- Bootstraping
    '-- Initializes ThisWorkBook.Maps if necessary
    If .Maps Is Nothing Then Set .Maps = New mxMaps

    '-- Resets application events manager
    Set .AppEvtMngr = Nothing
    Set .AppEvtMngr = New mxAppEventsManager
        
'---- Displays custom ribbon
    mmodCustomRibbon.DisplayMapeXlsmTab
    
'---- Adds a new sheet
    If Not .Maps.CloseUFormsBeforeLeaving Then Exit Sub   'the new map leaves the current sheet
    'This triggers application events : 1/AppEvent_WorkbookNewSheet 2/ AppEvent_SheetActivate 3/ AppEvent_SheetDeActivate
    'ActiveWorkbook.Sheets.Add after:=ActiveWorkbook.Sheets(ActiveWorkbook.Sheets.Count)
    .Maps.MapsSheets.SetNewSheet
    .Maps.AddNewMapSheet
    
    End With
    
    Exit Sub
    
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomMenus.RCbCustomizedInsert", Err.Description, Erl

End Sub

' Callback for btMySheetInsert getLabel
Private Sub RCbCustomizedInsertGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("MNU_SHEETMNU_CTL_CPTN_CUSTOMIZEDINSERT")
End Sub


'----------------------------------------------------------
' Chart contextual menus customization
'----------------------------------------------------------


'----------------------------------------------------------
'-- Purpose       : Context-menu onAction : opens the chart-type dialog and applies the new
'                   type to the map's data shapes.
'-- Prerequisites : an active chart on a map sheet.
'-- Invoked       : Excel chart context-menu onAction (customUI)
'-- Args          : control - the menu control (IRibbonControl)
'----------------------------------------------------------
Private Sub RCbCustomizedChangeChartType(control As IRibbonControl)
    
    On Error GoTo ErrH:

Dim oUForm As Object
Dim oParentShape As Shape
Dim exlChtType As XlChartType
Dim bDialogResult As Boolean

    Application.ScreenUpdating = False

'---- Sets variables
    exlChtType = ActiveChart.ChartType
    Set oParentShape = ActiveSheet.Shapes(ActiveChart.Parent.ShapeRange(1).Name)

'---- Refuses before the dialog while a chart of the type is hidden on the map. A map chart only :
'     any other chart gets the dialog as usual (mxDataShapes>ModifyDataShapesChartType asserts it)
    With ThisWorkbook.Maps
    If .MapsSheets.IsAMapSheet(ActiveSheet.CodeName) Then
        If .ActiveMap.MapIDsHandler.IsShapeAMapObject(oParentShape.Name) Then
            If .ActiveMap.DataShapes.HasHiddenChartsOfType(oParentShape) Then
                MsgBox GetText("MBX_USRWARNG_MSG_TEXT_CHARTSHIDDENNOTYPECHANGE"), vbExclamation
                Application.ScreenUpdating = True
                Exit Sub
            End If
        End If
    End If
    End With

'---- Opens dialog box
    bDialogResult = Application.Dialogs(xlDialogChartType).Show

'---- Exits if 'Cancel' button was clicked in dialog box
    If Not bDialogResult Then Exit Sub
    
    With ThisWorkbook.Maps
    
'---- Exits if chart handled is not a map chart or not on a map sheet
    If Not .MapsSheets.IsAMapSheet(ActiveSheet.CodeName) Then Exit Sub
    If Not .ActiveMap.MapIDsHandler.IsShapeAMapObject(ActiveChart.Parent.ShapeRange(1).Name) Then Exit Sub
    
'---- Closes uforms if opened
    For Each oUForm In VBA.UserForms
        Unload oUForm
    Next
    
'---- Launches custom procedure
    If ActiveChart.ChartType <> exlChtType Then
    
        With .ActiveMap.DataShapes
        If ThisWorkbook.Maps.MapsChartTypes.IsSupported(ActiveChart.ChartType) Then
            .ModifyDataShapesChartType ActiveChart.ChartType, oParentShape
        Else
            MsgBox GetText("RBN_CSTRIBBN_MSG_TEXT_CHARTTYPENOTSUPPORTED"), vbExclamation
            .Item(ActiveChart.Parent.ShapeRange(1).Name).DataChart.ModifyChartType exlChtType
        End If
        End With
    
    End If
    
    End With
    
    Application.ScreenUpdating = True
    
    Exit Sub
    
ErrH:
    Application.ScreenUpdating = True
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomMenus.RCbCustomizedChangeChartType", Err.Description, Erl

End Sub

' Callback for ChangeChartType getLabel
Private Sub RCbCustomizedChangeChartTypeGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("MNU_SHEETMNU_CTL_CPTN_CUSTOMIZEDCHANGECHARTTYPE")
End Sub


'----------------------------------------------------------
'-- Purpose       : True if the active chart belongs to the active map
'-- Prerequisites : none
'-- Invoked       : Me>RCbCustomizedChartEditDataSource, >RCbCustomizedCut, >RCbCustomizedChartDelete
'-- Args          : none
'-- Returns       : False with no active chart, on a chart sheet, and on any chart that is not the map's
'----------------------------------------------------------
Private Function IsActiveChartAMapChart() As Boolean

    On Error GoTo ErrH:

    If ActiveChart Is Nothing Then Exit Function
    If TypeName(ActiveChart.Parent) <> "ChartObject" Then Exit Function    'a chart sheet
    If ThisWorkbook.Maps Is Nothing Then Exit Function

    With ThisWorkbook.Maps
        If Not .MapsSheets.IsAMapSheet(ActiveSheet.CodeName) Then Exit Function
        If .ActiveMap Is Nothing Then Exit Function
        IsActiveChartAMapChart = _
            .ActiveMap.MapIDsHandler.HasIDAMapObjectPrefix(ActiveChart.Parent.ShapeRange(1).Name)
    End With

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mmodCustomMenus.IsActiveChartAMapChart", Err.Description, Erl

End Function


'----------------------------------------------------------
'-- Purpose       : Excel's "Select Data" command, repurposed : on a map chart, the user chooses between
'                   ufDataChoice and Excel's dialog ; any other chart is left to Excel
'-- Prerequisites : none
'-- Invoked       : customUI <command idMso="ChartEditDataSource"> and "ChartSourceDataContextualMenu"
'-- Args          : control       - the command (IRibbonControl)
'                   cancelDefault - [out] True : Excel's own dialog does not open
'----------------------------------------------------------
Private Sub RCbCustomizedChartEditDataSource(control As IRibbonControl, ByRef cancelDefault)

    On Error GoTo ErrH:

    cancelDefault = False
    If Not IsActiveChartAMapChart() Then Exit Sub

    Select Case MsgBox(GetText("MNU_SHEETMNU_MSG_TEXT_CONFIRMEDITDATASOURCEDIALOGOPENING"), vbYesNoCancel + vbQuestion)
        Case vbYes                                      '-- MapeXlsm editor (ufDataChoice)
            cancelDefault = True
            Dim uf As Object 'ufDataChoice
            Set uf = New ufDataChoice
            uf.Show
        Case vbNo                                       '-- Excel's own dialog opens
        Case vbCancel
            cancelDefault = True
    End Select

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomMenus.RCbCustomizedChartEditDataSource", Err.Description, Erl

End Sub


'----------------------------------------------------------
'-- Purpose       : Excel's "Cut" command, repurposed : refused on a map chart ; cells, texts, shapes and
'                   any other chart are left to Excel
'-- Prerequisites : none
'-- Invoked       : customUI <command idMso="Cut"> - the context menus and the Home tab
'-- Args          : control       - the command (IRibbonControl)
'                   cancelDefault - [out] True : Excel does not cut
'-- N.B           : Ctrl+X on a chart does not run this command : mxMapShapesEventsWatch sees the chart
'                   missing, and mxMapShapes undoes the cut
'----------------------------------------------------------
Private Sub RCbCustomizedCut(control As IRibbonControl, ByRef cancelDefault)

    On Error GoTo ErrH:

    cancelDefault = IsActiveChartAMapChart()
    If cancelDefault Then MsgBox GetText("MNU_SHEETMNU_MSG_TEXT_MAPCHARTNOCUTNODELETE"), vbExclamation

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomMenus.RCbCustomizedCut", Err.Description, Erl

End Sub


'----------------------------------------------------------
'-- Purpose       : Excel's "Delete" command of the chart menus, repurposed : the data of a map chart are
'                   kept ; its title, legend and labels, and any other chart, are left to Excel
'-- Prerequisites : none
'-- Invoked       : customUI <command idMso="ChartDelete">
'-- Args          : control       - the command (IRibbonControl)
'                   cancelDefault - [out] True : Excel does not delete
'----------------------------------------------------------
Private Sub RCbCustomizedChartDelete(control As IRibbonControl, ByRef cancelDefault)

    On Error GoTo ErrH:

    cancelDefault = False
    Select Case TypeName(Selection)
        Case "Series", "Point", "ChartArea"
            cancelDefault = IsActiveChartAMapChart()
    End Select
    If cancelDefault Then MsgBox GetText("MNU_SHEETMNU_MSG_TEXT_MAPCHARTNOCUTNODELETE"), vbExclamation

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomMenus.RCbCustomizedChartDelete", Err.Description, Erl

End Sub


'----------------------------------------------------------
'-- Purpose       : Wrapper for ThisWorkbook.Maps.MapsLocalizer.GetText function
'-- Prerequisites : None
'-- Invoked       : Me (7 procedures)
'-- Args          : text ID
'-- Returns       : localized text
'----------------------------------------------------------
Private Function GetText(ByVal sText As String) As String
    If ThisWorkbook.AppEvtMngr Is Nothing Then
        Set ThisWorkbook.AppEvtMngr = New mxAppEventsManager
    End If
    If ThisWorkbook.Maps Is Nothing Then
        Set ThisWorkbook.Maps = New mxMaps
        ThisWorkbook.InitMapsLanguage
    End If
    GetText = ThisWorkbook.Maps.MapsLocalizer.GetText(sText)
End Function


