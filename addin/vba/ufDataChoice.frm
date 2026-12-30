VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ufDataChoice 
   Caption         =   "Choix des données à représenter"
   ClientHeight    =   6210
   ClientLeft      =   50
   ClientTop       =   430
   ClientWidth     =   8690.001
   OleObjectBlob   =   "ufDataChoice.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "ufDataChoice"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
' Licensed under the MapeXlsm License 1.1
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Class name    : ufDataChoice
' Purpose       : allows to choose which data should be represented on map
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Private Enum ceTBL_LSKEYS_UFDCHOIC_BACKUP
'--------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' MxControls                            Collection                          Read Only   : collection of uf controls as mxControls
' DataSheetDeleted                      Boolean                             Read Write  : the data sheet was deleted while the form was open
' ClosingOnSheetChange                  Boolean                             Write Only  : set before an unload on a sheet change : no representation is built
' SkipBackupSheetPrompt                 Boolean                             Write Only  : set by a scripted caller : skips the copy-first prompt
'--------------------------------------

'--------------------------------------
' Events (UserForm)
'--------------------------------------
' Private UserForm_Initialize           ()                                                : uf initialization
' Private UserForm_Activate             ()                                                : uf activation : localizes controls, fills data sources, reloads previous state
' Private UserForm_QueryClose           (Cancel As Integer, CloseMode As Integer)         : uf closing : validates choices, then creates / updates DataShapeTypes and saves backup
' Private UserForm_Terminate            ()                                                : uf termination : removes the mxUForm companion
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  RefreshCounters               ()                                                : writes every counter label from what it counts (frames, comboboxes)
' Private IsAnyPieLeftWithSingleData    () As Boolean                                     : True when an active pie-chart frame would keep a single data
' Private IsAnyGroupWeightLost          () As Boolean                                     : True when a group weighted average would lose its weight column
' Private IsDataSheetChangedSinceMap    () As Boolean                                     : the data sheet does not match the map any more
' Private GetText                       (ByVal sText As String)                           : wrapper for Maps>GetText i18n function
'--------------------------------------

Option Explicit

'----- Class properties variables
Private cpMxControls                    As Collection
Private cpDataSheetDeleted              As Boolean
Private cpClosingOnSheetChange          As Boolean
Private cpSkipBackupSheetPrompt         As Boolean

'----- Class variables
Private coBackupTable                   As gpcTable    'the backup table read at load, rewritten at every save (gpcTable>ToSheet clears its previous block)


'----- Class enums
'N.B: enum is 1-based as lists keys indexes in a gpcTable are 1-based
Private Enum ceTBL_LSKEYS_UFDCHOIC_BACKUP
    ceCONTROLPARENTNAME = 1
    ceCONTROLVALUE
    ceCOMBOBOXLISTITEM
    ceCONTROLENABLED
End Enum


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get MxControls() As Collection
    Set MxControls = cpMxControls
End Property

Public Property Let DataSheetDeleted(bDeleted As Boolean)
    cpDataSheetDeleted = bDeleted
End Property

Public Property Get DataSheetDeleted() As Boolean
    DataSheetDeleted = cpDataSheetDeleted
End Property

'---- Set by mxMaps>CloseUFormsBeforeLeaving before unloading this form on a sheet or workbook change.
'     Without it QueryClose would see CloseMode = vbFormCode and take the command-button
'     branch, i.e. build the representations on a mere tab change
Public Property Let ClosingOnSheetChange(ByVal bClosingOnSheetChange As Boolean)
    cpClosingOnSheetChange = bClosingOnSheetChange
End Property

'---- Set by a scripted caller before Unload : the "copy the sheet first ?" prompt of the
'     modification path cannot be answered without a human, and there is nobody there
Public Property Let SkipBackupSheetPrompt(ByVal bSkipBackupSheetPrompt As Boolean)
    cpSkipBackupSheetPrompt = bSkipBackupSheetPrompt
End Property


'----------------------------------------------------------
' Events (UserForm)
'----------------------------------------------------------

Private Sub UserForm_Initialize()

    On Error GoTo ErrH:
    
    Set cpMxControls = New Collection
    
'---- Initializes Map>UForms.ActiveUForm
    If Not ThisWorkbook.Maps.ActiveMap Is Nothing Then
        Set ThisWorkbook.Maps.ActiveMap.UForms.ActiveUForm = Me
    Else
        MsgBox GetText("UFM_UFDCHOIC_MSG_TEXT_LOADINGERROR"), vbExclamation
    End If
    
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Initialize", Err.Description, Erl

End Sub

Private Sub UserForm_Activate()

    On Error GoTo ErrH:

Dim oSheet                  As Worksheet
Dim oCtrl                   As MSForms.control, oSpnBtn As MSForms.SpinButton
Dim mxUf                    As mxUForm
Dim mxIDHdler               As mxMapIDsHandler
Dim gpcTbl                  As gpcTable
Dim gpcTmpLst               As gpcSortableList, gpcCtrlAttribsLst As gpcSortableList
Dim vRowHeader              As Variant
Dim sCtlName                As String
Dim iFirstDataSerialNumber  As Integer
Dim iFrameCount             As Integer
Dim n                       As Long, i As Long, j As Long
        
    With ThisWorkbook.Maps.ActiveMap
    Set mxUf = New mxUForm
    Set mxUf.UserForm = Me
    Set mxUf.Parent = .UForms
    Set mxUf.ParentMap = ThisWorkbook.Maps.ActiveMap
    .UForms.AddUForm mxUf

    Set mxIDHdler = .MapIDsHandler
    iFirstDataSerialNumber = mxIDHdler.SetFirstDataSerialNumber

'---- Disables controls events
    .UForms(Me.Name).EventsEnabled = False

    End With

'---- Displays localized strings
    fmodMessagesFunctions.SetFormTitle Me, GetText("UFM_UFDCHOIC_FRM_TITL_TITLE")
    
    With mxIDHdler
    
    'LabelC_Instctn_A_gneric_AAA = instructions frame
        Set oCtrl = Me.Controls(.SetControlNameWithGenericLevelAndSuffix(peLabelC, peInstctn))
        oCtrl.Caption = GetText("UFM_UFDCHOIC_CTL_CPTN_DCHOICEINSTRUCTIONS")
    'FrameC_DSrcSht_A_gneric_AAA
        Set oCtrl = Me.Controls(.SetControlNameWithGenericLevelAndSuffix(peFrameC, peDSrcSht))
        oCtrl.Caption = GetText("UFM_UFDCHOIC_CTL_CPTN_DATASOURCESHEETCHOICE")
    
    'Frame and control for sectors labels visibility
        Set oCtrl = Me.Controls(.SetControlNameWithGenericLevelAndSuffix(peFrameC, peSLblVis))
        oCtrl.Caption = GetText("UFM_UFDCHOIC_CTL_CPTN_FRAMEC_SLBLVIS")
        Set oCtrl = Me.Controls(.SetControlNameWithGenericLevelAndSuffix(peChkBox, peSLblVis))
        oCtrl.Caption = GetText("UFM_UFDCHOIC_CTL_CPTN_CHKBOX_SLBLVIS")

    'FrameC_DChoice_A_series_C00 = sectors colors frame
        Set oCtrl = Me.Controls(.SetControlName(peFrameC, peDChoice, peAllLevels, peSeries, peNone, peContainerObjType, .SetSectorsColorsFrameSerialNumber))
        oCtrl.Caption = GetText("UFM_UFDCHOIC_CTL_CPTN_MAPDATACOLORS")
    'ChkBox_DatActv_A_series_C00
        Set oCtrl = Me.Controls(.SetControlName(peChkBox, peDatActv, peAllLevels, peSeries, peNone, peContainerObjType, .SetSectorsColorsFrameSerialNumber))
        oCtrl.Caption = GetText("UFM_UFDCHOIC_CTL_CPTN_DATAACTIVATE")
    'LabelC_ObjtCnt_A_series_C00
        Set oCtrl = Me.Controls(.SetControlName(peLabelC, peObjtCnt, peAllLevels, peSeries, peNone, peContainerObjType, .SetSectorsColorsFrameSerialNumber))
        oCtrl.Caption = GetText("UFM_UFDCHOIC_CTL_CPTN_DATA")
    'LabelC_ObjSerl_A_series_D01
        Set oCtrl = Me.Controls(.SetControlName(peLabelC, peObjSerl, peAllLevels, peSeries, peNone, peDataObjType, .MakeTwoDigitsSerial(iFirstDataSerialNumber)))
        oCtrl.Caption = GetText("UFM_UFDCHOIC_CTL_CPTN_NUMBER") & iFirstDataSerialNumber
    
    'LabelC_SersCnt_A_gneric_AAA = series count controls
        Set oCtrl = Me.Controls(.SetControlNameWithGenericLevelAndSuffix(peLabelC, peSersCnt))
        oCtrl.Caption = GetText("UFM_UFDCHOIC_CTL_CPTN_DATASERIESCOLLECTION")
    
    'FrameC_DChoice_A_series_C01 = first set of data frame
        Set oCtrl = Me.Controls(.SetControlName(peFrameC, peDChoice, peAllLevels, peSeries, peNone, peContainerObjType, .MakeTwoDigitsSerial(iFirstDataSerialNumber)))
        oCtrl.Caption = GetText("UFM_UFDCHOIC_CTL_CPTN_DATASERIES") & mxIDHdler.MakeTwoDigitsSerial(iFirstDataSerialNumber)
    'ChkBox_DatActv_A_series_C01
        Set oCtrl = Me.Controls(.SetControlName(peChkBox, peDatActv, peAllLevels, peSeries, peNone, peContainerObjType, .MakeTwoDigitsSerial(iFirstDataSerialNumber)))
        oCtrl.Caption = GetText("UFM_UFDCHOIC_CTL_CPTN_DATAACTIVATE")
    'LabelC_ObjtCnt_A_series_C01
        Set oCtrl = Me.Controls(.SetControlName(peLabelC, peObjtCnt, peAllLevels, peSeries, peNone, peContainerObjType, .MakeTwoDigitsSerial(iFirstDataSerialNumber)))
        oCtrl.Caption = GetText("UFM_UFDCHOIC_CTL_CPTN_DATA")
    
    'CmdBtn_DrwDShp_A_gneric_AAA = default "draw" caption (overridden by the "modify" caption on reload)
        Set oCtrl = Me.Controls(.SetControlNameWithGenericLevelAndSuffix(peCmdBtn, peDrwDShp))
        oCtrl.Caption = GetText("UFM_UFDCHOIC_CTL_CPTN_DRAWDTYPESTXT")
    
    End With


'---- Initializes combobox of available data sources
    Set oCtrl = Me.Controls(mxIDHdler.SetControlNameWithGenericLevelAndSuffix(peCmbBox, peDSrcSht))
    For Each oSheet In ThisWorkbook.Maps.MapsSheets.SheetsOfType(peOBJ_MTYPES_SHTTYPE_DATA, ActiveWorkbook)
        oCtrl.AddItem oSheet.Name
        oCtrl.List(n, peCTL_CLSTBX_COLINDX_UFDCHC_DATASOURCE) = oSheet.CodeName
        n = n + 1
    Next
    oCtrl.AddItem GetText("UFM_UFDCHOIC_CTL_VLUE_SRCENEWSHEET")
    oCtrl.List(n, peCTL_CLSTBX_COLINDX_UFDCHC_DATASOURCE) = peOBJ_MTYPES_SHTTYPE_DATA


'---- Adds DataChoice combobox and label in data series first frame
'     Those controls are added dynamically in order to allow their renaming during form modification

    'Me.FrameC_CmbBxes_A_series_C01
    With mxIDHdler
    Set oCtrl = Me.Controls(.SetControlName( _
        peFrameC, peCmbBxes, peAllLevels, peSeries, peNone, peContainerObjType, .MakeTwoDigitsSerial(iFirstDataSerialNumber)))
    End With
    
    'CmbBox_DChoice_A_series_D02
    With oCtrl.Controls.Add("Forms.ComboBox.1", _
        mxIDHdler.SetControlName(peCmbBox, peDChoice, peAllLevels, peSeries, peNone, peDataObjType, _
         mxIDHdler.MakeTwoDigitsSerial(iFirstDataSerialNumber + 1)))
        .BorderStyle = 0
        .Enabled = False
        .Height = 16
        .Left = 6
        .top = 6
        .Width = 114
        .TextAlign = 1
        .Visible = True
    End With
    
    'LabelC_ObjSerl_A_series_D02
    With oCtrl.Controls.Add("Forms.Label.1", _
        mxIDHdler.SetControlName(peLabelC, peObjSerl, peAllLevels, peSeries, peNone, peDataObjType, _
         mxIDHdler.MakeTwoDigitsSerial(iFirstDataSerialNumber + 1)))
        .BorderStyle = 0
        .Caption = GetText("UFM_UFDCHOIC_CTL_CPTN_NUMBER") & iFirstDataSerialNumber
        .Enabled = False
        .Height = 12
        .Left = 126
        .top = 8
        .Width = 24
        .TextAlign = 2
        .WordWrap = True
    End With
    
    
    With ThisWorkbook.Maps.ActiveMap
    

'---- Sets controls events by registering them as mxControls
    .UForms(Me.Name).RegisterControlsAsMxControl Me.MxControls
       
       
'---- Instantiates Map>UForms(Me).UserFormMxControls
    Set .UForms(Me.Name).UserFormMxControls = Me.MxControls
      
      
'---- Reloads UForm if DataShapeTypes are already choosen ...
    
    If .DataShapeTypes.Count > 0 Then
        
        mxUf.LoadingInProgress = True
        
        
    '-- Changes command button caption and activates it
        Set oCtrl = Me.Controls(mxIDHdler.SetControlNameWithGenericLevelAndSuffix(peCmdBtn, peDrwDShp))
        oCtrl.Caption = GetText("UFM_UFDCHOIC_CTL_CPTN_MODIFYDTYPESTXT"): oCtrl.Enabled = True


    '-- Reloads ChkBox_SLblVis (sectors labels drawn)
    '   N.B: Enabled is not set here : the reload loop further down restores it from the backup
    '        table and would overwrite it. See the re-enabling right after that loop
        Me.ChkBox_SLblVis_A_gneric_AAA.Value = .AreSectorLabelsDrawn


    '-- Loads comboboxes previous values
        Set gpcTmpLst = New gpcSortableList
        Set gpcTbl = .MapBackupSheet.LoadUfControlsTableUfDChoice
        Set coBackupTable = gpcTbl          'kept : the next save rewrites this very table, and so clears its block
        
        '- Creates necessary type frames
        ' Counts frames
        Set gpcCtrlAttribsLst = gpcTbl.GetList(ceCONTROLPARENTNAME)
        For i = 1 To gpcCtrlAttribsLst.Count
            sCtlName = gpcCtrlAttribsLst.GetByIndex(i)
            If Val(mxIDHdler.GetIDSerialNumber(sCtlName)) > iFrameCount Then _
               iFrameCount = Val(mxIDHdler.GetIDSerialNumber(sCtlName))
        Next i
        ' Adds frames
        For i = 2 To iFrameCount
            sCtlName = mxIDHdler.SetControlNameWithGenericLevelAndSuffix(peCSpBtn, peSersCnt)
            Set oSpnBtn = Me.Controls(sCtlName)
            mxUf.EventsEnabled = True
            oSpnBtn.Value = oSpnBtn.Value + 1
            mxUf.EventsEnabled = False
        Next
                      
        '- Adds necessary ComboBoxes in each frame
        ' Counts data per frame
        For Each vRowHeader In gpcTbl.RowsHeaders
            If mxIDHdler.GetMapObjectType(vRowHeader) = peDataObjType Then
                sCtlName = _
                    mxIDHdler.SetControlName(peCSpBtn, peObjtCnt, peAllLevels, peSeries, peNone, peContainerObjType, _
                                             mxIDHdler.GetIDSerialNumber(gpcTbl(ceCONTROLPARENTNAME, vRowHeader)))
                If gpcTmpLst.ContainsKey(sCtlName) Then
                    gpcTmpLst(sCtlName) = gpcTmpLst(sCtlName) + 1
                Else
                    gpcTmpLst.Add sCtlName, 1
                End If
            End If
        Next
        ' Adds ComboBoxes
        For i = 1 To gpcTmpLst.Count
            sCtlName = gpcTmpLst.GetKey(i)
            Set oSpnBtn = Me.Controls(sCtlName)
            For j = 1 To gpcTmpLst(sCtlName) - 1
                mxUf.EventsEnabled = True
                oSpnBtn.Value = oSpnBtn.Value + 1
                mxUf.EventsEnabled = False
            Next j
        Next i
     
        '- Reloads existing controls but DataChoice ComboBoxes
        For Each vRowHeader In gpcTbl.RowsHeaders
            sCtlName = vRowHeader
            Set oCtrl = Me.Controls(sCtlName)
        ' Reloads CmbBox_DataSourceSheet
            If mxIDHdler.HasControlPrefix(sCtlName, peCmbBox, peDSrcSht) Then
                'N.B: DataSheetName raises when the sheet is deleted -> leave the combo empty the user picks a new source
                If Me.DataSheetDeleted Then
                    oCtrl.Value = vbNullString
                Else
                    oCtrl.Value = ThisWorkbook.Maps.ActiveMap.DataSheetName
                End If
        ' Reloads other controls
            ElseIf Not mxIDHdler.HasControlPrefix(sCtlName, peCmbBox, peDChoice) Then
                oCtrl.Enabled = gpcTbl(ceCONTROLENABLED, sCtlName) '.Cells(i, ceRNG_BACKUP_COL_UFDATA_CTRLENABLED).Value
                mxUf.EventsEnabled = True
                oCtrl.Value = gpcTbl(ceCONTROLVALUE, sCtlName) '.Cells(i, ceRNG_BACKUP_COL_UFDATA_CTRLVALUE).Value
                mxUf.EventsEnabled = False
            End If
        Next
        
'- ChkBox_SLblVis and its frame stay available at every opening : unticking deletes the labels, so the
'  choice is reversible. Set after the loop above, which restores Enabled from the backup table
        Me.ChkBox_SLblVis_A_gneric_AAA.Enabled = True
        Me.FrameC_SLblVis_A_gneric_AAA.Enabled = True

        '- Reloads DataChoice ComboBoxes
        ' array of original ComboBoxes
        Dim avTmp2(), avTmp3()
        n = 0
        For Each vRowHeader In gpcTbl.RowsHeaders
            sCtlName = vRowHeader
            If mxIDHdler.GetMapObjectType(sCtlName) = peDataObjType Then
                ReDim Preserve avTmp2(0 To n)
                avTmp2(n) = _
                    gpcTbl(ceCONTROLPARENTNAME, sCtlName) _
                    & "," & mxIDHdler.MakeTwoDigitsSerial(n + 1) _
                    & "," & sCtlName _
                    & "," & gpcTbl(ceCONTROLVALUE, sCtlName) _
                    & "," & gpcTbl(ceCOMBOBOXLISTITEM, sCtlName)
                n = n + 1
            End If
        Next
        fmodArraysFunctions.Sort avTmp2, LBound(avTmp2), UBound(avTmp2)
        ' array of new ComboBoxes
        n = 0
        For Each oCtrl In Me.Controls
            If mxIDHdler.HasControlPrefix(oCtrl.Name, peCmbBox, peDChoice) Then
                ReDim Preserve avTmp3(0 To n)
                avTmp3(n) = _
                    oCtrl.Parent.Name _
                    & "," & oCtrl.Parent.top + oCtrl.top _
                    & "," & oCtrl.Name
                n = n + 1
            End If
        Next
        fmodArraysFunctions.Sort avTmp3, LBound(avTmp3), UBound(avTmp3)
        ' Reloads ComboBoxes (void if datasheet has been deleted)
        For i = LBound(avTmp3, 1) To UBound(avTmp3, 1)
            With Me.Controls(Split(avTmp3(i), ",")(2))
            If Me.DataSheetDeleted Then .Value = vbNullString Else .Value = Split(avTmp2(i), ",")(3)
            End With
        Next i
         
        
    '-- Resets mxUFrm.DataCounter to correct value
        mxUf.DataCounter = ThisWorkbook.Maps.ActiveMap.Data.Count
        
        
        mxUf.LoadingInProgress = False

                
    '-- Stores DataShapeTypes in DataShapeTypesBackup
        .BackupDTypes .UForms(Me.Name)


    Else


'---- ... else disables all controls
        With mxIDHdler
        For Each oCtrl In Me.Controls
            If oCtrl.Name = .SetControlNameWithGenericLevelAndSuffix(peLabelC, peInstctn) _
              Or TypeName(oCtrl) = "Frame" _
              Or .HasControlPrefix(oCtrl.Name, peCmbBox, peDSrcSht) Then
                oCtrl.Enabled = True
            Else
                oCtrl.Enabled = False
            End If
        Next
        End With
        
    End If


'---- Writes the counter labels from what they count, whichever branch ran above
    RefreshCounters


'---- Sets controls tooltips
'     This form does not go through mxMapsLocalizer>LocalizeForm : its captions are positional, composed
'     at run time or state-dependent, which a derived key cannot carry. The tooltips are not : they are
'     applied here from the keys LocalizeControls derives, last, once every dynamic control exists
    With ThisWorkbook.Maps.MapsLocalizer
    For Each oCtrl In Me.Controls
        sCtlName = .SetI18nKey(pei18N_CONTAINER_TYPE_UFM, peI18N_CONTAINER_NAME_UFDATACHOICE, _
                               peI18N_OBJECT_TYPE_CONTROL, peI18N_TEXT_TYPE_TOOLTIP, _
                               mxIDHdler.GetControlTypeAndFunction(oCtrl.Name))
        '-- a tooltip is optional : most controls have no key, and GetText raises on a missing one
        On Error Resume Next
        oCtrl.ControlTipText = .GetText(sCtlName)
        Err.Clear: On Error GoTo ErrH:
    Next
    End With


'---- Initializes Map>UForms(Me).EventsEnabled
    .UForms(Me.Name).EventsEnabled = True
        
    
    End With

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Activate", Err.Description, Erl

End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)

    On Error GoTo ErrH:

Dim oCtrl               As MSForms.control
Dim gpcTbl              As gpcTable
Dim avTmp()
Dim oBackupCopy         As Worksheet
Dim sFrameSerial        As String
Dim i                   As Long


'--- Closing because the sheet or the workbook changed. Nothing is built, pending choices are dropped.
    If cpClosingOnSheetChange Then
        With ThisWorkbook.Maps.ActiveMap
            If .DataShapeTypes.Count = 0 Then
                'In case some modifications were made in form, nullifies them
                If Not .Data Is Nothing Then
                    Set .Data = Nothing
                    Set .Data = New mxData
                End If
            End If
        End With
        GoTo ExitSub:
    End If

'--- Closing from code with modification of ThisWorkbook.Maps.ActiveMap.UForms(Me.Name).UnloadCreatingNewDataSource default value
    ' = unloading after choice of adding a new data source sheet in Me.CmbBox_DataSourceSheet
    ' -> Nothing to do
    If CloseMode = vbFormCode And ThisWorkbook.Maps.ActiveMap.UForms(Me.Name).UnloadCreatingNewDataSource = True Then
        GoTo ExitSub:
        
'--- Closing from command button
    ' -> tests for modification in userform

    ElseIf CloseMode = vbFormCode And ThisWorkbook.Maps.ActiveMap.UForms(Me.Name).UnloadCreatingNewDataSource = False Then 'Closing from command button if true
    
    '-- Tests controls modifications on userform
        If ThisWorkbook.Maps.ActiveMap.DataShapeTypes.Count > 0 Then
            
            Dim bCboxSameValue As Boolean
            Dim bChkboxSameValue As Boolean
            Dim bSpnBtnSameValue As Boolean
            Dim avUfDChoice() As Variant
            bChkboxSameValue = True
            bCboxSameValue = True
            bSpnBtnSameValue = True
            avUfDChoice = ThisWorkbook.Maps.ActiveMap.MapBackupSheet.LoadUfControlsTableUfDChoice.ToArray(True, True)
            '-- ToArray returns [column, row] : iterate rows (dim 2), index columns on dim 1
            For i = LBound(avUfDChoice, 2) + 1 To UBound(avUfDChoice, 2)
                For Each oCtrl In Me.Controls
                If oCtrl.Name = avUfDChoice(LBound(avUfDChoice, 1), i) Then          '-- dim1 first = control name (row key)
                    'tests if at least a checkbox has changed
                    If bChkboxSameValue And TypeName(oCtrl) = "CheckBox" Then
                        bChkboxSameValue = oCtrl.Value = avUfDChoice(LBound(avUfDChoice, 1) + 2, i)   '-- CTRLVALUE column
                    'tests if at least a combobox has changed
                    ElseIf bCboxSameValue And TypeName(oCtrl) = "ComboBox" Then
                        bCboxSameValue = oCtrl.Value = avUfDChoice(LBound(avUfDChoice, 1) + 2, i)
                    'tests if at least a spinbutton (data / series count) has changed
                    ElseIf bSpnBtnSameValue And TypeName(oCtrl) = "SpinButton" Then
                        bSpnBtnSameValue = oCtrl.Value = avUfDChoice(LBound(avUfDChoice, 1) + 2, i)
                    End If
                End If
                Next
            Next i
            
            '-- "no modification" holds only while the data sheet still matches the map : when it does not
            '   (a column moved or gone, values changed), validating unchanged choices is the repair - the
            '   tokens are rebuilt from the combos, which find their column by header
            If (bChkboxSameValue And bCboxSameValue And bSpnBtnSameValue) = True _
               And Not IsDataSheetChangedSinceMap() Then
                MsgBox GetText("UFM_UFDCHOIC_MSG_TEXT_NOMODIFICATIONDONE"), vbInformation
                Cancel = True
                GoTo ExitSub:
            End If
        
        End If
    
    '-- Controls if at least one data was selected
        Dim bAtLeastOneData As Boolean
        bAtLeastOneData = False
        For Each oCtrl In Me.Controls
            If TypeName(oCtrl) = "CheckBox" Then
                If oCtrl.Value Then bAtLeastOneData = True: Exit For
            End If
        Next
        If bAtLeastOneData = False Then
            MsgBox GetText("UFM_UFDCHOIC_MSG_TEXT_UNPROPERCHOICES"), vbCritical
            Cancel = True
            GoTo ExitSub:
        End If
    
           
    '-- Controls if all comboboxes have been filled
'   N.B: the empty combo of the sectors-colors frame (C00) gets its own message : "no
'        fill-color data chosen" is actionable where the generic text is not. Tested by position
'        (GetIDSerialNumber) and not with HasIDSuffix, which tests "contains"
        With ThisWorkbook.Maps.ActiveMap.MapIDsHandler
        For Each oCtrl In Me.Controls
            If .HasControlPrefix(oCtrl.Name, peCmbBox, peChrtTyp) Or _
               .HasControlPrefix(oCtrl.Name, peCmbBox, peDChoice) Then
               sFrameSerial = .GetIDSerialNumber(oCtrl.Parent.Name)
               If Me.Controls(.SetControlName(peChkBox, peDatActv, peAllLevels, peSeries, peNone, peContainerObjType, sFrameSerial)) Then
                If oCtrl.ListIndex = -1 Then
                    If sFrameSerial = .SetSectorsColorsFrameSerialNumber Then
                        MsgBox GetText("UFM_UFDCHOIC_MSG_TEXT_COLORMANDATORY"), vbCritical
                    Else
                        MsgBox GetText("UFM_UFDCHOIC_MSG_TEXT_UNPROPERCHOICES"), vbCritical
                    End If
                    Cancel = True
                    GoTo ExitSub:
                End If
                End If
            End If
        Next
        End With
    
        '-- Warns when a pie chart would be left with a single data. Asked before form closing and DataShapeTypes and DataShapes being modified.
        If IsAnyPieLeftWithSingleData() Then
            If MsgBox(GetText("UFM_UFDCHOIC_MSG_TEXT_PIECHARTSINGLEDATA"), _
                      vbOKCancel + vbExclamation) = vbCancel Then
                Cancel = True
                GoTo ExitSub:
            End If
        End If

        '-- Warns when a group weighted average would lose its weight
        If IsAnyGroupWeightLost() Then
            If MsgBox(GetText("UFM_UFDCHOIC_MSG_TEXT_GROUPWEIGHTLOST"), _
                      vbOKCancel + vbExclamation) = vbCancel Then
                Cancel = True
                GoTo ExitSub:
            End If
        End If
        
   '--- Closing from cancelling right up corner uform button without modification of ThisWorkbook.Maps.ActiveMap.UForms(Me.Name).UnloadCreatingNewDataSource default value
    Else
        With ThisWorkbook.Maps.ActiveMap
            If .DataShapeTypes.Count = 0 Then
                'In case some modifications were made in form, nullifies them
                If Not .Data Is Nothing Then
                    Set .Data = Nothing
                    Set .Data = New mxData
                End If
            End If
        End With
        MsgBox GetText("UFM_UFDCHOIC_MSG_TEXT_NOMODIFICATION"), vbInformation
        GoTo ExitSub:
        
    End If


'---- Handles DataShapeTypes and draws DataShapes
    ' -> only if modifications has been made and all controls are correctly filled
    
    With ThisWorkbook.Maps.ActiveMap
    
    
    '--- Makes a copy of active sheet, on the next openings : asked and made before anything is modified -
    '   the sector labels just below would otherwise be deleted before the copy
    Dim bMakeBackupSheet As Boolean
    Dim bIsUpdate As Boolean
    bIsUpdate = (.DataShapeTypes.Count > 0)    'the next openings : an update, announced once all is done (below)
    If bIsUpdate Then
        bMakeBackupSheet = False
        If Not cpSkipBackupSheetPrompt Then _
            bMakeBackupSheet = (MsgBox(GetText("UFM_UFDCHOIC_MSG_TEXT_ADDBACKUPSHEET"), vbYesNo + vbQuestion) = vbYes)
        If bMakeBackupSheet Then
            Application.EnableEvents = False
            Set oBackupCopy = ThisWorkbook.Maps.MapsSheets.CopySheetTo(.MapSheet, .MapSheet.Parent)
            '-- the map first : hiding the active sheet would leave the user on its neighbour
            .MapSheet.Activate
            oBackupCopy.Visible = xlSheetHidden
            Application.EnableEvents = True
        End If
    End If

    '--- Sectors labels visibility
'   N.B: unticking deletes the labels already drawn. Done before Init/UpdateDTypesAndDShapes, so
'        the shapes are gone when ModifyDataShapes indexes the collection and rebuilds the legend
    Dim bWereSectorLabelsDrawn As Boolean
    bWereSectorLabelsDrawn = .AreSectorLabelsDrawn
    .AreSectorLabelsDrawn = Me.ChkBox_SLblVis_A_gneric_AAA
    If bWereSectorLabelsDrawn And Not .AreSectorLabelsDrawn Then .DataShapes.DeleteSectorLabelDataShapes
    
    
    '--- First UForm opening : no DataShapeType objects are registered yet
    If .DataShapeTypes.Count = 0 Then
        '-- Sets SectorsLayersCount according to user's choice (NB : is initialized at 1 in SectorsLayersCount in mxMap>DrawMap)
        .SectorsLayersCount = Me.CSpBtn_ObjtCnt_A_series_C00 'TOIMPROVE(feat.):sectors layers
        '-- Initiates DataShapeTypes, Data and DataShapes
        .InitDShpTypesDataDShapes .UForms(Me.Name)
    '--- Next openings (the backup copy is made above, before anything is modified)
    Else
        '-- Sets SectorsLayersCount according to user's choice
        .SectorsLayersCount = Me.CSpBtn_ObjtCnt_A_series_C00 'TOIMPROVE(feat.):sectors layers
        '-- Updates DataShapeTypes, Data and DataShapes
        .UpdateDTypesAndDShapes .UForms(Me.Name)
    End If

    
'---- Saves UfDataChoice on sheet
    With .MapBackupSheet
    If .UfDataChoiceSaved > 0 Then .DeleteUfControlsTableUfDChoice
    avTmp = Array("ControlParentName", "ControlValue", "ComboBoxListItem", "ControlEnabled") 'N.B:table constants
    '-- The table read at load is the one rewritten : it knows the block it read, which gpcTable>ToSheet
    '   clears before writing. A new table would leave the last rows of a longer block on the sheet
    If coBackupTable Is Nothing Then Set coBackupTable = New gpcTable Else coBackupTable.Clear
    Set gpcTbl = coBackupTable
    For i = LBound(avTmp) To UBound(avTmp): gpcTbl.AddNewList avTmp(i): Next
    For Each oCtrl In Me.Controls
        Select Case True
        Case TypeOf oCtrl Is MSForms.Checkbox
            'Control Parent name
            gpcTbl(ceCONTROLPARENTNAME, oCtrl.Name) = oCtrl.Parent.Name
            'Control value
            gpcTbl(ceCONTROLVALUE, oCtrl.Name) = oCtrl.Value
            'Control enabled
            gpcTbl(ceCONTROLENABLED, oCtrl.Name) = oCtrl.Enabled
        Case TypeOf oCtrl Is MSForms.ComboBox
            'Control Parent name
            gpcTbl(ceCONTROLPARENTNAME, oCtrl.Name) = oCtrl.Parent.Name
            'Control value
            gpcTbl(ceCONTROLVALUE, oCtrl.Name) = oCtrl.Value
            'Control enabled
            gpcTbl(ceCONTROLENABLED, oCtrl.Name) = oCtrl.Enabled
            'Data source sheet code name / field column number for combobox data source sheet
            If oCtrl.Value <> vbNullString Then
                gpcTbl(ceCOMBOBOXLISTITEM, oCtrl.Name) = oCtrl.List(oCtrl.ListIndex, peCTL_CLSTBX_COLINDX_UFDCHC_DATASOURCE)
            End If
        Case TypeOf oCtrl Is MSForms.SpinButton
            'Control Parent name
            gpcTbl(ceCONTROLPARENTNAME, oCtrl.Name) = oCtrl.Parent.Name
            'Control value (data / series count)
            gpcTbl(ceCONTROLVALUE, oCtrl.Name) = oCtrl.Value
            'Control enabled
            gpcTbl(ceCONTROLENABLED, oCtrl.Name) = oCtrl.Enabled
        End Select
    Next
    .SaveUfControlsTableUfDChoice gpcTbl
    End With '.MapBackupSheet
        
    End With 'ThisWorkbook.Maps.ActiveMap
    
    mmodCustomRibbon.InvalidateDataControls

    '-- the success of an update is said once everything is done : model, drawing, data applied, form saved
    If bIsUpdate Then MsgBox GetText("UFM_UFDCHOIC_MSG_TEXT_SUCCESSFULUPDATE"), vbInformation

    GoTo ExitSub:
    
ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl

    On Error Resume Next
    Unload ufProgressBar
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    On Error GoTo 0

    fmodErrors_DisplayError lErrN, sErrSrc, Me.Name & ".UserForm_QueryClose", sErrDesc, lErrLine
    
ExitSub:
'---- Unhooks the control event sinks while the controls are still alive. QueryClose is the
'     last VBA event that runs before Unload destroys them ; unhooking a sink afterwards
'     issues a COM Unadvise on a dead control and crashes Excel.
'     Releases nothing : the wrapper's teardown is deferred by mxUForms>Remove to a clean stack.
'     Skipped when the close is cancelled : the form stays open and keeps its events
    If Cancel = 0 Then
        On Error Resume Next
        ThisWorkbook.Maps.ActiveMap.UForms(Me.Name).ReleaseControls
        On Error GoTo 0
    End If

End Sub

Private Sub UserForm_Terminate()

    On Error GoTo ErrH:

    ThisWorkbook.Maps.ActiveMap.UForms.Remove Me.Name
    Set ThisWorkbook.Maps.ActiveMap.UForms.ActiveUForm = Nothing
    
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Terminate", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Writes every counter label of the form from what it counts : "Number of series"
'                   from the data-series frames, each frame's "=n" from the data comboboxes of its
'                   own comboboxes container
'-- Prerequisites : the form controls exist
'-- Invoked       : Me>UserForm_Activate ; mxUfCtrlEventsHDataChoice>ObjtCnt, >SersCnt
'-- Args          : none
'-- N.B           : the one writer of these labels. Each was written by its own
'                   formula at seven places - a spin value, a serial minus one, a count of ticked
'                   series - and none counted what the label states : a reopened map showed "=0" for
'                   a one-combo frame and an empty count on the first series frame
'-- N.B           : the series count is the number of frames, the sectors colors frame left out.
'                   The value of CSpBtn_SersCnt is frames - 1 by design (SersCnt adds a
'                   frame when it reaches the frame count) : it is never what is displayed
'----------------------------------------------------------
Public Sub RefreshCounters()

    On Error GoTo ErrH:

Dim oCtrl           As MSForms.control
Dim oItem           As MSForms.control
Dim oCmbBxesFrame   As MSForms.Frame
Dim sSerial         As String
Dim lFramesCount    As Long
Dim lCmbBoxCount    As Long

    With ThisWorkbook.Maps.ActiveMap.MapIDsHandler

    For Each oCtrl In Me.Controls
        If .HasControlPrefix(oCtrl.Name, peFrameC, peDChoice) Then
            sSerial = .GetIDSerialNumber(oCtrl.Name)
        '-- the series count leaves the sectors colors frame out
            If Not .HasIDSuffix(oCtrl.Name, .SetSectorsColorsFrameSerialID) Then lFramesCount = lFramesCount + 1
        '-- the frame's own count : the comboboxes of its comboboxes container
            Set oCmbBxesFrame = Me.Controls(.SetControlName( _
                peFrameC, peCmbBxes, peAllLevels, peSeries, peNone, peContainerObjType, sSerial))
            lCmbBoxCount = 0
            For Each oItem In oCmbBxesFrame.Controls
                If TypeName(oItem) = "ComboBox" Then lCmbBoxCount = lCmbBoxCount + 1
            Next oItem
            Me.Controls(.SetControlName( _
                peCLabel, peObjtCnt, peAllLevels, peSeries, peNone, peContainerObjType, sSerial)).Caption = _
                GetText("UFM_UFDCHOIC_CTL_CPTN_EQUALS") & lCmbBoxCount
        End If
    Next oCtrl

    Me.Controls(.SetControlNameWithGenericLevelAndSuffix(peCLabel, peSersCnt)).Caption = _
        GetText("UFM_UFDCHOIC_CTL_CPTN_EQUALS") & lFramesCount

    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "ufDataChoice.RefreshCounters", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : True when at least one active pie-chart frame would be left with a single
'                   data
'-- Prerequisites : the form is filled ; Maps>ActiveMap>MapIDsHandler resolves
'-- Invoked       : Me>UserForm_QueryClose
'-- Args          : none
'-- Returns       : True as soon as one such frame is found
'-- N.B           : a pie holds one series and one point per data : a single one shows as a
'                   full disc. The chart-type combo carries the map shape type (_pieCht) in
'                   its hidden DSHAPETYPE column, which is what IsMxChartType tests - no XlChartType round trip
'----------------------------------------------------------
Private Function IsAnyPieLeftWithSingleData() As Boolean

    On Error GoTo ErrH:

Dim oChartTypeCtrl  As MSForms.control
Dim oDataCtrl       As MSForms.control
Dim lFilledData     As Long

    With ThisWorkbook.Maps.ActiveMap.MapIDsHandler

    For Each oChartTypeCtrl In Me.Controls
        If .HasControlPrefix(oChartTypeCtrl.Name, peCmbBox, peChrtTyp) Then
            If oChartTypeCtrl.ListIndex >= 0 Then
                If Me.Controls(.SetControlName(peChkBox, peDatActv, peAllLevels, peSeries, peNone, _
                               peContainerObjType, .GetIDSerialNumber(oChartTypeCtrl.Parent.Name))) Then
                    If .IsMxChartType(CStr(oChartTypeCtrl.List(oChartTypeCtrl.ListIndex, _
                                      peCTL_CLSTBX_COLINDX_UFDCHC_DSHAPETYPE)), pePie) Then
                        lFilledData = 0
                        For Each oDataCtrl In Me.Controls
                            If .HasControlPrefix(oDataCtrl.Name, peCmbBox, peDChoice) Then
                                If .GetIDSerialNumber(oDataCtrl.Parent.Name) = _
                                   .GetIDSerialNumber(oChartTypeCtrl.Parent.Name) _
                                   And oDataCtrl.ListIndex >= 0 Then lFilledData = lFilledData + 1
                            End If
                        Next
                        If lFilledData <= 1 Then
                            IsAnyPieLeftWithSingleData = True
                            Exit Function
                        End If
                    End If
                End If
            End If
        End If
    Next

    End With

    Exit Function

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".IsAnyPieLeftWithSingleData", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : True when a group weighted average would lose its weight : the data column it weighs
'                   by is chosen in no active frame any more
'-- Prerequisites : the form is filled ; the map's tokens are still those before the choice
'-- Invoked       : Me>UserForm_QueryClose
'-- Args          : none
'-- Returns       : True as soon as one weight column is not chosen any more
'-- N.B           : the twin, once the choice is applied, is mxSectorsGroups>RepointWeights : a weight
'                   follows its column into the rebuilt tokens, and its average turns plain when no token
'                   reads it. Both look at the column, never at the token ID, which a choice may renumber
'----------------------------------------------------------
Private Function IsAnyGroupWeightLost() As Boolean

    On Error GoTo ErrH:

Dim dctWeightColumns    As gpcDictionary
Dim dctChosenColumns    As gpcDictionary
Dim oCtrl               As MSForms.control
Dim vKey                As Variant

    With ThisWorkbook.Maps.ActiveMap

    If Not .AreGroupsDefined Then Exit Function
    Set dctWeightColumns = .SectorsGroups.WeightColumns
    If dctWeightColumns.Count = 0 Then Exit Function

'---- The columns the active frames choose
    Set dctChosenColumns = New gpcDictionary
    With .MapIDsHandler
    For Each oCtrl In Me.Controls
        If .HasControlPrefix(oCtrl.Name, peCmbBox, peDChoice) Then
            If oCtrl.ListIndex >= 0 Then
                If Me.Controls(.SetControlName(peChkBox, peDatActv, peAllLevels, peSeries, peNone, _
                               peContainerObjType, .GetIDSerialNumber(oCtrl.Parent.Name))) Then
                    dctChosenColumns(CStr(oCtrl.List(oCtrl.ListIndex, peCTL_CLSTBX_COLINDX_UFDCHC_DATACOLMNINDEX))) = True
                End If
            End If
        End If
    Next oCtrl
    End With

'---- A weight whose column is not chosen any more is lost
    For Each vKey In dctWeightColumns.Keys
        If Not dctChosenColumns.Exists(CStr(dctWeightColumns(vKey))) Then
            IsAnyGroupWeightLost = True
            Exit Function
        End If
    Next vKey

    End With

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".IsAnyGroupWeightLost", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : True when the data sheet no longer matches what the map drew from it - values,
'                   headers or columns (mxMapDataSheet>CompareWithMap)
'-- Prerequisites : ActiveMap is the map of this form
'-- Invoked       : Me>UserForm_QueryClose
'-- Args          : none
'-- Returns       : False as well when the data sheet no longer exists : that case has its own path
'-- N.B           : with a changed sheet, validating the form unchanged is the repair, so the "no
'                   modification" refusal must not stand in its way
'----------------------------------------------------------
Private Function IsDataSheetChangedSinceMap() As Boolean

    On Error GoTo ErrH:

Dim cRenamed    As Collection
Dim cMoved      As Collection

    With ThisWorkbook.Maps.ActiveMap
    If Not ThisWorkbook.Maps.MapsSheets.SheetExistsByCodeName(ActiveWorkbook, .DataSheetCodeName) Then Exit Function
    IsDataSheetChangedSinceMap = (.MapDataSheet.CompareWithMap(cRenamed, cMoved) <> peFCT_DTASHT_SHTCHGE_NONE)
    End With

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "ufDataChoice.IsDataSheetChangedSinceMap", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Wrapper for ThisWorkbook.Maps.MapsLocalizer.GetText.
'-- Prerequisites : None
'-- Invoked       : Me>UserForm_Activate, >UserForm_Initialize, >UserForm_QueryClose, >RefreshCounters
'-- Args          : sText - the string ID
'-- Returns       : the localized text
'----------------------------------------------------------
Private Function GetText(ByVal sText As String) As String
    GetText = ThisWorkbook.Maps.MapsLocalizer.GetText(sText)
End Function


