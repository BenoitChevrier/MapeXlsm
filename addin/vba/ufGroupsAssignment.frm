VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ufGroupsAssignment 
   Caption         =   "ufGroupsAssignment"
   ClientHeight    =   10220
   ClientLeft      =   120
   ClientTop       =   460
   ClientWidth     =   9360.001
   OleObjectBlob   =   "ufGroupsAssignment.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "ufGroupsAssignment"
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
' Class name    : ufGroupsAssignment
' Purpose       : edits the sector groups of a map that has more groups than ufGroupsModification
'                 shows : one row per group (its label, deactivation), one row per top-level sector
'                 (its group, picked in a list). Opened by mmodCustomRibbon>RCbGroupsModification
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' MxControls                            Collection                          Read-Only   : collection of uf controls as mxControls
' UfI18nID                              peI18N_CONTAINER_NAMES              Read-Only   : uf as peI18N_CONTAINER_NAME
'--------------------------------------

'--------------------------------------
' Events (UserForm)
'--------------------------------------
' Private UserForm_Initialize         ()                                                : uf initialization : localization, active form
' Private UserForm_Activate           ()                                                : builds the group rows and the sector rows, once
' Private UserForm_QueryClose         (Cancel As Integer, CloseMode As Integer)         : uf closing : applies the assignment (or cancels)
' Private UserForm_Terminate          ()                                                : uf termination : cleans up
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  AddGroupRow                 ()                                                : CmdBtn_AddGrps : a new, empty, active group row
' Public  ToggleGroupRow              (ByVal oToggle As MSForms.control)                : CTgBtn_GrpTggl : deactivates / reactivates a group row
' Public  RenameGroupRow              (ByVal oTextBox As MSForms.control)               : CTxBox_GrpLabl : the label shows at once in every sector list
' Private AddGroupRowControls         (ByVal lRow As Long, ByVal sLabel As String, _
'                                      ByVal sFormerGroupID As String)                  : the label textbox and the toggle of one group row
' Private ShowToggleCaption           (ByVal oToggle As Object)                         : the toggle caption, from its state
' Private AddSectorRow                (ByVal lIndex As Long, ByVal sLabel As String, _
'                                      ByVal sParentedID As String, _
'                                      ByVal lGroupRow As Long)                         : the label and the group list of one sector
' Private PlaceAddButton              ()                                                : the "+" button below the last group row
' Private FillSectorList              (ByVal oCombo As Object, _
'                                      ByVal lSelectedRow As Long)                      : the groups a sector list offers
' Private RefreshAllSectorLists       ()                                                : every sector list again, selections kept
' Private SelectedGroupRow            (ByVal oCombo As Object) As Long                  : the group row a sector list points at (0 = out of group)
' Private RowOfControl                (ByVal oCtrl As MSForms.control) As Long          : the row number a dynamic control carries in its name
' Private GroupLabelBox               (ByVal lRow As Long) As Object                    : the label textbox of a group row
' Private GroupToggle                 (ByVal lRow As Long) As Object                    : the toggle button of a group row
' Private DynamicControlName          (ByVal eType As peCTL_ALLUFS_CTLTYPES, _
'                                      ByVal eFunction As peCTL_ALLUFS_CTLFCTNS, _
'                                      ByVal lRow As Long) As String                    : the name of a control built at run time
' Private GetText                     (ByVal sText As String, [ByVal sLang As String] ) : wrapper for Maps>GetText i18n function
'--------------------------------------

Option Explicit

'----- Class property variables
Private cpMxControls                    As Collection

'----- Class variables
Private cbBuilt                         As Boolean          'the rows are built once, at the first activation
Private clGroupRows                     As Long             'group rows, the added ones included
Private clSectorRows                    As Long
Private csOutOfGroupLabel               As String           'the last entry of every sector list, in the map language

'----- Class constants : static controls (named in the designer)
Private Const csCTL_GROUPSFRAME         As String = "FrameC_MngGrps_0_grpShp_AAA"
Private Const csCTL_SECTORSFRAME        As String = "FrameC_SctAsgn_0_grpShp_AAA"
Private Const csCTL_ADDBUTTON           As String = "CmdBtn_AddGrps_0_grpShp_AAA"

'----- Class constants : layout of the rows, in points
Private Const cdROW_FIRSTTOP            As Double = 6
Private Const cdGROUPROW_PITCH          As Double = 24
Private Const cdSECTORROW_PITCH         As Double = 22
Private Const cdCTL_HEIGHT              As Double = 18
Private Const cdCTL_LEFT                As Double = 8
Private Const cdGROUPLABEL_WIDTH        As Double = 250
Private Const cdTOGGLE_LEFT             As Double = 268
Private Const cdTOGGLE_WIDTH            As Double = 90
Private Const cdSECTORLABEL_WIDTH       As Double = 210
Private Const cdCOMBO_LEFT              As Double = 226
Private Const cdCOMBO_WIDTH             As Double = 196


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get MxControls() As Collection
    Set MxControls = cpMxControls
End Property

Public Property Get UfI18nID() As peI18N_CONTAINER_NAMES
    UfI18nID = peI18N_CONTAINER_NAME_UFGROUPSASSIGN
End Property


'----------------------------------------------------------
' Events (UserForm)
'----------------------------------------------------------

Private Sub UserForm_Initialize()

    On Error GoTo ErrH:

    Set cpMxControls = New Collection

'---- Localizes the static controls : the rows built at activation carry their own texts
    ThisWorkbook.Maps.MapsLocalizer.LocalizeForm Me

'---- Initializes Map>UForms.ActiveUForm
    If Not ThisWorkbook.Maps.ActiveMap Is Nothing Then
        Set ThisWorkbook.Maps.ActiveMap.UForms.ActiveUForm = Me
    Else
        MsgBox GetText("UFM_UFGRMDFY_MSG_TEXT_LOADINGERROR"), vbExclamation
    End If

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Initialize", Err.Description, Erl

End Sub

Private Sub UserForm_Activate()

    On Error GoTo ErrH:

Dim mxSctGrp        As mxSectorsGroup
Dim mxSct           As mxSector
Dim dctRowOfGroup   As gpcDictionary            'GroupID -> its group row
Dim avSectors()     As Variant                  '0-based : label | ParentedID | group row
Dim abHasSector()   As Boolean                  'group row -> it holds a top-level sector ; 0 = out of group
Dim sDefaultID      As String
Dim lRow            As Long
Dim n               As Long

    If cbBuilt Then Exit Sub
    cbBuilt = True

    With ThisWorkbook.Maps.ActiveMap

    .UForms(Me.Name).EventsEnabled = False
    sDefaultID = .MapIDsHandler.GetIDDefaultGroupID
    csOutOfGroupLabel = GetText("PJT_SECTGRPS_OBJ_LBEL_OUTOFGROUP", .Language)

'---- One row per group : the out-of-group bucket is not a group to edit, it is the last list entry
    Set dctRowOfGroup = New gpcDictionary
    For Each mxSctGrp In .SectorsGroups
        If mxSctGrp.GroupID <> sDefaultID Then
            clGroupRows = clGroupRows + 1
            AddGroupRowControls clGroupRows, mxSctGrp.GetLabel(peFCT_UFFRMT_LBLSETG_SHORTLBL), mxSctGrp.GroupID
            dctRowOfGroup.Add mxSctGrp.GroupID, clGroupRows
        End If
    Next mxSctGrp
    PlaceAddButton
    ReDim abHasSector(0 To clGroupRows)

'---- One row per top-level sector, by label : a lower-level sector follows its ancestor
    For Each mxSct In .Sectors
        If CInt(mxSct.Level) = peLevel1 Then n = n + 1
    Next mxSct
    If n > 0 Then
        ReDim avSectors(0 To n - 1, 0 To 2)
        n = 0
        For Each mxSct In .Sectors
            If CInt(mxSct.Level) = peLevel1 Then
                avSectors(n, 0) = mxSct.GetLabel
                avSectors(n, 1) = mxSct.ParentedID
                If dctRowOfGroup.Exists(mxSct.GroupID) Then
                    avSectors(n, 2) = dctRowOfGroup(mxSct.GroupID)
                Else
                    avSectors(n, 2) = 0
                End If
                abHasSector(avSectors(n, 2)) = True
                n = n + 1
            End If
        Next mxSct
        If n > 1 Then avSectors = fmodArraysFunctions.SortedRowsByTextColumn(avSectors, 0)

        '-- a group without sector is a deactivated group : its row opens pressed, out of the other lists
        For lRow = 1 To clGroupRows
            If Not abHasSector(lRow) Then
                GroupToggle(lRow).Value = True
                ShowToggleCaption GroupToggle(lRow)
            End If
        Next lRow

        For lRow = LBound(avSectors, 1) To UBound(avSectors, 1)
            clSectorRows = clSectorRows + 1
            AddSectorRow clSectorRows, CStr(avSectors(lRow, 0)), CStr(avSectors(lRow, 1)), CLng(avSectors(lRow, 2))
        Next lRow
    End If
    With Me.Controls(csCTL_SECTORSFRAME)
        .ScrollHeight = cdROW_FIRSTTOP + clSectorRows * cdSECTORROW_PITCH
    End With

'---- Sets controls events : the static ones and every row built above
    With .UForms(Me.Name)
        .RegisterControlsAsMxControl Me.MxControls
        Set .UserFormMxControls = Me.MxControls
        .EventsEnabled = True
    End With

    End With

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Activate", Err.Description, Erl

End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)

    On Error GoTo ErrH:

Dim oCtrl           As MSForms.control
Dim avGroupRows()   As Variant
Dim dctSectorRow    As gpcDictionary
Dim lRow            As Long

    With ThisWorkbook.Maps.ActiveMap

'---- Cases when the form is unloaded and nothing happens
    '-- closing from the upper right x
    If CloseMode <> 1 Then
        MsgBox GetText("UFM_UFGRMDFY_MSG_TEXT_NOMODIFICATION"), vbInformation
        Exit Sub
    End If

    '-- the Cancel button
    If Not .UForms(Me.Name).CallerControl Is Nothing Then
        If .MapIDsHandler.HasControlPrefix(.UForms(Me.Name).CallerControl.Name, peCmdBtn, peCnclMdf) Then
            MsgBox GetText("UFM_UFGRMDFY_MSG_TEXT_NOMODIFICATION"), vbInformation
            Exit Sub
        End If
    End If

'---- The rows as the user left them : label | former GroupID | active
    ReDim avGroupRows(1 To clGroupRows, 1 To 3)
    For lRow = 1 To clGroupRows
        avGroupRows(lRow, 1) = GroupLabelBox(lRow).Value
        avGroupRows(lRow, 2) = GroupLabelBox(lRow).Tag
        avGroupRows(lRow, 3) = Not GroupToggle(lRow).Value
    Next lRow

'---- Each top-level sector and its group row
    Set dctSectorRow = New gpcDictionary
    For Each oCtrl In Me.Controls(csCTL_SECTORSFRAME).Controls
        If TypeName(oCtrl) = "ComboBox" Then dctSectorRow.Add oCtrl.Tag, SelectedGroupRow(oCtrl)
    Next oCtrl

'---- Applies the assignment, or keeps the form open when it is incomplete
    Cancel = .SectorsGroups.ApplyGroupsAssignment(avGroupRows, dctSectorRow)

    End With

    GoTo ExitSub:

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_QueryClose", Err.Description, Erl

ExitSub:
'---- Unhooks the control event sinks while the controls are still alive ; skipped when the
'     assignment kept the form open
    If Cancel = 0 Then
        On Error Resume Next
        ThisWorkbook.Maps.ActiveMap.UForms(Me.Name).ReleaseControls
        On Error GoTo 0
    End If

End Sub

Private Sub UserForm_Terminate()

    On Error GoTo ErrH:

    With ThisWorkbook.Maps.ActiveMap.UForms
        .Item(Me.Name).CtrlEventsBridge.EndControlEventsWatcher
        .Remove Me.Name
        Set .ActiveUForm = Nothing
    End With

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Terminate", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Methods : called by mxUfCtrlEventsHGrpsAssignment
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : A new, empty, active group row, offered at once in every sector list
'-- Prerequisites : the form is built
'-- Invoked       : mxUfCtrlEventsHGrpsAssignment>AddGrps
'-- N.B           : an empty row (no label, no sector) is not created at validation ; a kept added row
'                   takes a free GroupID (mxMapIDsHandler>MakeFreeGroupID)
'----------------------------------------------------------
Public Sub AddGroupRow()

    On Error GoTo ErrH:

    With ThisWorkbook.Maps.ActiveMap
        .UForms(Me.Name).EventsEnabled = False
        clGroupRows = clGroupRows + 1
        AddGroupRowControls clGroupRows, vbNullString, vbNullString
        .UForms(Me.Name).RegisterControlAsMxControl Me.MxControls, GroupLabelBox(clGroupRows)
        .UForms(Me.Name).RegisterControlAsMxControl Me.MxControls, GroupToggle(clGroupRows)
        PlaceAddButton
        RefreshAllSectorLists
        .UForms(Me.Name).EventsEnabled = True
    End With
    GroupLabelBox(clGroupRows).SetFocus

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".AddGroupRow", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Deactivates or reactivates a group row : a deactivated group leaves the sector
'                   lists, except the lists still pointing at it
'-- Prerequisites : the form is built
'-- Invoked       : mxUfCtrlEventsHGrpsAssignment>GrpTggl
'-- Args          : oToggle - the toggle button of the row ; pressed = deactivated
'-- N.B           : a sector left in a deactivated group refuses the validation
'                   (mxSectorsGroups>ApplyGroupsAssignment)
'-- N.B           : deactivated = empty : a group without sector opens deactivated (Me>UserForm_Activate)
'----------------------------------------------------------
Public Sub ToggleGroupRow(ByVal oToggle As MSForms.control)

    On Error GoTo ErrH:

    With ThisWorkbook.Maps.ActiveMap.UForms(Me.Name)
        .EventsEnabled = False
        ShowToggleCaption oToggle
        RefreshAllSectorLists
        .EventsEnabled = True
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".ToggleGroupRow", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The label being typed shows at once in every sector list offering the group
'-- Prerequisites : the form is built
'-- Invoked       : mxUfCtrlEventsHGrpsAssignment>GrpLabl
'-- Args          : oTextBox - the label textbox of the row
'-- N.B           : the text of the entry changes in place : no list is rebuilt, no selection moves
'----------------------------------------------------------
Public Sub RenameGroupRow(ByVal oTextBox As MSForms.control)

    On Error GoTo ErrH:

Dim oCtrl   As MSForms.control
Dim sRow    As String
Dim i       As Long

    sRow = CStr(RowOfControl(oTextBox))
    For Each oCtrl In Me.Controls(csCTL_SECTORSFRAME).Controls
        If TypeName(oCtrl) = "ComboBox" Then
            For i = 0 To oCtrl.ListCount - 1
                If oCtrl.List(i, 1) = sRow Then
                    oCtrl.List(i, 0) = oTextBox.Value
                    Exit For
                End If
            Next i
        End If
    Next oCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".RenameGroupRow", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Methods : private
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : The label textbox and the toggle button of one group row, in the groups frame
'-- Prerequisites : none
'-- Invoked       : Me>UserForm_Activate, >AddGroupRow
'-- Args          : lRow           - the row number, carried by the controls' names
'                   sLabel         - the label shown
'                   sFormerGroupID - the GroupID of the row on the map ; "" for a row added here
'-- N.B           : the textbox Tag holds the former GroupID : mxSectorsGroups>ApplyGroupsAssignment
'                   compares each row with the group it was
'----------------------------------------------------------
Private Sub AddGroupRowControls(ByVal lRow As Long, ByVal sLabel As String, ByVal sFormerGroupID As String)

    On Error GoTo ErrH:

Dim dTop As Double

    dTop = cdROW_FIRSTTOP + (lRow - 1) * cdGROUPROW_PITCH
    With Me.Controls(csCTL_GROUPSFRAME).Controls
        With .Add("Forms.TextBox.1", DynamicControlName(peCTxBox, peGrpLabl, lRow))
            .Left = cdCTL_LEFT
            .top = dTop
            .Width = cdGROUPLABEL_WIDTH
            .Height = cdCTL_HEIGHT
            .Value = sLabel
            .Tag = sFormerGroupID
        End With
        With .Add("Forms.ToggleButton.1", DynamicControlName(peCTgBtn, peGrpTggl, lRow))
            .Left = cdTOGGLE_LEFT
            .top = dTop
            .Width = cdTOGGLE_WIDTH
            .Height = cdCTL_HEIGHT
            .Value = False
            .Caption = GetText("UFM_UFGRASGN_CTL_VLUE_GRPDEACTIVATE")
        End With
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".AddGroupRowControls", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The caption of a group row's toggle, from its state : pressed = deactivated, it
'                   offers to reactivate
'-- Prerequisites : none
'-- Invoked       : Me>UserForm_Activate, >ToggleGroupRow
'-- Args          : oToggle - the toggle button of the row
'----------------------------------------------------------
Private Sub ShowToggleCaption(ByVal oToggle As Object)

    On Error GoTo ErrH:

    If oToggle.Value Then
        oToggle.Caption = GetText("UFM_UFGRASGN_CTL_VLUE_GRPREACTIVATE")
    Else
        oToggle.Caption = GetText("UFM_UFGRASGN_CTL_VLUE_GRPDEACTIVATE")
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".ShowToggleCaption", Err.Description, Erl

End Sub
'----------------------------------------------------------
'-- Purpose       : The label and the group list of one top-level sector, in the sectors frame
'-- Prerequisites : the group rows are built
'-- Invoked       : Me>UserForm_Activate
'-- Args          : lIndex      - the row number, carried by the controls' names
'                   sLabel      - the sector label
'                   sParentedID - the sector ParentedID, held by the list's Tag
'                   lGroupRow   - its group row ; 0 = out of group
'----------------------------------------------------------
Private Sub AddSectorRow(ByVal lIndex As Long, ByVal sLabel As String, ByVal sParentedID As String, _
                         ByVal lGroupRow As Long)

    On Error GoTo ErrH:

Dim oCombo  As Object
Dim dTop    As Double

    dTop = cdROW_FIRSTTOP + (lIndex - 1) * cdSECTORROW_PITCH
    With Me.Controls(csCTL_SECTORSFRAME).Controls
        With .Add("Forms.Label.1", DynamicControlName(peLabelC, peSctAsgn, lIndex))
            .Left = cdCTL_LEFT
            .top = dTop + 2
            .Width = cdSECTORLABEL_WIDTH
            .Height = cdCTL_HEIGHT - 2
            .Caption = sLabel
        End With
        Set oCombo = .Add("Forms.ComboBox.1", DynamicControlName(peCmbBox, peSctAsgn, lIndex))
    End With
    With oCombo
        .Left = cdCOMBO_LEFT
        .top = dTop
        .Width = cdCOMBO_WIDTH
        .Height = cdCTL_HEIGHT
        .Style = fmStyleDropDownList
        .ColumnCount = 2
        .ColumnWidths = ";0"
        .TextColumn = 1
        .Tag = sParentedID
    End With
    FillSectorList oCombo, lGroupRow

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".AddSectorRow", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The "+" button, below the last group row ; the frame scrolls to it
'-- Prerequisites : none
'-- Invoked       : Me>UserForm_Activate, >AddGroupRow
'----------------------------------------------------------
Private Sub PlaceAddButton()

    On Error GoTo ErrH:

Dim dTop As Double

    dTop = cdROW_FIRSTTOP + clGroupRows * cdGROUPROW_PITCH
    Me.Controls(csCTL_ADDBUTTON).top = dTop
    Me.Controls(csCTL_ADDBUTTON).Left = cdCTL_LEFT
    Me.Controls(csCTL_GROUPSFRAME).ScrollHeight = dTop + cdGROUPROW_PITCH + cdROW_FIRSTTOP

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".PlaceAddButton", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The groups a sector list offers : the active rows, the row it points at even when
'                   deactivated, and the out-of-group entry last
'-- Prerequisites : the group rows are built
'-- Invoked       : Me>AddSectorRow, >RefreshAllSectorLists
'-- Args          : oCombo       - the sector list
'                   lSelectedRow - the group row to select ; 0 = out of group
'-- N.B           : column 1 shows the label, the hidden column 2 holds the group row
'----------------------------------------------------------
Private Sub FillSectorList(ByVal oCombo As Object, ByVal lSelectedRow As Long)

    On Error GoTo ErrH:

Dim lIndex  As Long
Dim lRow    As Long

    oCombo.Clear
    lIndex = -1
    For lRow = 1 To clGroupRows
        If (Not GroupToggle(lRow).Value) Or lRow = lSelectedRow Then
            oCombo.AddItem GroupLabelBox(lRow).Value
            oCombo.List(oCombo.ListCount - 1, 1) = CStr(lRow)
            If lRow = lSelectedRow Then lIndex = oCombo.ListCount - 1
        End If
    Next lRow
    oCombo.AddItem csOutOfGroupLabel
    oCombo.List(oCombo.ListCount - 1, 1) = "0"
    If lIndex = -1 Then lIndex = oCombo.ListCount - 1
    oCombo.ListIndex = lIndex

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".FillSectorList", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Every sector list again, each keeping its selection
'-- Prerequisites : the events are suspended by the caller
'-- Invoked       : Me>AddGroupRow, >ToggleGroupRow
'----------------------------------------------------------
Private Sub RefreshAllSectorLists()

    On Error GoTo ErrH:

Dim oCtrl As MSForms.control

    For Each oCtrl In Me.Controls(csCTL_SECTORSFRAME).Controls
        If TypeName(oCtrl) = "ComboBox" Then FillSectorList oCtrl, SelectedGroupRow(oCtrl)
    Next oCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".RefreshAllSectorLists", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The group row a sector list points at
'-- Prerequisites : the list is filled (Me>FillSectorList always selects an entry)
'-- Invoked       : Me>UserForm_QueryClose, >RefreshAllSectorLists
'-- Args          : oCombo - the sector list
'-- Returns       : the group row ; 0 = out of group
'----------------------------------------------------------
Private Function SelectedGroupRow(ByVal oCombo As Object) As Long

    On Error GoTo ErrH:

    SelectedGroupRow = CLng(oCombo.List(oCombo.ListIndex, 1))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".SelectedGroupRow", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The row number a control built at run time carries at the end of its name
'-- Prerequisites : the control was named by Me>DynamicControlName
'-- Invoked       : Me>RenameGroupRow
'-- Args          : oCtrl - the control
'-- Returns       : the row number
'----------------------------------------------------------
Private Function RowOfControl(ByVal oCtrl As MSForms.control) As Long

    On Error GoTo ErrH:

    RowOfControl = CLng(Right$(oCtrl.Name, 3))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".RowOfControl", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The label textbox of a group row
'-- Prerequisites : the row exists
'-- Invoked       : Me>AddGroupRow, >FillSectorList, >UserForm_QueryClose
'-- Args          : lRow - the row number
'----------------------------------------------------------
Private Function GroupLabelBox(ByVal lRow As Long) As Object
    Set GroupLabelBox = Me.Controls(DynamicControlName(peCTxBox, peGrpLabl, lRow))
End Function

'----------------------------------------------------------
'-- Purpose       : The toggle button of a group row ; pressed = deactivated
'-- Prerequisites : the row exists
'-- Invoked       : Me>AddGroupRow, >FillSectorList, >UserForm_QueryClose
'-- Args          : lRow - the row number
'----------------------------------------------------------
Private Function GroupToggle(ByVal lRow As Long) As Object
    Set GroupToggle = Me.Controls(DynamicControlName(peCTgBtn, peGrpTggl, lRow))
End Function

'----------------------------------------------------------
'-- Purpose       : The name of a control built at run time : type and function decoded by
'                   mxMapIDsHandler like any other, the row on three digits at the end
'-- Prerequisites : none
'-- Invoked       : Me>AddGroupRowControls, >AddSectorRow, >GroupLabelBox, >GroupToggle
'-- Args          : eType     - the control type
'                   eFunction - the control function
'                   lRow      - the row number
'-- Returns       : the name
'----------------------------------------------------------
Private Function DynamicControlName( _
    ByVal eType As peCTL_ALLUFS_CTLTYPES, _
    ByVal eFunction As peCTL_ALLUFS_CTLFCTNS, _
    ByVal lRow As Long) As String

    With ThisWorkbook.Maps.ActiveMap.MapIDsHandler
        DynamicControlName = .SetControlType(eType) & .IDsDefaultSeparator & .SetControlFunction(eFunction) & _
                             "_0_grpShp_" & Format$(lRow, "000")
    End With

End Function

'----------------------------------------------------------
'-- Purpose       : Wrapper for ThisWorkbook.Maps.MapsLocalizer.GetText function
'-- Prerequisites : None
'-- Invoked       : every procedure that shows a text
'-- Args          : sText - text ID ; sLang - language, the interface's when omitted
'-- Returns       : localized text
'----------------------------------------------------------
Private Function GetText(ByVal sText As String, Optional ByVal sLang As String = vbNullString) As String
    GetText = ThisWorkbook.Maps.MapsLocalizer.GetText(sText, sLang)
End Function


