VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ufReloadShapesAttributes 
   Caption         =   "Rétablir les propriétés de forme"
   ClientHeight    =   3490
   ClientLeft      =   50
   ClientTop       =   430
   ClientWidth     =   5830
   OleObjectBlob   =   "ufReloadShapesAttributes.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "ufReloadShapesAttributes"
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
' Class name    : ufReloadShapesAttributes
' Purpose       : UI to selectively reload shape formatting attributes : a grid, one row per family of
'                 shapes, one column per category, a checkbox where the family can reload the category
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' MxControls                            Collection                          Read Only   : collection of uf controls as mxControls
' UfI18nID                              peI18N_CONTAINER_NAMES              Read Only   : uf as peI18N_CONTAINER_NAME
'--------------------------------------

'--------------------------------------
' Events (UserForm)
'--------------------------------------
' Private UserForm_Initialize         ()                                                : uf initialization
' Private UserForm_Activate           ()                                                : uf activation : builds the sections, registers the mxUForm companion
' Private UserForm_QueryClose         (Cancel As Integer, CloseMode As Integer)         : uf closing : releases the controls
' Private UserForm_Terminate          ()                                                : uf termination : cleanup
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Private BuildGrid                   ()                                                : builds the grid, sizes the form
' Private AddGridRow                  (ByVal sRowKey As String, ByVal avCats As Variant, _
'                                      ByVal sngTop As Single)                          : one row : its head button, a cell per category
'--------------------------------------

Option Explicit

'----- Class properties variables
Private cpMxControls            As Collection

'----- Class variables
Private cbHasFormBeenActivated  As Boolean

'----- Class constants
Private Const csngGRID_MARGIN           As Single = 6
Private Const csngGRID_ROWHEAD          As Single = 130
Private Const csngGRID_COLWIDTH         As Single = 58
Private Const csngGRID_HEADHEIGHT       As Single = 30
Private Const csngGRID_ROWHEIGHT        As Single = 20
Private Const csngGRID_BOXSIZE          As Single = 12


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get MxControls() As Collection
    Set MxControls = cpMxControls
End Property

Public Property Get UfI18nID() As peI18N_CONTAINER_NAMES
    UfI18nID = peI18N_CONTAINER_NAME_UFSHAPESATTS
End Property


'----------------------------------------------------------
' Events (UserForm)
'----------------------------------------------------------

Private Sub UserForm_Initialize()

    On Error GoTo ErrH:

    If ThisWorkbook.Maps.ActiveMap Is Nothing Then Exit Sub

    Set cpMxControls = New Collection
    Set ThisWorkbook.Maps.ActiveMap.UForms.ActiveUForm = Me

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Initialize", Err.Description, Erl

End Sub

Private Sub UserForm_Activate()

    On Error GoTo ErrH:

Dim mxUf As mxUForm

    If ThisWorkbook.Maps.ActiveMap Is Nothing Then Exit Sub

    With ThisWorkbook.Maps.ActiveMap

        '-- re-activation : nothing to rebuild
        If cbHasFormBeenActivated Then
            Set .UForms.ActiveUForm = Me
            Exit Sub
        End If

        '-- creates & registers the mxUForm companion (instantiates the handler via .UserForm)
        Set mxUf = New mxUForm
        Set mxUf.UserForm = Me
        Set mxUf.Parent = .UForms
        Set mxUf.ParentMap = ThisWorkbook.Maps.ActiveMap
        .UForms.AddUForm mxUf

        .UForms(Me.Name).EventsEnabled = False

        BuildGrid

        ThisWorkbook.Maps.MapsLocalizer.LocalizeForm Me

        With .UForms(Me.Name)
            Set .UserFormMxControls = Me.MxControls
            .RegisterControlsAsMxControl Me.MxControls
            .EventsEnabled = True
        End With

        cbHasFormBeenActivated = True

    End With

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Activate", Err.Description, Erl

End Sub

'---- Unhooks the control event sinks while the controls are still alive. This form has no
'     other QueryClose logic : the procedure exists only for that. Doing it in Terminate
'     would issue a COM Unadvise on controls Unload has already destroyed
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)

    On Error Resume Next
    ThisWorkbook.Maps.ActiveMap.UForms(Me.Name).ReleaseControls
    On Error GoTo 0

End Sub

Private Sub UserForm_Terminate()

    On Error GoTo ErrH:

    With ThisWorkbook.Maps.ActiveMap.UForms
        .Remove Me.Name
        Set .ActiveUForm = Nothing
    End With

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Terminate", Err.Description, Erl

End Sub


'----------------------------------------------------------
'-- Purpose       : Builds the grid - a row per family of the map, a column per category - and sizes
'                   the form to it
'-- Prerequisites : an active map
'-- Invoked       : Me>UserForm_Activate
'-- Args          : none
'-- N.B           : the families : the types (sector labels included, serial 00), the series labels of
'                   each chart type, the backgrounds, the geocoded objects. The column heads are captioned
'                   by LocalizeForm, the row heads here
'----------------------------------------------------------
Private Sub BuildGrid()

    On Error GoTo ErrH:

Dim mxIDsH          As mxMapIDsHandler
Dim mxDShpType      As mxDataShapeType
Dim cRowKeys        As Collection
Dim avCats          As Variant
Dim vRowKey         As Variant
Dim sTypeID         As String
Dim sLblTokenID     As String
Dim sngTop          As Single
Dim sngWidth        As Single
Dim i               As Long

    Set mxIDsH = ThisWorkbook.Maps.ActiveMap.MapIDsHandler
    avCats = Array(peCatFont, peCatText, peCatFill, peCatLine, peCatPosn, peCatVisb, peCatLblC)

'---- the rows : the families present on the map
    Set cRowKeys = New Collection
    With ThisWorkbook.Maps.ActiveMap
        For Each mxDShpType In .DataShapeTypes
            sTypeID = mxDShpType.InstanceUID
            If Val(mxIDsH.GetIDSerialNumber(sTypeID)) > 0 Or mxIDsH.IsType(sTypeID, peSector, peLabel) Then
                cRowKeys.Add sTypeID
                sLblTokenID = mxIDsH.GetChartLabelTokenID(sTypeID)      '"" for a type that is no chart
                If Len(sLblTokenID) > 0 Then cRowKeys.Add sLblTokenID
            End If
        Next mxDShpType
        If .BackgroundShapes.Count > 0 Then cRowKeys.Add mxIDsH.SetSuffixBackgroundShapeSuffix()
        If .GeocodedShapes.Count > 0 Then cRowKeys.Add mxIDsH.SetSuffixGeocodedShapeSuffix()
    End With

'---- the column heads : each ticks its column
    For i = LBound(avCats) To UBound(avCats)
        With Me.Controls.Add("Forms.CommandButton.1", mxIDsH.SetControlPrefix(peCmdBtn, avCats(i)))
            .Left = csngGRID_MARGIN + csngGRID_ROWHEAD + (i - LBound(avCats)) * csngGRID_COLWIDTH
            .top = csngGRID_MARGIN
            .Width = csngGRID_COLWIDTH - 2
            .Height = csngGRID_HEADHEIGHT
            .WordWrap = True
        End With
    Next i

'---- the rows
    sngTop = csngGRID_MARGIN + csngGRID_HEADHEIGHT + 4
    For Each vRowKey In cRowKeys
        AddGridRow CStr(vRowKey), avCats, sngTop
        sngTop = sngTop + csngGRID_ROWHEIGHT
    Next vRowKey

'---- the button, right-aligned under the grid ; the form sized to the whole
    sngWidth = csngGRID_ROWHEAD + (UBound(avCats) - LBound(avCats) + 1) * csngGRID_COLWIDTH
    With Me.Controls("CmdBtn_LoadFmt")
        .Width = 150
        .Height = 24
        .Left = csngGRID_MARGIN + sngWidth - .Width
        .top = sngTop + 8
        sngTop = .top + .Height
    End With
    Me.Width = Me.Width - Me.InsideWidth + sngWidth + 2 * csngGRID_MARGIN
    Me.Height = Me.Height - Me.InsideHeight + sngTop + csngGRID_MARGIN

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".BuildGrid", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Adds one row of the grid : its head button (the family's label, ticks the row), then
'                   a cell per category - a checkbox where the family reloads it, a dot elsewhere
'-- Prerequisites : an active map
'-- Invoked       : Me>BuildGrid
'-- Args          : sRowKey - the family (a type, a chart-label token, the background or geocoded suffix)
'                   avCats  - the categories, in column order
'                   sngTop  - the row's top
'-- N.B           : the checkbox names end with the row key, which mxUfCtrlEventsHReloadShpAttribs>
'                   ApplyReload reads back (mxMapIDsHandler>GetControlNameTail)
'----------------------------------------------------------
Private Sub AddGridRow(ByVal sRowKey As String, ByVal avCats As Variant, ByVal sngTop As Single)

    On Error GoTo ErrH:

Dim mxIDsH          As mxMapIDsHandler
Dim lReloadable     As peFCT_UFRLDA_CATGRIES_OPTIONS
Dim sCaption        As String
Dim sNoLocTag       As String
Dim sngLeft         As Single
Dim i               As Long

    Set mxIDsH = ThisWorkbook.Maps.ActiveMap.MapIDsHandler
    lReloadable = ThisWorkbook.Maps.ActiveMap.MapShapes.ReloadableCategories(sRowKey)
    sNoLocTag = ThisWorkbook.Maps.MapsLocalizer.NoLocalizationTag

'---- the row head
    sCaption = mxIDsH.GetLabelFromSuffix(mxIDsH.GetDataShapeTypeFromID(sRowKey))
    If Len(sCaption) = 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, Me.Name & ".AddGridRow", "No label for the family " & sRowKey
    With Me.Controls.Add("Forms.CommandButton.1", mxIDsH.SetControlPrefix(peCmdBtn, peSlctAtt) & sRowKey)
        .Left = csngGRID_MARGIN
        .top = sngTop
        .Width = csngGRID_ROWHEAD - 4
        .Height = csngGRID_ROWHEIGHT - 2
        .Caption = sCaption
        .Tag = sNoLocTag
    End With

'---- the cells
    For i = LBound(avCats) To UBound(avCats)
        sngLeft = csngGRID_MARGIN + csngGRID_ROWHEAD + (i - LBound(avCats)) * csngGRID_COLWIDTH
        If (lReloadable And ThisWorkbook.Maps.ActiveMap.MapShapes.CategoryBitOfFunction( _
                                mxIDsH.SetControlFunction(avCats(i)))) <> 0 Then
            With Me.Controls.Add("Forms.CheckBox.1", mxIDsH.SetControlPrefix(peChkBox, avCats(i)) & sRowKey)
                .Left = sngLeft + (csngGRID_COLWIDTH - csngGRID_BOXSIZE) / 2
                .top = sngTop + 2
                .Width = csngGRID_BOXSIZE + 2
                .Height = csngGRID_ROWHEIGHT - 4
                .Caption = vbNullString
                .Tag = sNoLocTag
            End With
        Else
            '-- a CLabel : LocalizeForm leaves it alone
            With Me.Controls.Add("Forms.Label.1", mxIDsH.SetControlPrefix(peCLabel, avCats(i)) & sRowKey)
                .Left = sngLeft
                .top = sngTop + 3
                .Width = csngGRID_COLWIDTH
                .Height = csngGRID_ROWHEIGHT - 4
                .Caption = Chr$(183)                'middle dot : no effect for this family
                .TextAlign = fmTextAlignCenter
                .ForeColor = RGB(150, 150, 150)
            End With
        End If
    Next i

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".AddGridRow", Err.Description, Erl

End Sub


