VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ufSvgImportWizard 
   Caption         =   "ufSvgImportWizard"
   ClientHeight    =   9440.001
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   8380.001
   OleObjectBlob   =   "ufSvgImportWizard.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "ufSvgImportWizard"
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
' Class name    : ufSvgImportWizard
' Purpose       : collects, in one modal page, every input of an interactive SVG import into a map
'                 source - the SVG files, the level labels, the background frame, an optional
'                 mapshaper labels CSV, and the georeferencing, gathered by ufSourceGeoreferencing
'                 which this form opens, or declined here - and sums up in one read-out what will be imported and
'                 what still blocks. It collects and writes nothing : forms collect, the caller
'                 writes. mxMapsSvgImport>ImportSvgInteractive reads the collection once the form
'                 is closed, then runs the import under ufProgressBar
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Private Enum ceFCT_SVGIMP_GREFRNGS                                                    : what the georeferencing step has produced
'--------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' UfI18nID                              peI18N_CONTAINER_NAMES              Read Only   : uf as peI18N_CONTAINER_NAME
' Confirmed                             Boolean                             Read Only   : Import was pressed : the collection may be read
' SvgPaths                              Variant                             Read Only   : the listed SVG paths, in list order ; Empty when none
' LevelLabels                           String                              Read Only   : the level labels, "|"-separated as ImportSvgToMapSource takes them
' WithFrame                             Boolean                             Read Only   : a background frame is wanted
' LabelsCsvPath                         String                              Read Only   : the mapshaper labels CSV, "" when none
' SvgText                               String                              Read Only   : the text of the first SVG, read once for the whole import
' InfoText                              String                              Read Only   : the mapshaper "-info" that calibrates ; "" when declined
' GeocodingWanted                       Boolean                             Read Only   : the dump holds bounds and geocoding was kept
'--------------------------------------

'--------------------------------------
' Events (UserForm)
'--------------------------------------
' Private UserForm_Activate             ()                                              : uf activation : localizes, then sums up an empty collection
' Private UserForm_QueryClose           (Cancel As Integer, CloseMode As Integer)       : uf closing : the window's X is a cancel, and only hides
'--------------------------------------

'--------------------------------------
' Events (Controls)
'--------------------------------------
' Private CmdBtn_AddSvgs_Click          ()                                              : picks SVG files, checks their shape, appends the ones not listed yet
' Private CmdBtn_DelSvgs_Click          ()                                              : drops the selected files
' Private CmdBtn_UpSvgFl_Click          ()                                              : promotes the selected file - the first one gives the frame
' Private CmdBtn_PickCsv_Click          ()                                              : picks the labels CSV
' Private CmdBtn_NoLbCsv_Click          ()                                              : forgets the labels CSV
' Private CmdBtn_GetGRef_Click          ()                                              : opens ufSourceGeoreferencing and keeps what it collected
' Private CmdBtn_NoGRef_Click           ()                                              : declines the georeferencing, without opening ufSourceGeoreferencing
' Private ChkBox_AddFram_Change         ()                                              : background frame toggled : sums up
' Private CTxBox_LvlLbl1_Change         ()                                              : level 1 label typed : sums up
' Private CTxBox_LvlLbl2_Change         ()                                              : level 2 label typed : sums up
' Private CTxBox_LvlLbl3_Change         ()                                              : level 3 label typed : sums up
' Private CTxBox_LvlLbl4_Change         ()                                              : level 4 label typed : sums up
' Private CmdBtn_RunImpt_Click          ()                                              : confirms : hands the collection to the caller
' Private CmdBtn_CnclImp_Click          ()                                              : cancels : closes with nothing collected
' Private CmdBtn_ShwHelp_Click          ()                                              : opens the user documentation on the chapter of this form
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Private PickSourceFile                (ByVal sFilter As String, ByVal sTitle As String, _
'                                        ByVal bMultiSelect As Boolean) As Variant      : the one file dialog of this form, on the remembered folder
' Private IsAlreadyListed               (ByVal sPath As String) As Boolean              : the path already sits in the list
' Private InvalidateGeoreferencing      ()                                              : drops what was georeferenced when the first SVG changed
' Private RefreshSummary                ()                                              : the whole state of the collection, and the Import gate
' Private GetText                       (ByVal sText As String) As String               : wrapper for ThisWorkbook.Maps.MapsLocalizer.GetText function
'--------------------------------------

Option Explicit

'---- Class enums
'     What the georeferencing step has produced. 'None' blocks the import : a source is georeferenced, or explicitly goes without
Private Enum ceFCT_SVGIMP_GREFRNGS
    ceFCT_SVGIMP_GREFRNGS_NONE = 0
    ceFCT_SVGIMP_GREFRNGS_SET
    ceFCT_SVGIMP_GREFRNGS_DECLINED
End Enum

'---- Class constants
'     The designer holds one label + text box pair per possible level (LabelC_LvlNum<row>,
'     CTxBox_LvlLbl<row>), all four always visible : the depth of the IDs is not parsed yet when this
'     form is filled. ciMAX_LEVELS is the twin of mxMapIDsHandler ciOBJ_MAXLEVELCOUNT, a Private Const
Private Const ciMAX_LEVELS      As Integer = 4
Private Const csFILTER_SVG      As String = "SVG (*.svg),*.svg"
Private Const csFILTER_CSV      As String = "CSV (*.csv;*.txt),*.csv;*.txt"
'     the chapter of the user documentation that explains this form (NodeID column of UserDoc)
Private Const csHELP_CHAPTER    As String = "C.2.4.3"
'     the list shows the file name and keeps the full path in a hidden second column : a full path
'     shown in a 276 pt box gets clipped where it matters, on its tail
Private Const clCOL_FILENAME    As Long = 0
Private Const clCOL_FULLPATH    As Long = 1

'---- Class variables
Private cbLocalized             As Boolean      'localize once : Activate fires again on every Show
Private cbConfirmed             As Boolean      'Import was pressed : the caller may read the collection
Private ceGeoState              As ceFCT_SVGIMP_GREFRNGS
Private csSvgSource             As String       'the file csSvgText was read from : the cache guard
Private csSvgText               As String       'the first SVG, whole - read once, used twice
Private csGeoInfo               As String       'the "-info" that calibrates ; "" when declined
Private csGeoLabel              As String       'the projection label ufSourceGeoreferencing detected
Private cbGeocoding             As Boolean      'geocoding kept, bounds being there


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get UfI18nID() As peI18N_CONTAINER_NAMES
    UfI18nID = peI18N_CONTAINER_NAME_UFSVGIMPORT
End Property

Public Property Get Confirmed() As Boolean
    Confirmed = cbConfirmed
End Property

'----------------------------------------------------------
'-- Purpose       : The SVG paths in list order - the first one gives the frame viewBox and
'                   calibrates the georeferencing
'-- Returns       : a 0-based array of paths ; Empty when the list is empty
'-- N.B           : reading row by row is what the volume rule forbids at volume : this list holds
'                   one file per level, four at the most
'----------------------------------------------------------
Public Property Get SvgPaths() As Variant

Dim asPaths()   As String
Dim i           As Long

    If Me.CLstBx_SvgFils.ListCount = 0 Then Exit Property

    ReDim asPaths(0 To Me.CLstBx_SvgFils.ListCount - 1)
    For i = 0 To Me.CLstBx_SvgFils.ListCount - 1
        asPaths(i) = CStr(Me.CLstBx_SvgFils.List(i, clCOL_FULLPATH))
    Next i

    SvgPaths = asPaths

End Property

'----------------------------------------------------------
'-- Purpose       : The level labels, "|"-separated as ImportSvgToMapSource splits them
'-- Returns       : the filled rows, in order, stopping at the first empty one
'-- N.B           : a hole would shift every deeper level, since the label of a sector's level is
'                   read at the index its ID depth gives
'----------------------------------------------------------
Public Property Get LevelLabels() As String

Dim sLabels     As String
Dim sLabel      As String
Dim i           As Integer

    For i = 1 To ciMAX_LEVELS
        sLabel = Trim$(Me.Controls("CTxBox_LvlLbl" & i).Text)
        If Len(sLabel) = 0 Then Exit For
        If Len(sLabels) > 0 Then sLabels = sLabels & "|"
        sLabels = sLabels & sLabel
    Next i

    LevelLabels = sLabels

End Property

Public Property Get WithFrame() As Boolean
    WithFrame = Me.ChkBox_AddFram.Value
End Property

Public Property Get LabelsCsvPath() As String
    LabelsCsvPath = Trim$(Me.CTxBox_LblsCsv.Text)
End Property

'-- the three below are the georeferencing the caller writes : the text of the first SVG, the dump
'   that calibrates it, and whether geocoding was kept. InfoText is empty on a declined
'   georeferencing, which the Import gate has made a deliberate act
Public Property Get SvgText() As String
    SvgText = csSvgText
End Property

Public Property Get InfoText() As String
    InfoText = csGeoInfo
End Property

Public Property Get GeocodingWanted() As Boolean
    GeocodingWanted = cbGeocoding
End Property


'----------------------------------------------------------
' Events (UserForm)
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Localizes the form, then sums up a collection that is still empty
'-- Prerequisites : none - this form takes nothing between Load and Show
'-- Invoked       : event
'----------------------------------------------------------
Private Sub UserForm_Activate()

    On Error GoTo ErrH:

    If cbLocalized Then Exit Sub

    ThisWorkbook.Maps.MapsLocalizer.LocalizeForm Me
    cbLocalized = True
    RefreshSummary

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Activate", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Turns the window's X into a cancel that only hides the form
'-- Prerequisites : none
'-- Invoked       : event
'-- N.B           : here the form collects and the caller writes : its state must survive the return of
'                   .Show, for ImportSvgInteractive to read it, so the form is hidden, not unloaded.
'                   cbConfirmed stays False, as when the form is closed by the X, and the caller unloads
'                   it
'----------------------------------------------------------
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)

    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Me.Hide
    End If

End Sub


'----------------------------------------------------------
' Events (Controls)
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Picks SVG files, checks the shape of each, and appends those not listed yet
'-- Prerequisites : none
'-- Invoked       : event
'-- N.B           : one file per level, and the SVGs of one mapshaper session must share their projection.
'                   A file already listed is silently skipped, it would write its sectors twice
'-- N.B           : the shape is checked here, at the pick, by mxMapsSvgImport>CheckSvgFormat : a
'                   refused file is not listed, and says why ; a warned one is listed, and says what
'                   the import will lose.
'-- N.B           : every picked file is read whole for the check, and read again by the import : the
'                   cache of Me>SvgText serves the first file only
'----------------------------------------------------------
Private Sub CmdBtn_AddSvgs_Click()

    On Error GoTo ErrH:

Dim vPicked     As Variant
Dim vFile       As Variant
Dim sPath       As String
Dim sDetail     As String
Dim eCheck      As peOBJ_SVGIMP_CHECKS

    vPicked = PickSourceFile(csFILTER_SVG, GetText("RBN_CSTRIBBN_MSG_TITL_PICKSVG"), True)
    If Not IsArray(vPicked) Then Exit Sub

    For Each vFile In vPicked
        sPath = CStr(vFile)
        If Not IsAlreadyListed(sPath) Then
            eCheck = ThisWorkbook.Maps.MapsSvgImport.CheckSvgFormat(fmodFilesFunctions.ReadWholeFile(sPath), sDetail)
            If eCheck = peOBJ_SVGIMP_CHECK_REFUSED Then
                MsgBox GetText("MBX_USRWARNG_MSG_TEXT_SVGREFUSED") & vbCrLf & vbCrLf & _
                       fmodFilesFunctions.FileOfPath(sPath) & vbCrLf & sDetail, _
                       vbExclamation, GetText("MBX_USRWARNG_MSG_TITL_SVGREFUSED")
            Else
                If eCheck = peOBJ_SVGIMP_CHECK_WARNED Then _
                    MsgBox GetText("MBX_USRWARNG_MSG_TEXT_SVGWARNED") & vbCrLf & vbCrLf & _
                           fmodFilesFunctions.FileOfPath(sPath) & vbCrLf & sDetail, _
                           vbInformation, GetText("MBX_USRWARNG_MSG_TITL_SVGWARNED")
                With Me.CLstBx_SvgFils
                    .AddItem fmodFilesFunctions.FileOfPath(sPath)
                    .List(.ListCount - 1, clCOL_FULLPATH) = sPath
                End With
            End If
        End If
    Next vFile

    RefreshSummary

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".CmdBtn_AddSvgs_Click", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Drops every selected file from the list
'-- Prerequisites : none
'-- Invoked       : event
'-- N.B           : walked backward : removing a row shifts every index above it
'----------------------------------------------------------
Private Sub CmdBtn_DelSvgs_Click()

    On Error GoTo ErrH:

Dim i As Long

    For i = Me.CLstBx_SvgFils.ListCount - 1 To 0 Step -1
        If Me.CLstBx_SvgFils.Selected(i) Then Me.CLstBx_SvgFils.RemoveItem i
    Next i

    RefreshSummary

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".CmdBtn_DelSvgs_Click", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Moves the first selected file up one place, the selection following it
'-- Prerequisites : none
'-- Invoked       : event
'-- N.B           : only the first row of the list has a meaning of its own : it gives the frame
'                   viewBox and calibrates the georeferencing. The level of a sector comes from the
'                   depth of its ID, never from the file order
'----------------------------------------------------------
Private Sub CmdBtn_UpSvgFl_Click()

    On Error GoTo ErrH:

Dim i       As Long
Dim sName   As String
Dim sPath   As String

    For i = 1 To Me.CLstBx_SvgFils.ListCount - 1
        If Me.CLstBx_SvgFils.Selected(i) Then
            With Me.CLstBx_SvgFils
                sName = CStr(.List(i, clCOL_FILENAME))
                sPath = CStr(.List(i, clCOL_FULLPATH))
                .RemoveItem i
                .AddItem sName, i - 1
                .List(i - 1, clCOL_FULLPATH) = sPath
                .Selected(i - 1) = True
            End With
            RefreshSummary
            Exit Sub
        End If
    Next i

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".CmdBtn_UpSvgFl_Click", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Picks the optional mapshaper labels CSV
'-- Prerequisites : none
'-- Invoked       : event
'-- N.B           : the box is locked : a path in it can only come from this dialog, so it exists.
'                   The file is read by the caller, once the form is closed - this form collects
'----------------------------------------------------------
Private Sub CmdBtn_PickCsv_Click()

    On Error GoTo ErrH:

Dim vPicked As Variant

    vPicked = PickSourceFile(csFILTER_CSV, GetText("RBN_CSTRIBBN_MSG_TITL_PICKLABELS"), False)
    If VarType(vPicked) = vbString Then Me.CTxBox_LblsCsv.Text = CStr(vPicked)
    RefreshSummary

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".CmdBtn_PickCsv_Click", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Forgets the labels CSV - the only way out of a locked box
'-- Prerequisites : none
'-- Invoked       : event
'----------------------------------------------------------
Private Sub CmdBtn_NoLbCsv_Click()

    On Error GoTo ErrH:

    Me.CTxBox_LblsCsv.Text = vbNullString
    RefreshSummary

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".CmdBtn_NoLbCsv_Click", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Opens ufSourceGeoreferencing on the first SVG and keeps what it collected -
'                   the dump that calibrates, its projection label, the geocoding choice ; or,
'                   when nothing calibrates and the user confirmed it, a declined georeferencing
'-- Prerequisites : the button is enabled, which takes at least one SVG file
'-- Invoked       : event
'-- N.B           : modal on modal is allowed - what #401 forbids is a modeless form under a modal.
'                   Nothing is written : the dump travels to ImportSvgInteractive, which applies it
'                   after the rows are in, through the very procedure the scripted import shares
'-- N.B           : the first SVG is read whole, and cached : the caller takes the same text back through
'                   Me>SvgText, so a 34 MB file is read once for the whole import
'----------------------------------------------------------
Private Sub CmdBtn_GetGRef_Click()

    On Error GoTo ErrH:

    If Len(csSvgText) = 0 Then
        csSvgSource = CStr(Me.CLstBx_SvgFils.List(0, clCOL_FULLPATH))
        csSvgText = fmodFilesFunctions.ReadWholeFile(csSvgSource)
    End If

    Load ufSourceGeoreferencing
    
    With ufSourceGeoreferencing
    .SvgText = csSvgText
    .InfoText = csGeoInfo      'a previous pass comes back as it was left
    .Show
    If .Confirmed Then
        csGeoLabel = .ProjectionLabel
        If .Calibrates Then
            csGeoInfo = .InfoText
            cbGeocoding = .GeocodingWanted
            ceGeoState = ceFCT_SVGIMP_GREFRNGS_SET
        Else
            csGeoInfo = vbNullString
            cbGeocoding = False
            ceGeoState = ceFCT_SVGIMP_GREFRNGS_DECLINED
        End If
    End If
    End With
    
    Unload ufSourceGeoreferencing

    RefreshSummary

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".CmdBtn_GetGRef_Click", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Declines the georeferencing without opening ufSourceGeoreferencing : the way
'                   out for an SVG that comes without a mapshaper "-info"
'-- Prerequisites : the button is enabled, which takes at least one SVG file
'-- Invoked       : event
'-- N.B           : csSvgSource takes the first file : InvalidateGeoreferencing compares it with the
'                   head of the list, and left empty it would reset the state at the very next
'                   RefreshSummary. csSvgText is left as it is - empty, or the text of that same
'                   file : the guard has just run, so the cache stays honest either way
'----------------------------------------------------------
Private Sub CmdBtn_NoGRef_Click()

    On Error GoTo ErrH:

    If MsgBox(GetText("MBX_USRWARNG_MSG_TEXT_GEOREFCONFIRMNONE"), vbQuestion + vbOKCancel) <> vbOK Then Exit Sub

    csSvgSource = CStr(Me.CLstBx_SvgFils.List(0, clCOL_FULLPATH))
    csGeoInfo = vbNullString
    csGeoLabel = vbNullString
    cbGeocoding = False
    ceGeoState = ceFCT_SVGIMP_GREFRNGS_DECLINED

    RefreshSummary

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".CmdBtn_NoGRef_Click", Err.Description, Erl

End Sub

'-- the five handlers below only sum up : RefreshSummary carries its own error handler
Private Sub ChkBox_AddFram_Change()
    RefreshSummary
End Sub

Private Sub CTxBox_LvlLbl1_Change()
    RefreshSummary
End Sub

Private Sub CTxBox_LvlLbl2_Change()
    RefreshSummary
End Sub

Private Sub CTxBox_LvlLbl3_Change()
    RefreshSummary
End Sub

Private Sub CTxBox_LvlLbl4_Change()
    RefreshSummary
End Sub

'----------------------------------------------------------
'-- Purpose       : Confirms the collection : the caller may read it
'-- Prerequisites : the button is enabled, which RefreshSummary alone decides
'-- Invoked       : event
'-- N.B           : Me.Hide, not Unload : see Me>UserForm_QueryClose
'----------------------------------------------------------
Private Sub CmdBtn_RunImpt_Click()
    cbConfirmed = True
    Me.Hide
End Sub

'----------------------------------------------------------
'-- Purpose       : Cancels : closes with nothing collected
'-- Prerequisites : none
'-- Invoked       : event
'----------------------------------------------------------
Private Sub CmdBtn_CnclImp_Click()
    Me.Hide
End Sub

'----------------------------------------------------------
'-- Purpose       : Opens the user documentation on the chapter that explains this form
'-- Prerequisites : none
'-- Invoked       : event
'----------------------------------------------------------
Private Sub CmdBtn_ShwHelp_Click()

    On Error GoTo ErrH:

    ufUserDocumentation.ShowChapter csHELP_CHAPTER

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".CmdBtn_ShwHelp_Click", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : The one file dialog of this form : opens on the folder of the last pick, and
'                   remembers the folder of this one
'-- Prerequisites : none
'-- Invoked       : Me>CmdBtn_AddSvgs_Click, >CmdBtn_PickCsv_Click
'-- Args          : sFilter      - GetOpenFilename filter
'                   sTitle       - the dialog title
'                   bMultiSelect - True to allow several files
'-- Returns       : GetOpenFilename's own result : False when cancelled, a String, or a 1-based
'                   array of Strings under bMultiSelect
'-- N.B           : the remembered folder outlives Excel because it is kept in the default user
'                   library, the only durable home of a user choice - the .xlam is replaced at
'                   every version. Written here and nowhere else : ufSourceGeoreferencing only
'                   reads it, its -info sitting in the folder these picks have just recorded
'----------------------------------------------------------
Private Function PickSourceFile(ByVal sFilter As String, ByVal sTitle As String, _
                                ByVal bMultiSelect As Boolean) As Variant

    On Error GoTo ErrH:

Dim vPicked     As Variant
Dim sFirst      As String

    vPicked = fmodFilesFunctions.PickFileToOpen(sFilter, sTitle, _
                  ThisWorkbook.Maps.MapsLibraries.ReadUserSetting(peOBJ_MXTPES_LIBSTNG_LASTIMPORTFOLDER), _
                  bMultiSelect)

    If IsArray(vPicked) Then
        sFirst = CStr(vPicked(LBound(vPicked)))
    ElseIf VarType(vPicked) = vbString Then
        sFirst = CStr(vPicked)
    End If

    If Len(sFirst) > 0 Then _
        ThisWorkbook.Maps.MapsLibraries.SaveUserSetting peOBJ_MXTPES_LIBSTNG_LASTIMPORTFOLDER, _
            fmodFilesFunctions.FolderOfPath(sFirst)

    PickSourceFile = vPicked

    Exit Function

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".PickSourceFile", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Tests whether a path already sits in the list
'-- Prerequisites : none
'-- Invoked       : Me>CmdBtn_AddSvgs_Click
'-- Args          : sPath - the full path to look for
'-- Returns       : Boolean
'-- N.B           : compared case-insensitively : two Windows paths differing by case name the
'                   same file
'----------------------------------------------------------
Private Function IsAlreadyListed(ByVal sPath As String) As Boolean

Dim i           As Long

    For i = 0 To Me.CLstBx_SvgFils.ListCount - 1
        If StrComp(CStr(Me.CLstBx_SvgFils.List(i, clCOL_FULLPATH)), sPath, vbTextCompare) = 0 Then
            IsAlreadyListed = True
            Exit Function
        End If
    Next i

End Function

'----------------------------------------------------------
'-- Purpose       : Drops the whole georeferencing collection when the first SVG is not the one it was
'                   computed on
'-- Prerequisites : none
'-- Invoked       : Me>RefreshSummary - the single door every list change goes through
'-- N.B           : the calibration ties a dump to one drawing : a file promoted, dropped or added
'                   in first place makes what was collected describe another SVG. Adding a deeper
'                   level changes nothing, and the guard sees it - it compares the first path only
'----------------------------------------------------------
Private Sub InvalidateGeoreferencing()

Dim sFirst      As String

    If Me.CLstBx_SvgFils.ListCount > 0 Then sFirst = CStr(Me.CLstBx_SvgFils.List(0, clCOL_FULLPATH))
    If StrComp(sFirst, csSvgSource, vbTextCompare) = 0 Then Exit Sub

    csSvgSource = vbNullString
    csSvgText = vbNullString
    csGeoInfo = vbNullString
    csGeoLabel = vbNullString
    cbGeocoding = False
    ceGeoState = ceFCT_SVGIMP_GREFRNGS_NONE

End Sub

'----------------------------------------------------------
'-- Purpose       : The whole state of the collection in one read-out, and the gate of the Import
'                   button : this single-page form has no step list, the summary is it
'-- Prerequisites : none
'-- Invoked       : Me>UserForm_Activate, >CmdBtn_AddSvgs_Click, >CmdBtn_DelSvgs_Click,
'                   >CmdBtn_UpSvgFl_Click, >CmdBtn_PickCsv_Click, >CmdBtn_NoLbCsv_Click,
'                   >CmdBtn_GetGRef_Click, >CmdBtn_NoGRef_Click, >ChkBox_AddFram_Change,
'                   >CTxBox_LvlLbl1_Change to >CTxBox_LvlLbl4_Change
'-- N.B           : displays its own errors instead of raising : it is the leaf of twelve event
'                   handlers, which would otherwise each need a handler for one statement
'----------------------------------------------------------
Private Sub RefreshSummary()

    On Error GoTo ErrH:

Dim sText       As String
Dim sCsv        As String
Dim lFiles      As Long
Dim lLabels     As Long

    InvalidateGeoreferencing            'every list change passes here

    lFiles = Me.CLstBx_SvgFils.ListCount
    If Len(Me.LevelLabels) > 0 Then lLabels = UBound(Split(Me.LevelLabels, "|")) + 1
    sCsv = Me.LabelsCsvPath

'---- the files, and which one the frame and the calibration will come from
    If lFiles = 0 Then
        sText = GetText("UFM_UFSVGIMP_MSG_TEXT_NOSVG")
    Else
        sText = lFiles & " " & GetText("UFM_UFSVGIMP_MSG_TEXT_FILESPICKED") & vbCrLf & _
                GetText("UFM_UFSVGIMP_MSG_TEXT_FRAMEFROM") & " " & _
                CStr(Me.CLstBx_SvgFils.List(0, clCOL_FILENAME))
    End If

'---- the level labels : one file per level is the rule, but a combo SVG may hold several levels,
'     so a mismatch is reported, never blocking
    sText = sText & vbCrLf
    If lLabels = 0 Then
        sText = sText & GetText("UFM_UFSVGIMP_MSG_TEXT_NOLABEL")
    Else
        sText = sText & lLabels & " " & GetText("UFM_UFSVGIMP_MSG_TEXT_LABELSGIVEN")
        If lFiles > 0 And lLabels <> lFiles Then _
            sText = sText & " " & GetText("UFM_UFSVGIMP_MSG_TEXT_LVLCOUNTWARN")
    End If

'---- the background frame
    sText = sText & vbCrLf
    If Me.WithFrame Then
        sText = sText & GetText("UFM_UFSVGIMP_MSG_TEXT_WITHFRAME")
    Else
        sText = sText & GetText("UFM_UFSVGIMP_MSG_TEXT_WITHOUTFRAME")
    End If

'---- the labels CSV : without it, every sector keeps its code for label
    sText = sText & vbCrLf
    If Len(sCsv) = 0 Then
        sText = sText & GetText("UFM_UFSVGIMP_MSG_TEXT_NOCSV")
    Else
        sText = sText & fmodFilesFunctions.FileOfPath(sCsv)
    End If

'---- the georeferencing : set, declined, or still to be gone through
    sText = sText & vbCrLf
    Select Case ceGeoState
        Case ceFCT_SVGIMP_GREFRNGS_SET
            sText = sText & GetText("UFM_UFSVGIMP_MSG_TEXT_GEOREFSET") & " " & csGeoLabel
        Case ceFCT_SVGIMP_GREFRNGS_DECLINED
            sText = sText & GetText("UFM_UFSVGIMP_MSG_TEXT_GEOREFNO")
        Case Else
            sText = sText & GetText("UFM_UFSVGIMP_MSG_TEXT_GEOREFNONE")
    End Select

    Me.CLabel_Summary.Caption = sText

'---- the gates : georeferencing takes at least one SVG to evaluate, and the import takes files,
'     labels, and a georeferencing step gone through - set or declined, never left open
    Me.CmdBtn_GetGRef.Enabled = (lFiles > 0)
    Me.CmdBtn_NoGRef.Enabled = (lFiles > 0)
    Me.CmdBtn_RunImpt.Enabled = (lFiles > 0 And lLabels > 0 And ceGeoState <> ceFCT_SVGIMP_GREFRNGS_NONE)

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".RefreshSummary", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Wrapper for ThisWorkbook.Maps.MapsLocalizer.GetText function
'-- Prerequisites : None
'-- Invoked       : Me>CmdBtn_AddSvgs_Click, >CmdBtn_PickCsv_Click, >CmdBtn_NoGRef_Click, >RefreshSummary
'-- Args          : text ID
'-- Returns       : localized text
'----------------------------------------------------------
Private Function GetText(ByVal sText As String) As String
    GetText = ThisWorkbook.Maps.MapsLocalizer.GetText(sText)
End Function


