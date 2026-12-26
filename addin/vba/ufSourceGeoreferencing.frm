VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ufSourceGeoreferencing 
   Caption         =   "Géoréférencement de la source"
   ClientHeight    =   6740
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   5690
   OleObjectBlob   =   "ufSourceGeoreferencing.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "ufSourceGeoreferencing"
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
' Class name    : ufSourceGeoreferencing
' Purpose       : evaluates the mapshaper "-info" of a map source being imported : reads the dump
'                 (pasted or loaded) and shows what it yields - the detected projection, whether it
'                 calibrates the drawing, the WGS84 bounds. It collects and writes nothing :
'                 ufSvgImportWizard opens it and keeps what it gathered, mxMapsSvgImport>
'                 ImportSvgInteractive writes it through ApplySvgGeoreferencing once the rows are
'                 in - the procedure the scripted import shares. The projection is detected, never
'                 chosen ; geocoding is a capability, offered only when the dump calibrates the
'                 drawing and holds bounds ; a dump that does not calibrate is a declined
'                 georeferencing, confirmed out loud
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' UfI18nID                              peI18N_CONTAINER_NAMES              Read Only   : uf as peI18N_CONTAINER_NAME
' SvgText                               String                              Read-Write  : the SVG text the -info describes ; set between Load and Show
' InfoText                              String                              Read-Write  : the "-info" ; seeded between Load and Show, read back from the box without its command lines
' Confirmed                             Boolean                             Read Only   : Validate was pressed : the collection may be read
' Calibrates                            Boolean                             Read Only   : the dump calibrates the drawing - set, as opposed to declined
' ProjectionLabel                       String                              Read Only   : the projection detected, "" when none
' GeocodingWanted                       Boolean                             Read Only   : bounds are there and geocoding was kept
'--------------------------------------

'--------------------------------------
' Events (UserForm)
'--------------------------------------
' Private UserForm_Activate             ()                                              : uf activation : localizes, then waits for an -info
' Private UserForm_QueryClose           (Cancel As Integer, CloseMode As Integer)       : uf closing : the window's X is a cancel, and only hides
'--------------------------------------

'--------------------------------------
' Events (Controls)
'--------------------------------------
' Private CTxBox_ProjInf_Change         ()                                              : -info pasted or loaded : evaluates it
' Private CmdBtn_LoadInf_Click          ()                                              : loads an -info file into the text box
' Private CmdBtn_VldGRef_Click          ()                                              : validates - or confirms going without - and hands the collection back
' Private CmdBtn_ShwHelp_Click          ()                                              : opens the user documentation on the chapter of this form
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Private EvaluateInfo                  ()                                              : dry run of the -info : status, bounds, geocoding offer
' Private WithoutCommandLines           (ByVal sInfo As String) As String               : the -info without the commands that the web console echoes
' Private GetText                       (ByVal sText As String) As String               : wrapper for ThisWorkbook.Maps.MapsLocalizer.GetText function
'--------------------------------------

Option Explicit

'---- Class constants
'     the chapter of the user documentation that explains this form (NodeID column of UserDoc)
Private Const csHELP_CHAPTER            As String = "C.2.4.2"

'---- Class variables
Private cbLocalized                     As Boolean      'localize and seed once : Activate can fire again when the help closes
Private cpSvgText                       As String
Private cpInfoText                      As String       'the dump of a previous pass, seeded between Load and Show
Private cpProjectionLabel               As String       'the projection the dump was detected as
Private cbConfirmed                     As Boolean      'Validate was pressed : the collection may be read
Private cbCalibrates                    As Boolean      'the -info calibrates the SVG : set, as opposed to declined
Private cbHasBounds                     As Boolean      'the -info also holds WGS84 bounds : geocoding can be offered


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get UfI18nID() As peI18N_CONTAINER_NAMES
    UfI18nID = peI18N_CONTAINER_NAME_UFSOURCEGEOREF
End Property

Public Property Let SvgText(ByVal sSvgText As String)
    cpSvgText = sSvgText
End Property

Public Property Get SvgText() As String
    SvgText = cpSvgText
End Property

'-- InfoText is seeded between Load and Show, and read back from the box : what the caller gets is
'   what the user left there, not what it handed over, and the text that Me>EvaluateInfo has read
Public Property Let InfoText(ByVal sInfo As String)
    cpInfoText = sInfo
End Property

Public Property Get InfoText() As String
    InfoText = WithoutCommandLines(Me.CTxBox_ProjInf.Text)
End Property

Public Property Get Confirmed() As Boolean
    Confirmed = cbConfirmed
End Property

Public Property Get Calibrates() As Boolean
    Calibrates = cbCalibrates
End Property

Public Property Get ProjectionLabel() As String
    ProjectionLabel = cpProjectionLabel
End Property

'-- geocoding is a capability : wanted only when the dump holds bounds and the box stayed ticked
Public Property Get GeocodingWanted() As Boolean
    GeocodingWanted = (cbHasBounds And Me.ChkBox_GeoCodg.Value)
End Property


'----------------------------------------------------------
' Events (UserForm)
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Localizes the form, then starts from an empty -info
'-- Prerequisites : Me>SvgText set between Load and Show ; Me>InfoText optionally seeded
'-- Invoked       : event
'-- N.B           : nothing is read from the source settings. A stored ProjectionInfo is compact -
'                   it lacks the "Bounds" blocks a calibration needs - so it cannot be fed back :
'                   georeferencing always starts from the -info of the import
'----------------------------------------------------------
Private Sub UserForm_Activate()

    On Error GoTo ErrH:

    If cbLocalized Then Exit Sub

    ThisWorkbook.Maps.MapsLocalizer.LocalizeForm Me
    cbLocalized = True
    '-- a previous pass of this session comes back as it was left - a session cache, not a setting :
    '   setting a non-empty text fires Change, which evaluates it, so only an empty one asks here
    Me.CTxBox_ProjInf.Text = cpInfoText
    If Len(cpInfoText) = 0 Then EvaluateInfo
    
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Activate", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Turns the window's X into a cancel that only hides the form
'-- Prerequisites : none
'-- Invoked       : event
'-- N.B           : here the form collects and the caller writes : ufSvgImportWizard reads this form back,
'                   and ImportSvgInteractive writes. An unload would lose what was collected, so the form
'                   is hidden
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
'-- Purpose       : A pasted or loaded -info is evaluated at once
'-- Prerequisites : Me>SvgText set
'-- Invoked       : event
'-- N.B           : each evaluation scans the whole SVG. A paste or a load fires one Change ;
'                   typing the dump by hand would rescan at every key
'----------------------------------------------------------
Private Sub CTxBox_ProjInf_Change()

    On Error GoTo ErrH:

    EvaluateInfo

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".CTxBox_ProjInf_Change", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Loads an -info file into the text box - which evaluates it
'-- Prerequisites : none
'-- Invoked       : event
'-- N.B           : read as UTF-8, what Out-File -Encoding utf8 writes. A plain ">" redirection
'                   in Windows PowerShell 5.1 writes UTF-16 and would read as garbage : the dump
'                   then simply does not calibrate, and the status says so
'----------------------------------------------------------
Private Sub CmdBtn_LoadInf_Click()

    On Error GoTo ErrH:

Dim vPath As Variant


    vPath = Application.GetOpenFilename("mapshaper -info (*.txt),*.txt", , GetText("RBN_CSTRIBBN_MSG_TITL_PICKINFO"), , False)
    If VarType(vPath) = vbString Then Me.CTxBox_ProjInf.Text = fmodFilesFunctions.ReadFileUtf8(CStr(vPath))

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".CmdBtn_LoadInf_Click", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Validates : hands the collection back to ufSvgImportWizard
'-- Prerequisites : none
'-- Invoked       : event
'-- N.B           : an -info that does not calibrate, or an empty box, is a declined georeferencing :
'                   there is no "later", so the user confirms it. Me>Calibrates tells the two cases apart
'-- N.B           : Me.Hide, not Unload : see Me>UserForm_QueryClose
'----------------------------------------------------------
Private Sub CmdBtn_VldGRef_Click()

    On Error GoTo ErrH:

    If Not cbCalibrates Then
        If MsgBox(GetText("MBX_USRWARNG_MSG_TEXT_GEOREFCONFIRMNONE"), vbQuestion + vbOKCancel) <> vbOK Then Exit Sub
    End If

    cbConfirmed = True
    Me.Hide

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".CmdBtn_VldGRef_Click", Err.Description, Erl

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
'-- Purpose       : Dry run of the -info against the SVG, writing Nothing to the source : shows
'                   the detected projection or why the dump cannot calibrate, fills the four
'                   bounds, and offers geocoding only when calibration and bounds both hold
'-- Prerequisites : Me>SvgText set
'-- Invoked       : Me>UserForm_Activate, >CTxBox_ProjInf_Change
'-- N.B           : the same tests, in the same order, as mxMapsSvgImport>ApplySvgGeoreferencing :
'                   what this shows is what closing writes. The bounds are shown in the "."
'                   format they are stored in
'----------------------------------------------------------
Private Sub EvaluateInfo()

Dim sInfo           As String, sLabel As String
Dim dX1 As Double, dY1 As Double, dX2 As Double, dY2 As Double
Dim dW As Double, dS As Double, dE As Double, dN As Double

    sInfo = WithoutCommandLines(Me.CTxBox_ProjInf.Text)
    cbCalibrates = False
    cbHasBounds = False
    cpProjectionLabel = vbNullString
    
    If Len(Trim$(sInfo)) > 0 Then
        With ThisWorkbook.Maps.MapsSvgImport
            cbCalibrates = .ComputeDrawnProjectedBounds(cpSvgText, sInfo, dX1, dY1, dX2, dY2)
            If cbCalibrates Then cbHasBounds = .ParseMapshaperBounds(sInfo, dW, dS, dE, dN)
        End With
    End If

    '-- status
    If Len(Trim$(sInfo)) = 0 Then
        Me.CLabel_PrjStat.Caption = GetText("UFM_UFSRCGEO_MSG_TEXT_WAITINFO")
    ElseIf Not cbCalibrates Then
        Me.CLabel_PrjStat.Caption = GetText("UFM_UFSRCGEO_MSG_TEXT_UNUSABLEINFO")
    Else
        With ThisWorkbook.Maps.MapsProjections
            sLabel = .GetLabel(.GetProjectionCodeFromProj4(sInfo))
        End With
        If Len(sLabel) = 0 Then sLabel = "?"
        cpProjectionLabel = sLabel                      'the wizard reads it for its summary
        Me.CLabel_PrjStat.Caption = GetText("UFM_UFSRCGEO_MSG_TEXT_PROJDETECTED") & " " & sLabel & _
            IIf(cbHasBounds, vbNullString, vbCrLf & GetText("UFM_UFSRCGEO_MSG_TEXT_NOBOUNDS"))
    End If

    '-- bounds : shown only when they will be written
    If cbHasBounds Then
        Me.CTxBox_WestLng = Trim$(Str$(dW)): Me.CTxBox_SouthLt = Trim$(Str$(dS))
        Me.CTxBox_EastLng = Trim$(Str$(dE)): Me.CTxBox_NorthLt = Trim$(Str$(dN))
    Else
        Me.CTxBox_WestLng = vbNullString: Me.CTxBox_SouthLt = vbNullString
        Me.CTxBox_EastLng = vbNullString: Me.CTxBox_NorthLt = vbNullString
    End If

    '-- geocoding : offered, and ticked by default, only when it can be written
    Me.ChkBox_GeoCodg.Enabled = cbHasBounds
    Me.ChkBox_GeoCodg.Value = cbHasBounds

End Sub

'----------------------------------------------------------
'-- Purpose       : Blanks the command lines of a text copied from the web console of mapshaper, which
'                   echoes each command after a ">"
'-- Prerequisites : none
'-- Invoked       : Me>InfoText, >EvaluateInfo
'-- Args          : sInfo - the text of the box
'-- Returns       : the text without its commands
'-- N.B           : an echoed command can hold "bounds" or "+proj=", which the parsers of mxMapsSvgImport
'                   look for
'----------------------------------------------------------
Private Function WithoutCommandLines(ByVal sInfo As String) As String

    On Error GoTo ErrH:

Dim avLines     As Variant
Dim lLine       As Long

    avLines = Split(Replace(Replace(sInfo, vbCrLf, vbLf), vbCr, vbLf), vbLf)
    For lLine = LBound(avLines) To UBound(avLines)
        If Left$(LTrim$(avLines(lLine)), 1) = ">" Then avLines(lLine) = vbNullString
    Next lLine
    WithoutCommandLines = Join(avLines, vbCrLf)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "ufSourceGeoreferencing.WithoutCommandLines", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Wrapper for ThisWorkbook.Maps.MapsLocalizer.GetText function
'-- Prerequisites : None
'-- Invoked       : Me>CmdBtn_VldGRef_Click, >CmdBtn_LoadInf_Click, >EvaluateInfo
'-- Args          : text ID
'-- Returns       : localized text
'----------------------------------------------------------
Private Function GetText(ByVal sText As String) As String
    GetText = ThisWorkbook.Maps.MapsLocalizer.GetText(sText)
End Function

